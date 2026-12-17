"""Evidence-first plan builder. Prefer explicit fields to inferred page content."""
import json
import re
from pathlib import Path
from zipfile import ZipFile
from audit import norm, tokens, contains
from office import sha, inside


def many(value):
    return value if isinstance(value,list) else ([] if value is None else [value])


def first(obj, *keys):
    if isinstance(obj,dict):
        return next((obj[k] for k in keys if obj.get(k) not in (None,"",[])),None)


def text(v):
    return v.strip() if isinstance(v,str) else ""


def ref(file,unit,quote,support,**extra):
    return dict(file=file,unit=unit,quote=quote,supports=support,**extra)


def leaves(obj, path="#"):
    """Only consider material-bearing fields. Never use case labels as science."""
    if isinstance(obj,list):
        for i,v in enumerate(obj):
            yield from leaves(v,path+"/"+str(i))
    elif isinstance(obj,dict):
        for k,v in obj.items():
            if k.lower() not in ("instructions","task","mode","output_contract","workorder","evaluation"):
                yield from leaves(v,path+"/"+k.replace("~","~0").replace("/","~1"))
    elif text(obj):
        yield path,obj


def relevant_refs(index, phrases, limit=7):
    """Exact, inspectable matches only. No semantic verification is implied."""
    hits=[]
    for file,item in index.items():
        if item["kind"] not in ("pdf","txt","docx","csv","xlsx","json","md","tsv") or \
                Path(file).name in ("task.md","case.json","slide-workorder.json"):
            continue
        for unit,passage in item["units"].items():
            if item["kind"]=="json" and not unit.startswith("#/"):
                continue
            if not passage.strip():
                continue
            flat=norm(passage)
            for phrase in phrases:
                s=norm(phrase)
                if len(s)<4:
                    continue
                if s in flat or (len(flat)>=8 and flat in s):
                    hits.append((2,ref(file,unit,s if s in flat else flat,"verbatim match")))
                    break
                match=tokens(s)&tokens(flat)
                if match and any(len(v)>2 for v in match) and len(flat)<240:
                    hits.append((1,ref(file,unit,flat,"numeric candidate; check population and units",candidate=True)))
                    break
    return [x[1] for x in sorted(hits,key=lambda x:-x[0])[:limit]]


def material_records(inp, index):
    candidates=[]
    name=next((p for p in index if Path(p).name=="material.json"),None)
    if name:
        data=json.loads(inside(inp,name).read_text("utf-8-sig"),parse_float=str)
        def walk(obj,path="#"):
            if isinstance(obj,list):
                for n,v in enumerate(obj):
                    yield from walk(v,path+"/"+str(n))
            elif isinstance(obj,dict):
                head=next((k for k in ("claim","headline","finding","statement","takeaway","title","text","summary","content","主张","标题","结论")
                           if text(obj.get(k))),None)
                if head:
                    refs=[]
                    for key,val in leaves(obj,path):
                        if key.split("/")[-1] in ("id","file","path","role","type","url","language","image","figure_file"):
                            continue
                        if key.count("/")<=path.count("/")+2 and len(val)<=1400:
                            refs.append(ref(name,key,val,key.split("/")[-1]))
                    yield dict(obj,claim=text(obj[head]),_refs=refs,role=first(obj,"role","type","section","页型"))
                for k,v in obj.items():
                    if k in ("evidence","references","sources","table","rows","instructions","output_contract","metadata"):
                        continue
                    key=path+"/"+k.replace("~","~0").replace("/","~1")
                    if isinstance(v,(dict,list)):
                        yield from walk(v,key)
                    elif not head and text(v) and re.search(r"question|objective|methods?|results?|findings?|limitations?|discussion|abstract|conclusion|背景|目的|问题|方法|结果|局限|结论",k,re.I):
                        yield dict(claim=v,role=k,_refs=[ref(name,key,v,k)])
            elif text(obj):
                yield dict(claim=obj,_refs=[ref(name,path,obj,"source statement")])
        candidates=list(walk(data))
    if not candidates:
        for file,item in index.items():
            if item["kind"] not in ("txt","pdf","docx","md") or Path(file).name=="task.md":
                continue
            for key,paragraph in item["units"].items():
                for s in re.split(r"(?<=[。！？])|(?<=[.!?])\s+",norm(paragraph)):
                    if 9<=len(s)<=200 and not re.match(r"https?://",s):
                        candidates.append(dict(claim=s,_refs=[ref(file,key,s,"source excerpt")],_excerpt=True))
                    if len(candidates)>=100:
                        return candidates
    return candidates


def title(slide):
    items=slide["shapes"]
    return next((s for s in items if s.get("type") in ("title","ctrTitle") and s["text"]),
                next((s for s in items if s["text"] and s["kind"]=="sp"),None))


def edit_page(page,slide,num,req,issues):
    ops=[]
    notes=slide["notes"]
    head=title(slide)
    claim=head["text"] if head else ""
    changes=[e for e in req.get("edits",[]) if isinstance(e,dict)
             and str(first(e,"slide","page","slide_number","slide_no","page_number","source","slide_index"))==str(num)]
    current_values={}
    reasons=[]
    for edit in changes:
        if not isinstance(edit,dict):
            issues.append(f"p{num}: interpret edit in workorder")
            continue
        ident=first(edit,"id","shape_id","object_id","shape","object","target","name","object_name","shape_name")
        old=first(edit,"find","old","old_text","from","before")
        replace=first(edit,"text","new","new_text","to","after","replacement","replace")
        if not isinstance(replace,str):
            issues.append(f"p{num}: edit lacks explicit replacement")
            continue
        if ident in ("notes","speaker_notes") or edit.get("notes") is True:
            if old is not None and notes.count(old)!=1:
                issues.append(f"p{num}: notes match not unique")
                continue
            notes=notes.replace(old,replace,1) if old is not None else replace
        else:
            found=[s for s in slide["shapes"] if str(ident)==str(s["id"]) or s["name"]==ident or
                   ("ph" in edit and s.get("ph")==edit["ph"])]
            if len(found)!=1:
                issues.append(f"p{num}: identify edit object {ident!r}")
                continue
            shape=found[0]
            op={"id":shape["id"],"text":replace}
            current=shape["text"]
            if "cell" in edit:
                r,c=edit["cell"]
                if min(r,c)<1:
                    raise ValueError("cell is 1-based")
                op["cell"]=[r,c]
                current=shape["cells"][r-1][c-1]
            selector=(shape["id"],tuple(op.get("cell",[])))
            current=current_values.get(selector,current)
            if old is not None:
                if current.count(old)!=1:
                    issues.append(f"p{num}: edit match not unique for #{ident}")
                    continue
                op["find"]=old
            current_values[selector]=current.replace(old,replace,1) if old is not None else replace
            if head==shape:
                claim=current_values[selector]
            ops.append(op)
        reasons.append(text(first(edit,"reason","why")) or "explicit workorder edit")
    page.update(source=num,claim=claim or page["role"])
    if notes!=slide["notes"]:
        page["notes"]=notes
    if reasons:
        page.update(ops=ops,why=" · ".join(dict.fromkeys(reasons)))
    else:
        page.update(keep=True,why="preserved pending explicit instruction")


def layout_for(deck,entry):
    layouts=deck["layouts"]
    requested=first(entry,"layout","layout_index","layout_name")
    if requested is not None:
        chosen=[(i,l) for i,l in enumerate(layouts,1) if str(i)==str(requested) or l.get("name")==requested]
        if len(chosen)!=1:
            raise ValueError(f"layout not resolved: {requested}")
        return chosen[0]
    def score(row):
        items=row[1]["shapes"]
        title=any(s.get("type")=="title" for s in items)
        body=sum(s.get("type") in ("body","obj") for s in items)
        return (title,body==1,-body)
    return max(enumerate(layouts,1),key=score)


def fit_size(s,w,lo,hi):
    columns=sum(1 if ord(c)>255 else 0.53 for c in s)
    return min(hi,max(lo,int(w*69/max(columns,1))))


def transfer_image(inp,work,base,s,refs):
    part=s["media"]
    if Path(part).suffix.lower() not in (".jpg",".jpeg",".png"):
        return None
    with ZipFile(inside(inp,base)) as z:
        data=z.read(part)
    out=work/("source-"+sha(data)[:12]+"-"+sha((base+part).encode())[:8]+Path(part).suffix)
    out.write_bytes(data)
    trace=dict(file=base,unit=part,sha256=sha(inside(inp,base).read_bytes()),image_sha256=sha(data),engine="OOXML")
    Path(str(out)+".json").write_text(json.dumps(trace,ensure_ascii=False),"utf-8")
    refs.append(dict(file=base,unit=part,visual=s["name"],supports="transferred original image"))
    return dict(kind="image",crop=out.name,alt=s["name"],name=s["name"])


def compose_page(page,record,entry,target,inp,work,index,source,base,issues,no):
    refs=list(record.get("_refs",[]))
    head=title(source) if source else None
    claim=record.get("claim") or (head["text"] if head else "")
    if not claim:
        raise ValueError(f"p{no}: no supported claim. Supply material or complete the plan manually.")
    paragraphs=[]
    assets=[]
    prior_label=""
    if source:
        for s in source["shapes"]:
            if head==s or s.get("type") in ("dt","ftr","sldNum"):
                continue
            if s["name"].lower() in ("source","citation","reference","来源","出处") and s.get("text"):
                prior_label=s["text"]
            elif s.get("cells"):
                assets.append(dict(kind="table",rows=s["cells"],name=s["name"]))
            elif s.get("media"):
                pic=transfer_image(inp,work,base,s,refs)
                if pic:
                    assets.append(pic)
                else:
                    issues.append(f"p{no}: inspect unsupported original picture {s['name']}")
            elif s["kind"]=="sp" and s["text"]:
                paragraphs.append(s["text"])
            elif s["kind"] in ("graphicFrame","grpSp"):
                issues.append(f"p{no}: complex object requires separate transfer {s['name']}")
    else:
        for k in ("body","bullets","points","detail","details","content","finding","text","limitation","caption","要点","正文"):
            for v in many(record.get(k)):
                if text(v) and text(v)!=claim and text(v) not in paragraphs:
                    paragraphs.append(text(v))
        table=first(record,"table","rows")
        if isinstance(table,dict):
            table=table.get("rows")
        if isinstance(table,list) and table and all(isinstance(r,list) and r for r in table):
            assets.append(dict(kind="table",rows=[[str(v) for v in row] for row in table],name="Data"))
        image=first(record,"image","figure_file","image_path")
        if isinstance(image,str):
            if image in index and Path(image).suffix.lower() in (".png",".jpg",".jpeg"):
                assets.append(dict(kind="image",file=image,alt=text(record.get("caption")) or image,name="Figure"))
                refs.append(dict(file=image,unit="image",visual=text(record.get("caption")) or image,supports="source figure"))
            else:
                issues.append(f"p{no}: missing or unsupported figure {image}")
    for e in many(record.get("evidence")):
        if isinstance(e,dict) and e.get("file") and e.get("unit"):
            refs.append(dict(e,supports=e.get("supports",claim)))
    layout,desc=layout_for(target,entry)
    width,height=target["size_inches"]
    slots=desc["shapes"]
    t=next((s for s in slots if s.get("type") in ("title","ctrTitle")),None)
    body=next((s for s in slots if s.get("type") in ("body","obj") and s.get("box")),None)
    tx,ty,tw,th=t["box"] if t and t["box"] else [.06*width,.06*height,.88*width,.17*height]
    # In a bare Office template resized from 10 × 7.5, title and body
    # can both retain 9-inch extents. Reflow only these default slots.
    resized=(t and body and t.get("box") and body.get("box") and width>12.8 and
             len([s for s in slots if s.get("type") in ("body","obj")])==1 and
             abs(tw-9)<.01 and abs(tx-.5)<.01 and abs(body["box"][2]-9)<.01 and
             all("ph" in s for s in slots) and not entry.get("fixed_geometry"))
    title_spec={"ph":t["ph"]} if t else {"box":[tx,ty,tw,th]}
    if resized:
        tx,tw=.065*width,.87*width
        title_spec["box"]=[tx,ty,tw,th]
    ops=[dict(title_spec,text=claim,size=fit_size(claim,tw,22,34),name="Claim")]
    top=max(ty+th+.12,.23*height)
    bottom=min([.87*height]+[s["box"][1]-.12 for s in slots if s.get("type") in ("ftr","dt","sldNum") and s["box"] and s["box"][1]>.7*height])
    x,w=.06*width,.88*width
    if body:
        x,y,w,h=body["box"]
        top=max(y,top)
        # Prefer the available canvas when a layout has room on both sides.
        if resized or len(assets) and paragraphs and w<width*.62:
            x,w=.06*width,.88*width
    if bottom-top<1.1:
        raise ValueError(f"p{no}: choose a layout with usable content area")
    height_left=bottom-top-.42
    if paragraphs:
        col=w*(.45 if assets else 1)
        txt="\n".join(paragraphs)
        region={"box":[x,top,col,height_left]}
        if not assets and body and body["box"][1]+body["box"][3]<bottom-.30 and body["box"][1]>=ty+th:
            region={"ph":body["ph"]}
        size=16 if len(txt)>220 else 21 if assets or len(txt)>100 else 25
        ops.append(dict(region,name="Evidence",text=txt,size=size,center_y=len(txt)<180,
                        paragraph_gap=12 if len(paragraphs)>1 else 0))
        if len(txt)>max(80,col*height_left*9):
            issues.append(f"p{no}: dense text; shorten or move details to notes")
        x+=col+.16
        w-=col+.16
    for j,obj in enumerate(assets):
        span=height_left/len(assets)
        obj["box"]=[x,top+j*span,w,span-.09]
        if obj["kind"]=="table":
            obj["size"]=max(12,min(21,int(span*44/len(obj["rows"]))))
            if len(obj["rows"])<=4 and len(assets)==1:
                h=min(obj["box"][3],len(obj["rows"])*.92)
                obj["box"][1]+=(obj["box"][3]-h)/2
                obj["box"][3]=h
        ops.append(obj)
    notes=text(first(record,"notes","speaker_notes","讲稿")) or (source or {}).get("notes") or " ".join([claim]+paragraphs)
    if not refs or source:
        refs.extend(relevant_refs(index,[claim]+paragraphs+[notes]))
    if source:
        refs.extend(original_refs(index,base,page["source"],source))
    label=text(first(record,"citation","source_label","reference","出处")) or prior_label
    if not label and refs:
        r=next((r for r in refs if not r.get("candidate")),None)
        if r:
            label=Path(r["file"]).name
            if not r["unit"].startswith("#/"):
                label+=" · "+r["unit"]
    if label:
        ops.append(dict(name="Source",box=[.06*width,bottom-.36,width*.88,.36],size=12,text=label))
    page.update(claim=claim,ops=ops,notes=notes,evidence=refs,layout=layout,
                why="transfer into target layout" if source else "compose from located research material")


def original_refs(index,name,num,slide):
    out=[]
    for k in ("s","n"):
        key=k+str(num)
        s=index[name]["units"].get(key,"").strip()
        if s:
            out.append(ref(name,key,s[:1000],"original placement only",origin_only=True))
    return out


def draft(req,index,decks,inp,work):
    order=req.get("workorder") or {}
    mode=req.get("mode") or ("edit" if req.get("start") else "generate")
    base=req.get("start" if mode=="edit" else "template")
    if base not in decks or "error" in decks[base]:
        raise ValueError(f"missing or unreadable {mode} base deck: {base}")
    target=decks[base]
    start=req.get("start")
    if mode=="adapt" and (start not in decks or "slides" not in decks[start]):
        raise ValueError("missing or unreadable starting deck for adaptation")
    original=decks[start]["slides"] if mode!="generate" else []
    records=material_records(inp,index)
    roles=req.get("order") or []
    entries=first(order,"slides","pages","slide_plan","page_plan","slide_order") or []
    if not isinstance(entries,list):
        entries=[]
    count=req.get("count") or len(roles) or len(entries) or len(original) or len(records)
    if not isinstance(count,int) or count<=0:
        raise ValueError("no page count or usable material")
    if mode=="edit" and count!=len(original):
        raise ValueError("edit changes page count; explicitly map source/drop/insertion in a manual plan")
    issues=[]
    duration=req.get("seconds") or min(count*45,req.get("max_seconds") or count*45)
    for key in ("seconds","audience","language","count","mode"):
        if not req.get(key):
            issues.append("confirm inferred or unspecified "+key)
    plan=dict(mode=mode,base=base,count=count,seconds=duration,language=req.get("language") or "unspecified",
              audience=req.get("audience") or "unspecified",pages=[],uncertainty=[],unmet=issues,auto=True)
    if mode=="adapt":
        plan["start"]=start
    by_page={str(first(e,"slide","page","number","slide_number") or n):e
             for n,e in enumerate(entries,1) if isinstance(e,dict)}
    available=list(range(len(records)))
    for i in range(count):
        num=i+1
        entry=by_page.get(str(num),{})
        role=(roles[i] if i<len(roles) else None) or first(entry,"role","type","slide_type")
        if isinstance(role,dict):
            role=first(role,"role","type","slide_type")
        role=text(role)
        rid=first(entry,"material_id","claim_id","evidence_id")
        record={}
        choice=next((j for j in available if rid and rid==first(records[j],"id","claim_id","material_id")),None)
        if choice is None:
            choice=next((j for j in available if role and role.casefold()==text(records[j].get("role")).casefold()),None)
        if choice is None and available and mode=="generate":
            choice=available[0]
        if choice is not None:
            record=records[choice]
            available.remove(choice)
        sec=entry.get("seconds",round(duration*num/count)-round(duration*i/count))
        page=dict(role=role or text(record.get("role")) or f"Slide {num}",seconds=sec)
        if mode=="edit":
            src=original[i]
            edit_page(page,src,num,req,issues)
            phrases=[page["claim"],page.get("notes",src["notes"])]+[s["text"] for s in src["shapes"]]
            page["evidence"]=record.get("_refs",[])+relevant_refs(index,phrases)+original_refs(index,start,num,src)
        else:
            src=None
            if mode=="adapt":
                j=first(entry,"source_slide","source_page","source") or (req.get("source_order") or list(range(1,count+1)))[i]
                if not isinstance(j,int) or not 1<=j<=len(original):
                    raise ValueError(f"p{num}: specify original source slide")
                page["source"]=j
                src=original[j-1]
                # Do not use unrelated material titles to overwrite original titles.
                record={"_refs":record.get("_refs",[])} if record else {}
            if record.get("_excerpt"):
                issues.append(f"p{num}: verify source excerpt and narrative role")
            compose_page(page,record,entry,target,inp,work,index,src,start,issues,num)
        seen=set()
        refs=[]
        for item in page["evidence"]:
            key=(item["file"],item["unit"],item.get("quote"),item.get("visual"))
            if key not in seen or item.get("bindings"):
                refs.append(item)
            seen.add(key)
        page["evidence"]=refs
        plan["pages"].append(page)
    if mode=="edit" and all(p.get("keep") for p in plan["pages"]):
        issues.append("no executable edits found; read workorder and supply authorized operations")
    if mode=="adapt":
        plan["drop"]=sorted(set(range(1,len(original)+1))-{p["source"] for p in plan["pages"]})
        if plan["drop"]:
            issues.append("check omitted or merged slides "+str(plan["drop"]))
    return plan

