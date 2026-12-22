"""Read-only comparisons against the reopened deck. No edits, planning, or permissions inferred."""
import re


def pick(obj, *keys):
    return next((obj[k] for k in keys if k in obj), None)


def norm(s):
    return " ".join(str(s).casefold().split())


def lang(s):
    x = norm(s).replace("_", "-")
    if x in ("zh", "zh-cn", "zh-hans", "chinese", "中文", "简体中文"):
        return "zh"
    if x in ("en", "en-us", "en-gb", "english", "英文", "英语"):
        return "en"
    return x


def number(x):
    return int(x) if str(x).isdecimal() and len(str(x))<12 else None


def many(x):
    return x if isinstance(x, list) else ([] if x is None else [x])


def selectors(items, page=None):
    """Source page (1-based), shape id/name or notes, optional 1-based cell. Unknown rules stay reviewable."""
    for item in many(items):
        if isinstance(item, dict) and item and all(number(k) for k in item):
            for p, objects in item.items():
                yield from selectors(objects, int(p))
            continue
        if isinstance(item, str):
            m = re.fullmatch(r"(?:slide|page|s|p)?\s*(\d+)\s*[:/#.]\s*(?:shape|object|id|#)?\s*(.+)", item, re.I)
            item = {"slide":m[1],"id":m[2]} if m else {"name":item}
        if number(item):
            item = {"id":item}
        obj = item if isinstance(item, dict) else {}
        n = pick(obj, "slide", "page", "slide_number", "source")
        n = number(n) if n is not None else page
        ids = pick(obj, "shapes", "objects", "shape_ids", "object_ids")
        if ids is not None:
            yield from selectors(ids, n)
            if not obj.get("notes"):
                continue
        k = pick(obj, "id", "shape_id", "object_id", "name", "shape_name", "object_name", "target", "shape", "object")
        if obj.get("notes") is True or norm(k) in ("notes", "speaker_notes", "speaker notes", "备注"):
            k = "@notes"
        c = obj.get("cell")
        if not n or not isinstance(k, (str,int)) or not k or (c is not None and
                (not isinstance(c,list) or len(c)!=2 or not all(number(i) for i in c))):
            yield None
        else:
            yield (n, number(k) or k, tuple(map(int,c)) if c else None)


def match(rule, n, item, cell):
    if not rule or rule[0]!=n:
        return False
    k = rule[1]
    return (k==item.get("id") or k==item.get("name")) and (rule[2] is None or rule[2]==cell)


def value(obj, cell):
    if cell:
        r,c = cell
        grid = obj.get("cells",[])
        return grid[r-1][c-1] if 0<r<=len(grid) and 0<c<=len(grid[r-1]) else None
    return obj.get("text")


def changes(before, after):
    """Report actual native object or cell deltas. ID spaces are local to each slide."""
    if any(before.get(k)!=after.get(k) for k in ("notes","notes_sha256")):
        yield {"id":"@notes"},None
    left,right = ({s["id"]:s for s in page["shapes"]} for page in (before,after))
    for k in sorted(set(left)|set(right)):
        a,b = left.get(k,{}),right.get(k,{})
        if a==b:
            continue
        x,y = a.get("cells"), b.get("cells")
        if (x and y and list(map(len,x))==list(map(len,y)) and
                all(a.get(f)==b.get(f) for f in ("kind","ph","name","box"))):
            diff = [(r,c) for r,(row,other) in enumerate(zip(x,y),1)
                    for c,(s,t) in enumerate(zip(row,other),1) if s!=t]
            if diff:
                for cell in diff:
                    yield a,cell
                continue
        yield a or b,None


def check_order(case: dict, order: dict, plan: dict, original: dict, final: dict) -> list[dict]:
    """Return independent pass/fail/review rows. Compare case and workorder separately."""
    rows = []
    def add(name, ok, detail):
        rows.append(dict(name=name,status="review" if ok is None else "pass" if ok else "fail",detail=str(detail)))

    pages,old,new = plan["pages"],original["slides"],final["slides"]
    mode = plan["mode"]
    mapped = [p.get("source") for p in pages]
    if mode=="edit":
        by_part = {s["part"]:i for i,s in enumerate(old,1)}
        saved = [by_part.get(s["part"]) for s in new]
        add("source_order",saved==mapped,f"original slide numbers by saved part: {saved}, plan: {mapped}")
        mapped = saved
    if mode=="adapt":
        add("adaptation_map",None if any(not n for n in mapped) else True,f"declared original pages: {mapped}")
    groups = {i:[] for i in range(1,len(old)+1)}
    for j,(n,slide) in enumerate(zip(mapped,new)):
        for source in ([n]+(many(pages[j].get("merged_from")) if mode=="adapt" else [])):
            if isinstance(source,int) and source in groups:
                groups[source].append(slide)
    roles = [pick(p,"slide_type","type","role") for p in pages]
    secs = sum(p.get("seconds",0) for p in pages)
    text = "\n".join(s["text"] for slide in new for s in slide["shapes"])
    add("mode",mode in ("edit","generate","adapt"),mode)
    add("slide_count",len(new)==len(pages)==plan["count"],f"plan={plan['count']}, saved={len(new)}")
    add("planned_time",secs==plan["seconds"],f"page allocations={secs}s, planned={plan['seconds']}s; not measured")
    labels = lang(plan.get("language"))
    han,latin = len(re.findall(r"[\u3400-\u9fff]",text)),len(re.findall(r"[A-Za-z]+",text))
    seen = (labels=="zh" and han>0) or (labels=="en" and latin>0 and latin>=han)
    add("language_script",True if seen else None,f"{labels}, visible Han characters={han}, Latin runs={latin}. Check mixed-language text visually")
    add("page_roles",all(roles) and len(roles)==len(new),f"declared order: {roles}")
    if mode=="edit":
        for page in pages:
            n=page.get("source")
            if page.get("keep") and n in groups:
                add(f"keep.{n}",groups[n]==[old[n-1]],"untouched slide and notes, including shape fingerprints")
    else:
        # When a title placeholder was written once, its actual text anchors the planned order.
        for i,(page,slide) in enumerate(zip(pages,new),1):
            title=[op for op in page.get("ops",[]) if op.get("ph")==0]
            if len(title)==1 and "text" in title[0] and "find" not in title[0]:
                saved=[s.get("text") for s in slide["shapes"] if s.get("ph")==0]
                add(f"title_slot.{i}",list(map(norm,saved))==[norm(title[0]["text"])],
                    f"planned title slot on page {i} compared with reopened PPTX")

    for tag,raw in (("case",case),("workorder",order)):
        if not isinstance(raw,dict):
            add(tag,None,"expected a JSON object")
            continue
        obj = {}
        for section in ("constraints","requirements","scope","permissions","edit_scope"):
            if isinstance(raw.get(section),dict):
                obj.update(raw[section])
        obj.update(raw)
        for attr,fields,actual,canon in (
                ("mode",("mode","task_mode"),mode,norm),
                ("count",("slide_count","total_slide_count","total_slides","page_count","count"),len(new),number),
                ("seconds",("duration_seconds","time_seconds","total_seconds","seconds","time_budget_seconds"),secs,number),
                ("language",("language","presentation_language","output_language"),plan.get("language"),lang),
                ("audience",("audience","target_audience"),plan.get("audience"),norm)):
            required=pick(obj,*fields)
            if required is not None:
                is_simple = isinstance(required,(int,str)) and canon(required) is not None
                add(tag+"."+attr,canon(required)==canon(actual) if is_simple else None,
                    f"required={required}, {'saved' if attr=='count' else 'planned'}={actual}")
        minutes=pick(obj,"duration_minutes","time_minutes")
        if minutes is not None:
            add(tag+".minutes",secs==minutes*60 if type(minutes) in (float,int) else None,f"{minutes} min, planned={secs}s")
        seq=pick(obj,"fixed_order","fixed_slide_order","slide_order","page_order","slide_types","fixed_page_order","source_order")
        if isinstance(seq,str):
            seq=re.split(r"\s*(?:->|→|[,，、;；|])\s*",seq)
        if isinstance(seq,list):
            if len(seq)!=len(new):
                add(tag+".order_length",False,f"expected={len(seq)}, saved={len(new)}")
            for i,part in enumerate(seq[:min(len(new),len(pages))]):
                role=pick(part,"role","type","slide_type","page_type") if isinstance(part,dict) else part
                src=pick(part,"source","source_slide","source_page") if isinstance(part,dict) else number(part)
                if src is not None:
                    actual=(i+1 if mode=="generate" else mapped[i])
                    add(f"{tag}.source.{i+1}",actual==number(src),f"expected={src}, mapped={actual}")
                if isinstance(role,str) and not number(role):
                    add(f"{tag}.role.{i+1}",norm(roles[i])==norm(role),f"required={role}, declared={roles[i]}")
                elif src is None:
                    add(f"{tag}.order.{i+1}",None,part)
        elif seq is not None and not isinstance(seq,bool):
            add(tag+".order",None,"inspect unsupported order representation")
        if mode=="generate" and not any(k in obj for k in ("preserve_objects","locked_objects","must_preserve_objects")):
            continue
        if mode!="generate":
            if pick(obj,"preserve_order","keep_order") or seq is True:
                actual=[n for n in mapped if n]
                add(tag+".preserve_order",actual==sorted(actual),mapped)
            if pick(obj,"preserve_all","preserve_all_slides"):
                missing=[n for n,v in groups.items() if not v]
                add(tag+".retention",not missing,f"unmapped original slides: {missing}")
            for page in many(pick(obj,"locked_slides","preserve_slides","protected_slides","keep_slides")):
                n=number(page)
                ok=(n in groups and groups[n]==[old[n-1]]) if n and mode=="edit" else None
                add(f"{tag}.locked.{page}",ok,"original slide, notes, objects and saved fingerprints")
            if pick(obj,"preserve_notes","preserve_speaker_notes") or obj.get("allow_notes") is False:
                changed=[i for i,dest in groups.items() if not dest or any(s["notes"]!=old[i-1]["notes"] for s in dest)]
                add(tag+".notes",not changed,f"changed or omitted notes on source slides: {changed}")

        keep=pick(obj,"preserve_objects","locked_objects","must_preserve_objects","protected_objects","keep_objects")
        for i,rule in enumerate(selectors(keep),1):
            ok=None
            if rule:
                n,k,cell=rule
                src = old[n-1] if n in groups else None
                dest = groups.get(n,[]) if mode!="generate" else new[n-1:n]
                if src is not None and k=="@notes":
                    ok=bool(dest) and all(s["notes"]==src["notes"] for s in dest)
                elif src is not None:
                    start=[s for s in src["shapes"] if match(rule,n,s,cell)]
                    end=[s for page in dest for s in page["shapes"]]
                    if len(start)==1:
                        a=start[0]
                        if cell:
                            end=[s for s in end if s["id"]==a["id"] or mode!="edit" and s["name"]==a["name"]]
                            ok=value(a,cell) is not None and any(value(a,cell)==value(b,cell) for b in end)
                        elif mode=="edit":
                            ok=a in end
                        else:
                            # Rebuilding under a new master changes IDs. Compare meaningful payload only.
                            field=next((f for f in ("image_sha256","cells","text") if a.get(f)),None)
                            if field:
                                ok=any(a[field]==b.get(field) or field=="text" and a[field] in b.get("text","") for b in end)
            add(f"{tag}.preserve.{i}",ok,f"original page, object, cell: {rule or keep}")

        allowed=pick(obj,"allowed_objects","editable_objects","allowed_shapes","editable_shapes","allowed_edits")
        allowed_pages=pick(obj,"allowed_slides","editable_slides","allowed_pages")
        if allowed is None and allowed_pages is None:
            continue
        if mode!="edit":
            add(tag+".edit_scope",None,"object IDs can change across templates; verify permissions on the source mapping")
            continue
        ids=list(selectors(allowed))
        nums=[number(n) for n in many(allowed_pages)]
        if None in nums or None in ids:
            add(tag+".selectors",None,"unrecognized scope selectors; inspect workorder")
        for n,src in enumerate(old,1):
            dest=groups[n]
            if len(dest)!=1:
                add(f"{tag}.scope.{n}",obj.get("allow_delete"),"original slide absent or duplicated")
                continue
            delta=list(changes(src,dest[0]))
            if src!=dest[0] and not delta:
                add(f"{tag}.scope.{n}",None,"slide-level change outside the object inventory")
            for item,cell in delta:
                notes=item.get("id")=="@notes"
                permitted=allowed is None or (notes and obj.get("allow_notes") is True) or any(match(r,n,item,cell) for r in ids)
                if allowed_pages is not None and n not in nums:
                    permitted=False if None not in nums else None
                elif not permitted and None in ids:
                    permitted=None
                ref=f"source {n}, object {item['id']}" + (f", cell {cell}" if cell else "")
                add(f"{tag}.scope.{n}.{item['id']}"+(f".{cell[0]}.{cell[1]}" if cell else ""),permitted,ref)
            if not delta and src==dest[0]:
                add(f"{tag}.scope.{n}",True,"source slide unchanged")
        if None in mapped:
            add(tag+".insert",obj.get("allow_insert"),"verify inserted pages against supplied scope")
    return rows

