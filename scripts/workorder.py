"""Read case constraints, limit mutations to authorized targets and compare the reopened PPTX."""
import json
import math
from pathlib import Path, PurePosixPath
import re


def many(value):
    return value if isinstance(value, list) else ([] if value is None else [value])


def key(s):
    return re.sub(r"[\s_:-]+", "", str(s)).casefold()


def pick(obj, *names):
    if isinstance(obj, dict):
        return next((obj[k] for k in names if obj.get(k) is not None), None)


def num(x):
    if isinstance(x, int) and not isinstance(x, bool):
        return x
    if isinstance(x, str) and re.fullmatch(r"\s*\d+\s*", x):
        return int(x)


def language(s):
    x = key(s)
    if x in ("zh", "zhcn", "zhhans", "chinese", "mandarin", "中文", "简体中文", "汉语"):
        return "zh"
    if x in ("en", "enus", "engb", "english", "英文", "英语"):
        return "en"
    return x


def mode_name(value):
    x = key(value)
    return next((m for m, names in (
        ("edit", ("edit", "editing", "editexisting", "editdeck", "revision", "revise", "modify", "编辑", "修改", "局部编辑")),
        ("adapt", ("adapt", "adaptation", "templateadaptation", "transfer", "retemplate", "适配", "迁移", "模板适配")),
        ("generate", ("generate", "generation", "create", "new", "fromscratch", "生成", "新建"))
    ) if x in names), None)


def duration(value, minutes=False):
    m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*(minutes?|mins?|m|分钟|s|seconds?|secs?|秒)?\s*", str(value), re.I)
    if m:
        seconds = float(m[1]) * (60 if (m[2] or "").lower().startswith(("m", "分")) or minutes else 1)
        if math.isfinite(seconds) and seconds.is_integer():
            return int(seconds)


def task_rules(raw):
    """Only high-confidence declarations become executable restrictions. Keep other lines for review."""
    text = re.sub(r"[*\x60]", "", raw)
    text = re.sub(r"[ \t]+", " ", text)
    rules = {}
    for k, rx in (
        ("mode", r"(?:\b(?:task )?mode|模式)\s*[:：=]\s*([A-Za-z_-]+|生成|编辑|适配|迁移)"),
        ("count", r"(?:\b(?:exactly|total(?: of| slides)?|fixed|number of slides|slide[_ ]count)|总页数|页数|共|恰好|严格为|生成|制作)\s*[:：=]?\s*(\d+)(?:\s*(?:slides?|pages?|页|张))?"),
        ("max_count", r"(?:at most|up to|maximum(?: of)?|最多|不超过|至多)\s*(\d+)\s*(?:slides?|pages?|页|张)"),
        ("min_count", r"(?:at least|minimum(?: of)?|至少|不少于)\s*(\d+)\s*(?:slides?|pages?|页|张)"),
        ("seconds", r"(?:duration|time budget|总?时长|汇报时间)\s*[:：=]?\s*(\d+(?:\.\d+)?\s*(?:minutes?|mins?|seconds?|secs?|分钟|秒|[ms]\b))"),
        ("max_seconds", r"(?:at most|up to|maximum(?: of)?|within|最多|不超过|至多|限时)\s*(\d+(?:\.\d+)?\s*(?:minutes?|mins?|seconds?|secs?|分钟|秒|[ms]\b))"),
        ("language", r"(?:language|语言|全程使用|用|[ ]in|presentation in)\s*[:：=]?\s*(English|Chinese|中文|英文|英语|简体中文)"),
        ("audience", r"(?:^|\n)\s*(?:[-#] *)?(?:target audience|audience|目标受众|听众|受众)\s*[:：=]\s*([^\n,;，。；]+)"),
        ("fixed_order", r"(?:slide order|page order|fixed order|固定页序|页序|页面顺序)\s*[:：=]\s*([^\n;。；]+)"),
        ("template", r"(?:target[_ -]template|template|目标模板|模板)\s*[:：=]\s*([^\n,;，。；]+?\.p[op]tx)"),
        ("start", r"(?:starting[_ -]deck|source[_ -]deck|起始稿|原稿)\s*[:：=]\s*([^\n,;，。；]+?\.pptx)"),
    ):
        m = re.search(rx, text, re.I)
        if m:
            if k=="count" and not re.search(r"count|页数|number of slides|slides?|pages?|页|张",m[0],re.I):
                continue
            rules[k] = m[1].strip().rstrip(".")
    flat = re.sub(r"\s+", " ", text)
    span = re.search(r"(\d+)\s*(?:to|[-–—~至到])\s*(\d+)\s*(?:slides?|pages?|页|张幻灯片)", flat, re.I)
    if span:
        rules.update(min_count=span[1],max_count=span[2])
    for k, unit in (("count", r"(?:slides?|pages?|页(?:幻灯片)?|张幻灯片)"),
                    ("seconds", r"(?:minutes?|mins?|seconds?|secs?|分钟|秒)")):
        if k in rules or "max_"+k in rules or "min_"+k in rules:
            continue
        matches = re.findall(r"(?<![\w.\-–—第])(\d+)\s*("+unit+r")(?=[^\w]|$|[\u4e00-\u9fff])", flat, re.I)
        if len(set(matches))==1:
            rules[k] = matches[0][0] + (matches[0][1] if k=="seconds" else "")
    for name, seq in (
        ("locked_slides", r"(?:preserve|lock|freeze|keep|do not (?:edit|change|modify)) (?:the )?slides? (\d+(?:(?:, *| and )\d+)*)|(?:保留|锁定|禁止修改|不得改动|不改)第?\s*([\d、,， ]+)页"),
        ("allowed_slides", r"(?:edit|change|modify|update) only (?:the )?slides? (\d+(?:(?:, *| and )\d+)*)|仅(?:可|允许)?(?:修改|改动|编辑)第?\s*([\d、,， ]+)页")
    ):
        ids=[]
        for hit in re.finditer(seq,flat,re.I):
            numbers=[int(i) for i in re.findall(r"\d+",hit[0])]
            accessory=re.match(r"\s*(?:的|['’]s\s*)?(title|table|notes|footer|logo|标题|表格|备注|页脚|图片)\b",flat[hit.end():],re.I)
            if name=="locked_slides" and accessory:
                rules.setdefault("preserve_objects",[]).extend({"slide":i,"target":accessory[1]} for i in numbers)
            else:
                ids.extend(numbers)
        if ids:
            rules[name] = sorted(set(ids))
    # Resolve narrowly worded prose scopes, without granting all objects on the same page.
    matched = re.search(r"(?:edit|change|modify|update) only (?:the )?slide (\d+) ([^.!?]+)|仅(?:可|允许)?(?:修改|改动|编辑)第?\s*(\d+)页(?:的)?([^。；\n]+)", flat, re.I)
    if matched:
        n, desc = int(matched[1] or matched[3]), matched[2] or matched[4]
        targets = []
        for kind, pattern in (("title",r"\btitle\b|标题"),("table",r"\btable\b|表格"),("notes",r"\bnotes?\b|备注")):
            if re.search(pattern,desc,re.I):
                t = {"slide":n,"target":kind}
                if kind=="table" and re.search(r"\bcell\b|单元格",desc,re.I):
                    t["cell_only"]=True
                targets.append(t)
        targets.extend({"slide":n,"id":int(x)} for x in re.findall(r"(?:shape|object|id|对象|形状)\s*#?\s*(\d+)",desc,re.I))
        if targets:
            rules["allowed_objects"] = targets
    if re.search(r"preserve .{0,70}slide order|(?:保持|保留|不得改变|不改变).{0,12}页序",flat,re.I):
        rules["preserve_order"] = True
    if re.search(r"preserve (?:both|all) (?:pages?|slides?) and (?:their )?notes|保留所有页.{0,6}备注",flat,re.I):
        rules["preserve_notes"]=True
    paths = re.findall(r"(?:/app/output/|(?:deliver|output|save as|输出|交付|保存为)\s*[:：]?\s*)([\w./-]+\.(?:pptx|pdf|json|md|png))",text,re.I)
    for path in paths:
        if path.lower().endswith(".pptx"):
            rules["deck_name"] = path
        if path.lower().endswith(".pdf"):
            rules["pdf_name"] = path
    rules["delivery_files"] = sorted(set(paths))
    return rules


def obj_rules(val, default=None):
    """Convert compact page maps or selectors to the same slide/id/name/cell representation."""
    result = []
    for item in many(val):
        if isinstance(item, dict) and item and all(num(k) for k in item):
            for page, items in item.items():
                result.extend(obj_rules(items, int(page)))
            continue
        if isinstance(item,str):
            m = re.fullmatch(r"(?:slide|page|s|p)?\s*(\d+)\s*[:/#.]\s*(?:shape|object|id|#)?\s*(.+)",item,re.I)
            item = {"slide":int(m[1]),"target":m[2]} if m else {"target":item}
        if num(item) is not None:
            item={"id":item}
        if not isinstance(item,dict):
            result.append({"unresolved":str(item)})
            continue
        slide=pick(item,"slide","slide_number","slide_no","page","page_number","source","slide_index")
        row={}
        if slide is not None or default is not None:
            row["slide"]=num(slide if slide is not None else default)
            if not row["slide"]:
                row["unresolved"]=str(item)
        group=pick(item,"objects","shapes","ids","object_ids","shape_ids","editable_shapes","allowed_objects")
        if group is not None:
            result.extend(obj_rules(group,row.get("slide")))
            if not item.get("notes") and not item.get("allow_notes"):
                continue
        target=pick(item,"id","shape_id","object_id","shape","object","target","name","object_name","shape_name","type")
        if item.get("notes") is True or item.get("allow_notes") is True or key(target) in ("notes","speakernotes","备注"):
            row["notes"]=True
        elif "ph" in item:
            row["ph"]=num(item["ph"])
        elif isinstance(target,dict):
            result.extend(obj_rules(target,row.get("slide")))
            continue
        elif num(target) is not None:
            row["id"]=num(target)
        elif isinstance(target,str) and target.strip():
            row["name"]=target.strip()
        elif row.get("slide") and not item.get("cell") and len(item)==1:
            row["whole_slide"]=True
        else:
            row["unresolved"]=str(item)
        for k in ("cell","cell_only","action"):
            if k in item:
                row[k]=item[k]
        result.append(row)
    return result


def roles(value):
    if isinstance(value,str):
        value = re.split(r"\s*(?:->|→|>|[,，、;；|])\s*", value)
    if not isinstance(value,list) or not value:
        return None,None
    seq, numbers=[],[]
    for entry in value:
        if isinstance(entry,dict):
            t=pick(entry,"role","type","slide_type","page_type","section","页型")
            n=pick(entry,"source_slide","source_page","source")
        else:
            t=entry if isinstance(entry,str) and not num(entry) else None
            n=entry
        seq.append(t.strip() if isinstance(t,str) else "")
        numbers.append(num(n))
    return (seq if any(seq) else None,numbers if all(numbers) else None)


def requirements(inp: Path, case: dict, decks: dict) -> dict:
    inp=Path(inp).resolve()
    errors, review, origins = [],[],{}
    req=dict.fromkeys("mode count min_count max_count seconds max_seconds language audience template start order "
                      "source_order deck_name pdf_name allowed_objects allowed_slides allow_notes".split())
    req.update(conflicts=errors,review=review,origins=origins,locked_slides=[],preserve_objects=[],
               delivery_files=[],edits=[],task_constraints=[],required_content=[],checkpoints=[])
    def read(name):
        name=name.replace("\\","/").removeprefix("/input/")
        if name.startswith("/") or ":" in name or ".." in name.split("/"):
            errors.append("Invalid input reference")
            return
        p=inp/name
        if p.exists():
            if inp not in p.resolve().parents or p.is_symlink() or not p.is_file():
                errors.append("Invalid input path "+name)
            else:
                try:
                    return p.read_text("utf-8-sig")
                except (UnicodeError,OSError) as exc:
                    errors.append(f"Cannot read {name}: {exc}")
    order=pick(case,"workorder","slide_workorder")
    wo=order if isinstance(order,dict) else {}
    workfile="artifacts/slide-workorder.json"
    raw=read(workfile)
    if raw is None:
        workfile=order if isinstance(order,str) else "slide-workorder.json"
        raw=read(workfile)
    if raw is not None:
        try:
            data=json.loads(raw,parse_constant=lambda v: (_ for _ in ()).throw(ValueError(v)))
            if not isinstance(data,dict):
                raise ValueError("object expected")
            wo=data
        except ValueError as exc:
            errors.append(f"Invalid workorder: {exc}")
    elif isinstance(order,str):
        errors.append("Missing referenced workorder")
    elif not wo:
        review.append("No separate slide-workorder.json. Verify scope against case.json and task.md")
    req["workorder"]=wo
    task=read("task.md") or ""
    if not task:
        review.append("task.md missing or blank. Check whether case/workorder is sufficient")
    for n,line in enumerate(task.splitlines(),1):
        if line.strip():
            req["task_constraints"].append({"line":n,"text":line.strip()})
    parsed=task_rules(task)
    req["task_rules"]=parsed
    req["delivery_files"]=parsed["delivery_files"]
    def record(k,val,src):
        if val is None or val=="":
            return
        old=req.get(k)
        canon=language if k=="language" else key if k in ("mode","audience") else lambda v:v
        if old is not None and canon(old)!=canon(val):
            errors.append(f"Conflicting {k}: {origins.get(k)}={old!r}, {src}={val!r}")
        else:
            req[k]=val
            origins.setdefault(k,src)
    def deck(value):
        if isinstance(value,dict):
            value=pick(value,"path","file","filename","name","relative_path")
        if not isinstance(value,str):
            return None
        p=value.strip().replace("\\","/").removeprefix("/input/").removeprefix("./")
        if PurePosixPath(p).is_absolute() or ".." in PurePosixPath(p).parts or ":" in p:
            errors.append(f"Unsafe deck reference {p}")
            return None
        if p not in decks:
            matches=[f for f in decks if f.endswith("/"+p)]
            if len(matches)==1:
                p=matches[0]
            else:
                errors.append(f"Missing or ambiguous deck {p}")
        return p
    groups=[]
    def collect(obj,src):
        if not isinstance(obj,dict):
            return
        groups.append((obj,src))
        for name in ("constraints","requirements","presentation","task","brief","inputs","files","artifacts",
                     "outputs","delivery","edit_scope","permissions","scope","slide_workorder","workorder"):
            collect(obj.get(name),src+"."+name)
    collect(wo,"workorder")
    collect(case,"case")
    collect(parsed,"task.md")
    for obj,src in groups:
        def field(k,*keys):
            return pick(obj,k,*keys)
        m=field("mode","task_mode","operation_mode","presentation_mode","模式")
        if m:
            if mode_name(m):
                record("mode",mode_name(m),src)
            else:
                review.append(f"Unrecognized mode in {src}: {m}")
        for k,aliases in (
            ("count",("slide_count","total_slide_count","total_slides","exact_slide_count","required_slide_count",
                      "n_slides","num_slides","page_count","total_pages","target_slide_count","页数")),
            ("min_count",("min_slides","minimum_slides","min_slide_count")),
            ("max_count",("max_slides","maximum_slides","max_slide_count","slide_limit")),
            ("seconds",("duration_seconds","talk_seconds","time_seconds","total_seconds","time_budget_seconds",
                        "presentation_seconds","duration","time_limit_seconds")),
            ("max_seconds",("max_duration_seconds","max_time_seconds")),
            ("language",("output_language","presentation_language","slide_language","语言")),
            ("audience",("target_audience","audience_type","听众")),
            ("template",("target_template","template_pptx","template_path","target_template_pptx","target_template_path")),
            ("start",("starting_deck","source_deck","base_deck","input_deck","starting_deck_path","starting_deck_pptx")),
            ("deck_name",("output_pptx","output_file","output_filename","output_deck","target_file","target_filename","editable_source","pptx_filename")),
            ("pdf_name",("output_pdf","pdf_filename","export_artifact"))):
            val=field(k,*aliases)
            if val is None:
                continue
            if k in ("template","start"):
                if isinstance(val,dict) and not pick(val,"path","file","filename","name","relative_path"):
                    continue
                val=deck(val)
            elif k in ("deck_name","pdf_name"):
                if isinstance(val,dict):
                    val=pick(val,"path","filename","value")
                if not isinstance(val,str) or not val.lower().endswith(".pptx" if k=="deck_name" else ".pdf"):
                    continue
                val=val.replace("\\","/").removeprefix("/app/output/").removeprefix("./")
                if not val or val.startswith("/") or ".." in val.split("/") or ":" in val:
                    errors.append("Unsafe output path")
                    continue
            elif k.endswith("count"):
                if isinstance(val,dict):
                    record("min_count",num(val.get("min")),src)
                    record("max_count",num(val.get("max")),src)
                    val=pick(val,"exact","value","total")
                    if val is None:
                        continue
                val=num(val)
            elif k.endswith("seconds"):
                val=duration(val)
            elif not isinstance(val,str):
                val=None
            if val is None:
                review.append(f"Read {src}.{k} manually")
            else:
                record(k,val,src)
        mins=field("duration_minutes","time_minutes","talk_minutes","time_budget_minutes")
        if mins is not None:
            record("seconds",duration(mins,True),src)
        sequence=field("fixed_order","fixed_slide_order","slide_order","slide_types","required_slide_order",
                       "page_order","required_slide_types","order","page_types","fixed_page_order")
        entries=field("slides","pages","slide_plan","page_plan")
        if num(entries) and not isinstance(entries,bool):
            record("count",num(entries),src)
        role_list, numbers=roles(sequence)
        inferred,originals=roles(entries)
        if isinstance(entries,list) and any(isinstance(e,dict) and
                (num(pick(e,"slide","page","number","slide_number")) or i)!=i for i,e in enumerate(entries,1)):
            inferred,originals=None,None  # Sparse work instructions do not specify the whole deck.
        record("order",role_list or inferred,src)
        record("source_order",numbers or originals,src)
        if isinstance(sequence,list) and sequence:
            record("count",len(sequence),src)
        elif isinstance(sequence,bool) and sequence:
            req["preserve_order"]=True
        if isinstance(entries,list) and entries and all(isinstance(e,dict) for e in entries):
            for n,e in enumerate(entries,1):
                page=num(pick(e,"slide","page","number","slide_number","source")) or n
                if e.get("locked") is True or e.get("keep") is True or e.get("editable") is False:
                    req["locked_slides"].append(page)
                req["edits"].extend({"slide":page,**edit} for edit in many(pick(e,"edits","ops","operations")) if isinstance(edit,dict))
                req["preserve_objects"].extend(obj_rules(pick(e,"preserve_objects","locked_objects","protected_objects"),page))
                allowed=pick(e,"allowed_objects","editable_objects","editable_shapes")
                if allowed is not None:
                    req["allowed_objects"]=(req["allowed_objects"] or [])+obj_rules(allowed,page)
        for k,keys in (
            ("locked_slides",("preserve_slides","protected_slides","frozen_slides","keep_slides","immutable_slides","do_not_edit_slides")),
            ("allowed_slides",("editable_slides","edit_slides","allowed_pages","modifiable_slides"))):
            value=field(k,*keys)
            if value is not None:
                ids=[num(x) for x in many(value)]
                if not all(ids):
                    review.append(f"Unresolved page selector in {src}.{k}")
                ids=[x for x in ids if x]
                if k=="locked_slides":
                    req[k].extend(ids)
                else:
                    req[k]=ids if req[k] is None else sorted(set(ids)&set(req[k]))
        fixed=field("preserve_objects","must_preserve_objects","required_objects","protected_objects",
                    "locked_objects","keep_objects","immutable_objects","preserve_shapes","locked_shapes")
        req["preserve_objects"].extend(obj_rules(fixed))
        allowed=field("allowed_objects","editable_objects","allowed_shapes","editable_shapes",
                      "allowed_edits","modifiable_objects","allowed_targets")
        if allowed is not None:
            candidates=obj_rules(allowed)
            if req["allowed_objects"] is None:
                req["allowed_objects"]=candidates
            elif req["allowed_objects"]!=candidates:
                req.setdefault("scope_limits",[]).append(candidates)
        if src!="task.md":
            req["edits"].extend(e for e in many(field("edits","operations","replacements","changes")) if isinstance(e,dict))
        for k,alt in (("allow_notes","allow_notes_edit"),("allow_add","allow_insert_objects"),
                      ("allow_insert","allow_add_slides"),("allow_delete","allow_delete_slides"),
                      ("allow_reorder","allow_reorder_slides"),("preserve_order","keep_order"),
                      ("preserve_all","preserve_all_slides"),("preserve_notes","preserve_speaker_notes")):
            v=field(k,alt)
            if isinstance(v,bool):
                record(k,v,src)
        req["required_content"].extend(many(field("must_include","required_content","required_sections","required_elements")))
        for k in ("must_preserve","preserve","allowed_changes","source_preservation","preservation_rules",
                  "template_inheritance","restrictions","forbidden_changes","required_figures","exceptions","uncertainty_rules"):
            if k in obj:
                req["checkpoints"].append({"source":src+"."+k,"rule":obj[k]})
    req["locked_slides"]=sorted(set(req["locked_slides"]))
    if req["allowed_objects"] is None and req["edits"]:
        req["allowed_objects"]=obj_rules(req["edits"])
    for k,names in (("start",r"starting[-_]deck|starter|source[-_]deck|original|起始|原稿"),
                    ("template",r"target[-_]template|template|模板")):
        if not req[k]:
            candidates=[name for name in decks if re.search(names,Path(name).stem,re.I)]
            if len(candidates)==1:
                record(k,candidates[0],"deck filename")
    if len(decks)==1:
        name=next(iter(decks))
        if req["mode"]=="edit" and not req["start"]:
            record("start",name,"only available deck")
        if not req["template"] and not req["start"] and req["mode"]!="adapt":
            record("template",name,"only available deck")
    if not req["count"] and (req["order"] or req["source_order"]):
        record("count",len(req["order"] or req["source_order"]),"fixed sequence")
    if req["count"] is not None:
        count=req["count"]
        if count<1 or (req["min_count"] and count<req["min_count"]) or (req["max_count"] and count>req["max_count"]):
            errors.append("Invalid or incompatible page count")
        for k in ("order","source_order"):
            if req[k] and len(req[k])!=count:
                errors.append(f"{k} length differs from required count")
    if req["min_count"] and req["max_count"] and req["min_count"]>req["max_count"]:
        errors.append("Inconsistent slide count bounds")
    if req["seconds"] and req["max_seconds"] and req["seconds"]>req["max_seconds"]:
        errors.append("Duration exceeds maximum")
    return req

def named(shape, name):
    if not shape:
        return False
    v=key(name)
    if v==key(shape.get("name")):
        return True
    if v in ("title","标题"):
        return shape.get("type") in ("title","ctrTitle")
    if v in ("table","表格"):
        return bool(shape.get("cells"))
    if v in ("image","figure","picture","图","图片"):
        return shape.get("kind")=="pic"
    if v in ("footer","页脚"):
        return shape.get("type")=="ftr"
    return False


def match(rule, page, shape, cell=None, notes=False, protect=False):
    if rule.get("unresolved") or rule.get("slide",page)!=page:
        return False
    if rule.get("whole_slide"):
        return True
    if notes or rule.get("notes"):
        return notes and rule.get("notes",False)
    if shape is None or not any(k in rule for k in ("ph","name","id")):
        return False
    if "name" in rule and not named(shape,rule["name"]):
        return False
    if any(k in rule and rule[k]!=shape.get(k) for k in ("id","ph")):
        return False
    if protect and cell is None:
        return True
    return (not rule.get("cell_only") or bool(cell)) and ("cell" not in rule or rule["cell"]==cell)


def target(slide,op):
    selector={k:op[k] for k in ("id","ph") if k in op}
    found=[s for s in slide["shapes"] if match(selector,1,s,protect=True)]
    return found[0] if len(found)==1 else None


def current(slide, rule):
    if rule.get("notes"):
        return slide.get("notes")
    found=[s for s in slide["shapes"] if match(rule,rule.get("slide",1),s,protect=True)]
    if len(found)!=1:
        return None
    if "cell" in rule:
        try:
            r,c=rule["cell"]
            if min(r,c)>=1:
                return found[0]["cells"][r-1][c-1]
        except (ValueError,TypeError,KeyError,IndexError):
            pass
        return None
    return found[0].get("text")


def protected(rule,n,slide):
    if rule.get("slide",n)!=n:
        return []
    if rule.get("notes"):
        return [{"notes":slide.get("notes")}]
    return [s for s in slide["shapes"] if match(rule,n,s,protect=True)]


def authorized(req,n,shape,cell=None,notes=False):
    if any(match(rule,n,shape,cell,notes,True) for rule in req.get("preserve_objects",[])):
        return "protected object"
    if req.get("allowed_slides") is not None and n not in req["allowed_slides"]:
        return "outside editable slides"
    if notes and (req.get("allow_notes") is False or req.get("preserve_notes")):
        return "notes are locked"
    bounds=[req["allowed_objects"]] if req.get("allowed_objects") is not None else []
    bounds+=req.get("scope_limits",[])
    for candidates in bounds:
        if not any(match(rule,n,shape,cell,notes) for rule in candidates) and not (notes and req.get("allow_notes")):
            return "outside editable objects"
    if not bounds and req.get("allowed_slides") is None and not (notes and req.get("allow_notes")):
        return "no explicit edit authorization"


def apply_change(before,operation):
    old=pick(operation,"find","old","old_text","from","before")
    new=pick(operation,"text","new","new_text","to","after","replacement","replace")
    if not isinstance(new,str):
        return None
    if old is None:
        return new
    if isinstance(before,str) and isinstance(old,str) and old and before.count(old)==1:
        return before.replace(old,new,1)


def prose_scope(req,plan):
    """A manual crosswalk can narrow ambiguous prose. It never overrides structured scopes."""
    if (not plan.get("edit_scope") or req.get("allowed_objects") is not None
            or req.get("allowed_slides") is not None or req.get("edits")):
        return req
    raw=" ".join(" ".join(row["text"] for row in req["task_constraints"]).split())
    accepted=[]
    for item in many(plan["edit_scope"]):
        if not isinstance(item,dict) or not num(item.get("slide")) or not isinstance(item.get("quote"),str):
            continue
        quote=" ".join(item["quote"].split())
        if len(quote)<5 or quote not in raw or not re.search(r"\b(edit|update|change|replace|revise|correct|rewrite|translate|fix)\b|改|更新|替换|翻译|修正|更正|调整",quote,re.I):
            continue
        prefix=re.split(r"[.?!。；;]",raw[:raw.index(quote)])[-1]
        if re.search(r"\b(do not|don't|never|cannot|forbidden|must not)\b|禁止|不得|不要|不可|严禁",prefix+quote,re.I):
            continue
        selector={"slide":num(item["slide"])}
        if item.get("notes") is True:
            selector["notes"]=True
        elif num(item.get("id")):
            selector["id"]=num(item["id"])
            if "cell" in item:
                selector["cell"]=item["cell"]
        else:
            continue
        accepted.append(selector)
    return dict(req,allowed_objects=accepted)


def guard(req,plan,original):
    """Reject unambiguous conflicts and changes outside the permitted scope before composing."""
    violations=list(req.get("conflicts",[]))
    mode=plan.get("mode")
    pages=plan.get("pages",[])
    slides=original.get("slides",[])
    if req.get("mode") and mode!=req["mode"]:
        violations.append("mode must be "+req["mode"])
    expected=req.get("start" if mode=="edit" else "template")
    if expected and plan.get("base")!=expected:
        violations.append("incorrect base deck, expected "+expected)
    if mode=="adapt" and req.get("start") and plan.get("start")!=req["start"]:
        violations.append("incorrect original deck for adaptation")
    if req.get("deck_name") and plan.get("deck_name",req["deck_name"])!=req["deck_name"]:
        violations.append("wrong output deck name")
    if (req.get("count") and req["count"]!=len(pages)) or plan.get("count")!=len(pages):
        violations.append("slide count conflicts with task or plan")
    if len(pages)<(req.get("min_count") or 0) or len(pages)>(req.get("max_count") or math.inf):
        violations.append("number of slides outside allowed range")
    mapping=[p.get("source") for p in pages]
    if req.get("source_order") and mapping!=req["source_order"]:
        violations.append("source slide order not permitted")
    if mode!="edit":
        return violations
    req=prose_scope(req,plan)
    kept=[n for n in mapping if n is not None]
    if len(kept)!=len(set(kept)) or any(not num(n) or not 1<=n<=len(slides) for n in kept):
        return violations+["invalid or repeated source slide"]
    if None in mapping and not req.get("allow_insert"):
        violations.append("inserting slides not authorized")
    if kept!=sorted(kept) and (req.get("preserve_order") or not (req.get("allow_reorder") or req.get("source_order"))):
        violations.append("reordering slides not authorized")
    dropped=set(range(1,len(slides)+1))-set(kept)
    if dropped and (not req.get("allow_delete") or req.get("preserve_all")):
        violations.append("deleting slides not authorized")
    if set(plan.get("drop",[]))!=dropped:
        violations.append("declare omitted slides explicitly")
    for n in dropped:
        if (n in req.get("locked_slides",[]) or
                (req.get("allowed_slides") is not None and n not in req["allowed_slides"]) or
                any(protected(r,n,slides[n-1]) for r in req.get("preserve_objects",[]))):
            violations.append(f"p{n}: cannot remove a protected slide")
    for page in pages:
        n=page.get("source")
        if not n:
            continue
        before=slides[n-1]
        ops=page.get("ops",[])
        if page.get("keep") or n in req.get("locked_slides",[]):
            if ops or "notes" in page:
                violations.append(f"p{n}: locked slide")
            continue
        if "notes" in page:
            why=authorized(req,n,None,notes=True)
            if why:
                violations.append(f"p{n} notes: {why}")
        for op in ops:
            if "cell" in op and op.get("kind","text")!="text":
                violations.append(f"p{n}: a cell selector cannot authorize graphic replacement")
                continue
            if "id" in op and "ph" in op:
                violations.append(f"p{n}: choose either id or ph")
                continue
            shape=target(before,op)
            if not shape:
                if "id" in op or not req.get("allow_add") or (req.get("allowed_slides") is not None and n not in req["allowed_slides"]):
                    violations.append(f"p{n}: new or ambiguous object not authorized")
                continue
            why=authorized(req,n,shape,op.get("cell"))
            if why:
                violations.append(f"p{n} #{shape['id']}: {why}")
    return violations


def checks(req,plan,original,final):
    """Cross-check the actual saved file, including collateral changes and omitted requested edits."""
    result=[]
    def add(name,ok,detail):
        status="review" if ok is None else "pass" if ok else "fail"
        result.append({"name":name,"status":status,"detail":str(detail)})
    pages,slides=plan["pages"],final["slides"]
    mode=plan["mode"]
    origin=original.get("slides",[])
    count=len(slides)
    problems=guard(req,plan,original)
    add("workorder.scope",not problems," | ".join(problems) or mode+" · no identified scope conflict")
    add("mode",not req.get("mode") or mode==req["mode"],mode)
    add("slide_count",count==plan["count"] and count==(req.get("count") or count) and
        (req.get("min_count") or 0)<=count<=(req.get("max_count") or math.inf),
        f"saved={count}, expected={req.get('count') or plan['count']}")
    if req.get("deck_name"):
        add("target_file",plan.get("deck_name")==req["deck_name"],req["deck_name"])
    seconds=sum(p["seconds"] for p in pages)
    add("duration",seconds==plan["seconds"] and (req.get("seconds") is None or seconds==req["seconds"])
        and seconds<=(req.get("max_seconds") or math.inf),f"planned page sum {seconds} s, not an observed performance")
    if req.get("audience"):
        add("audience",key(req["audience"])==key(plan.get("audience")),plan.get("audience"))
    all_text="\n".join(s["text"] for slide in slides for s in slide["shapes"])
    lang=language(req.get("language") or plan.get("language"))
    han=len(re.findall(r"[\u3400-\u9fff]",all_text))
    words=len(re.findall(r"\b[A-Za-z]{2,}\b",all_text))
    match_lang=language(plan.get("language"))==lang
    if match_lang and ((lang=="zh" and not han) or (lang=="en" and (not words or han>words)) or lang not in ("en","zh")):
        match_lang=None
    add("language",match_lang,f"plan={plan.get('language')}, approximate visible script check: {han} Han characters, {words} Latin words")
    order=[p.get("type") or p.get("slide_type") or p.get("role") for p in pages]
    fixed=req.get("order")
    ok=not fixed or (len(fixed)==len(order) and all(not a or key(a)==key(b) for a,b in zip(fixed,order)))
    add("page_roles",ok,"declared order: "+str(order)+"; compare meaning with rendered pages")
    source_ids=[p.get("source") for p in pages]
    if mode in ("adapt","edit"):
        mapped={n for n in source_ids if n}
        if mode=="adapt":
            mapped.update(j for p in pages for j in p.get("merged_from",[]))
        missing=set(range(1,len(origin)+1))-mapped
        ordered=not req.get("source_order") or source_ids==req["source_order"]
        if req.get("preserve_order"):
            ordered=ordered and [n for n in source_ids if n]==sorted(n for n in source_ids if n)
        if mode=="edit":
            ordered=ordered and all(not n or (1<=n<=len(origin) and s["part"]==origin[n-1]["part"]) for n,s in zip(source_ids,slides))
        add("source_order",ordered and len(source_ids)==count,f"output to original: {source_ids}")
        add("source_retention",not (missing and req.get("preserve_all")) and missing==set(plan.get("drop",[])),
            f"omitted original slides: {sorted(missing)}")
        if req.get("preserve_notes"):
            changed=[i for i,(n,s) in enumerate(zip(source_ids,slides),1)
                     if n and (n>len(origin) or s.get("notes")!=origin[n-1].get("notes"))]
            add("preserve_notes",not changed,f"pages with changed notes: {changed}")
    if mode=="edit":
        if prose_scope(req,plan) is not req:
            for idx,entry in enumerate(many(plan.get("edit_scope")),1):
                add(f"edit_scope.{idx}",None,f"Verify the proposed mapping to task.md: {entry}")
        # Diff every object, including slide parts outside the declared operations.
        for i,(page,after) in enumerate(zip(pages,slides),1):
            n=page.get("source")
            if not n or not 1<=n<=len(origin):
                continue
            before=origin[n-1]
            issues=[]
            strict=page.get("keep") or n in req.get("locked_slides",[])
            if strict and before!=after:
                issues.append("locked slide changed")
            if not page.get("ops") and before.get("sha256")!=after.get("sha256"):
                issues.append("slide XML changed without operations")
            if "notes" not in page and any(before.get(k)!=after.get(k) for k in ("notes","notes_sha256")):
                issues.append("notes changed without authorization")
            if "notes" in page and page["notes"].strip()!=after.get("notes"):
                issues.append("speaker notes differ from plan")
            if any(before.get(k)!=after.get(k) for k in ("part","hidden","layout","master")):
                issues.append("slide identity, visibility or layout changed")
            ops={}
            additions=0
            for op in page.get("ops",[]):
                shape=target(before,op)
                if shape:
                    ops.setdefault(shape["id"],[]).append(op)
                else:
                    additions+=1
            old={s["id"]:s for s in before["shapes"]}
            new={s["id"]:s for s in after["shapes"]}
            if len(set(new)-set(old))!=additions or [k for k in new if k in old]!=list(old):
                issues.append("unexpected shape insertion, loss or stacking change")
            for ident,s in old.items():
                t=new.get(ident)
                if t is None or (ident not in ops and s!=t):
                    issues.append(f"#{ident} missing or changed outside plan")
                    continue
                if ident not in ops:
                    continue
                if all(x.get("kind","text")=="text" for x in ops[ident]):
                    expected=s.get("text")
                    grid=[row[:] for row in s.get("cells",[])]
                    for op in ops[ident]:
                        if "cell" in op:
                            r,c=op["cell"]
                            grid[r-1][c-1]=apply_change(grid[r-1][c-1],op)
                        else:
                            expected=apply_change(expected,op)
                    if grid and grid!=t.get("cells") or not grid and (expected is None or expected.strip()!=t.get("text")):
                        issues.append(f"#{ident} differs from planned text/cell edits")
                    if any(s.get(k)!=t.get(k) for k in ("name","box","kind","type","ph")):
                        issues.append(f"#{ident} geometry or role changed")
            add(f"edit.p{i}",not issues," | ".join(issues) or f"source {n}: unchanged objects and declared deltas verified")
        staged,requests={},[]
        for idx,op in enumerate(req.get("edits",[]),1):
            for rule in obj_rules(op):
                n=rule.get("slide")
                selector=None
                valid=None
                if n and 1<=n<=len(origin) and n in source_ids and source_ids.index(n)<count:
                    found=protected(rule,n,origin[n-1])
                    selector=(n,"notes" if rule.get("notes") else found[0]["id"] if len(found)==1 else None,
                              tuple(rule.get("cell",[])))
                    old=staged.get(selector,current(origin[n-1],rule))
                    expected=apply_change(old,op)
                    if isinstance(old,str) and isinstance(expected,str):
                        staged[selector]=expected
                        valid=True
                    elif pick(op,"text","new","new_text","to","after","replacement") is not None:
                        valid=False
                requests.append((idx,rule,selector,valid))
        for idx,rule,selector,valid in requests:
            if valid:
                actual=current(slides[source_ids.index(rule["slide"])],rule)
                valid=actual==staged[selector].strip()
            add(f"requested_edit.{idx}",valid,f"source selector {rule}")
    for j,rule in enumerate(req.get("preserve_objects",[]),1):
        source=origin if mode!="generate" else slides
        matched=0
        ok=True
        for n,slide in enumerate(source,1):
            for shape in protected(rule,n,slide):
                matched+=1
                pool=[s for k,s in enumerate(slides) if (k+1==n if mode=="generate" else k<len(source_ids)
                      and (source_ids[k]==n or (mode=="adapt" and n in pages[k].get("merged_from",[]))))]
                candidates=[obj for s in pool for obj in s["shapes"]]
                if rule.get("notes"):
                    valid=any(s.get("notes")==shape["notes"] for s in pool)
                elif "cell" in rule:
                    valid=current(slide,rule) is not None and any(current(s,rule)==current(slide,rule) for s in pool)
                elif mode=="edit":
                    valid=shape in candidates
                elif mode=="adapt":
                    valid=any((shape.get("image_sha256") and s.get("image_sha256")==shape["image_sha256"]) or
                              (shape.get("cells") and s.get("cells")==shape["cells"]) or
                              (shape.get("text") and shape["text"] in s.get("text","")) for s in candidates)
                else:
                    valid=True
                ok=ok and valid
        add(f"preserve.{j}",None if "unresolved" in rule else ok and matched>0,f"{rule}: {matched} matching objects")
    for j,content in enumerate(req.get("required_content",[]),1):
        present=isinstance(content,str) and content.casefold() in all_text.casefold()
        add(f"required_content.{j}",True if present else None,content)
    for n,rule in enumerate(req.get("checkpoints",[]),1):
        add(f"instruction.{n}",None,rule)
    for n,rule in enumerate(req.get("review",[]),1):
        add(f"requirements.review.{n}",None,rule)
    for row in req.get("task_constraints",[]):
        if re.search(r"must|forbid|preserv|caveat|uncertain|precis|unit|chart|axis|sample size|exception|mandatory|"
                     r"必|禁止|不得|保留|样本量|图表|坐标|单位|精度|例外|不确定",row["text"],re.I):
            add(f"task.md.L{row['line']}",None,row["text"])
    return result


