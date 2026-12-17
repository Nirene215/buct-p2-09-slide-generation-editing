"""Evidence alignment and structural comparisons on the saved package."""
import json
import re
import unicodedata
from itertools import combinations
from office import inside, sha

NUMBER = re.compile(r"(?<![\d.])(?:[+\-−±]?\d+(?:[.,]\d+)*(?:[eE][+−-]?\d+)?[%‰]?)(?!\d)")


def norm(s):
    return " ".join(unicodedata.normalize("NFC",s).split())


def tokens(text):
    return set(NUMBER.findall(text))


def contains(text, value):
    if not isinstance(value, str) or not value:
        return False
    if NUMBER.fullmatch(value):
        return value in tokens(text)
    return norm(value) in norm(text)


def spot(slide, binding):
    if binding.get("notes"):
        return slide["notes"]
    item = next((s for s in slide["shapes"] if s["id"] == binding["id"]), None)
    if not item:
        return ""
    if "cell" in binding:
        r,c = binding["cell"]
        if min(r,c) < 1:
            return ""
        return item["cells"][r-1][c-1]
    return item["text"]


def delta(before, after):
    before = before or {}
    left = {s["id"]:s for s in before.get("shapes",[])}
    right = {s["id"]:s for s in after["shapes"]}
    diff = [{"id":k,"before":left.get(k),"after":right.get(k)}
            for k in sorted(set(left)|set(right)) if left.get(k)!=right.get(k)]
    row = {"before_part":before.get("part"),"after_part":after["part"],"shapes":diff,
           "page_xml_equal":before.get("sha256")==after["sha256"],
           "notes_xml_equal":before.get("notes_sha256")==after["notes_sha256"],
           "layout_before":before.get("layout"),"layout_after":after["layout"]}
    if before.get("notes") != after["notes"]:
        row["notes"] = {"before":before.get("notes"),"after":after["notes"]}
    return row


def layout_risks(slide, size):
    items = [s for s in slide["shapes"] if s["text"] or s["kind"]=="pic"]
    for s in items:
        if s["box"] is None:
            yield f"#{s['id']} geometry inherited or unknown"
            continue
        x,y,w,h = s["box"]
        if min(x,y)<-0.01 or x+w>size[0]+0.01 or y+h>size[1]+0.01:
            yield f"#{s['id']} extends outside slide"
    for a,b in combinations(items,2):
        if not a["box"] or not b["box"]:
            continue
        x,y,w,h = a["box"]
        u,v,m,n = b["box"]
        area = max(0,min(x+w,u+m)-max(x,u))*max(0,min(y+h,v+n)-max(y,v))
        if area>0.06*min(w*h,m*n):
            yield f"possible overlap #{a['id']} / #{b['id']}"


def audit(plan, case, index, base, start, final, work):
    errors, checks, changes, pages, citations = [], [], [], [], []
    same = all(final["protected"].get(k)==v for k,v in base["protected"].items())
    if not same or base["size_inches"] != final["size_inches"]:
        errors.append("master/layout/theme or slide size mismatch")
    total = len(final["slides"])
    if total != plan["count"] or total != len(plan["pages"]):
        errors.append("wrong slide count")
    if sum(p["seconds"] for p in plan["pages"]) != plan["seconds"]:
        errors.append("page timing does not sum to planned duration")
    for name,key in (("slide_count","count"),("duration_seconds","seconds"),("audience","audience"),("language","language")):
        if name in case and case[name] != plan[key]:
            checks.append(f"{name}: case={case[name]!r}, plan={plan[key]!r}")
    if plan["mode"]=="edit" and isinstance(case.get("starting_deck"),str) and case["starting_deck"]!=plan["base"]:
        checks.append("confirm the specified original deck path")
    for i,(page,slide) in enumerate(zip(plan["pages"],final["slides"]),1):
        tag = f"p{i}: "
        if not page.get("role") or not page.get("claim") or page["seconds"]<0:
            errors.append(tag+"role, claim and nonnegative time required")
        if not page["seconds"]:
            checks.append(tag+"confirm untimed slide is permitted")
        if not slide["notes"]:
            checks.append(tag+"no speaker notes")
        if slide["hidden"]:
            checks.append(tag+"hidden in slide show")
        if not slide["shapes"]:
            errors.append(tag+"no slide objects")
        if "notes" in page and norm(slide["notes"])!=norm(page["notes"]):
            errors.append(tag+"notes read-back mismatch")
        if not slide["layout"] or not slide["master"]:
            errors.append(tag+"missing layout or master")
        if "layout" in page and slide["layout"]!=base["layouts"][page["layout"]-1]["part"]:
            errors.append(tag+"wrong layout")
        idx = page.get("source")
        if plan["mode"]=="generate" and idx is not None:
            raise ValueError("generate uses layouts, not source slides")
        if plan["mode"]=="adapt" and not idx:
            checks.append(tag+"new page without source in adaptation")
        if idx is not None and not 1<=idx<=len(start["slides"]):
            raise ValueError(tag+"invalid source number")
        before = start["slides"][idx-1] if idx else None
        change = delta(before, slide)
        change.update(page=i, source=idx, why=page.get("why"))
        if page.get("keep") and not (change["page_xml_equal"] and change["notes_xml_equal"]):
            errors.append(tag+"locked page changed")
        if (not change["page_xml_equal"] or not change["notes_xml_equal"] or idx!=i) and not page.get("why"):
            checks.append(tag+"explain why the page changed")
        changes.append(change)
        checks.extend(tag+s for s in layout_risks(slide, final["size_inches"]))
        refs = []
        pool = set()
        if not page.get("evidence"):
            errors.append(tag+"no cited sources")
        for ref in page.get("evidence",[]):
            file,unit = ref["file"],ref["unit"]
            record = index.get(file,{})
            passage = record.get("units",{}).get(unit)
            quote,visual = ref.get("quote",""),ref.get("visual","")
            valid = passage is not None and bool(ref.get("supports"))
            if quote:
                valid = valid and bool(norm(quote)) and contains(passage,norm(quote))
            elif not visual:
                valid = False
            if not valid:
                errors.append(tag+f"unmatched source, quote or support: {file} {unit}")
            if visual:
                checks.append(tag+f"inspect original visual: {file} {unit}")
            results = []
            for binding in ref.get("bindings",[]):
                val = binding["value"]
                actual = spot(slide,binding)
                match = valid and contains(actual,val) and contains(quote,val) and contains(passage,val)
                results.append(dict(binding=binding, verified=match))
                if not match:
                    errors.append(tag+f"source/target mismatch for {val!r}: {file} {unit} {binding}")
            if valid and not ref.get("origin_only") and not ref.get("candidate"):
                pool.update(tokens(quote))
            refs.append(dict(ref,sha256=record.get("sha256"),located=valid,
                             quote_matched=bool(quote and valid),binding_checks=results))
        images = []
        for op in page.get("ops",[]):
            if op.get("kind")!="image":
                continue
            if "crop" in op:
                data = inside(work,op["crop"]).read_bytes()
                trace = json.loads(inside(work,op["crop"]+".json").read_text("utf-8"))
                if trace.get("warning"):
                    checks.append(tag+"crop: "+trace["warning"])
            else:
                digest = index[op["file"]]["sha256"]
                trace = dict(file=op["file"],unit="image",sha256=digest,image_sha256=digest)
                data = None
            if not (any(r["file"]==trace["file"] and r["unit"]==trace["unit"] and r["located"] for r in refs)
                    and (data is None or sha(data)==trace["image_sha256"])
                    and trace["sha256"]==index[trace["file"]]["sha256"]
                    and any(s.get("image_sha256")==trace["image_sha256"] for s in slide["shapes"])):
                errors.append(tag+"image cannot be traced from source to slide")
            images.append(trace)
        visible = "\n".join(s["text"] for s in slide["shapes"])
        unmatched = sorted(tokens(visible + "\n"+slide["notes"]+"\n"+page["claim"])-pool)
        if unmatched:
            checks.append(tag+"numbers outside quoted passages (check page numbers, calculations, units): "+", ".join(unmatched))
        citations.append(dict(page=i,claim=page["claim"],references=refs,images=images,unmatched_numbers=unmatched))
        pages.append(dict(page=i, role=page["role"], claim=page["claim"], seconds=page["seconds"],
                          layout=slide["layout"], notes=slide["notes"], source=idx,
                          evidence=[r["file"]+"#"+r["unit"] for r in refs]))
    return dict(slides=pages, sources=citations, changes=changes, errors=errors, checks=checks,
                template_parts_equal=same, added_protected_parts=sorted(set(final["protected"])-set(base["protected"])),
                drop=plan.get("drop",[]))

