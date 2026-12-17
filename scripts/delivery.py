"""Build the evidence ledger from files reopened after authoring."""
import json
import re
from pathlib import Path, PurePosixPath
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from audit import tokens, contains
from office import sha, Deck
import contracts


def safe_file(value,extension):
    s=str(value).replace("\\","/").removeprefix("/app/output/")
    if not s.lower().endswith(extension) or ":" in s or s.startswith("/") or \
            any(p in ("",".","..") for p in s.split("/")):
        raise ValueError("invalid relative output name for "+extension)
    return str(PurePosixPath(s))


def filenames(req,case,plan):
    declared=contracts.filenames(case.get("output_contract"))
    result={}
    for ext,field,default in (("pptx","deck_name","presentation.pptx"),("pdf","pdf_name","presentation.pdf")):
        options=[safe_file(n,"."+ext) for n in (declared.get(ext),req.get(field),plan.get(field)) if n]
        if len(set(options))>1:
            raise ValueError("conflicting target names: "+str(options))
        result[ext]=options[0] if options else default
    return result


def bind_numbers(plan,final,index):
    """Add exact links for every visible occurrence, without endorsing mere candidates."""
    for page,slide in zip(plan["pages"],final["slides"]):
        fields=[({"notes":True},slide["notes"])]
        for item in slide["shapes"]:
            if item.get("cells"):
                fields.extend(({"id":item["id"],"cell":[r,c]},s)
                              for r,row in enumerate(item["cells"],1) for c,s in enumerate(row,1))
            elif item["text"]:
                fields.append(({"id":item["id"]},item["text"]))
        for evidence in page.get("evidence",[]):
            if evidence.get("candidate") or evidence.get("origin_only"):
                continue
            passage=index.get(evidence["file"],{}).get("units",{}).get(evidence["unit"],"")
            eligible=tokens(evidence.get("quote",""))&tokens(passage)
            for target,s in fields:
                for val in sorted(tokens(s)&eligible):
                    link=dict(target,value=val)
                    items=evidence.setdefault("bindings",[])
                    if link not in items:
                        items.append(link)


def change_ledger(report,plan,original,final):
    ledger={k:report[k] for k in ("changes","since_previous","previous_count") if k in report}
    used=set()
    for row,page,after in zip(ledger["changes"],plan["pages"],final["slides"]):
        ids=page.get("merged_from",[])
        ids=list(dict.fromkeys(([page["source"]] if page.get("source") else [])+ids))
        used.update(ids)
        row["original_pages"]=ids
        row["action"]=("merge" if len(ids)>1 else "create" if not ids else
                       "adapt" if plan["mode"]=="adapt" else "preserve" if row["page_xml_equal"]
                       and row["notes_xml_equal"] and row["source"]==row["page"] else "modify")
        row["why"]=row["why"] or ("outside requested edit scope" if row["action"]=="preserve" else None)
        prior=original["slides"][ids[0]-1]["shapes"] if ids else []
        left={s["id"]:s for s in prior}
        right={s["id"]:s for s in after["shapes"]}
        if plan["mode"]=="adapt":
            # Shape IDs are local to each deck. Equal IDs do not establish identity.
            row["objects"]=[dict(action="source",slide=i,id=s["id"],name=s["name"])
                            for i in ids for s in original["slides"][i-1]["shapes"]]
            row["objects"].extend(dict(action="rebuilt",id=s["id"],name=s["name"]) for s in after["shapes"])
        else:
            row["objects"]=[dict(id=k,name=(right.get(k) or left[k])["name"],
                            action="added" if k not in left else "deleted" if k not in right else
                            "preserved" if left[k]==right[k] else "modified") for k in sorted(set(left)|set(right))]
    omitted=sorted(set(range(1,len(original["slides"])+1))-used) if plan["mode"]!="generate" else []
    ledger["drop"]=omitted
    ledger["deleted"]=[dict(source=i,objects=[dict(id=s["id"],name=s["name"]) for s in original["slides"][i-1]["shapes"]],
                          why=plan.get("drop_reasons",{}).get(str(i),plan.get("drop_reason"))) for i in omitted]
    if any(not x["why"] for x in ledger["deleted"]):
        report["checks"].append("explain dropped pages "+str(omitted))
    return ledger


def records(report,plan,review=None):
    mapping=[]
    timing=[]
    for page,source in zip(report["slides"],report["sources"]):
        physical=source["references"]
        mapping.append(dict(page,claim_id=f"p{page['page']}",evidence=physical,figures=source["images"],
                       unmatched_numbers=source["unmatched_numbers"]))
        notes=page["notes"]
        cjk=len(re.findall(r"[\u3400-\u9fff]",notes))
        words=len(re.findall(r"[A-Za-z0-9]+(?:[.-][A-Za-z0-9]+)*",notes))
        obs=(review or {}).get("pages",[])
        spoken=obs[page["page"]-1].get("actual_seconds") if obs else None
        if spoken is not None and (type(spoken) not in (int,float) or spoken<0):
            raise ValueError("actual_seconds must be measured, numeric and nonnegative")
        timing.append(dict(page=page["page"],planned_seconds=page["seconds"],actual_seconds=spoken,
                      estimated_seconds=round(60*(cjk/230+words/125),1) if notes else None))
    time=dict(planned_seconds=plan.get("seconds"),allocated_seconds=sum(p["planned_seconds"] for p in timing),
              actual_seconds=sum(p["actual_seconds"] for p in timing) if timing and all(p["actual_seconds"] is not None for p in timing) else None,
              estimate_method="Notes only, 230 Chinese characters/min plus 125 words/min. No pauses. Null actual means unmeasured.",
              pages=timing)
    return mapping,time


def file_checks(folder,report):
    issues=[]
    for name in ("plan.json","claim-source.json","time-record.json","changes.json","compliance.json","evidence.json",
                 "audit.json","structure.json","history.json","notes.md",report["deck_name"]):
        try:
            f=folder/name
            if not f.is_file() or not f.stat().st_size:
                raise ValueError("missing or empty")
            if name.endswith(".json"):
                json.loads(f.read_text("utf-8"))
            if name==report["deck_name"]:
                with ZipFile(f) as z:
                    if z.testzip():
                        raise ValueError("CRC failure")
                    for part in z.namelist():
                        if part.endswith((".xml",".rels")):
                            ET.fromstring(z.read(part))
                if len(Deck(f).slides)!=len(report["slides"]) or sha(f.read_bytes())!=report["deck_sha256"]:
                    raise ValueError("PPTX changed after audit")
        except Exception as exc:
            issues.append(f"{name}: {exc}")
    render=report["render"]
    if not render.get("pdf") or render.get("actual_pages")!=len(report["slides"]):
        issues.append("missing PDF or PDF page count mismatch")
    else:
        pdf=folder/render["pdf"]
        if not pdf.is_file() or sha(pdf.read_bytes())!=render["pdf_sha256"]:
            issues.append("PDF export changed")
    pngs=render.get("pages",[])
    if len(pngs)!=len(report["slides"]):
        issues.append("incomplete preview set")
    for item in pngs:
        path=folder/(item.get("png") or "")
        if not path.is_file() or not path.read_bytes().startswith(b"\x89PNG") or \
                item.get("png_sha256") and sha(path.read_bytes())!=item["png_sha256"]:
            issues.append(f"p{item['page']}: preview missing or changed")
    return issues


def unique(strings):
    return list(dict.fromkeys(s if isinstance(s,str) else json.dumps(s,ensure_ascii=False) for s in strings if s))


def clean_message(msg,roots):
    for name,path in roots.items():
        for value in (str(path),path.as_posix()):
            msg=msg.replace(value,name)
    return msg


def finalize(folder,case,plan,report,review,write,history):
    mapping,timing=records(report,plan,review)
    write(folder/"claim-source.json",mapping)
    write(folder/"time-record.json",timing)
    rows=list(report["workorder_checks"])
    def check(name,ok,detail,pending=False):
        rows.append(dict(name=name,status="pass" if ok else ("review" if pending else "fail"),detail=detail))
    total=len(mapping)
    render=report["render"]
    checks=report["checks"]
    counted=sum(len(r.get("binding_checks",[])) for p in mapping for r in p["evidence"])
    mismatched=sum(not b["verified"] for p in mapping for r in p["evidence"] for b in r.get("binding_checks",[]))
    missing=[p["page"] for p in mapping if not any(r["located"] and not r.get("origin_only") and not r.get("candidate")
                                                  for r in p["evidence"])]
    check("editable_pages",total==plan["count"],{"expected":plan["count"],"actual":total})
    check("template_parts",report["template_parts_equal"],"original masters, layouts and themes compared by SHA-256")
    check("planned_time",timing["planned_seconds"]==timing["allocated_seconds"],timing["allocated_seconds"])
    check("binding_values",not mismatched,dict(verified=counted-mismatched,mismatched=mismatched))
    check("primary_sources",not missing,{"without_confirmed_primary_source":missing})
    check("structural_and_source_audit",not report["errors"],report["errors"])
    check("rendered_pages",render["status"]=="ok",{"renderer":render.get("renderer"),"issues":render["issues"],
          "expected":total,"pdf_count":render.get("actual_pages"),"fonts":render.get("fonts")})
    pending=list(plan.get("unmet",[])) + list((review or {}).get("unresolved",[]))
    if not review:
        pending.append("pending page review (sources, actual previews and delivery)")
    elif not all(p["ok"] for p in review["pages"]):
        pending.append("unresolved page review")
    if checks and not (review or {}).get("checks_explained"):
        pending.extend(checks)
    check("page_review",not pending,pending,True)
    if review and review.get("checks_explained") and not pending:
        rows=[dict(r,status="reviewed",resolution="review.json") if r["status"]=="review" else r for r in rows]
    write(folder/"history.json",history)
    write(folder/"audit.json",report)
    write(folder/"compliance.json",rows)
    files=file_checks(folder,report)
    for name in report.get("delivery_files",[]):
        if name=="result.json":
            continue
        try:
            contracts._check_file(folder.resolve(),safe_file(name,Path(name).suffix))
        except Exception as exc:
            files.append(f"task.md required file {name}: {type(exc).__name__}")
    check("file_integrity",not files,files)
    failures=unique(report["errors"]+render["issues"]+files+pending+
                    [str(c["name"])+": "+str(c["detail"]) for c in rows
                     if c["status"] in ("fail","review") and c["name"] not in
                     ("rendered_pages","page_review","file_integrity","structural_and_source_audit")])
    extras={**plan.get("fields",{}),**(review or {}).get("fields",{})}
    paths=dict(plan_file="plan.json",claim_source="claim-source.json",time_record="time-record.json",
               change_record="changes.json",compliance="compliance.json",evidence="evidence.json")
    artifacts=dict(plan="plan.json",audit="audit.json",history="history.json",notes="notes.md",changes="changes.json",
                   **paths)
    if review:
        artifacts["review"]="review.json"
    if case.get("case_id") is None:
        failures.append("missing input case_id")
    values=dict(extras)
    values.update(case_id=case.get("case_id"),version=folder.name,slides=report["slides"],sources=report["sources"],
                  slide_count=total,seconds=plan["seconds"],mode=plan["mode"],language=plan["language"],
                  audience=plan["audience"],notes="notes.md",
                  changes=report["changes"],pptx=report["deck_name"],pdf=render.get("pdf"),artifacts=artifacts,
                  editable_source=report["deck_name"],export_artifact=render.get("pdf"),content_map=mapping,
                  compliance_checks=rows,previews=[p["png"] for p in render["pages"] if p.get("png")],
                  **paths)
    schema=case.get("output_contract") or plan.get("contract_keys")
    uncertainty=plan.get("uncertainty",[])
    def resolve():
        values.update(status="partial" if failures else "complete",limitations=failures,exceptions=unique(failures+uncertainty),
                      uncertainty=unique(uncertainty+failures))
        return contracts.resolve(schema,values,folder)
    _,issues=resolve()
    check("output_contract",not issues,issues)
    failures=unique(failures+issues)
    result,again=resolve()
    if set(again)-set(issues):
        failures=unique(failures+again)
        rows[-1].update(status="fail",detail=unique(issues+again))
        result,_=resolve()
    report.update(compliance_checks=rows,limitations=failures,uncertainty=uncertainty)
    write(folder/"compliance.json",rows)
    write(folder/"audit.json",report)
    return result,failures


def blocked(case,folder,reason,write,plan=None):
    checks=[dict(name="preflight",status="fail",detail=reason)]
    for name,obj in (("plan",plan or {}),("claim-source",[]),("time-record",dict(pages=[],actual_seconds=None)),
                     ("changes",dict(changes=[],drop=[])),("compliance",checks),("evidence",[]),
                     ("audit",dict(errors=[reason],compliance_checks=checks))):
        write(folder/(name+".json"),obj)
    values=dict(case_id=case.get("case_id"),status="blocked",editable_source=None,export_artifact=None,
                content_map=[],compliance_checks=checks,exceptions=[reason],limitations=[reason],uncertainty=[reason])
    result,issues=contracts.resolve(case.get("output_contract"),values,folder)
    if issues:
        values.update(exceptions=unique([reason]+issues),limitations=unique([reason]+issues))
        result,_=contracts.resolve(case.get("output_contract"),values,folder)
    write(folder/"result.json",result)
    return result

