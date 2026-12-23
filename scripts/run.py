"""Prepare, build and verify one actual presentation case at a time."""
import argparse
import json
import os
from pathlib import Path
import shutil
import sys
import time
from datetime import datetime, timezone
from office import Deck, inside, sha
from sources import index_sources
from audit import audit, delta
from render import render_deck


def read(path):
    return json.loads(Path(path).read_text("utf-8-sig"))


def write(path,obj):
    path.parent.mkdir(parents=True,exist_ok=True)
    tmp = path.with_suffix(path.suffix+".tmp")
    tmp.write_text(json.dumps(obj,ensure_ascii=False,indent=2,allow_nan=False)+"\n","utf-8")
    os.replace(tmp,path)


def now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def keys(contract):
    if isinstance(contract,dict):
        for name in ("properties","fields","required_fields","output_fields"):
            if isinstance(contract.get(name),(list,dict)):
                section = contract[name]
                names = list(section) if isinstance(section,dict) else keys(section)
                required = contract.get("required",[])
                if isinstance(required,list):
                    names.extend(keys(required))
                return list(dict.fromkeys(names))
        if isinstance(contract.get("required"),list):
            return keys(contract["required"])
        return list(contract)
    if isinstance(contract,list):
        fields = []
        for item in contract:
            if isinstance(item,str):
                fields.append(item)
            elif isinstance(item,dict):
                fields.append(item.get("name") or item.get("field") or item.get("key"))
        return list(dict.fromkeys(k for k in fields if isinstance(k,str)))
    return []


def contract(case,plan):
    return plan.get("contract_keys") or keys(case.get("output_contract",{}))


def initial(case,status,issue):
    return dict({k:None for k in contract(case,{})},case_id=case.get("case_id"),
                status=status,uncertainty=[issue],sources=[],changes=[])


def scan(a,case):
    data = index_sources(a.input,a.work)
    decks = {}
    for name,item in data["files"].items():
        if Path(name).suffix.lower() in (".pptx",".potx"):
            try:
                decks[name] = Deck(inside(a.input,name)).inventory()
            except Exception as ex:
                decks[name] = {"error":str(ex)}
    write(a.work/"decks.json",decks)
    return dict(files=len(data["files"]),decks={k:v.get("error") or
                [len(v["slides"]),len(v["layouts"])] for k,v in decks.items()},
                contract_keys=contract(case,{}),work=str(a.work))


def output_fields(case,plan,report,version,review=None):
    confirmed = review is not None
    render = report["render"]
    errors = list(report["errors"])
    reasons = list(plan.get("uncertainty",[]))
    unmet = list(plan.get("unmet",[]))
    if not confirmed:
        unmet.append("page-by-page source, layout and presentation checks pending")
    else:
        unmet.extend(review.get("unresolved",[]))
        if any(not p.get("ok") for p in review["pages"]):
            unmet.append("review identified page defects")
        if report["checks"] and not review.get("checks_explained"):
            unmet.append("unresolved flags in audit.json")
    if not render["pdf"] or render["actual_pages"]!=plan["count"] or len(render["pages"])!=plan["count"] or any(not p["png"] for p in render["pages"]):
        unmet.append("real PDF and one checked PNG per slide required")
    if render["issues"]:
        unmet.extend(render["issues"])
    if case.get("case_id") is None:
        errors.append("case_id missing from input")
    fields = contract(case,plan)
    if not fields:
        unmet.append("read output_contract and specify contract_keys")
    result = {k:None for k in fields}
    result.update(case_id=case.get("case_id"),version=version,slides=report["slides"],
                  sources=report["sources"],changes=report["changes"],pptx=report["deck_name"],
                  pdf=render["pdf"],previews=[p["png"] for p in render["pages"] if p.get("png")],
                  artifacts=dict(audit="audit.json",changes="changes.json",evidence="evidence.json",
                                 history="history.json",plan="plan.json",notes="notes.md"),
                  limitations=unmet+errors,uncertainty=reasons+unmet+errors,status="partial")
    if confirmed:
        result["artifacts"]["review"]="review.json"
    extra = {**plan.get("fields",{}),**(review or {}).get("fields",{})}
    for k,v in extra.items():
        if k in result and result[k] is not None:
            raise ValueError(f"automatic field {k} cannot be overwritten. Adapt final JSON to the actual schema separately.")
        result[k]=v
    missing = [k for k in fields if result.get(k) is None]
    if missing:
        msg = "unfilled contract fields: "+", ".join(missing)
        result["uncertainty"].append(msg)
        result["limitations"].append(msg)
    if not result["limitations"]:
        result["status"]="ok"
    # Append aliases after v1 has resolved the contract and status. Even null is an existing value.
    result.setdefault("editable_source", result["pptx"])
    result.setdefault("export_artifact", result["pdf"])
    result.setdefault("content_map", result["slides"])
    result.setdefault("compliance_checks", report["checks"])
    result.setdefault("exceptions", result["uncertainty"])
    return result


def publish(a,version):
    # Replace only the preceding export of this same run. Revisions remain in work.
    folder = a.work/"versions"/version
    manifest = a.work/"published.json"
    old = read(manifest) if manifest.exists() else {}
    current = {p.relative_to(folder).as_posix():sha(p.read_bytes())
               for p in folder.rglob("*") if p.is_file()}
    for key in set(current)|set(old):
        dest = a.out/key
        if a.out not in dest.resolve().parents:
            raise ValueError("invalid output path")
        if dest.exists():
            if key=="result.json" and key not in old and read(dest).get("status") in ("partial","failed"):
                continue
            if not dest.is_file() or sha(dest.read_bytes())!=old.get(key):
                raise ValueError(f"unmanaged or changed output {key}. Use a fresh output directory.")
    for key in set(old)-set(current):
        if (a.out/key).exists():
            (a.out/key).unlink()
    for key in sorted(current,key=lambda k:k=="result.json"):
        (a.out/key).parent.mkdir(parents=True,exist_ok=True)
        shutil.copyfile(folder/key,a.out/key)
    write(manifest,current)
    write(a.work/"latest.json",{"version":version})


def snapshot(a,folder,result,report,history,event):
    history.append(dict(version=folder.name,event=event,utc=now(),status=result["status"],
                        deck_sha256=report["deck_sha256"],pdf_sha256=report["render"].get("pdf_sha256"),
                        plan_sha256=sha((folder/"plan.json").read_bytes()),
                        changed_pages=[c["page"] for c in report["changes"] if
                                       not c["page_xml_equal"] or not c["notes_xml_equal"] or c["source"]!=c["page"]],
                        limitations=result["limitations"]))
    write(folder/"history.json",history)
    write(folder/"result.json",result)
    publish(a,folder.name)
    return dict(status=result["status"],version=folder.name,output=str(a.out),
                limitations=result["limitations"],checks=report["checks"][:15])


def build(a,case):
    start_time = time.monotonic()
    plan = read(a.plan)
    if not plan["pages"] or plan["count"]!=len(plan["pages"]):
        raise ValueError("plan.count must equal positive number of pages")
    for key in ("base","audience","seconds","language"):
        if not plan[key]:
            raise ValueError(key+" is required")
    if not (a.work/"sources.json").exists():
        scan(a,case)
    index = read(a.work/"sources.json")["files"]
    for name,record in index.items():
        if record.get("sha256") and sha(inside(a.input,name).read_bytes())!=record["sha256"]:
            raise ValueError(f"{name} changed since indexing. Run scan again.")
    if plan["base"] not in index:
        raise ValueError("base not in index. Check relative path and run scan again.")
    versions = a.work/"versions"
    versions.mkdir(exist_ok=True)
    version = "v%03d"%(max([0]+[int(p.name[1:]) for p in versions.glob("v*") if p.name[1:].isdigit()])+1)
    folder = versions/version
    folder.mkdir()
    latest = a.work/"latest.json"
    previous,history = None,[]
    if latest.exists():
        prior = versions/read(latest)["version"]
        history = read(prior/"history.json")
        previous = read(prior/"structure.json")["slides"]
    write(folder/"plan.json",plan)
    deck = Deck(inside(a.input,plan["base"]))
    base = deck.inventory()
    original = base
    if plan["mode"]=="adapt":
        original = Deck(inside(a.input,plan["start"])).inventory()
    deck.compose(plan,a.input,a.work)
    name = plan.get("deck_name","deck.pptx")
    if Path(name).name!=name or not name.lower().endswith(".pptx"):
        raise ValueError("deck_name must be a single PPTX filename")
    deck.save(folder/name)
    final = Deck(folder/name).inventory()
    write(folder/"structure.json",final)
    report = audit(plan,case,index,base,original,final,a.work)
    report["errors"].extend(deck.warnings)
    report.update(deck_name=name,deck_sha256=sha((folder/name).read_bytes()),
                  input_hashes={k:v.get("sha256") for k,v in index.items()},
                  master_layout_theme=final["protected"],declared_fonts=final["fonts"],
                  version=version,contract_keys=contract(case,plan))
    if previous is not None:
        report["since_previous"] = [dict(page=i+1,**delta(previous[i] if i<len(previous) else None,s))
                                    for i,s in enumerate(final["slides"])]
        report["previous_count"]=len(previous)
    write(folder/"evidence.json",report["sources"])
    write(folder/"changes.json",{k:report[k] for k in ("changes","drop","since_previous","previous_count") if k in report})
    (folder/"notes.md").write_text("\n\n".join(
        f"## {s['page']} · {s['role']} · {s['seconds']} s\n\n{s['notes']}\n\n"
        + " · ".join(s["evidence"]) for s in report["slides"])+"\n","utf-8")
    expected = [[line.strip() for s in page["shapes"] for line in s["text"].splitlines() if line.strip()]
                for page in final["slides"]]
    if a.draft:
        render = dict(status="partial",pdf=None,pages=[],actual_pages=None,issues=["draft: render skipped"])
    else:
        render = render_deck(folder/name,folder,expected,a.pdf)
    report.update(render=render,elapsed_seconds=round(time.monotonic()-start_time,3))
    if a.pdf:
        report["checks"].append("confirm external PDF exported from this revision")
    write(folder/"audit.json",report)
    result = output_fields(case,plan,report,version)
    write(a.work/"review-form.json",dict(version=version,deck_sha256=report["deck_sha256"],
          pdf_sha256=render.get("pdf_sha256"),checks_explained="",unresolved=[],
          pages=[dict(page=i,ok=False,source_check="",visual_check="",delivery_check="")
                 for i in range(1,len(expected)+1)]))
    return snapshot(a,folder,result,report,history,"build")


def finish(a,case):
    review = read(a.review)
    version = read(a.work/"latest.json")["version"]
    folder = a.work/"versions"/version
    report,plan = read(folder/"audit.json"),read(folder/"plan.json")
    if review.get("version")!=version or review.get("deck_sha256")!=report["deck_sha256"] or \
            not review.get("pdf_sha256") or review["pdf_sha256"]!=report["render"].get("pdf_sha256"):
        raise ValueError("review must refer to the current deck and exported PDF")
    if [p["page"] for p in review["pages"]] != list(range(1,plan["count"]+1)):
        raise ValueError("review every page in order")
    for row in review["pages"]:
        if not isinstance(row["ok"],bool) or not all(row[k].strip() for k in ("source_check","visual_check","delivery_check")):
            raise ValueError(f"incomplete review of page {row['page']}")
    for key,digest in read(a.work/"published.json").items():
        if sha((folder/key).read_bytes())!=digest:
            raise ValueError("revision has changed; rebuild")
    for name,digest in report["input_hashes"].items():
        if digest and sha(inside(a.input,name).read_bytes())!=digest:
            raise ValueError("inputs changed; rescan and rebuild")
    result=output_fields(case,plan,report,version,review)
    write(folder/"review.json",review)
    history=read(folder/"history.json")
    return snapshot(a,folder,result,report,history,"review")


def main():
    for stream in (sys.stdout,sys.stderr):
        if hasattr(stream,"reconfigure"):
            stream.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description=__doc__)
    for flag,path in (("input","/input"),("work","/app/work"),("out","/app/output")):
        parser.add_argument("--"+flag, type=Path,default=Path(path))
    sub=parser.add_subparsers(dest="cmd",required=True)
    sub.add_parser("scan")
    b=sub.add_parser("build")
    b.add_argument("plan",type=Path)
    group=b.add_mutually_exclusive_group()
    group.add_argument("--draft",action="store_true")
    group.add_argument("--pdf",type=Path,help="actual external Office export of the identical build")
    sub.add_parser("finish").add_argument("review",type=Path)
    a=parser.parse_args()
    a.input,a.work,a.out = [p.resolve() for p in (a.input,a.work,a.out)]
    for path in (a.work,a.out):
        if path==a.input or a.input in path.parents or path in a.input.parents:
            raise SystemExit("input must be separate from work/output")
    if a.work==a.out or a.work in a.out.parents or a.out in a.work.parents:
        raise SystemExit("separate work and output directories required")
    a.work.mkdir(parents=True,exist_ok=True)
    a.out.mkdir(parents=True,exist_ok=True)
    case={}
    result=a.out/"result.json"
    try:
        case=read(inside(a.input,"case.json"))
        if result.exists() and read(result).get("case_id")!=case.get("case_id"):
            raise ValueError("use a new work/output pair per case")
        if not result.exists():
            write(result,initial(case,"partial","awaiting material review and editable deck"))
        info={"scan":scan,"build":build,"finish":finish}[a.cmd](a,case)
        print(json.dumps(info,ensure_ascii=False,indent=2))
    except Exception as ex:
        issue=f"{type(ex).__name__}: {ex}"
        write(a.work/"last-failure.json",dict(utc=now(),stage=a.cmd,error=issue))
        if not (a.work/"published.json").exists() and (not result.exists() or
            read(result).get("case_id")==case.get("case_id") and not read(result).get("version")):
            write(result,initial(case,"failed",issue))
        print(issue,file=sys.stderr)
        sys.exit(1)


if __name__=="__main__":
    main()

