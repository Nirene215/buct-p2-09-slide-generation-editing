"""Build one case from its real workorder or from a refined, replayable plan."""
import argparse
import json
import os
from pathlib import Path
import shutil
import sys
import time
from datetime import datetime, timezone
from office import Deck, inside, sha
from sources import index_sources, digest
from audit import audit, delta
from render import render_deck
from planner import draft
import workorder
import delivery
import contracts


def reject(value):
    raise ValueError("nonfinite JSON value: "+value)


def read(path):
    return json.loads(Path(path).read_text("utf-8-sig"),parse_constant=reject)


def write(path,obj):
    path.parent.mkdir(parents=True,exist_ok=True)
    tmp=path.with_suffix(path.suffix+".tmp")
    tmp.write_text(json.dumps(obj,ensure_ascii=False,indent=2,allow_nan=False)+"\n","utf-8")
    os.replace(tmp,path)


def now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def scan(a,case):
    data=index_sources(a.input,a.work)
    decks={}
    for name in data["files"]:
        if Path(name).suffix.lower() in (".pptx",".potx"):
            try:
                decks[name]=Deck(inside(a.input,name)).inventory()
            except Exception as ex:
                decks[name]={"error":str(ex)}
    write(a.work/"decks.json",decks)
    req=workorder.requirements(a.input,case,decks)
    req["input_issues"]=data["issues"]
    req["source_files"]={k:dict(sha256=v.get("sha256"),issues=v["issues"]) for k,v in data["files"].items()}
    req["output_contract"]=case.get("output_contract",list(contracts.DEFAULT))
    write(a.work/"requirements.json",req)
    return data["files"],decks,req


def publish(a,folder):
    """Only replace an intact, managed export. Keep prior revisions in work."""
    manifest=a.work/"published.json"
    old=read(manifest) if manifest.exists() else {}
    current={p.relative_to(folder).as_posix():digest(p) for p in folder.rglob("*") if p.is_file()}
    for key in set(current)|set(old):
        dest=a.out/key
        if a.out not in dest.resolve().parents or dest.is_symlink():
            raise ValueError("invalid output path")
        if dest.exists():
            if not dest.is_file() or digest(dest)!=old.get(key):
                raise ValueError(f"unmanaged or changed output {key}. Use a fresh output directory.")
    for key in set(old)-set(current):
        if (a.out/key).exists():
            (a.out/key).unlink()
    for key in sorted(current,key=lambda k:k=="result.json"):
        (a.out/key).parent.mkdir(parents=True,exist_ok=True)
        tmp=(a.out/key).with_name("."+Path(key).name+".publishing")
        shutil.copyfile(folder/key,tmp)
        os.replace(tmp,a.out/key)
    write(manifest,current)
    write(a.work/"latest.json",{"version":folder.name})


def folder_for(a):
    versions=a.work/"versions"
    versions.mkdir(exist_ok=True)
    version="v%03d"%(max([0]+[int(p.name[1:]) for p in versions.glob("v*") if p.name[1:].isdigit()])+1)
    folder=versions/version
    folder.mkdir()
    return folder


def add_supplements(work,folder,plan,names):
    """Copy only explicitly named supplemental records. Never replace generated files."""
    reserved={"history.json","result.json","claim-source.json","time-record.json","review.json",
              "compliance.json","audit.json","preview.pdf",*names.values()}
    for output,source in plan.get("extra_files",{}).items():
        ext=Path(output).suffix.lower()
        if ext not in (".json",".md",".txt",".csv",".tsv",".png",".xlsx",".docx",".pdf"):
            raise ValueError("unsupported supplemental attachment type")
        rel=delivery.safe_file(output,ext)
        dest=folder/rel
        if dest.exists() or rel.casefold() in {s.casefold() for s in reserved} or rel.split("/")[0].casefold()=="pages":
            raise ValueError("supplement conflicts with managed artifact "+rel)
        src=inside(work,source)
        if src.suffix.lower()!=ext:
            raise ValueError("preserve supplemental attachment extension")
        dest.parent.mkdir(parents=True,exist_ok=True)
        shutil.copyfile(src,dest)
        contracts._check_file(folder.resolve(),rel)


def snapshot(a,folder,case,plan,report,history,event,review=None):
    history.append(dict(version=folder.name,event=event,utc=now(),status="partial",
                        deck_sha256=report["deck_sha256"],pdf_sha256=report["render"].get("pdf_sha256"),
                        plan_sha256=digest(folder/"plan.json"),elapsed_seconds=round(time.monotonic()-a.started,3),
                        changed_pages=[c["page"] for c in report["changes"] if
                                       not c["page_xml_equal"] or not c["notes_xml_equal"] or c["source"]!=c["page"]]))
    result,limits=delivery.finalize(folder,case,plan,report,review,write,history)
    history[-1].update(status=result["status"],limitations=limits)
    write(folder/"history.json",history)
    write(folder/"result.json",result)
    publish(a,folder)
    return dict(status=result["status"],version=folder.name,output=str(a.out),pptx=report["deck_name"],
                pdf=report["render"]["pdf"],limitations=limits[:12],checks=report["checks"][:12])


def build(a,case):
    # Refresh all input hashes and constraints before authoring so a stale scan
    # cannot grant edit permission. An auto plan never replaces a manual file.
    index,decks,req=scan(a,case)
    if req["conflicts"]:
        raise ValueError(" | ".join(req["conflicts"]))
    if a.cmd=="auto":
        plan=draft(req,index,decks,a.input,a.work)
        write(a.work/"plan.auto.json",plan)
    else:
        plan=read(a.plan)
    a.plan_data=plan
    if not plan["pages"] or plan["count"]!=len(plan["pages"]):
        raise ValueError("plan.count must equal positive number of pages")
    for key in ("base","audience","seconds","language"):
        if not plan[key]:
            raise ValueError(key+" is required")
    names=delivery.filenames(req,case,plan)
    name=names["pptx"]
    plan.update(deck_name=name,pdf_name=names["pdf"])
    base=decks[plan["base"]]
    original=decks[plan["start"]] if plan["mode"]=="adapt" else base
    denied=workorder.guard(req,plan,original)
    if denied:
        raise ValueError("workorder: "+" | ".join(denied))
    deck=Deck(inside(a.input,plan["base"]))
    if digest(inside(a.input,plan["base"]))!=index[plan["base"]]["sha256"]:
        raise ValueError("source deck changed during scan")
    deck.compose(plan,a.input,a.work)
    folder=folder_for(a)
    (folder/name).parent.mkdir(parents=True,exist_ok=True)
    deck.save(folder/name)
    final=Deck(folder/name).inventory()
    write(folder/"structure.json",final)
    # Derive bindings from the saved objects, never from guessed IDs.
    delivery.bind_numbers(plan,final,index)
    write(folder/"plan.json",plan)
    report=audit(plan,case,index,base,original,final,a.work)
    report["errors"].extend(deck.warnings)
    rows=workorder.checks(req,plan,original,final)
    report["checks"].extend(str(c["name"])+": "+str(c["detail"]) for c in rows if c["status"]=="review")
    report.update(deck_name=name,deck_sha256=digest(folder/name),workorder_checks=rows,
                  delivery_files=req.get("delivery_files",[]),
                  input_hashes={k:v.get("sha256") for k,v in index.items()},
                  master_layout_theme=final["protected"],declared_fonts=final["fonts"],version=folder.name)
    history=[]
    if (a.work/"latest.json").exists():
        prior=a.work/"versions"/read(a.work/"latest.json")["version"]
        if (prior/"history.json").exists():
            history=read(prior/"history.json")
        if (prior/"structure.json").exists():
            previous=read(prior/"structure.json")["slides"]
            report["since_previous"]=[dict(page=i+1,**delta(previous[i] if i<len(previous) else None,s))
                                      for i,s in enumerate(final["slides"])]
            report["previous_count"]=len(previous)
    write(folder/"evidence.json",report["sources"])
    write(folder/"changes.json",delivery.change_ledger(report,plan,original,final))
    (folder/"notes.md").write_text("\n\n".join(
        f"## {s['page']} · {s['role']} · {s['seconds']} s\n\n{s['notes']}\n\n"
        + " · ".join(s["evidence"]) for s in report["slides"])+"\n","utf-8")
    add_supplements(a.work,folder,plan,names)
    expected=[[line.strip() for s in page["shapes"] for line in s["text"].splitlines() if line.strip()]
              for page in final["slides"]]
    report["render"]=dict(status="partial",pdf=None,pages=[],actual_pages=None,issues=["draft: render pending"])
    report["elapsed_seconds"]=round(time.monotonic()-a.started,3)
    info=snapshot(a,folder,case,plan,report,history,"draft")
    if a.draft:
        return info
    render=render_deck(folder/name,folder,expected,a.pdf)
    if render.get("pdf") and render["pdf"]!=names["pdf"]:
        dest=folder/names["pdf"]
        dest.parent.mkdir(parents=True,exist_ok=True)
        (folder/render["pdf"]).rename(dest)
        render["pdf"]=names["pdf"]
    report.update(render=render,elapsed_seconds=round(time.monotonic()-a.started,3))
    report["checks"].extend(render.get("warnings",[]))
    write(a.work/"review-form.json",dict(version=folder.name,deck_sha256=report["deck_sha256"],
          pdf_sha256=render.get("pdf_sha256"),checks_explained="",unresolved=[],
          pages=[dict(page=i,ok=False,source_check="",visual_check="",delivery_check="")
                 for i in range(1,len(expected)+1)]))
    return snapshot(a,folder,case,plan,report,history,"render")


def finish(a,case):
    review=read(a.review)
    version=read(a.work/"latest.json")["version"]
    folder=a.work/"versions"/version
    report,plan=read(folder/"audit.json"),read(folder/"plan.json")
    if review.get("version")!=version or review.get("deck_sha256")!=report.get("deck_sha256") or \
            not review.get("pdf_sha256") or review["pdf_sha256"]!=report["render"].get("pdf_sha256"):
        raise ValueError("review must refer to the current deck and exported PDF")
    if [p["page"] for p in review["pages"]]!=list(range(1,plan["count"]+1)):
        raise ValueError("review every page in order")
    for row in review["pages"]:
        if not isinstance(row["ok"],bool) or not all(row[k].strip() for k in ("source_check","visual_check","delivery_check")):
            raise ValueError(f"incomplete review of page {row['page']}")
    for key,h in read(a.work/"published.json").items():
        if digest(folder/key)!=h or digest(a.out/key)!=h:
            raise ValueError("revision has changed; rebuild")
    for name,h in report["input_hashes"].items():
        if h and digest(inside(a.input,name))!=h:
            raise ValueError("inputs changed; rescan and rebuild")
    history=read(folder/"history.json")
    write(folder/"review.json",review)
    return snapshot(a,folder,case,plan,report,history,"review",review)


def main():
    for stream in (sys.stdout,sys.stderr):
        if hasattr(stream,"reconfigure"):
            stream.reconfigure(encoding="utf-8")
    parser=argparse.ArgumentParser(description=__doc__)
    for flag,path in (("input","/input"),("work","/app/work"),("out","/app/output")):
        parser.add_argument("--"+flag,type=Path,default=Path(path))
    sub=parser.add_subparsers(dest="cmd",required=True)
    sub.add_parser("scan")
    for cmd in ("build","auto"):
        b=sub.add_parser(cmd)
        if cmd=="build":
            b.add_argument("plan",type=Path)
        group=b.add_mutually_exclusive_group()
        group.add_argument("--draft",action="store_true")
        group.add_argument("--pdf",type=Path,help="real external Office export of the identical deck")
    sub.add_parser("finish").add_argument("review",type=Path)
    a=parser.parse_args()
    a.started=time.monotonic()
    a.input,a.work,a.out=[p.resolve() for p in (a.input,a.work,a.out)]
    if any(p==q or p in q.parents or q in p.parents for p,q in
            ((a.work,a.input),(a.out,a.input),(a.work,a.out))):
        raise SystemExit("separate input, work and output directories required")
    a.work.mkdir(parents=True,exist_ok=True)
    a.out.mkdir(parents=True,exist_ok=True)
    case={}
    result=a.out/"result.json"
    try:
        case=read(inside(a.input,"case.json"))
        if not isinstance(case,dict):
            case={}
            raise ValueError("case.json must be an object")
        run_case=a.work/"run-case.json"
        if run_case.exists() and read(run_case).get("case_id")!=case.get("case_id"):
            raise ValueError("use a fresh work/output pair per case")
        write(run_case,dict(case_id=case.get("case_id")))
        if a.cmd=="scan":
            files,decks,req=scan(a,case)
            info=dict(files=len(files),decks=list(decks),work=str(a.work),conflicts=req["conflicts"])
        elif a.cmd=="finish":
            info=finish(a,case)
        else:
            info=build(a,case)
        print(json.dumps(info,ensure_ascii=False,indent=2))
    except Exception as ex:
        issue=delivery.clean_message(f"{type(ex).__name__}: {ex}",dict(INPUT=a.input,WORK=a.work,OUT=a.out))
        write(a.work/"last-failure.json",dict(utc=now(),stage=a.cmd,error=issue))
        if not result.exists() and not (a.work/"published.json").exists():
            folder=folder_for(a)
            delivery.blocked(case,folder,issue,write,getattr(a,"plan_data",None))
            publish(a,folder)
        print(issue,file=sys.stderr)
        sys.exit(1)


if __name__=="__main__":
    main()


