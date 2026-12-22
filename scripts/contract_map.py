"""Reconcile a completed v1 run with the case contract. No authoring or rendering."""
import argparse
import json
import math
import os
from pathlib import Path, PurePosixPath
import sys
import tempfile
import xml.etree.ElementTree as ET
from zipfile import ZipFile, BadZipFile

import contracts
from claim_check import check_claims
from office import Deck, shapes, nv, inside, sha
from order_check import check_order
from sources import digest, extract


def read(path, fallback=None):
    if not path.is_file():
        return fallback
    return json.loads(path.read_text("utf-8-sig"), parse_constant=reject)


def reject(value):
    raise ValueError("nonfinite JSON number "+value)


def encode(data):
    return (json.dumps(data, ensure_ascii=False, allow_nan=False, indent=2)+"\n").encode()


def save(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as temp:
        temp.write(data)
    os.replace(temp.name, path)


def safe(root, value):
    if not isinstance(value,str) or not value or ":" in value or "\\" in value or "\0" in value:
        raise ValueError("expected relative file name")
    if value.startswith("/") or any(s in ("",".","..") for s in value.split("/")):
        raise ValueError("invalid relative path")
    p=root/PurePosixPath(value)
    if root not in p.resolve().parents or p.is_symlink():
        raise ValueError("untrusted path")
    return p


def snapshot(path):
    deck=Deck(path)
    result=deck.inventory()
    for slide in result["slides"]:
        for row,shape in zip(slide["shapes"], shapes(deck.xml(slide["part"]))):
            if row["id"]!=int(nv(shape).get("id")):
                raise ValueError("slide shape identity mismatch")
            row["xml_sha256"]=sha(ET.canonicalize(ET.tostring(shape), rewrite_prefixes=True).encode())
    return result


def unique(items):
    return list(dict.fromkeys(i if isinstance(i,str) else json.dumps(i,ensure_ascii=False) for i in items if i))


def time_record(plan,review):
    observations={row["page"]:row for row in review.get("pages",[])}
    times=[]
    for n,page in enumerate(plan.get("pages",[]),1):
        observed=observations.get(n,{}).get("actual_seconds")
        if type(observed) not in (int,float) or not math.isfinite(observed) or observed<0:
            observed=None
        times.append(dict(page=n,role=page.get("role"),planned_seconds=page.get("seconds"),
                          actual_seconds=observed,actual_source="review.json" if observed is not None else None))
    measured=times and all(t["actual_seconds"] is not None for t in times)
    return dict(planned_seconds=plan.get("seconds"),allocated_seconds=sum(t["planned_seconds"] for t in times),
                actual_seconds=sum(t["actual_seconds"] for t in times) if measured else None,
                note="Null means no measured talk duration was recorded. Build time is not talk time.",pages=times)


def change_record(plan,raw,original,final):
    """Do not infer identity from coincident IDs after moving between masters."""
    original_pages=original.get("slides",[]) if plan.get("mode")!="generate" else []
    used=set()
    bypage={r["page"]:r for r in raw.get("changes",[])}
    rows=[]
    for i,page in enumerate(plan.get("pages",[]),1):
        if i>len(final.get("slides",[])):
            break
        new=final["slides"][i-1]
        row=dict(bypage.get(i,{}))
        src=page.get("source")
        links=list(dict.fromkeys(([src] if src else [])+page.get("merged_from",[])))
        if any(type(j)!=int or not 1<=j<=len(original_pages) for j in links):
            raise ValueError("invalid source mapping on page "+str(i))
        used.update(links)
        action=("merge" if len(links)>1 else "create" if not links else "adapt" if plan["mode"]=="adapt"
                else "preserve" if row.get("page_xml_equal") and row.get("notes_xml_equal") and i==src else "modify")
        reason=page.get("why") or ("retained as supplied" if action=="preserve" else None)
        items=[]
        if action in ("merge","adapt"):
            for j in links:
                for obj in original_pages[j-1]["shapes"]:
                    items.append(dict(source_page=j,id=obj["id"],name=obj["name"],
                                      action="merge_source" if action=="merge" else "source"))
            for obj in new["shapes"]:
                items.append(dict(id=obj["id"],name=obj["name"],action="rebuilt"))
        else:
            before={obj["id"]:obj for obj in original_pages[src-1]["shapes"]} if src else {}
            after={obj["id"]:obj for obj in new["shapes"]}
            for k in sorted(set(before)|set(after)):
                state=("added" if k not in before else "deleted" if k not in after else
                       "preserved" if before[k]==after[k] else "modified")
                items.append(dict(id=k,name=(after.get(k) or before[k])["name"],action=state))
        row.update(page=i,source=src,original_pages=links,action=action,why=reason,objects=items)
        rows.append(row)
    deleted=[dict(source=i,action="delete",why=plan.get("drop_reasons",{}).get(str(i),plan.get("drop_reason")),
                  objects=[dict(id=s["id"],name=s["name"],action="deleted") for s in slide["shapes"]])
             for i,slide in enumerate(original_pages,1) if i not in used]
    return dict(raw,changes=rows,deleted=deleted)


class Mapping:
    def __init__(self,inp,work,out):
        self.inp,self.work,self.out=inp,work,out
        self.case=read(inside(inp,"case.json"))
        if not isinstance(self.case,dict):
            raise ValueError("case.json must contain an object")
        self.schema=self.case.get("output_contract") or list(contracts.DEFAULT)
        self.manifest=read(work/"published.json",{})
        self.latest=read(work/"latest.json",{}).get("version")
        self.folder=safe(work,"versions/"+self.latest) if self.latest else None
        self.writes={}
        self.rows=[]
        self.exceptions=[]
        self.pdf=self.pptx=None
        self.names=contracts.filenames(self.schema)
        self.paths=dict(plan_file="plan.json",claim_source="claim-source.json",time_record="time-record.json",
                        change_record="changes.json",compliance="compliance.json",evidence="evidence.json",
                        history="history.json",audit="audit.json",notes="notes.md")
        self.shapes=[]
        self.evidence=[]
        self.plan={}
        self.review={}
        self.report={}
        self.changes={"changes":[]}
        self.timing=time_record({},{})
        self.mapping=[]
        self.previews=[]

    def check(self,name,ok,detail):
        self.rows.append(dict(name=name,status="pass" if ok else "fail",detail=detail))

    def issue(self,name,msg):
        self.check(name,False,str(msg))

    def attempt(self,name,task):
        try:
            task()
        except (ValueError,OSError,IndexError,KeyError,TypeError,AttributeError,ArithmeticError,BadZipFile,ET.ParseError) as exc:
            self.issue(name,f"{type(exc).__name__}: {exc}")

    def load_order(self):
        path="artifacts/slide-workorder.json"
        embedded=self.case.get("slide_workorder",self.case.get("workorder"))
        if not (self.inp/path).is_file():
            if isinstance(embedded,dict):
                return embedded
            path=embedded if isinstance(embedded,str) else "slide-workorder.json"
            if not (self.inp/path).is_file():
                if isinstance(embedded,str):
                    self.issue("workorder","referenced workorder unavailable")
                return {}
        data=read(inside(self.inp,path))
        if not isinstance(data,dict):
            raise ValueError("workorder is not a JSON object")
        return data

    def stage(self,key,data):
        """Register only adapter files. Native assets are copied byte-for-byte, never rewritten."""
        p=safe(self.out,key)
        if key in self.writes and self.writes[key]!=data:
            raise ValueError("conflicting output paths: "+key)
        if p.exists() and (p.read_bytes()!=data or key not in self.manifest):
            tracked=self.manifest.get(key)==digest(p)
            if not tracked and (key!="result.json" or key in self.manifest):
                raise ValueError("preserve unmanaged output "+key)
            if key=="result.json" and not tracked and read(p,{}).get("case_id")!=self.case.get("case_id"):
                raise ValueError("existing result belongs to a different case")
            if key not in ("changes.json","result.json","claim-source.json","time-record.json","compliance.json"):
                state=read(self.work/"contract-files.json",{})
                if state.get(key)!=digest(p):
                    raise ValueError("refusing to replace an original artifact: "+key)
        self.writes[key]=data

    def alias(self,src,key):
        p=inside(self.out,src)
        if key!=src:
            if Path(key).suffix.lower()!=p.suffix.lower():
                raise ValueError("requested artifact extension mismatch")
            self.stage(key,p.read_bytes())
        return key

    def inspect_inputs(self):
        mismatches=[]
        for rel,expected in self.report["input_hashes"].items():
            try:
                if not expected or digest(inside(self.inp,rel))!=expected:
                    mismatches.append(rel)
            except (OSError,ValueError):
                mismatches.append(rel)
        self.check("input_identity",not mismatches,mismatches or "all indexed source hashes match")
        index=read(self.work/"sources.json",{}).get("files",{})
        files={r["file"] for p in self.evidence for r in p.get("references",[])}
        source={}
        for name in files:
            if name in mismatches or name not in self.report["input_hashes"]:
                continue
            raw=inside(self.inp,name)
            expected=self.report["input_hashes"][name]
            rec=index.get(name)
            if not rec or rec.get("sha256")!=expected or raw.suffix.lower() in (".txt",".md",".csv",".tsv",".json"):
                rec=dict(sha256=expected,kind=raw.suffix.lower()[1:],units={},issues=[])
                extract(raw,rec)
            source[name]=rec
        self.mapping,checks=check_claims(self.plan,self.evidence,self.final,source)
        self.rows.extend(checks)

    def inspect_native(self):
        report=self.report
        src=report["deck_name"]
        p=inside(self.out,src)
        if digest(p)!=report.get("deck_sha256"):
            raise ValueError("deck no longer matches the audited revision")
        with ZipFile(p) as z:
            if z.testzip():
                raise ValueError("PPTX package CRC mismatch")
        self.final=snapshot(p)
        self.shapes=self.final["slides"]
        if not self.shapes:
            raise ValueError("no slides in output")
        self.pptx=self.alias(src,self.names.get("pptx","presentation.pptx"))
        self.check("editable_source",True,dict(path=self.pptx,sha256=digest(p),slides=len(self.shapes)))
        base=snapshot(inside(self.inp,self.plan["base"]))
        original=snapshot(inside(self.inp,self.plan["start"])) if self.plan["mode"]=="adapt" else base
        self.check("template",bool(report.get("template_parts_equal")) and
                   self.final["size_inches"]==base["size_inches"] and all(
                   self.final["protected"].get(k)==v for k,v in base["protected"].items()),
                   "compared slide masters, layouts, themes and canvas with "+self.plan["base"])
        order=self.load_order()
        for tag,record in (("case",self.case),("workorder",order)):
            pairs=(("starting_deck",self.plan.get("start") if self.plan["mode"]=="adapt" else self.plan["base"]),
                   ("target_template",self.plan["base"]))
            for name,used in pairs:
                if not record.get(name) or (name=="starting_deck" and self.plan["mode"]=="generate"):
                    continue
                supplied=record[name]
                if isinstance(supplied,dict):
                    supplied=supplied.get("path",supplied.get("file"))
                if isinstance(supplied,str):
                    supplied=supplied.replace("\\","/").removeprefix("/input/").removeprefix("./")
                if name=="target_template" and self.plan["mode"]=="edit" and used!=supplied:
                    self.attempt(tag+".target_template",lambda: self.compare_template(supplied))
                else:
                    self.check(tag+"."+name,used==supplied,dict(required=supplied,used=used))
        self.rows.extend(check_order(self.case,order,self.plan,original,self.final))
        self.changes=change_record(self.plan,self.changes,original,self.final)
        self.check("change_reasons",all(r.get("why") for r in self.changes["changes"]+self.changes["deleted"]),
                   "each changed, merged or omitted page needs a reason")

    def compare_template(self,name):
        target=Deck(inside(self.inp,name)).inventory()
        self.check("target_template",target["size_inches"]==self.final["size_inches"] and all(
                   self.final["protected"].get(k)==v for k,v in target["protected"].items()),
                   "starting deck checked against separately specified template "+name)

    def inspect_export(self):
        render=self.report.get("render",{})
        available=render.get("pdf")
        if available:
            pdf=inside(self.out,available)
            if not self.pptx or digest(pdf)!=render.get("pdf_sha256") or not pdf.read_bytes().startswith(b"%PDF-"):
                raise ValueError("export not tied to this audited deck and PDF")
            self.pdf=self.alias(available,self.names.get("pdf",available))
        actual=render.get("actual_pages")
        for row in render.get("pages",[]):
            if row.get("png"):
                png=inside(self.out,row["png"])
                if png.read_bytes().startswith(b"\x89PNG\r\n\x1a\n") and self.manifest.get(row["png"])==digest(png):
                    self.previews.append(row["png"])
        ok=(self.pdf and render.get("status")=="ok" and actual==len(self.shapes)==len(self.previews)
            and all(row.get("missing_text")==[] for row in render["pages"]))
        self.check("render",ok,dict(pdf=self.pdf,pages=actual,pngs=len(self.previews),renderer=render.get("renderer"),
                                   issues=render.get("issues",[])))
        self.exceptions.extend(render.get("issues",[]))

    def inspect_review(self):
        r=self.review
        rows=r.get("pages",[])
        ok=(self.pdf and r.get("version")==self.report.get("version")
            and r.get("deck_sha256")==self.report["deck_sha256"]
            and r.get("pdf_sha256")==self.report["render"]["pdf_sha256"]
            and [row["page"] for row in rows]==list(range(1,len(self.shapes)+1))
            and all(row.get("ok") is True and all(row.get(k) for k in ("source_check","visual_check","delivery_check"))
                    for row in rows) and not r.get("unresolved")
            and (not self.report.get("checks") or r.get("checks_explained")))
        self.check("page_review",ok,"reviewed against actual export" if ok else "finish pending or unresolved review")
        self.exceptions.extend(r.get("unresolved",[]))
        self.timing=time_record(self.plan,r if ok else {})

    def inspect(self):
        failure=self.work/"last-failure.json"
        history_file=self.out/"history.json"
        if failure.is_file() and (not history_file.is_file() or failure.stat().st_mtime_ns>history_file.stat().st_mtime_ns):
            self.issue("latest_attempt","newer v1 failure at "+str(read(failure,{}).get("stage"))+
                       ". See last-failure.json before relying on an earlier revision.")
        self.report=read(self.out/"audit.json",{})
        if not self.report:
            self.issue("baseline","no completed build or audit.json")
            prior=read(self.out/"result.json",{})
            if not self.manifest:
                self.exceptions.extend(prior.get("uncertainty",[]))
            elif (self.out/"compliance.json").is_file():
                self.exceptions.extend(read(self.out/"compliance.json",{}).get("exceptions",[]))
            return
        report=self.report
        self.plan=read(self.out/"plan.json",{})
        self.review=read(self.out/"review.json",{})
        self.evidence=read(self.out/"evidence.json",[])
        self.changes=read(self.out/"changes.json",dict(changes=[]))
        self.mapping=report.get("slides",[])
        self.exceptions.extend(self.plan.get("unmet",[]))
        self.exceptions.extend(report.get("errors",[]))
        self.check("v1_audit",not report.get("errors"),report.get("errors",[]))
        changed=[k for k,v in self.manifest.items() if not safe(self.out,k).is_file() or digest(safe(self.out,k))!=v]
        self.check("revision",bool(self.manifest) and self.latest==report.get("version") and not changed,
                   dict(version=report.get("version"),changed=changed))
        history=read(self.out/"history.json",[])
        self.check("v1_records",bool(history) and history[-1].get("deck_sha256")==report.get("deck_sha256")
                   and history[-1].get("plan_sha256")==digest(self.out/"plan.json")
                   and self.evidence==report.get("sources") and bool((self.out/"notes.md").stat().st_size),
                   "plan, evidence, history and notes for this deck")
        self.attempt("editable_source",self.inspect_native)
        self.attempt("render",self.inspect_export)
        if self.pptx:
            self.attempt("claims",self.inspect_inputs)
        self.attempt("review",self.inspect_review)
        self.check("page_mapping",len(self.mapping)==len(self.shapes)==self.plan.get("count"),
                   dict(mapped=len(self.mapping),captured=len(self.shapes)))
        self.check("case_id",self.case.get("case_id") is not None and
                   read(self.out/"result.json",{}).get("case_id")==self.case.get("case_id"),"case identity")

    def values(self,paths):
        problems=unique(self.exceptions+self.plan.get("uncertainty",[])+[
            f"{row['name']} ({row['status']}): {row['detail']}" for row in self.rows if row["status"]!="pass"])
        status="blocked" if not self.pptx else "partial" if problems else "complete"
        artifacts=dict(paths,plan=paths["plan_file"],changes=paths["change_record"])
        if self.review:
            artifacts["review"]="review.json"
        values={**self.plan.get("fields",{}),**self.review.get("fields",{}),**paths}
        values.update(case_id=self.case.get("case_id"),status=status,editable_source=self.pptx,
                      export_artifact=self.pdf,content_map=self.mapping,compliance_checks=self.rows,
                      exceptions=problems,previews=self.previews,artifacts=artifacts,
                      sources=self.evidence,changes=self.changes["changes"],slides=self.mapping,
                      pptx=self.pptx,pdf=self.pdf,uncertainty=problems,limitations=problems,
                      plan=paths["plan_file"],version=self.report.get("version"),
                      slide_count=len(self.shapes),seconds=self.plan.get("seconds"),
                      language=self.plan.get("language"),audience=self.plan.get("audience"),mode=self.plan.get("mode"))
        return values

    def records(self,paths,values):
        generated={"claim-source.json":self.mapping,"time-record.json":self.timing,
                   "compliance.json":dict(case_id=values["case_id"],status=values["status"],
                                          checks=self.rows,exceptions=values["exceptions"])}
        if self.plan and self.shapes:
            generated["changes.json"]=self.changes
        for key,data in generated.items():
            self.stage(key,encode(data))
        for role,dst in paths.items():
            src=self.paths[role]
            if src!=dst:
                if dst.casefold() in {k.casefold() for k in (*self.paths.values(),"result.json","review.json","structure.json")}:
                    raise ValueError("reserved record path: "+dst)
                data=self.writes.get(src)
                if data is not None or safe(self.out,src).is_file():
                    self.stage(dst,data if data is not None else safe(self.out,src).read_bytes())

    def commit(self):
        """Preserve v1's revision checks and next-build cleanup. No native file edits."""
        folder=self.folder if self.folder and self.folder.is_dir() else None
        owned=read(self.work/"contract-files.json",{})
        for key,data in self.writes.items():
            dest=safe(self.out,key)
            if folder:
                copy=safe(folder,key)
                if copy.exists() and digest(copy)!=self.manifest.get(key) and copy.read_bytes()!=data:
                    raise ValueError("revision differs from manifest: "+key)
                if key in ("result.json","changes.json") and dest.is_file() and owned.get(key)!=digest(dest):
                    backup=safe(self.work,"before-mapping/"+self.latest+"/"+digest(dest)+"/"+key)
                    if not backup.exists():
                        save(backup,dest.read_bytes())
                if not copy.exists() or copy.read_bytes()!=data:
                    save(copy,data)
            if not dest.exists() or dest.read_bytes()!=data:
                save(dest,data)
            self.manifest[key]=owned[key]=sha(data)
        save(self.work/"contract-files.json",encode(owned))
        save(self.work/"published.json",encode(self.manifest))
        self.writes.clear()

    def run(self):
        previous=read(safe(self.out,"result.json"),{})
        if previous and previous.get("case_id")!=self.case.get("case_id"):
            raise ValueError("use a separate work and output directory for each case")
        self.attempt("baseline",self.inspect)
        paths=dict(self.paths)
        override=contracts.records(self.schema)
        # Withhold aliases that would take another record's place.
        for role,key in override.items():
            if key==self.paths[role]:
                continue
            if key.casefold() in {k.casefold() for k in (*self.paths.values(),"result.json","review.json","structure.json")}:
                self.issue("record_alias","reserved path "+key)
            elif safe(self.out,key).exists() and read(self.work/"contract-files.json",{}).get(key)!=digest(safe(self.out,key)):
                self.issue("record_alias","unmanaged path "+key)
            else:
                paths[role]=key
        self.check("output_contract",True,"requested fields and referenced files")
        # Project against the actual files. Re-evaluate constraints after any downgrade.
        for _ in range(3):
            values=self.values(paths)
            self.records(paths,values)
            self.commit()
            result,errors=contracts.resolve(self.schema,values,self.out)
            new=[e for e in errors if e not in self.exceptions]
            if not new:
                break
            self.rows[-1].update(status="fail",detail="unresolved fields or files listed in exceptions")
            self.exceptions.extend(new)
        else:
            raise ValueError("contract validation did not stabilize")
        self.stage("result.json",encode(result))
        self.commit()
        return dict(case_id=self.case.get("case_id"),status=contracts.state(result,values["status"]),checks=len(self.rows),
                    exceptions=values["exceptions"],editable_source=self.pptx,export_artifact=self.pdf)


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input",type=Path,default=Path("/input"))
    parser.add_argument("--work",type=Path,default=Path("/app/work"))
    parser.add_argument("--out",type=Path,default=Path("/app/output"))
    args=parser.parse_args()
    roots=[p.resolve() for p in (args.input,args.work,args.out)]
    if len(set(roots))!=3 or any(a in b.parents for a in roots for b in roots):
        parser.error("input, work and output must be separate, non-nested directories")
    if not roots[0].is_dir():
        parser.error("input not found")
    for root in roots[1:]:
        root.mkdir(parents=True,exist_ok=True)
    for stream in (sys.stdout,sys.stderr):
        if hasattr(stream,"reconfigure"):
            stream.reconfigure(encoding="utf-8")
    try:
        print(json.dumps(Mapping(*roots).run(),ensure_ascii=False,allow_nan=False))
    except (ValueError,OSError,TypeError,KeyError,AttributeError) as exc:
        sys.exit(f"Cannot safely map delivery: {exc}")


if __name__=="__main__":
    main()

