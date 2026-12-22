"""Reconcile v1 citations with the saved deck. Lexical support is not scientific validation."""
import csv
import re
from collections import defaultdict
from audit import contains, norm, spot


# Separate reference identifiers from measurements. Keep signs, precision and
# SI capitalization. A different unit never licenses converting a value.
FIG = re.compile(r"(?<![a-z])(?P<type>fig(?:ure)?\.?|图|表|tab(?:le)?\.?)\s*"
                 r"(?P<num>S?\d+(?:[.-]\d+)*)(?P<panel>\s*\([a-z]\)|[a-z])?(?![a-z\d])", re.I)
NUMBER = re.compile(r"(?<![\d.])[+±-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)"
                    r"(?:[eE][+-]?\d+|[⁻⁺]?[⁰¹²³⁴⁵⁶⁷⁸⁹]+)?")
SCALE = (r"(?:[fpnμumcdkMGT]?(?:mol|g|L|l|m(?:[²³]|\^?[23])?|s|M|Hz|Pa|J|K|W|V|A|N|B|Da|Ω|eV|Gy)"
         r"|min|h|°[CF]|mmHg|ppm|ppb|rpm|dB|%|‰)")
UNIT = re.compile(r"(?<![a-zA-Zμ])" + SCALE + r"(?:\s*[/_]\s*" + SCALE + r")?(?![a-zA-Zμ])")
PAGE = re.compile(r"(?i)\b(?:p\.|page|slide)\s*\d+\b|第\s*\d+\s*页")


def facts(text):
    """Extract surface facts from one statement, header, or individual cell."""
    text = text.replace("−", "-").replace("µ", "μ").replace("℃", "°C").replace("（","(").replace("）",")")
    labels = set()
    for m in FIG.finditer(text):
        kind = "Table" if m["type"].lower().startswith(("t", "表")) else "Fig"
        labels.add(kind + " " + m["num"].upper() + (m["panel"] or "").strip(" ()").lower())
    text = PAGE.sub(" ", FIG.sub(" ", text))
    text = re.sub(r"(?<![a-zA-Zμ])(" + SCALE + r")\s*[· ]\s*(" + SCALE + r")(?:-1|⁻¹)(?!\d)", r"\1/\2", text)
    text = re.sub(r"(?<![a-zA-Zμ])([fpnμumcdkMGT]?m)\^?([23])(?![a-zA-Z\d])",
                  lambda m: m[1] + ("²" if m[2]=="2" else "³"), text)
    numbers = {m.end(): m[0] for m in NUMBER.finditer(text)}
    units, pairs = set(), set()
    for m in UNIT.finditer(text):
        prefix = text[:m.start()].rstrip()
        unit = re.sub(r"\s+", "", m[0]).replace("_", "/")
        # An isolated A, B, N, etc. is often a sample or variable name.
        if len(unit) == 1 and unit not in "%‰" and not re.search(r"[\d(\[_]$", prefix):
            continue
        units.add(unit)
        if len(prefix) in numbers:
            pairs.add((numbers[len(prefix)], unit))
    return {"numbers": set(numbers.values()), "units": units, "figures": labels, "pairs": pairs}


def fields(claim, slide):
    yield "claim", facts(claim)
    yield "notes", facts(slide.get("notes", ""))
    for shape in slide["shapes"]:
        if shape.get("type") in ("sldNum", "dt"):
            continue
        name = "#" + str(shape["id"])
        if shape.get("cells"):
            headers = [facts(value)["units"] for value in shape["cells"][0]]
            for r, row in enumerate(shape["cells"], 1):
                for c, value in enumerate(row, 1):
                    item = facts(value)
                    if r>1 and c<=len(headers) and len(headers[c-1])==1 and not item["units"]:
                        item["pairs"].update((n,u) for n in item["numbers"] for u in headers[c-1])
                    yield f"{name}[{r},{c}]", item
        elif shape.get("text"):
            yield name, facts(shape["text"])


def verify(ref, previous, index, slide):
    """Re-read the located unit and every declared target, including table cells."""
    file, unit = ref.get("file"), ref.get("unit")
    obj = index.get(file, {})
    raw = obj.get("units", {}).get(unit)
    quote = ref.get("quote") or ""
    valid = bool(isinstance(raw, str) and obj.get("sha256") and previous.get("sha256") == obj["sha256"]
                 and previous.get("located") and all(previous.get(k) == v for k, v in ref.items())
                 and str(ref.get("supports") or "").strip())
    if quote:
        valid = valid and bool(norm(quote)) and contains(raw, norm(quote))
    else:
        valid = valid and bool(str(ref.get("visual") or "").strip())
    results = []
    for binding in ref.get("bindings", []):
        try:
            value = binding["value"]
            ok = valid and all(contains(s, value) for s in (quote, raw, spot(slide, binding)))
        except (KeyError, TypeError, IndexError, ValueError):
            ok = False
        results.append(dict(binding=binding, verified=ok))
    return dict(ref, sha256=obj.get("sha256"), located=valid, quote_matched=bool(valid and quote),
                binding_checks=results)


def support(refs, index):
    """Build lookup tables from cited excerpts only, never from plan assertions."""
    matches = defaultdict(set)
    csv_units, csv_numbers = defaultdict(set), defaultdict(set)
    for ref in refs:
        if not ref["located"] or ref.get("candidate") or ref.get("origin_only"):
            continue
        name, unit, quote = ref["file"], ref["unit"], ref.get("quote", "")
        loc = name + "#" + unit
        kind = index[name].get("kind")
        parts = quote.split("\t")
        if kind == "csv":
            try:
                parts = next(csv.reader([quote]))
            except csv.Error:
                parts = [quote]  # A partial row cannot establish column identity.
        for col, text in enumerate(parts):
            parsed = facts(text)
            for key, values in parsed.items():
                for value in values:
                    matches[key, value].add(loc)
            if kind in ("csv", "tsv") and len(parts)>1 and quote == index[name]["units"][unit]:
                if not parsed["numbers"]:
                    for u in parsed["units"]:
                        csv_units[name, col].add((u, loc))
                for n in parsed["numbers"]:
                    csv_numbers[name, col].add((n, loc))
        # A caption may be in the same physical unit but outside the short quote.
        labels = facts(str(ref.get("figure", "")))["figures"]
        if labels:
            for label in labels & facts(index[name]["units"][unit])["figures"]:
                matches["figures", label].add(loc)
    for column, values in csv_numbers.items():
        for n, data_loc in values:
            for u, header_loc in csv_units[column]:
                matches["pairs", (n, u)].update((data_loc, header_loc))
    return matches


def check_claims(plan, evidence, final, index):
    """Return content_map and pass/fail/review records. No mutations or I/O."""
    mapped, checks = [], []
    slides, pages = final.get("slides", []), plan.get("pages", [])
    if not slides or len(slides) != len(pages) or [e.get("page") for e in evidence] != list(range(1, len(slides)+1)):
        checks.append(dict(name="claim_pages", status="fail", detail="plan, evidence and saved page sequence differ"))
    by_page = {e.get("page"): e for e in evidence}
    for i, slide in enumerate(slides, 1):
        page = pages[i-1] if i <= len(pages) else {}
        prior = by_page.get(i, {})
        claim, notes = page.get("claim") or "", slide.get("notes", "")

        def check(name, problems, summary, status="fail"):
            checks.append(dict(name=f"p{i}.{name}", status=status if problems else "pass",
                               detail=" | ".join(problems) if problems else summary))

        before = prior.get("references", [])
        refs = [verify(r, before[j] if j < len(before) else {}, index, slide)
                for j, r in enumerate(page.get("evidence", []))]
        bad = [f"{r.get('file')}#{r.get('unit')}: check locator, hash, quote and support"
               for r in refs if not r["located"]]
        if not any(r["located"] and not r.get("candidate") and not r.get("origin_only") for r in refs):
            bad.append("no located supporting reference")
        if len(before) != len(refs) or not claim or prior.get("claim") != claim:
            bad.append("plan and evidence disagree or claim missing")
        check("sources", bad, f"{len(refs)} source locations checked")
        links = [b for r in refs for b in r["binding_checks"]]
        check("bindings", [f"target or source mismatch {b['binding']}" for b in links if not b["verified"]],
              f"{len(links)} explicit bindings checked")
        if "notes" in page and norm(page["notes"]) != norm(notes):
            check("notes", ["speaker notes differ from plan"], "")
        else:
            check("notes", ["missing speaker notes"] if page.get("seconds") and not notes.strip() else [],
                  f"{len(notes)} characters read from deck", "review")

        matches = support(refs, index)
        observed = defaultdict(set)
        for where, parsed in fields(claim, slide):
            for kind, values in parsed.items():
                for value in values:
                    observed[kind, value].add(where)
        items = []
        for kind in ("numbers", "units", "figures", "pairs"):
            missing = []
            values = sorted(v for k, v in observed if k == kind)
            for val in values:
                targets = sorted(observed[kind, val])
                origins = sorted(matches[kind, val])
                label = " ".join(val) if isinstance(val, tuple) else val
                items.append(dict(kind=kind, value=label, targets=targets, sources=origins))
                if not origins:
                    missing.append(f"{label} ({', '.join(targets)}) lacks excerpt support")
                if "claim" in targets and not any(t.startswith("#") for t in targets):
                    missing.append(f"{label} appears in claim but not visible objects")
            check(kind, missing, f"{len(values)} distinct {kind} matched", "review")

        images = prior.get("images", [])
        traces = []
        for image in images:
            file, unit, digest = image.get("file"), image.get("unit"), image.get("image_sha256")
            if not (digest and any(s.get("image_sha256") == digest for s in slide["shapes"])
                    and image.get("sha256") == index.get(file, {}).get("sha256")
                    and (unit != "image" or digest == image.get("sha256"))
                    and any(r["located"] and (r["file"], r["unit"]) == (file, unit) for r in refs)):
                traces.append(f"image source or saved media differs: {file}#{unit}")
        if len(images) != sum(op.get("kind") == "image" for op in page.get("ops", [])):
            traces.append("image operations and source traces differ")
        check("images", traces, f"{len(images)} inserted image traces checked")
        mapped.append(dict(page=i, role=page.get("role"), claim=claim, seconds=page.get("seconds"),
                           source=page.get("source"), layout=slide.get("layout"), notes=notes,
                           evidence=refs, figures=[a["value"] for a in items if a["kind"] == "figures"],
                           images=images, fact_links=items))
    return mapped, checks
