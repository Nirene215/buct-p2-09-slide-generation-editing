"""Project measured presentation results into the requested JSON contract.

No writes. The caller owns the status and must feed errors back into the
exceptions before publishing. A file declaration is never proof of delivery.
"""
import hashlib
import json
import math
from pathlib import Path
import re
from xml.etree import ElementTree as ET
import zipfile


DEFAULT = ("case_id", "status", "editable_source", "export_artifact",
           "content_map", "compliance_checks", "exceptions")
GROUPS = ("fields", "output_fields", "required_fields", "properties", "root_fields")
ENUM = ("enum", "allowed", "allowed_values", "choices", "options", "values")
STATUS = ("status_enum", "allowed_statuses", "status_values")
KINDS = {"path", "file", "filepath", "file_path", "string", "str", "number",
         "float", "integer", "int", "array", "list", "object", "dict", "map",
         "boolean", "bool", "null"}
META = set(GROUPS + ENUM + STATUS) | {
    "type", "format", "description", "title", "required", "required_files",
    "items", "const", "default", "value", "example", "examples", "nullable",
    "minItems", "maxItems", "minLength", "maxLength", "maximum", "minimum",
    "additionalProperties", "$schema", "$id", "schema_version", "result.json"
}
ALIASES = {
    "case_id": ("caseid", "input_id"),
    "status": ("state", "run_status", "delivery_status"),
    "editable_source": ("pptx", "deck", "presentation", "editable", "editable_pptx",
                        "source_pptx", "presentation_pptx", "editable_deck", "output_pptx"),
    "export_artifact": ("pdf", "preview_pdf", "rendered_pdf", "export_pdf",
                        "export", "output_pdf", "presentation_pdf", "pdf_export"),
    "content_map": ("page_map", "slide_map", "pages", "slides", "slide_content"),
    "compliance_checks": ("compliance", "checks", "validation_checks"),
    "exceptions": ("limitations", "issues", "unresolved", "uncertainty"),
    "slide_count": ("count", "page_count", "total_slides"),
    "seconds": ("duration_seconds", "total_seconds", "duration_sec"),
    "claim_source": ("claim_sources", "claim_source_map"),
    "time_record": ("timing", "time_records"),
    "changes": ("change_record", "change_log"),
    "notes": ("speaker_notes",),
}
CANON = {alias: k for k, group in ALIASES.items() for alias in group}
ROW_KEYS = {
    "slide": "page", "slide_number": "page", "page_number": "page", "slide_no": "page",
    "main_claim": "claim", "slide_role": "role", "planned_seconds": "seconds",
    "citations": "evidence", "sources": "evidence", "source_refs": "evidence",
    "figure_refs": "figures", "check": "name"
}
STATES = {
    "complete": ("completed", "ok", "success", "successful", "done", "passed", "pass", "完成", "成功"),
    "partial": ("incomplete", "partially_complete", "partial_success", "needs_review",
                "warning", "partial_completion", "部分完成", "部分成功"),
    "blocked": ("failed", "failure", "error", "fail", "unable_to_complete", "失败", "受阻")
}
PATH_TYPES = ("path", "file", "filepath", "file_path")
OUTPUT_NAME = re.compile(r"[^\n]+\.(?:pptx|pdf|txt|json|md|png|csv|svg|xlsx|docx|zip)$", re.I)
MISSING = object()


def _key(name):
    return re.sub(r"(?<=[a-z0-9])(?=[A-Z])", "_", name).lower().replace("-", "_")


def _canonical(name):
    name = re.sub(r"_(?:path|file|filename)$", "", _key(name))
    return CANON.get(name, name)


def _spec(raw, name):
    if isinstance(raw, dict):
        if _canonical(name) == "status" and not any(k in raw for k in ENUM):
            val = raw.get("value")
            if isinstance(val, list) or isinstance(val, str) and re.search(r"[|,/]", val):
                raw = {**raw, **_spec(val, name)}
        if raw.get("type") == "enum":
            return {k: v for k, v in raw.items() if k != "type"}
        if raw.get("type") in ("array", "list") and "items" not in raw:
            value = raw.get("value")
            if isinstance(value, list) and value and isinstance(value[0], dict):
                return dict(raw, items=value[0])
        return raw
    if isinstance(raw, str):
        if raw.lower() in KINDS:
            return {"type": raw.lower()}
        if _canonical(name) == "status" and re.search(r"[|,/]", raw):
            return {"enum": [s.strip() for s in re.split(r"[|,/]", raw)]}
        if OUTPUT_NAME.fullmatch(raw):
            return {"type": "path", "value": raw}
    if isinstance(raw, list):
        if _canonical(name) == "status":
            return {"enum": raw}
        return {"type": "array", "items": raw[0] if raw else {}}
    return {}


def _listed(section):
    """Accept names, named descriptors and dictionaries of descriptors."""
    if isinstance(section, dict):
        return section
    result = {}
    for item in section if isinstance(section, list) else [section]:
        if isinstance(item, str):
            result[item] = {}
        elif isinstance(item, dict):
            tag = next((k for k in ("name", "field", "key", "field_name")
                        if isinstance(item.get(k), str)), None)
            if tag:
                result[item[tag]] = {k: v for k, v in item.items() if k != tag}
            else:
                result.update(item)
    return result


def _fields(raw, root=False):
    if not isinstance(raw, dict):
        return _listed(raw)
    excluded = META
    if root and not any(k in raw for k in GROUPS) and raw.get("type") != "object":
        # A flat field map can itself request "title", "value", "description", etc.
        excluded = {"required", "required_files", "result.json", *STATUS}
    direct = {k: v for k, v in raw.items() if k not in excluded}
    if not any(k in raw for k in GROUPS) and (
            raw.get("type") in PATH_TYPES or raw.get("type") in ("array", "list", "string", "str")):
        direct = {}
    for group in GROUPS:
        if group in raw:
            direct.update(_listed(raw[group]))
    if isinstance(raw.get("required"), (list, dict)):
        for name, desc in _listed(raw["required"]).items():
            direct.setdefault(name, desc)
    if "result.json" in raw and isinstance(raw["result.json"], (dict, list)):
        direct.update(_fields(raw["result.json"]))
    if isinstance(raw.get("value"), dict) and raw.get("type") in ("object", "dict", "map"):
        for name, desc in raw["value"].items():
            direct.setdefault(name, desc)
    return direct


def _root(contract):
    if isinstance(contract, dict) and any(k in contract for k in ("name", "field", "key")) and (
            contract.get("type") in PATH_TYPES or "value" in contract):
        fields = _listed([contract])
    else:
        fields = _fields(contract, True) if contract else {}
    if not fields:
        fields = dict.fromkeys(DEFAULT)
    fields.setdefault("case_id", {})
    status = fields.get("status", next((v for k, v in fields.items() if _canonical(k) == "status"), {}))
    if isinstance(contract, dict):
        for key in STATUS:
            if isinstance(contract.get(key), list):
                status = dict(_spec(status, "status"), enum=contract[key])
    fields["status"] = status
    return fields


def _relative(value):
    """Return a portable output-relative path. Never follow drive or UNC paths."""
    if not isinstance(value, str):
        return None
    path = value.replace("\\", "/").removeprefix("/app/output/").removeprefix("./")
    parts = path.split("/")
    if (any(s in ("", ".", "..") or s.strip() != s or s.endswith(".") for s in parts)
            or re.search(r'[\x00-\x1f<>:"|?*{}]', path)):
        return None
    return path


def _hint(spec):
    for key in ("path", "filename", "file_name", "file", "value", "const"):
        val = spec.get(key)
        if isinstance(val, str) and (OUTPUT_NAME.fullmatch(val) or spec.get("type") in PATH_TYPES):
            return val


def _paths(spec):
    """An explicit array of file declarations may be used only after validation."""
    if (spec.get("type") in ("array", "list") and isinstance(spec.get("value"), list)
            and _spec(spec.get("items"), "").get("type") in PATH_TYPES):
        return spec["value"]


def _files(contract):
    """Yield optional field name and required path, keeping explicit associations."""
    raw = contract.get("required_files", []) if isinstance(contract, dict) else []
    if isinstance(raw, dict) and not _hint(raw):
        pairs = raw.items()
    else:
        pairs = ((None, item) for item in (raw if isinstance(raw, list) else [raw]))
    for key, item in pairs:
        if item is False:
            continue
        if isinstance(item, dict):
            if item.get("required") is False:
                continue
            name = item.get("name")
            path = _hint(item)
            key = item.get("field") or item.get("key") or (name if path else None) or key
            item = path or name
        if key and isinstance(key, str) and OUTPUT_NAME.fullmatch(key):
            yield None, key
        else:
            yield key, item


def filenames(contract) -> dict:
    """Only use unambiguous explicit output names. No default renaming here."""
    found = {"pptx": set(), "pdf": set()}

    def collect(value):
        path = _relative(value)
        if path:
            ext = Path(path).suffix.lower()[1:]
            if ext in found:
                found[ext].add(path)

    def visit(fields):
        for key, raw in fields.items():
            spec = _spec(raw, key)
            # A cited paper or input template is not an export destination.
            if _canonical(key) == "content_map" or _key(key) in (
                    "sources", "references", "evidence", "figures", "template",
                    "starting_deck", "target_template", "source_file"):
                continue
            collect(_hint(spec))
            for path in _paths(spec) or []:
                collect(path)
            visit(_fields(spec))
            if isinstance(spec.get("items"), dict):
                visit(_fields(spec["items"]))

    for _, value in _files(contract):
        collect(value)
    visit(_root(contract))
    return {key: next(iter(items)) for key, items in found.items() if len(items) == 1}


def _check_file(root, name):
    """Lightweight container checks. Rendering and slide consistency are separate."""
    path = root / name
    if root not in path.resolve().parents or not path.is_file() or path.stat().st_size == 0:
        raise ValueError("missing, empty or outside output")
    ext = path.suffix.lower()
    if ext == ".pptx":
        with zipfile.ZipFile(path) as z:
            ET.fromstring(z.read("[Content_Types].xml"))
            pres = ET.fromstring(z.read("ppt/presentation.xml"))
            if not pres.findall("./{*}sldIdLst/{*}sldId"):
                raise ValueError("empty PPTX")
    elif ext in (".pdf", ".png"):
        with path.open("rb") as f:
            head = f.read(1024)
            f.seek(max(0, path.stat().st_size - 1024))
            tail = f.read()
        if ext == ".pdf" and (b"%PDF-" not in head or b"startxref" not in tail or b"%%EOF" not in tail):
            raise ValueError("PDF header or trailer missing")
        if ext == ".png" and (not head.startswith(b"\x89PNG\r\n\x1a\n") or tail[-8:-4] != b"IEND"):
            raise ValueError("incomplete PNG")
    elif ext == ".json":
        json.dumps(json.loads(path.read_text("utf-8-sig")), allow_nan=False)
    else:
        with path.open("rb") as f:
            f.read(1)


def _matches(value, kind):
    if isinstance(kind, list):
        return any(_matches(value, t) for t in kind)
    if kind in ("number", "float", "integer", "int"):
        return type(value) is int or kind in ("number", "float") and type(value) is float
    if kind in ("array", "list"):
        return isinstance(value, list)
    if kind in ("object", "dict", "map"):
        return isinstance(value, dict)
    if kind in ("boolean", "bool"):
        return isinstance(value, bool)
    if kind == "null":
        return value is None
    return isinstance(value, str) and kind in ("str", "string", *PATH_TYPES)


def _lookup(pool, name):
    if name in pool:
        return pool[name]
    for key, val in pool.items():
        if _key(key) == _key(name):
            return val
    canonical = _canonical(name)
    if canonical in pool:
        return pool[canonical]
    if canonical + "_file" in pool:
        return pool[canonical + "_file"]
    for alt in ALIASES.get(canonical, ()):
        if alt in pool:
            return pool[alt]
    return MISSING


def _state(value, options):
    """Never upgrade an incomplete delivery to a successful status."""
    if not options or value in options:
        return value
    for status in (value, "blocked" if value == "partial" else value):
        for alias in (status, *STATES.get(status, ())):
            for choice in options:
                if isinstance(choice, str) and _key(choice) == alias:
                    return choice
    return value


def resolve(contract, values: dict, folder: Path):
    """Return (contract-shaped result, errors) without changing the input values."""
    root = Path(folder).resolve()
    errors, files, labels = [], {}, {}
    artifacts = values.get("artifacts", {})
    if not isinstance(artifacts, dict):
        artifacts = {}

    def problem(where, reason):
        errors.append(f"{where}: {reason}")

    def check(value, where):
        path = _relative(value)
        if not path:
            problem(where, "expected a safe output-relative file path")
            return None
        if path not in files:
            try:
                _check_file(root, path)
                files[path] = None
            except (OSError, ValueError, KeyError, zipfile.BadZipFile, RuntimeError, ET.ParseError) as exc:
                files[path] = type(exc).__name__
        if files[path]:
            problem(where, f"missing, empty or unreadable file {path} ({files[path]})")
            return None
        return path

    def field(name, raw, value, where, row=False):
        spec = _spec(raw, name)
        kind = spec.get("type")
        canonical = _canonical(name)
        children = _fields(spec)
        hint = _hint(spec) if not children else None
        if not row and not children and name in labels and (
                value is MISSING or hint or kind in PATH_TYPES or isinstance(value, str)):
            if hint and _relative(hint) != _relative(labels[name]):
                problem(where, "field path conflicts with required_files")
            else:
                hint = labels[name]
        is_file = isinstance(value, str) and OUTPUT_NAME.fullmatch(value)
        path = (kind in PATH_TYPES or spec.get("format") in PATH_TYPES or hint is not None
                or not row and (canonical in ("editable_source", "export_artifact")
                                or _key(name).endswith(("_path", "_file"))
                                or is_file and (name in artifacts or _key(name) in (
                                    "path", "file", "filename", "plan", "claim_source",
                                    "time_record", "change_record", "compliance", "evidence"))))
        options = next((spec[k] for k in ENUM if isinstance(spec.get(k), list)), None)
        if not row and canonical == "status":
            value = _state(values.get("status"), options)
        elif not row and canonical == "case_id":
            value = values.get("case_id")
        if path and not row and (value is MISSING or isinstance(value, (list, dict)) and not children):
            record = _lookup(artifacts, "claim_source" if canonical == "content_map" else name)
            if record is MISSING and canonical in ("content_map", "compliance_checks"):
                record = values.get("claim_source" if canonical == "content_map" else "compliance")
            if isinstance(record, str):
                value = record
        if hint and value is MISSING:
            value = hint
        if value is MISSING and _paths(spec) is not None:
            value = _paths(spec)
        if (not row and kind in ("array", "list", "object", "dict", "map")
                and isinstance(value, str) and value.lower().endswith(".json")):
            verified = check(value, where)
            if not verified:
                return None
            # Use the live ledger where it is still being finalized.
            if verified == "compliance.json" and isinstance(values.get("compliance_checks"), list):
                value = values["compliance_checks"]
            else:
                value = json.loads((root / verified).read_text("utf-8-sig"))
            path = False
        if children:
            local = value if isinstance(value, dict) else {}
            projected = {}
            required = spec.get("required", [])
            if isinstance(value, str) and path and any(k in children for k in ("size", "size_bytes", "sha256")):
                verified = check(value, where)
                if verified:
                    file = root / verified
                    local = {"size": file.stat().st_size, "size_bytes": file.stat().st_size}
                    if "sha256" in children:
                        local["sha256"] = hashlib.sha256(file.read_bytes()).hexdigest()
            for k, desc in children.items():
                v = _lookup(local, k)
                if row and v is MISSING and _key(k) in ROW_KEYS:
                    v = local.get(ROW_KEYS[_key(k)], MISSING)
                if v is MISSING and isinstance(value, str) and k in ("path", "file", "filename"):
                    v, desc = value, dict(_spec(desc, k), type="path")
                if v is MISSING and isinstance(value, list) and k in ("items", "pages", "slides", "checks"):
                    v = value
                if v is MISSING and not row:
                    v = _lookup(values, k)
                if (v is MISSING and _spec(desc, k).get("required") is False
                        and not (isinstance(required, list) and k in required)):
                    continue
                projected[k] = field(k, desc, v, where + "." + k, row)
            value = projected
        elif value is MISSING or value is None or isinstance(value, str) and not value.strip():
            problem(where, "no verified value")
            return None
        elif kind in ("object", "dict", "map") and isinstance(value, list):
            for k in ("page", "slide", "id", "check", "name"):
                if value and all(isinstance(v, dict) and v.get(k) is not None for v in value):
                    indexed = {str(v[k]): v for v in value}
                    if len(indexed) == len(value):
                        value = indexed
                        break
        elif kind in ("array", "list") and isinstance(value, dict):
            for k in ("pages", "slides", "checks", "items", "changes"):
                if isinstance(value.get(k), list):
                    value = value[k]
                    break
        if isinstance(value, list) and "items" in spec:
            value = [field("", spec["items"], item, f"{where}[{i}]", True)
                     for i, item in enumerate(value)]
            if _paths(spec) is not None and value != [_relative(path) for path in _paths(spec)]:
                problem(where, "file array differs from the contract")
        if name == "previews" and isinstance(value, list):
            value = [check(v, f"{where}[{i}]") for i, v in enumerate(value)]
        if name == "artifacts" and isinstance(value, dict) and not children:
            value = {k: check(v, where + "." + k) if isinstance(v, str) else v
                     for k, v in value.items()}
        if path and not children and not isinstance(value, (list, dict)):
            if hint and (not _relative(hint) or _relative(hint) != _relative(value)):
                problem(where, "file name differs from the contract")
            ext = {"editable_source": ".pptx", "export_artifact": ".pdf"}.get(canonical)
            if ext and isinstance(value, str) and not value.lower().endswith(ext):
                problem(where, f"expected {ext}")
            value = check(value, where)
        if kind and not _matches(value, kind):
            problem(where, f"expected {kind}")
        if not kind and not children and not row:
            if name in ("editable_source", "export_artifact") and isinstance(value, (dict, list)):
                problem(where, "expected a file path")
            if name in ("content_map", "compliance_checks", "exceptions") and not isinstance(value, (dict, list)):
                problem(where, "expected structured records")
        if options is not None and value not in options:
            problem(where, "value outside enum")
        if "const" in spec and not hint and value != spec["const"]:
            problem(where, "value differs from const")
        for bound in ("minimum", "maximum"):
            limit = spec.get(bound)
            if type(value) in (int, float) and type(limit) in (int, float):
                if (value < limit if bound == "minimum" else value > limit):
                    problem(where, f"{bound} violated")
        if canonical in ("content_map", "compliance_checks") and not value:
            problem(where, "empty required record")
        for bound, what in (("minItems", list), ("maxItems", list),
                            ("minLength", str), ("maxLength", str)):
            if isinstance(value, what) and type(spec.get(bound)) is int:
                if (len(value) < spec[bound] if bound.startswith("min") else len(value) > spec[bound]):
                    problem(where, f"{bound} violated")
        return value

    def clean(value, where):
        if isinstance(value, dict):
            return {k: clean(v, where + "." + k) for k, v in value.items()}
        if isinstance(value, list):
            return [clean(v, f"{where}[{i}]") for i, v in enumerate(value)]
        if type(value) is float and not math.isfinite(value):
            problem(where, "nonfinite number")
            return None
        if isinstance(value, str) and re.match(r"^(?:[a-zA-Z]:[\\/]|[\\/]|\.\.[\\/])", value):
            problem(where, "absolute or escaping path")
            return None
        return value

    for i, (label, path) in enumerate(_files(contract)):
        # result.json is serialized by the caller immediately after resolution.
        if _relative(path) != "result.json":
            check(path, f"required_files[{i}]")
            if isinstance(label, str):
                if label in labels and _relative(labels[label]) != _relative(path):
                    problem(label, "conflicting required files")
                labels[label] = path
    if values.get("status") not in STATES:
        problem("status", "expected complete, partial or blocked")
    result = {}
    for key, raw in _root(contract).items():
        v = _lookup(values, key)
        if v is MISSING and _spec(raw, key).get("required") is False and key not in ("case_id", "status"):
            continue
        result[key] = field(key, raw, v, key)
    return clean(result, "result"), list(dict.fromkeys(errors))
