"""Focused Transitional OOXML editor. Only changed parts are serialized."""
import hashlib
import io
import posixpath as pos
import re
from pathlib import Path
from urllib.parse import unquote
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
from xml.etree import ElementTree as E
from xml.sax.saxutils import quoteattr

NS = dict(p="http://schemas.openxmlformats.org/presentationml/2006/main",
          a="http://schemas.openxmlformats.org/drawingml/2006/main",
          r="http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          rel="http://schemas.openxmlformats.org/package/2006/relationships",
          ct="http://schemas.openxmlformats.org/package/2006/content-types")
PRES = "ppt/presentation.xml"
CT = "[Content_Types].xml"
EMU = 914400


def sha(b):
    return hashlib.sha256(b).hexdigest()


def inside(root, name):
    base = Path(root).resolve()
    path = (base / name).resolve()
    if Path(name).is_absolute() or base not in path.parents or not path.is_file():
        raise ValueError(f"Missing or out-of-tree file: {name}")
    return path


def q(tag):
    prefix, local = tag.split(":")
    return "{%s}%s" % (NS[prefix], local)


def add(parent, tag, **attrs):
    return E.SubElement(parent, q(tag), {k: str(v) for k, v in attrs.items()})


def serialize(el, original=None):
    # Some extension attributes contain prefix lists (mc:Ignorable, mc:Choice).
    # Retain even declarations referenced only inside attribute values.
    decls = {}
    if original:
        for event, item in E.iterparse(io.BytesIO(original), events=("start-ns",)):
            decls.setdefault(*item)
    for name, uri in {**NS, **decls}.items():
        if name != "xml" and not re.fullmatch(r"ns\d+", name):
            E.register_namespace(name, uri)
    b = E.tostring(el, encoding="utf-8", xml_declaration=True)
    split = b.index(b">", b.index(b"?>")+2)
    for k, v in decls.items():
        key = ("xmlns"+(":"+k if k else "")+"=").encode()
        if key not in b[:split] and k != "xml":
            i = split - (b[split-1:split] == b"/")
            b = b[:i] + b" " + key + quoteattr(v).encode() + b[i:]
            split = b.index(b">", i)
    return b


def relfile(part):
    return pos.join(pos.dirname(part), "_rels", pos.basename(part)+".rels")


def target(part, node):
    if node.get("TargetMode") != "External":
        return pos.normpath(pos.join(pos.dirname(part), unquote(node.get("Target").split("#")[0]))).lstrip("/")


def plain(shape):
    return "\n".join("".join(t.text or "" for t in p.iter(q("a:t")))
                     for p in shape.iter(q("a:p"))).strip()


def shapes(root):
    tree = root.find("p:cSld/p:spTree", NS)
    if tree is not None:
        for child in tree:
            if child.tag in [q("p:"+t) for t in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp")]:
                yield child


def nv(shape):
    return shape.find("./*/p:cNvPr", NS)


def placeholder(shape):
    return shape.find("./*/p:nvPr/p:ph", NS)


def ph_idx(shape):
    ph = placeholder(shape)
    return int(ph.get("idx", 0)) if ph is not None else None


def bbox(shape):
    xf = shape.find("p:spPr/a:xfrm", NS)
    if xf is None:
        xf = shape.find("p:xfrm", NS)
    if xf is not None:
        xy, wh = xf.find(q("a:off")), xf.find(q("a:ext"))
        if xy is not None and wh is not None:
            return [round(int(n.get(k))/EMU, 5) for n, k in
                    [(xy, "x"), (xy, "y"), (wh, "cx"), (wh, "cy")]]


def bodytext(body, text, size=None, bold=None, color=None):
    """Retain first-run and paragraph properties, discard stale field/hyperlink data."""
    if not isinstance(text, str):
        raise ValueError("text must be a string, including numbers")
    paragraphs = body.findall(q("a:p"))
    prop = body.find("a:p/a:pPr", NS)
    fmt = body.find("a:p/a:r/a:rPr", NS)
    for par in paragraphs:
        body.remove(par)
    if fmt is None:
        fmt = E.Element(q("a:rPr"))
    for el in list(fmt):
        if el.tag in (q("a:hlinkClick"), q("a:hlinkMouseOver")):
            fmt.remove(el)
    if size is not None:
        fmt.set("sz", str(round(float(size)*100)))
    if bold is not None:
        fmt.set("b", "1" if bold else "0")
    if color:
        if not re.fullmatch("[0-9a-fA-F]{6}", color):
            raise ValueError("color needs 6 hex digits")
        for el in list(fmt):
            if el.tag.endswith(("Fill", "fill")):
                fmt.remove(el)
        fill = E.Element(q("a:solidFill"))
        add(fill, "a:srgbClr", val=color)
        fmt.insert(int(fmt.find(q("a:ln")) is not None), fill)
    for line in text.split("\n"):
        par = add(body, "a:p")
        if prop is not None:
            par.append(prop)
        run = add(par, "a:r")
        run.append(fmt)
        add(run, "a:t").text = line


def replace_once(body, old, new):
    # Match within a paragraph, including words split into several formatting runs.
    if not old or "\n" in new:
        raise ValueError("Use nonempty find and a single-line replacement")
    found = []
    for p in body.findall(q("a:p")):
        nodes = p.findall("a:r/a:t", NS)
        s = "".join(t.text or "" for t in nodes)
        hits = [m.start() for m in re.finditer(re.escape(old), s)]
        found.extend((nodes, i) for i in hits)
    if len(found) != 1:
        raise ValueError(f"Expected one match, got {len(found)} for {old!r}")
    nodes, start = found[0]
    stop, offset = start + len(old), 0
    for t in nodes:
        s = t.text or ""
        if offset < stop and offset + len(s) > start:
            t.text = s[:max(0, start-offset)] + (new if offset <= start else "") + s[stop-offset:]
        offset += len(s)


def new_tree(kind):
    root = E.Element(q("p:"+kind))
    tree = add(add(root, "p:cSld"), "p:spTree")
    meta = add(tree, "p:nvGrpSpPr")
    add(meta, "p:cNvPr", id=1, name="")
    add(meta, "p:cNvGrpSpPr")
    add(meta, "p:nvPr")
    add(tree, "p:grpSpPr")
    add(add(root, "p:clrMapOvr"), "a:masterClrMapping")
    return root


def new_shape(root, name, kind="sp", ph=None, ident=None):
    tree = root.find("p:cSld/p:spTree", NS)
    if ident is None:
        ident = 1 + max(int(x.get("id")) for x in tree.iter(q("p:cNvPr")))
    node = E.Element(q("p:"+kind))
    ext = tree.find(q("p:extLst"))
    if ext is None:
        tree.append(node)
    else:
        tree.insert(list(tree).index(ext), node)
    typ = kind[0].upper()+kind[1:]
    meta = add(node, "p:nv"+typ+"Pr")
    add(meta, "p:cNvPr", id=ident, name=name)
    cn = add(meta, "p:cNv"+typ+"Pr")
    vp = add(meta, "p:nvPr")
    if ph is not None:
        add(vp, "p:ph", **ph)
    if kind == "sp":
        if ph is None:
            cn.set("txBox", "1")
        add(node, "p:spPr")
        body = add(node, "p:txBody")
        add(body, "a:bodyPr")
        add(body, "a:lstStyle")
        add(body, "a:p")
    return node


def geometry(node, box):
    x, y, w, h = [round(i*EMU) for i in box]
    if w <= 0 or h <= 0:
        raise ValueError("invalid size")
    if node.tag == q("p:graphicFrame"):
        xf = add(node, "p:xfrm")
    else:
        props = node.find(q("p:spPr"))
        xf = add(props, "a:xfrm")
        add(add(props, "a:prstGeom", prst="rect"), "a:avLst")
    add(xf, "a:off", x=x, y=y)
    add(xf, "a:ext", cx=w, cy=h)
    return w, h


class Deck:
    def __init__(self, path):
        with ZipFile(path) as z:
            self.files = {p: z.read(p) for p in z.namelist() if not p.endswith("/")}
        self.original = self.files.copy()
        self.pres, self.types = self.xml(PRES), self.xml(CT)
        if self.pres.tag != q("p:presentation") or any(p.endswith("vbaProject.bin") for p in self.files):
            raise ValueError("Requires transitional, macro-free PPTX")
        size = self.pres.find("p:sldSz", NS)
        self.size = [round(int(size.get(k))/EMU, 5) for k in ("cx", "cy")]
        self.slides = self.parts(self.pres, PRES, "sld")
        self.layouts = []
        for master in self.parts(self.pres, PRES, "sldMaster"):
            self.layouts.extend(self.parts(self.xml(master), master, "sldLayout"))
        self.warnings = []
        for node in self.types:
            if node.get("PartName")=="/"+PRES and node.get("ContentType","").endswith(".template.main+xml"):
                node.set("ContentType",node.get("ContentType").replace(".template.",".presentation."))
                self.put(CT,self.types)

    def xml(self, path):
        return E.fromstring(self.files[path])

    def put(self, path, root):
        self.files[path] = serialize(root, self.files.get(path))

    def rels(self, path):
        return self.xml(relfile(path)) if relfile(path) in self.files else E.Element(q("rel:Relationships"))

    def parts(self, root, path, kind):
        mapping = {r.get("Id"): target(path, r) for r in self.rels(path)}
        return [mapping[x.get(q("r:id"))] for x in root.findall(f"p:{kind}IdLst/p:{kind}Id", NS)]

    def linked(self, part, kind):
        return next((target(part, r) for r in self.rels(part) if r.get("Type").endswith("/"+kind)), None)

    def link(self, part, kind, to):
        rel = self.rels(part)
        keys = {el.get("Id") for el in rel}
        rid = next("rId"+str(i) for i in range(1, len(keys)+2) if "rId"+str(i) not in keys)
        add(rel, "rel:Relationship", Id=rid, Type=NS["r"]+"/"+kind, Target=pos.relpath(to, pos.dirname(part)))
        self.put(relfile(part), rel)
        return rid

    def part(self, kind):
        folder = f"ppt/{kind}s/{kind}"
        i = 1
        while f"{folder}{i}.xml" in self.files:
            i += 1
        path = f"{folder}{i}.xml"
        add(self.types, "ct:Override", PartName="/"+path,
            ContentType=f"application/vnd.openxmlformats-officedocument.presentationml.{kind}+xml")
        return path

    def rect(self, node, layout=None, master=None):
        box = bbox(node)
        ph = placeholder(node)
        if box or ph is None:
            return box
        if layout:
            for item in shapes(layout):
                if ph_idx(item) == ph_idx(node):
                    return self.rect(item, None, master)
        if master:
            kind = ph.get("type", "obj")
            kind = {"ctrTitle": "title", "subTitle": "body", "obj": "body", "pic": "body"}.get(kind, kind)
            for item in shapes(master):
                mp = placeholder(item)
                if mp is not None and mp.get("type", "obj") == kind:
                    return bbox(item)

    def describe(self, part):
        root = self.xml(part)
        layout = self.linked(part, "slideLayout")
        master = self.linked(layout or part, "slideMaster")
        related = {r.get("Id"): target(part, r) for r in self.rels(part)}
        items = []
        for item in shapes(root):
            ph = placeholder(item)
            meta = nv(item)
            row = dict(id=int(meta.get("id")), name=meta.get("name"), kind=item.tag.split("}")[-1],
                       xml_sha256=sha(E.canonicalize(E.tostring(item), rewrite_prefixes=True).encode()),
                       text=plain(item), box=self.rect(item, self.xml(layout) if layout else None,
                                                       self.xml(master) if master else None))
            if ph is not None:
                row.update(ph=ph_idx(item), type=ph.get("type", "obj"))
            rows = item.findall(".//a:tbl/a:tr", NS)
            if rows:
                row["cells"] = [[plain(c) for c in r.findall("a:tc", NS)] for r in rows]
            if item.tag == q("p:pic"):
                blip = item.find(".//a:blip", NS)
                key = related.get(blip.get(q("r:embed"))) if blip is not None else None
                row.update(media=key, image_sha256=sha(self.files[key]) if key in self.files else None)
            items.append(row)
        notes = self.linked(part, "notesSlide")
        speaker = self.note_body(self.xml(notes)) if notes else None
        return dict(part=part, name=root.find("p:cSld", NS).get("name"), layout=layout, master=master,
                    hidden=root.get("show") in ("0", "false"), shapes=items,
                    notes=plain(speaker) if speaker is not None else "", sha256=sha(self.files[part]),
                    notes_sha256=sha(self.files[notes]) if notes else None)

    def inventory(self):
        return dict(size_inches=self.size, slides=[self.describe(s) for s in self.slides],
                    layouts=[self.describe(s) for s in self.layouts],
                    protected={k: sha(v) for k,v in self.files.items()
                               if k.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/"))},
                    fonts=sorted({el.get("typeface") for k in self.files
                                  if k.startswith(("ppt/theme/", "ppt/slide")) and k.endswith(".xml")
                                  for el in self.xml(k).iter() if el.get("typeface")}))

    @staticmethod
    def note_body(root):
        return next((s.find(q("p:txBody")) for s in shapes(root)
                     if placeholder(s) is not None and placeholder(s).get("type") == "body"), None)

    def notes(self, path, text):
        note = self.linked(path, "notesSlide")
        if note:
            root = self.xml(note)
        else:
            master = self.linked(PRES, "notesMaster")
            if not master:
                master = self.part("notesMaster")
                nm = new_tree("notesMaster")
                nm.remove(nm.find(q("p:clrMapOvr")))
                add(nm, "p:clrMap", bg1="lt1", tx1="dk1", bg2="lt2", tx2="dk2",
                    **{k: k for k in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")})
                for i, (kind, box) in enumerate([("sldImg", [.75, .6, 6, 3.38]), ("body", [.75, 4.4, 6, 5])]):
                    geometry(new_shape(nm, kind, ph={"type":kind, "idx":str(i)}), box)
                self.put(master, nm)
                theme = self.linked(PRES, "theme") or self.linked(self.parts(self.pres, PRES, "sldMaster")[0], "theme")
                # A new notes master needs a distinct theme part for PowerPoint.
                i = 1
                while f"ppt/theme/theme{i}.xml" in self.files:
                    i += 1
                notes_theme = f"ppt/theme/theme{i}.xml"
                self.files[notes_theme] = self.files[theme]
                add(self.types,"ct:Override",PartName="/"+notes_theme,
                    ContentType="application/vnd.openxmlformats-officedocument.theme+xml")
                if relfile(theme) in self.files:
                    self.files[relfile(notes_theme)] = self.files[relfile(theme)]
                self.link(master, "theme", notes_theme)
                lst = E.Element(q("p:notesMasterIdLst"))
                self.pres.insert(1, lst)
                add(lst, "p:notesMasterId").set(q("r:id"), self.link(PRES, "notesMaster", master))
            note = self.part("notesSlide")
            root = new_tree("notes")
            new_shape(root, "Slide image", ph={"type": "sldImg"})
            self.link(path, "notesSlide", note)
            self.link(note, "notesMaster", master)
            self.link(note, "slide", path)
        body = self.note_body(root)
        if body is None:
            body = new_shape(root, "Speaker notes", ph={"type":"body","idx":"1"}).find(q("p:txBody"))
        bodytext(body, text)
        self.put(note, root)

    def picture(self, root, part, box, name, data, ident, ph):
        if data.startswith(b"\x89PNG\r\n\x1a\n"):
            ext = "png"
            width, height = [int.from_bytes(data[i:i+4], "big") for i in (16,20)]
        elif data.startswith(b"\xff\xd8"):
            ext, i = "jpeg", 2
            while i+9 < len(data):
                if data[i] != 255:
                    raise ValueError("invalid JPEG")
                if data[i+1] in (192,193,194,195):
                    height, width = [int.from_bytes(data[j:j+2], "big") for j in (i+5,i+7)]
                    break
                i += 2 + int.from_bytes(data[i+2:i+4], "big")
            else:
                raise ValueError("unsupported JPEG")
        else:
            raise ValueError("Supply an actual PNG or JPEG")
        media = "ppt/media/fig_"+sha(data)[:24]+"."+ext
        self.files[media] = data
        if not any(t.get("Extension") == ext for t in self.types):
            self.types.insert(0, E.Element(q("ct:Default"), Extension=ext, ContentType="image/"+ext))
        pic = new_shape(root, name, "pic", ph, ident)
        fill = add(pic, "p:blipFill")
        add(fill, "a:blip").set(q("r:embed"), self.link(part, "image", media))
        add(add(fill, "a:stretch"), "a:fillRect")
        add(pic, "p:spPr")
        x,y,w,h = box
        scale = min(w/width, h/height)
        a,b = width*scale, height*scale
        geometry(pic, [x+(w-a)/2, y+(h-b)/2, a, b])
        return pic

    def table(self, root, box, name, op, ident, ph):
        rows = op["rows"]
        n, m = len(rows), len(rows[0])
        weights = op.get("widths", [1]*m)
        if not m or len(weights) != m or min(weights) <= 0 or any(len(r) != m for r in rows):
            raise ValueError("supply a rectangular table and positive column weights")
        frame = new_shape(root, name, "graphicFrame", ph, ident)
        w, h = geometry(frame, box)
        data = add(add(frame, "a:graphic"), "a:graphicData",
                   uri="http://schemas.openxmlformats.org/drawingml/2006/table")
        table = add(data, "a:tbl")
        pr = add(table, "a:tblPr", firstRow="1", bandRow="1")
        add(pr, "a:tableStyleId").text = op.get("style", "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}")
        grid = add(table, "a:tblGrid")
        for val in weights:
            add(grid, "a:gridCol", w=round(w*val/sum(weights)))
        for i, row in enumerate(rows):
            tr = add(table, "a:tr", h=round(h/n))
            for cell in row:
                tc = add(tr, "a:tc")
                body = add(tc, "a:txBody")
                add(body, "a:bodyPr")
                add(body, "a:lstStyle")
                bodytext(body, cell, op.get("size", 17), i == 0)
                add(tc, "a:tcPr", anchor="ctr")
        return frame

    def apply(self, root, part, op, inp, work, is_new):
        kind = op.get("kind", "text")
        layout = self.xml(self.linked(part, "slideLayout"))
        master = self.xml(self.linked(self.linked(part, "slideLayout"), "slideMaster"))
        obj, ph, ident = None, None, None
        name = op.get("name", kind)
        if "id" in op and "ph" in op:
            raise ValueError("choose id or ph")
        if "id" in op or "ph" in op:
            matches = [s for s in shapes(root) if
                       (int(nv(s).get("id")) == op["id"] if "id" in op else ph_idx(s) == op["ph"])]
            if not matches and "ph" in op:
                options = [s for s in shapes(layout) if ph_idx(s) == op["ph"]]
                if len(options) != 1:
                    raise ValueError(f"layout lacks unique slot {op['ph']}")
                ph = placeholder(options[0]).attrib
                name = op.get("name", nv(options[0]).get("name"))
                obj = new_shape(root, name, ph=ph)
            elif len(matches) == 1:
                obj = matches[0]
            else:
                raise ValueError(f"target not unique in {part}: {op}")
            if placeholder(obj) is not None:
                ph = placeholder(obj).attrib
            ident = nv(obj).get("id")
            name = op.get("name", nv(obj).get("name"))
        if kind == "text":
            if obj is None:
                obj = new_shape(root, name)
                geometry(obj, op["box"])
            elif "box" in op:
                if not is_new or bbox(obj) or "ph" not in op:
                    raise ValueError("existing text target retains original position, omit box")
                geometry(obj,op["box"])
            body = obj.find("p:txBody", NS)
            if "cell" in op:
                r, c = op["cell"]
                if min(r,c) < 1:
                    raise ValueError("cell is 1-based")
                cell = obj.findall(".//a:tbl/a:tr", NS)[r-1].findall("a:tc", NS)[c-1]
                body = cell.find(q("a:txBody"))
            if body is None:
                raise ValueError("target is not an editable text body")
            if "find" in op:
                if any(k in op for k in ("color","size","bold")):
                    raise ValueError("find preserves formatting. Use a full text replacement to restyle.")
                replace_once(body, op["find"], op["text"])
            else:
                if any(el.tag.endswith(("}oMath", "}fld")) for el in body.iter()):
                    raise ValueError("full replacement would erase an equation or field")
                bodytext(body, op["text"], op.get("size"), op.get("bold"), op.get("color"))
            if is_new and op.get("center_y"):
                body.find(q("a:bodyPr")).set("anchor","ctr")
            if is_new and op.get("paragraph_gap"):
                for para in body.findall(q("a:p")):
                    if para.find(q("a:pPr")) is None:
                        props=E.Element(q("a:pPr"))
                        add(add(props,"a:spcAft"),"a:spcPts",val=round(op["paragraph_gap"]*100))
                        para.insert(0,props)
            return
        if kind not in ("image","table"):
            raise ValueError(f"unsupported kind {kind}")
        tree = root.find("p:cSld/p:spTree", NS)
        box = op.get("box")
        if obj is not None:
            if not is_new and not op.get("replace"):
                raise ValueError("replacing an existing graphic/slot requires replace:true")
            if obj.tag == q("p:grpSp"):
                raise ValueError("cannot replace a group")
            box = box or self.rect(obj, layout, master)
            z = list(tree).index(obj)
            tree.remove(obj)
        if not box:
            raise ValueError("supply box in inches or use a measurable placeholder")
        if kind == "table":
            item = self.table(root, box, name, op, ident, ph)
        else:
            data = inside(work if "crop" in op else inp, op.get("crop") or op.get("file")).read_bytes()
            item = self.picture(root, part, box, name, data, ident, ph)
            nv(item).set("descr", op["alt"])
        if obj is not None:
            tree.remove(item)
            tree.insert(z, item)

    def compose(self, plan, inp, work):
        mode = plan["mode"]
        if mode not in ("edit","generate","adapt"):
            raise ValueError("mode must be edit, generate or adapt")
        lst = self.pres.find(q("p:sldIdLst"))
        if lst is None:
            lst = E.Element(q("p:sldIdLst"))
            self.pres.insert(list(self.pres).index(self.pres.find(q("p:sldSz"))), lst)
        current = list(lst)
        nxt = max([255]+[int(e.get("id")) for e in current])+1
        used, ordered = set(), []
        for no,page in enumerate(plan["pages"],1):
            create = mode != "edit" or "source" not in page
            if page.get("keep") and (create or page.get("ops") or "notes" in page):
                raise ValueError(f"page {no}: keep conflicts with modifications")
            if create:
                layout = page["layout"]
                if not 1 <= layout <= len(self.layouts):
                    raise ValueError(f"page {no}: invalid layout")
                part = self.part("slide")
                root = new_tree("sld")
                self.link(part, "slideLayout", self.layouts[layout-1])
                entry = E.Element(q("p:sldId"), id=str(nxt))
                nxt += 1
                entry.set(q("r:id"), self.link(PRES,"slide",part))
            else:
                idx = page["source"]
                if idx in used or not 1 <= idx <= len(current) or "layout" in page:
                    raise ValueError(f"page {no}: invalid/reused original slide or layout override")
                used.add(idx)
                part, entry = self.slides[idx-1], current[idx-1]
                root = self.xml(part)
            ordered.append(entry)
            for j,op in enumerate(page.get("ops", []),1):
                try:
                    self.apply(root, part, op, inp, work, create)
                except Exception as e:
                    raise ValueError(f"page {no}, op {j}: {e}") from e
            if create or page.get("ops"):
                self.put(part, root)
            if "notes" in page:
                self.notes(part, page["notes"])
        dropped = set(range(1,len(current)+1))-used
        if mode == "edit" and dropped != set(plan.get("drop",[])):
            raise ValueError(f"explicitly account for omitted original slides via drop: {sorted(dropped)}")
        if current != ordered:
            if any(el.tag.endswith(("}sectionLst", "}custShowLst")) for el in self.pres.iter()):
                raise ValueError("preserve original order or explicitly reconcile sections/custom shows with specialist tooling")
            lst[:] = ordered
            rels = self.rels(PRES)
            for el in list(rels):
                if el.get("Id") in [current[i-1].get(q("r:id")) for i in dropped]:
                    rels.remove(el)
            self.put(relfile(PRES), rels)
        if current != ordered or self.original.get(relfile(PRES)) != self.files.get(relfile(PRES)):
            self.put(PRES,self.pres)
        if any(p not in self.original for p in self.files):
            self.put(CT,self.types)
        if dropped:
            self.prune({self.slides[i-1] for i in dropped})
        self.slides = self.parts(self.pres, PRES, "sld")
        if current != ordered and "docProps/app.xml" in self.files:
            props = self.xml("docProps/app.xml")
            counts = dict(Slides=len(self.slides),
                          Notes=sum(bool(self.linked(s,"notesSlide")) for s in self.slides),
                          HiddenSlides=sum(self.xml(s).get("show") in ("0","false") for s in self.slides))
            ratio = self.size[0]/self.size[1]
            for width,height in ((4,3),(16,9),(16,10)):
                if abs(ratio-width/height)<0.001:
                    counts["PresentationFormat"]=f"On-screen Show ({width}:{height})"
            for node in list(props):
                prop = node.tag.rsplit("}",1)[-1]
                if prop in counts:
                    node.text = str(counts[prop])
                elif prop in ("HeadingPairs","TitlesOfParts","Words","Paragraphs"):
                    props.remove(node)  # Optional caches may contain retired template titles.
            self.put("docProps/app.xml",props)

    def prune(self, removed):
        # Trace package relationships. Never remove assets referenced by a kept slide.
        def reachable(todo):
            seen = set()
            while todo:
                path = todo.pop()
                if path in seen:
                    continue
                seen.add(path)
                seen.add(relfile(path))
                for el in self.rels(path):
                    t = target(path, el)
                    if t and t in self.files:
                        todo.append(t)
            return seen
        active = reachable([""])
        if removed & active:
            raise ValueError("a retained part still links to a removed slide")
        retired = reachable(list(removed))-active
        for path in retired:
            self.files.pop(path, None)
        for el in list(self.types):
            if el.get("PartName","").lstrip("/") in retired:
                self.types.remove(el)
        self.put(CT,self.types)

    def save(self, path):
        for part, data in self.original.items():
            if part.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")) and self.files.get(part) != data:
                raise ValueError(f"protected template part changed: {part}")
        for name in self.files:
            if name.endswith(".rels"):
                src = pos.join(pos.dirname(pos.dirname(name)),pos.basename(name)[:-5])
                for rel in self.xml(name):
                    dst = target(src,rel)
                    if dst is not None and dst not in self.files:
                        self.warnings.append(f"unresolved relationship: {name} -> {dst}")
        with ZipFile(path, "w", ZIP_DEFLATED) as z:
            for name,data in self.files.items():
                z.writestr(ZipInfo(name),data,compress_type=ZIP_DEFLATED)


