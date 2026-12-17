"""Inspect a PPTX without running its contents. Supports plans generated for rebuild.mjs."""
import argparse
import collections
import json
import posixpath
import sys
import xml.etree.ElementTree as ET
import zipfile

NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


def target(base, value):
    return posixpath.normpath(posixpath.join(posixpath.dirname(base), value)).lstrip("/")


def relationships(z, part):
    d, name = posixpath.split(part)
    data = ET.fromstring(z.read(d + "/_rels/" + name + ".rels"))
    return {a.get("Id"): target(part, a.get("Target")) for a in data
            if a.get("TargetMode") != "External"}


def lines(element):
    return "\n".join("".join(t.text or "" for t in p.iterfind(".//a:t", NS))
                     for p in element.findall("./p:txBody/a:p", NS))


def norm(s):
    return s.replace("\r\n", "\n").replace("\r", "\n")


def inspect(deck, plan=None, canvas=None):
    errors, warnings, pages = [], [], []
    plan = plan or {}
    expected = plan.get("pages")
    if canvas is None:
        canvas = plan.get("canvas", [1280, 720])
    with zipfile.ZipFile(deck) as z:
        base = "ppt/presentation.xml"
        pres = ET.fromstring(z.read(base))
        size = pres.find("p:sldSz", NS)
        dim = [int(size.get(k)) for k in ("cx", "cy")]
        if any(abs(a-b*9525) > 1 for a, b in zip(dim, canvas)):
            errors.append("Slide size differs from requested 96 dpi canvas")
        rel = relationships(z, base)
        parts = [rel[s.get("{" + NS["r"] + "}id")] for s in pres.findall("p:sldIdLst/p:sldId", NS)]
        if not parts or expected is not None and len(parts) != len(expected):
            errors.append("Slide count mismatch or empty presentation")
        for index, part in enumerate(parts):
            label = "Slide " + str(index + 1) + ": "
            root = ET.fromstring(z.read(part))
            get = lambda name: root.findall(".//" + name, NS)
            texts, edges, names = [], [], {}
            for shape in get("p:sp"):
                info = shape.find("p:nvSpPr/p:cNvPr", NS)
                if info is not None:
                    names[info.get("id")] = info.get("name")
                value = lines(shape)
                if value.strip():
                    texts.append(norm(value))
            pic = get("p:pic")
            for picture in pic:
                ext = picture.find("p:spPr/a:xfrm/a:ext", NS)
                if ext is not None and int(ext.get("cx"))*int(ext.get("cy")) >= .90*dim[0]*dim[1]:
                    warnings.append(label + "Large picture: check for flattened page or residual text")
                ref = picture.find("p:blipFill/a:blip", NS)
                key = ref.get("{" + NS["r"] + "}embed") if ref is not None else None
                if not key or relationships(z, part).get(key) not in z.namelist():
                    errors.append(label + "Missing or externally linked picture")
            links = get("p:cxnSp")
            for link in links:
                a = link.find(".//a:stCxn", NS)
                b = link.find(".//a:endCxn", NS)
                if a is not None and b is not None and a.get("id") in names and b.get("id") in names:
                    edges.append((names[a.get("id")], names[b.get("id")]))
            if len(links) != len(edges):
                warnings.append(label + "Some connections need a manual endpoint check")
            if not texts and not get("a:tbl") and not get("p:graphicFrame"):
                warnings.append(label + "No native text found. Verify this is an image-only source")
            if get("p:bg") and root.find("./p:cSld/p:bg//a:blip", NS) is not None:
                warnings.append(label + "Check background for flattened text")
            if any(el.get("noTextEdit") in ("1", "true") or el.get("noSelect") in ("1", "true")
                   for el in root.iter()):
                warnings.append(label + "Check object editing locks")
            if expected is not None and index < len(expected):
                planned = expected[index]["items"]
                vals = [norm(i["text"]) for i in planned if i["kind"] in ("text", "node")]
                pairs = [(i["from"], i["to"]) for i in planned if i["kind"] == "link"]
                if collections.Counter(texts) != collections.Counter(vals):
                    errors.append(label + "Native text content or repetition differs from plan")
                if len(pic) != sum(i["kind"] == "photo" for i in planned):
                    errors.append(label + "Independent picture count differs from plan")
                if len(links) != len(pairs) or collections.Counter(edges) != collections.Counter(pairs):
                    errors.append(label + "Connector endpoints or count differ from plan")
            pages.append(dict(page=index+1, text=len(texts), pictures=len(pic), connectors=len(links),
                              attached=len(edges), tables=len(get("a:tbl")),
                              charts=len(root.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart"))))
    return dict(size_emu=dim, pages=pages, errors=errors, review=warnings)


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("file")
    p.add_argument("--plan", help="JSON plan used by rebuild.mjs")
    p.add_argument("--canvas", nargs=2, type=float, metavar=("WIDTH", "HEIGHT"))
    args = p.parse_args()
    plan = None
    if args.plan:
        with open(args.plan, encoding="utf-8-sig") as f:
            plan = json.load(f)
    try:
        report = inspect(args.file, plan, args.canvas)
    except (zipfile.BadZipFile, ET.ParseError, OSError, KeyError, TypeError, AttributeError, ValueError) as exc:
        sys.exit("Cannot audit package: " + str(exc))
    print(json.dumps(report, ensure_ascii=False, indent=2))
    sys.exit(1 if report["errors"] else 0)
