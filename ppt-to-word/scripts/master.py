"""Conservative master-only cleanup. Reject uncertain backgrounds and contrast."""

import re

from indexer import bounds
from prepare import E, ZipFile, digest, kind, save
from recipe import data, require

P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def edit(x, sz):
    tree = x.find(".//" + P + "spTree")
    for s in list(tree)[2:]:
        ph = s.find(".//" + P + "ph")
        if ph is not None:
            if ph.get("type") in ("dt", "ftr", "sldNum"):
                tree.remove(s)
            continue
        pos = bounds(s, sz)
        if (
            kind(s) in ("S", "L")
            and pos
            and pos[0] <= 5
            and pos[2] >= 1795
            and pos[1] == pos[3]
            and not s.findall(".//" + A + "blip")
        ):
            tree.remove(s)
        else:
            raise ValueError("母版有非占位对象，保留原版")
    hdr = x.find(P + "hf")
    if hdr is not None:
        for a in ["dt", "ftr", "sldNum"]:
            hdr.set(a, "0")
    cs = x.find(P + "cSld")
    bg = cs.find(P + "bg")
    if bg is not None:
        require(not bg.findall(".//" + A + "blip"), "背景为图片，保留原版")
        cs.remove(bg)
    fill = E.Element(P + "bg")
    E.SubElement(
        E.SubElement(E.SubElement(fill, P + "bgPr"), A + "solidFill"),
        A + "srgbClr",
        val="FFFFFF",
    )
    cs.insert(0, fill)
    for rp in x.iter(A + "defRPr", A + "rPr"):
        color = rp.find(A + "solidFill")
        if color is None or not len(color):
            continue
        if color[0].get("val", "").upper() in (
            "FFFFFF",
            "LT1",
            "BG1",
            "TX1",
            "DK1",
            "000000",
        ):
            color.clear()
            E.SubElement(color, A + "srgbClr", val="000000")
    return E.tostring(x, encoding="utf-8", xml_declaration=True, standalone=True)


def simplified(src, dest):
    dest.parent.mkdir(parents=True, exist_ok=True)
    report = dest.with_suffix(".json")
    if report.exists():
        rec = data(report)
        require(digest(src) == rec["hash"], "源文件变化")
        return dest if rec["use"] and digest(dest) == rec["clean"] else src
    changes = {}
    why = ""
    with ZipFile(src) as z:
        try:
            sz = E.fromstring(z.read("ppt/presentation.xml")).find(P + "sldSz")
            for name in z.namelist():
                if re.fullmatch(
                    r"ppt/(slideMasters/slideMaster|slideLayouts/slideLayout)\d+\.xml",
                    name,
                ):
                    changes[name] = edit(E.fromstring(z.read(name)), sz)
                if re.fullmatch(r"ppt/slides/slide\d+\.xml", name):
                    slide = E.fromstring(z.read(name))
                    require(slide.find(".//" + P + "bg") is None, "有自定义页背景")
                    for rp in slide.iter(A + "defRPr", A + "rPr"):
                        c = rp.find(A + "solidFill")
                        if c is not None and len(c):
                            require(
                                c[0].get("val", "").upper()
                                not in ("FFFFFF", "LT1", "BG1"),
                                "有独立浅色文字",
                            )
        except ValueError as e:
            why = str(e)
        if not why:
            with ZipFile(dest, "x") as out:
                for i in z.infolist():
                    out.writestr(i, changes.get(i.filename, z.read(i)))
    save(
        report,
        dict(
            hash=digest(src),
            use=not why,
            reason=why,
            clean=digest(dest) if not why else "",
        ),
    )
    return src if why else dest
