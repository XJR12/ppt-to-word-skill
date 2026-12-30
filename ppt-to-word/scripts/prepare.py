import hashlib
import json
import posixpath
from zipfile import ZipFile as ZipFile

from lxml import etree as E


def save(path, data):
    import os
    import tempfile

    with tempfile.NamedTemporaryFile(
        dir=path.parent, delete=False, mode="w", encoding="utf8"
    ) as tmp:
        json.dump(data, tmp, ensure_ascii=False, indent=1)
    os.replace(tmp.name, path)


def digest(p):
    h = hashlib.sha256()
    with p.open("rb") as f:
        for block in iter(lambda: f.read(1048576), b""):
            h.update(block)
    return h.hexdigest()


def parts(z):
    rel = {
        r.get("Id"): r.get("Target")
        for r in E.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
    }
    doc = E.fromstring(z.read("ppt/presentation.xml"))
    for s in doc.find("{*}sldIdLst"):
        path = posixpath.normpath(
            posixpath.join(
                "ppt",
                rel[
                    s.get(
                        "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
                    )
                ],
            )
        ).lstrip("/")
        slide = E.fromstring(z.read(path))
        for f in slide.findall(".//{*}Fallback"):
            f.getparent().remove(f)
        yield path, slide.find(".//{*}spTree")[2:], doc.find("{*}sldSz")


def kind(x):
    tag = E.QName(x).localname
    if tag == "grpSp":
        return "G"
    if x.find(".//{*}tbl") is not None:
        return "B"
    if x.find(".//{*}oMath") is not None:
        return "M"
    o = x.find(".//{*}oleObj")
    if o is not None and o.get("progId", "").startswith(("Equation", "MathType")):
        return "F"
    if tag == "pic":
        return "P"
    if tag == "cxnSp":
        return "L"
    if (
        x.find(".//{*}txBody") is not None
        and "".join(t.text or "" for t in x.findall(".//{*}t")).strip()
    ):
        return "T"
    return "S"


def number(x):
    d = x.find(".//{*}cNvPr")
    return int(d.get("id")) if d is not None else None
