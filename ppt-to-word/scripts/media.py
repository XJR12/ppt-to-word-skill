"""Return source pixels only when displayed without effects or cropping."""

import functools
import io
import posixpath
from zipfile import ZipFile

from lxml import etree as E
from PIL import Image
from prepare import kind, number, parts


@functools.lru_cache(7)
def originals(job):
    mapping = {}
    native = (job.parents[1] / "work" / "print-source").is_file()
    with ZipFile(job / "source.pptx") as z:
        for i, (path, xs, sz) in enumerate(parts(z), 1):
            folder, base = posixpath.split(path)
            name = folder + "/_rels/" + base + ".rels"
            if name not in z.namelist():
                continue
            rel = {
                r.get("Id"): posixpath.normpath(
                    posixpath.join(folder, r.get("Target"))
                ).lstrip("/")
                for r in E.fromstring(z.read(name))
                if r.get("TargetMode") != "External"
            }
            for x in xs:
                if kind(x) != "P":
                    continue
                fill = x.find("{*}blipFill")
                sp = x.find("{*}spPr")
                if fill is None or sp is None:
                    continue
                blip = fill.find("{*}blip")
                if blip is None or any(E.QName(u).localname != "extLst" for u in blip):
                    continue
                p = rel.get(
                    blip.get(
                        "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
                    ),
                    "",
                )
                if not p.lower().endswith((".png", ".jpg", ".jpeg")):
                    continue

                def plain(u):
                    tag = E.QName(u).localname
                    if tag in ("xfrm", "prstGeom", "noFill", "extLst"):
                        return True
                    if native and tag == "ln" and u.find("{*}noFill") is not None:
                        return True
                    return native and tag == "effectLst" and len(u) == 0

                if not all(plain(u) for u in sp):
                    continue
                tr = sp.find("{*}xfrm")
                geom = sp.find("{*}prstGeom")
                if (
                    tr is None
                    or tr.attrib
                    or geom is not None
                    and geom.get("prst") != "rect"
                ):
                    continue
                ext = tr.find("{*}ext")
                if ext is None or int(ext.get("cy")) <= 0:
                    continue
                if fill.find("{*}tile") is not None or any(
                    int(v)
                    for q in [fill.find("{*}srcRect"), fill.find(".//{*}fillRect")]
                    if q is not None
                    for v in q.attrib.values()
                ):
                    continue
                if native and any(
                    int(v)
                    for q in fill.findall(".//{*}fillRect")
                    for v in q.attrib.values()
                ):
                    continue
                try:
                    with Image.open(io.BytesIO(z.read(p))) as im:
                        if (
                            im.format not in ["PNG", "JPEG"]
                            or im.mode == "CMYK"
                            or im.getexif().get(274, 1) != 1
                        ):
                            continue
                        if (
                            abs(
                                im.width
                                / im.height
                                / (int(ext.get("cx")) / int(ext.get("cy")))
                                - 1
                            )
                            > 0.015
                        ):
                            continue
                except Exception:
                    continue
                mapping[f"P{i:03}-{number(x)}"] = p
    return mapping
