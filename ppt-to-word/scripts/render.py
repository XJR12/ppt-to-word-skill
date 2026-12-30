"""Word assembly. No macros, no execution of embedded objects."""

import hashlib
import io
import os
import re
from copy import deepcopy
from functools import lru_cache
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as VA
from docx.enum.table import WD_TABLE_ALIGNMENT as TA
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from indexer import A
from lxml import etree as E
from PIL import Image
from prepare import kind, number
from recipe import data, require


@lru_cache(maxsize=1)
def transform():
    from doctor import stylesheet

    return E.XSLT(E.parse(str(stylesheet())))


def mathxml(s):
    try:
        from latex2mathml.converter import convert
    except ImportError:
        raise ValueError("请安装 latex2mathml 或保留公式原图并记录疑点")
    root = transform()(E.fromstring(convert(s).encode())).getroot()
    require(root is not None and E.QName(root).localname == "oMath", "LaTeX 转换失败")
    return root


def tag(name, **attr):
    e = OxmlElement("w:" + name)
    for k, v in attr.items():
        e.set(qn("w:" + k), str(v))
    return e


def font(obj, sz=10.5, bold=False, red=False, layout=None):
    layout = layout or {}
    obj.font.name = layout.get("en", "Arial")
    obj.font.size = Pt(sz)
    obj.font.bold = bold
    obj.font.color.rgb = RGBColor.from_string("D00000" if red else "000000")
    obj._element.get_or_add_rPr().rFonts.set(
        qn("w:eastAsia"), layout.get("zh", "微软雅黑")
    )


def init(title, layout):
    d = Document()
    sec = d.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin = sec.bottom_margin = Cm(1.9)
    for name, sz in [
        ("Normal", layout.get("size", 10.5)),
        ("Title", 17),
        ("Heading 1", 14),
        ("Heading 2", 12),
    ]:
        sty = d.styles[name]
        font(sty, sz, name != "Normal", layout)
        for elm in [sty._element.rPr.rFonts]:
            for k in list(elm.attrib):
                if "theme" in k.lower():
                    del elm.attrib[k]
        fmt = sty.paragraph_format
        fmt.line_spacing = float(layout.get("spacing", 1))
        fmt.space_after = Pt(3 if name == "Normal" else 5)
        fmt.space_before = Pt(0 if name == "Normal" else 7)
        for e in sty._element.findall(".//" + qn("w:pBdr")):
            e.getparent().remove(e)
    p = sec.footer.paragraphs[0]
    p.alignment = Align.CENTER
    p._p.append(tag("fldSimple", instr="PAGE"))
    d.core_properties.title = title
    d.core_properties.author = ""
    d.add_paragraph(title, "Title").alignment = Align.CENTER
    return d


def para(d, style="", num=0, center=False):
    p = d.add_paragraph(
        style={"##": "Heading 1", "###": "Heading 2"}.get(style, "Normal")
    )
    if center:
        p.alignment = Align.CENTER
    elif style == "-":
        p.paragraph_format.left_indent = Pt(42)
        p.paragraph_format.first_line_indent = Pt(-21)
        p.add_run((chr(0x2460 + num - 1) if 1 <= num <= 20 else str(num) + ".") + " ")
    elif not style:
        p.paragraph_format.first_line_indent = Pt(21)
    return p


def run(p, s, style="", bold=False, red=False, baseline=0):
    r = p.add_run(s)
    if red or style == "!!":
        r.font.color.rgb = RGBColor.from_string("D00000")
    if red or bold or style in ["**", "!!"]:
        r.bold = True
    if baseline > 0:
        r.font.superscript = True
    if baseline < 0:
        r.font.subscript = True


def drawpara(p, ap, style="", header=False, print_source=False):
    for node in ap:
        if node.tag == A + "br":
            p.add_run().add_break()
        elif node.tag in [A + "r", A + "fld"]:
            rp = node.find(A + "rPr")
            base = 0
            emph = False
            red = False
            if rp is not None:
                base = float(rp.get("baseline", "0").rstrip("%"))
                emph = rp.get("b") in ("1", "true")
                c = rp.find(A + "solidFill/" + A + "srgbClr")
                red = c is not None and c.get("val", "").upper() in [
                    "C00000",
                    "FF0000",
                    "D00000",
                    "E60000",
                ]
                if print_source and c is not None:
                    rgb = c.get("val", "").upper()
                    red = red or rgb in ("CC0000", "C71103", "FF3300", "FF0066")
                    emph = emph or rgb in (
                        "0000FF",
                        "0000CC",
                        "0033CC",
                        "FFCC00",
                        "FFFF00",
                    )
            run(p, node.findtext(A + "t", ""), style, header or emph, red, base)
            if print_source and rp is not None and rp.get("u", "none") != "none":
                p.runs[-1].underline = True
        else:
            for m in node.findall(".//{*}oMath"):
                eq = deepcopy(m)
                for obj in eq.findall(".//" + A + "rPr"):
                    obj.getparent().remove(obj)
                p._p.append(eq)


def table(d, x):
    tbl = x.find(".//" + A + "tbl")
    rows = tbl.findall(A + "tr")
    widths = [int(c.get("w")) for c in tbl.find(A + "tblGrid")]
    tab = d.add_table(len(rows), len(widths))
    tab.style = "Table Grid"
    tab.alignment = TA.CENTER
    tab.autofit = False
    for j, w in enumerate(widths):
        adj = Cm(16.4 * (0.8 * w / sum(widths) + 0.2 / len(widths)))
        tab.columns[j].width = adj
        for cell in tab.columns[j].cells:
            cell.width = adj
    for i, row in enumerate(rows):
        row.get("h")
        tab.rows[i]._tr.get_or_add_trPr().append(tag("cantSplit"))
        if i == 0:
            tab.rows[i]._tr.get_or_add_trPr().append(tag("tblHeader"))
        for j, tc in enumerate(row.findall(A + "tc")):
            if any(tc.get(k) in ("1", "true") for k in ["hMerge", "vMerge"]):
                continue
            r, c = int(tc.get("rowSpan", 1)), int(tc.get("gridSpan", 1))
            cell = tab.cell(i, j)
            if max(r, c) > 1:
                cell = cell.merge(tab.cell(i + r - 1, j + c - 1))
            cell.vertical_alignment = VA.CENTER
            bg = tc.find(A + "tcPr/" + A + "solidFill/" + A + "srgbClr")
            if bg is not None:
                cell._tc.get_or_add_tcPr().append(tag("shd", fill=bg.get("val")))
            for ix, ap in enumerate(tc.findall(A + "txBody/" + A + "p")):
                p = cell.add_paragraph() if ix else cell.paragraphs[0]
                p.alignment = Align.CENTER if i == 0 or j == 0 else Align.LEFT
                p.paragraph_format.space_after = Pt(1)
                drawpara(p, ap, header=i == 0)
    return tab


def original(job, n, pic):
    if "bounds" in pic:
        with Image.open(job / "original" / (n + ".png")) as im:
            b = io.BytesIO()
            im.crop(pic["bounds"]).save(b, format="PNG")
            return b.getvalue()
    if pic["id"].startswith("P"):
        from media import originals

        path = originals(job).get(pic["id"])
        if path:
            with ZipFile(job / "source.pptx") as z:
                return z.read(path)
    return (job / "assets" / (pic["id"][1:] + ".png")).read_bytes()


def pid(n, pic):
    return (
        pic["id"]
        + "_"
        + hashlib.sha256(str(pic.get("bounds", "")).encode()).hexdigest()[:10]
    )


def render(job, idx, pages, out, decisions=None, title=None):
    print_source = (job.parents[1] / "work" / "print-source").is_file()
    cover = None
    if print_source and not title and pages and pages[0]["page"] == "001":
        first = next((a for a in pages[0]["actions"] if a["op"] != "skip"), {})
        if first.get("id", "").startswith("T"):
            s = idx["pages"]["001"]["items"][first["id"]]["text"].strip()
            if (
                not any(c in s for c in ("/", "\\"))
                and (
                    re.match(r"^第[一二三四五六七八九十百0-9]+章", s)
                    or s == idx["title"]
                )
                and len(s) < 55
                and " / " not in s
            ):
                cover = first["id"]
                title = s
    config = job.parents[1] / "project.json"
    layout = data(config)["layout"] if config.exists() else {}
    d = init(title or idx["title"], layout)
    if cover:
        with ZipFile(job / "source.pptx") as source:
            tree = E.fromstring(source.read(idx["pages"]["001"]["path"]))
            shape = next(
                x
                for x in tree.find(".//{*}spTree")[2:]
                if number(x) == int(cover.split("-")[1])
            )
            runs = shape.findall(".//{*}txBody/" + A + "p")
            if len(runs) == 1:
                d.paragraphs[0].clear()
                drawpara(d.paragraphs[0], runs[0], print_source=True)
    layout = job.parents[1] / "work/table-pictures.json"
    table_maps = (
        data(layout).get(job.name, {}) if print_source and layout.exists() else {}
    )
    inline = job.parents[1] / "work/inline-pictures.json"
    in_text = data(inline).get(job.name, {}) if print_source and inline.exists() else {}
    insert_at = {}
    cell_pics = {}
    decisions = decisions or {}
    book = []
    count = 0
    with ZipFile(job / "source.pptx") as z:
        for focus in [True, False]:
            group = [p for p in pages if p["focus"] == focus]
            if not group:
                continue
            if focus:
                d.add_heading("本章重点与小结", 1)
            elif any(p["focus"] for p in pages):
                d.add_heading("正文", 1)
            for page in group:
                n = page["page"]
                if page.get("new") and page is not group[0]:
                    d.add_page_break()
                slide = E.fromstring(z.read(idx["pages"][n]["path"]))
                for f in slide.findall(".//{*}Fallback"):
                    f.getparent().remove(f)
                xs = {
                    kind(x) + n + "-" + str(number(x)): x
                    for x in slide.find(".//{*}spTree")[2:]
                }
                count = 0
                for a in page["actions"]:
                    op = a["op"]
                    if op == "skip":
                        continue
                    style = a.get(
                        "style", {"head": "##", "lead": "###", "point": "-"}.get(op, "")
                    )
                    if style != "-":
                        count = 0
                    if "pics" in a:
                        p = None
                        for token in a.get("parts", a["pics"]):
                            if isinstance(token, str):
                                if p is None:
                                    p = para(d, center=True)
                                if token == "=":
                                    p.add_run(" = ")
                                    continue
                                if token.startswith("M"):
                                    for ap in xs[token].findall(
                                        ".//{*}txBody/" + A + "p"
                                    ):
                                        drawpara(p, ap)
                                    continue
                                pic = next(v for v in a["pics"] if v["id"] == token)
                            else:
                                pic = token
                            k = pid(n, pic)
                            record = decisions.get(k, {})
                            action = record.get("action", "keep")
                            book.append(
                                dict(
                                    key=k,
                                    page=n,
                                    pic=pic,
                                    flag=page["flags"].get(pic["id"], ""),
                                )
                            )
                            if action == "delete":
                                continue
                            raw = (
                                (job / "review" / (k + ".png")).read_bytes()
                                if action == "replace"
                                else original(job, n, pic)
                            )
                            if (
                                print_source
                                and action != "replace"
                                and "bounds" not in pic
                                and pic["id"].startswith("P")
                            ):
                                with Image.open(io.BytesIO(raw)) as candidate:
                                    if candidate.width * 2.54 / pic["width"] < 125:
                                        raw = (
                                            job / "assets" / (pic["id"][1:] + ".png")
                                        ).read_bytes()
                            placed = pic["id"] in insert_at
                            if placed:
                                p, suffix = insert_at.pop(pic["id"])
                            elif p is None and pic["id"] in cell_pics:
                                p = cell_pics[pic["id"]]
                            elif p is None:
                                p = para(d, center=True)
                            elif op != "row":
                                p.add_run("  ")
                            with Image.open(io.BytesIO(raw)) as im:
                                width = min(pic["width"], 22 * im.width / im.height)
                                if (
                                    print_source
                                    and im.format == "PNG"
                                    and len(raw) > 400000
                                    and action != "replace"
                                ):
                                    # Limit the embedded print rendition of large slide exports.
                                    limit = round(width * 240 / 2.54)
                                    if im.width > limit:
                                        im.thumbnail(
                                            (limit, round(22 * 240 / 2.54)),
                                            Image.Resampling.LANCZOS,
                                        )
                                        stream = io.BytesIO()
                                        im.save(stream, format="PNG", dpi=(240, 240))
                                        raw = stream.getvalue()
                            shape = p.add_run().add_picture(
                                io.BytesIO(raw),
                                width=Cm(width),
                                height=Cm(width * im.height / im.width),
                            )
                            shape._inline.docPr.set(
                                "descr", job.name + " " + n + " " + pic["id"]
                            )
                            if placed:
                                p.runs[-1]._r.get_or_add_rPr().append(
                                    tag(
                                        "position",
                                        val=-max(0, round(shape.height.pt - 5)),
                                    )
                                )
                                p.add_run(suffix)
                            if op == "row":
                                # Align the middle of a rendered fraction with the math baseline.
                                p.runs[-1]._r.get_or_add_rPr().append(
                                    tag(
                                        "position",
                                        val=-max(0, round(shape.height.pt - 5)),
                                    )
                                )
                    elif op == "ref":
                        key = a["id"]
                        if key == cover:
                            continue
                        x = xs[key]
                        if key.startswith("B"):
                            if key in table_maps and d._element.body[-2].tag == qn(
                                "w:tbl"
                            ):
                                spacer = d.add_paragraph().paragraph_format
                                spacer.line_spacing = Pt(2)
                                spacer.space_after = Pt(0)
                                spacer.space_before = Pt(0)
                            tab = table(d, x)
                            if key in table_maps:
                                for cell in tab.rows[0].cells:
                                    for para0 in cell.paragraphs:
                                        para0.paragraph_format.keep_with_next = True
                                targets = table_maps[key]
                                require(len(targets) in (1, 2), "表格图片配置错误")
                                row = (
                                    tab.rows[-1] if len(tab.rows) > 1 else tab.add_row()
                                )
                                require(
                                    all(not cell.text.strip() for cell in row.cells),
                                    "禁止覆盖表格文字",
                                )
                                row._tr.get_or_add_trPr().append(tag("cantSplit"))
                                cells = (
                                    [row.cells[0].merge(row.cells[-1])]
                                    if len(targets) == 1
                                    else [row.cells[0], row.cells[-1]]
                                )
                                for code, cell in zip(targets, cells):
                                    cell.text = ""
                                    cell.vertical_alignment = VA.CENTER
                                    cell_pics[code] = cell.paragraphs[0]
                                    cell_pics[code].alignment = Align.CENTER
                        else:
                            for ap in x.findall(".//{*}txBody/" + A + "p"):
                                if (
                                    not any(t.text for t in ap.findall(".//{*}t"))
                                    and ap.find(".//{*}oMath") is None
                                ):
                                    continue
                                if style == "-":
                                    count += 1
                                p = para(
                                    d,
                                    style,
                                    count,
                                    key.startswith("M")
                                    and not "".join(
                                        t.text or ""
                                        for t in ap.findall(".//" + A + "t")
                                    ).strip(),
                                )
                                drawpara(p, ap, style, print_source=print_source)
                    elif op == "latex":
                        para(d, center=True)._p.append(mathxml(a["body"]))
                    else:
                        if style == "-":
                            count += 1
                        p = para(d, style, count)
                        match = next(
                            (
                                code
                                for code, body in in_text.items()
                                if code[1:4] == n and body == a["body"]
                            ),
                            None,
                        )
                        if match:
                            prefix, suffix = re.split(
                                r"(?<=\() +(?=\))", a["body"], maxsplit=1
                            )
                            p.add_run(prefix)
                            insert_at[match] = (p, suffix)
                            continue
                        for part in re.split(r"(\*\*.+?\*\*|!!.+?!!)", a["body"]):
                            special = part.startswith(("**", "!!")) and len(part) > 4
                            run(
                                p,
                                part[2:-2] if special else part,
                                style,
                                special,
                                special and part.startswith("!!"),
                            )
    require(not insert_at, "行内图片未使用")
    out.parent.mkdir(parents=True, exist_ok=True)
    import tempfile

    with tempfile.NamedTemporaryFile(dir=out.parent, suffix=".docx", delete=False) as t:
        tmp = Path(t.name)
    try:
        d.save(tmp)
        Document(tmp)
        os.replace(tmp, out)
    finally:
        if tmp.exists():
            tmp.unlink()
    return book
