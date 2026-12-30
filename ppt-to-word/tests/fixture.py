"""Self-authored OOXML deck. No Office templates, personal metadata or external media."""

import io
import sys
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw


def make(dest, count=3):
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns = f'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{rel}"'
    files = {}
    types = []

    def add(path, kind, content):
        files[path] = content
        types.append(
            f'<Override PartName="/{path}" ContentType="application/vnd.openxmlformats-officedocument.{kind}+xml"/>'
        )

    def links(path, *targets):
        body = "".join(
            f'<Relationship Id="rId{i}" Type="{rel}/{t}" Target="{p}"/>'
            for i, (t, p) in enumerate(targets, 1)
        )
        files[path] = (
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{body}</Relationships>'
        )

    def tree(body):
        return (
            '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            + body
            + "</p:spTree></p:cSld>"
        )

    def txt(text, base=0, red=False):
        color = "C00000" if red else "132F40"
        return f'<a:r><a:rPr lang="zh-CN" sz="2600" b="{int(red)}" baseline="{base}"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:rPr><a:t>{text}</a:t></a:r>'

    def textbox(i, y, body):
        return f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="Text {i}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="550000" y="{y}"/><a:ext cx="7900000" cy="980000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>{body}</a:p></p:txBody></p:sp>'

    links("_rels/.rels", ("officeDocument", "ppt/presentation.xml"))
    ids = "".join(
        f'<p:sldId id="{255 + i}" r:id="rId{i + 1}"/>' for i in range(1, count + 1)
    )
    add(
        "ppt/presentation.xml",
        "presentationml.presentation.main",
        f'<p:presentation {ns}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>{ids}</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
    )
    links(
        "ppt/_rels/presentation.xml.rels",
        ("slideMaster", "slideMasters/slideMaster1.xml"),
        *(("slide", f"slides/slide{i}.xml") for i in range(1, count + 1)),
    )
    add(
        "ppt/slideMasters/slideMaster1.xml",
        "presentationml.slideMaster",
        f'<p:sldMaster {ns}>{tree("")}<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>',
    )
    links(
        "ppt/slideMasters/_rels/slideMaster1.xml.rels",
        ("slideLayout", "../slideLayouts/slideLayout1.xml"),
        ("theme", "../theme/theme1.xml"),
    )
    add(
        "ppt/slideLayouts/slideLayout1.xml",
        "presentationml.slideLayout",
        f'<p:sldLayout {ns} type="blank">{tree("")}</p:sldLayout>',
    )
    links(
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
        ("slideMaster", "../slideMasters/slideMaster1.xml"),
    )
    colors = "".join(
        f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>'
        for k, v in zip(
            "dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink".split(),
            "000000 FFFFFF 163044 F5F8FF 155156 D65824 325660 408899 884433 225599 0066DD 776688".split(),
        )
    )
    fonts = "".join(
        f'<a:{k}Font><a:latin typeface="Arial"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Arial"/></a:{k}Font>'
        for k in ["major", "minor"]
    )
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    styles = "".join(
        f"<a:{k}StyleLst>{v * 3}</a:{k}StyleLst>"
        for k, v in [
            ("fill", fill),
            ("ln", "<a:ln>" + fill + "</a:ln>"),
            ("effect", "<a:effectStyle><a:effectLst/></a:effectStyle>"),
            ("bgFill", fill),
        ]
    )
    add(
        "ppt/theme/theme1.xml",
        "theme",
        f'<a:theme {ns} name="Lab"><a:themeElements><a:clrScheme name="Lab">{colors}</a:clrScheme><a:fontScheme name="Lab">{fonts}</a:fontScheme><a:fmtScheme name="Lab">{styles}</a:fmtScheme></a:themeElements></a:theme>',
    )
    im = Image.new("RGB", (800, 400), "#eaf5f6")
    pen = ImageDraw.Draw(im)
    for n, h in enumerate([80, 180, 290]):
        pen.rectangle(
            (130 + n * 220, 340 - h, 240 + n * 220, 340),
            fill=["#234e65", "#167878", "#da6337"][n],
        )
    buf = io.BytesIO()
    im.save(buf, "PNG")
    files["ppt/media/bars.png"] = buf.getvalue()
    pic = '<p:pic><p:nvPicPr><p:cNvPr id="3" name="bars"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="650000" y="1400000"/><a:ext cx="5200000" cy="2600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'

    def cell(t, attr=""):
        return f'<a:tc {attr}><a:txBody><a:bodyPr/><a:p>{txt(t)}</a:p></a:txBody><a:tcPr><a:solidFill><a:srgbClr val="DAF1F1"/></a:solidFill></a:tcPr></a:tc>'

    rows = (
        '<a:tr h="810000">'
        + cell("记录", 'gridSpan="2"')
        + cell("", 'hMerge="1"')
        + '</a:tr><a:tr h="810000">'
        + cell("样本 A")
        + cell("−2.5 °C")
        + "</a:tr>"
    )
    table = (
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Data"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="650000" y="1500000"/><a:ext cx="7000000" cy="1620000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="3500000"/><a:gridCol w="3500000"/></a:tblGrid>'
        + rows
        + "</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"
    )
    math = '<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r><m:t>x+y=5</m:t></m:r></m:oMath></a14:m>'
    pages = [
        textbox(2, 250000, txt("示例一", red=True))
        + textbox(
            3,
            1400000,
            txt("H")
            + txt("2", -25000)
            + txt("O · 3 m")
            + txt("2", 30000)
            + txt(" ± 0.1"),
        )
        + textbox(4, 2500000, math),
        textbox(2, 250000, txt("示例二")) + table,
        textbox(2, 250000, txt("示例三")) + pic,
    ]
    for i in range(1, count + 1):
        body = pages[i - 1] if i <= 3 else textbox(2, 300000, txt(f"记录 {i} 号"))
        add(
            f"ppt/slides/slide{i}.xml",
            "presentationml.slide",
            f"<p:sld {ns}>{tree(body)}</p:sld>",
        )
        links(
            f"ppt/slides/_rels/slide{i}.xml.rels",
            ("slideLayout", "../slideLayouts/slideLayout1.xml"),
            *([("image", "../media/bars.png")] if i == 3 else []),
        )
    files["[Content_Types].xml"] = (
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/>'
        + "".join(types)
        + "</Types>"
    )
    with zipfile.ZipFile(dest, "x") as archive:
        for path, blob in files.items():
            archive.writestr(zipfile.ZipInfo(path), blob, zipfile.ZIP_DEFLATED)


if __name__ == "__main__":
    make(Path(sys.argv[1]))
