"""Generate read-only indexes and writable starter files, never reset a live job."""

import math
from zipfile import ZipFile

from PIL import Image, ImageDraw
from prepare import digest, kind, number, parts, save

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def content(x):
    return " / ".join(
        "".join(t.text or "" for t in p.findall(".//{*}t"))
        for p in x.findall(".//" + A + "p")
    ).strip()


def bounds(x, sz):
    tr = x.find(".//{*}xfrm")
    if tr is None:
        return None
    a, b = tr.find("{*}off"), tr.find("{*}ext")
    if a is None or b is None:
        return None
    k = 1800 / int(sz.get("cx"))
    l, t = int(a.get("x")), int(a.get("y"))
    return [round(v * k) for v in [l, t, l + int(b.get("cx")), t + int(b.get("cy"))]]


def make(w, key, config):
    job = w / "jobs" / key
    if (job / "index.json").exists():
        return
    pages = {}
    with ZipFile(job / "source.pptx") as z:
        for i, (path, xs, sz) in enumerate(parts(z), 1):
            n = f"{i:03}"
            png = job / "original" / (n + ".png")
            if not png.exists():
                print("等待原页", key, n)
                return
            with Image.open(png) as im:
                size = im.size
            items = {}
            for x in xs:
                sid = number(x)
                k = kind(x)
                code = k + n + "-" + str(sid)
                if code in items or sid == None:
                    raise ValueError(code)
                txt = content(x)
                pos = bounds(x, sz)
                asset = job / "assets" / (code[1:] + ".png")
                valid = asset.exists() and asset.stat().st_size > 0
                if k != "T" and not valid:
                    print("无独立图", key, code)
                ph = x.find(".//{*}ph")
                title = ph is not None and ph.get("type") in ["title", "ctrTitle"]
                items[code] = {
                    "text": txt,
                    "pos": pos,
                    "title": title,
                    "asset": k != "T" and valid,
                }
            pages[n] = {"path": path, "size": size, "items": items}
    packs = {}
    first = 1
    for last in [*config["cut"], len(pages)]:
        count = math.ceil((last - first + 1) / 12)
        for step in range(count):
            lo = first + step * (last - first + 1) // count
            hi = first + (step + 1) * (last - first + 1) // count - 1
            name = f"{lo:03}-{hi:03}"
            pack = job / "packs" / name
            pack.mkdir(exist_ok=True)
            packs[name] = [f"{i:03}" for i in range(lo, hi + 1)]
            ins = [
                "# " + config["title"] + "　" + name,
                "",
                "原页在 ../../original/页号.png，对象在 ../../assets/去首字母的编号.png。坐标为左、上、右、下，单位像素。",
                "",
            ]
            ans = []
            sheet = Image.new(
                "RGB", (3 * 400, math.ceil((hi - lo + 1) / 3) * 325), "#ebebeb"
            )
            pen = ImageDraw.Draw(sheet)
            for offset, n in enumerate(packs[name]):
                page = pages[n]
                with Image.open(job / "original" / (n + ".png")) as im:
                    im.thumbnail((394, 297))
                    x, y = offset % 3 * 400, offset // 3 * 325
                    sheet.paste(im, (x, y))
                    pen.text((x + 4, y + 299), n, fill="black", font_size=18)
                ins += ["## " + n + "　" + " × ".join(map(str, page["size"])), ""]
                ans += [
                    "?" + n + (" focus" if int(n) in config.get("focus", []) else "")
                ]
                order = sorted(
                    page["items"].items(),
                    key=lambda p: (
                        not p[1]["title"],
                        (p[1]["pos"] or [0, 0])[1],
                        (p[1]["pos"] or [0, 0])[0],
                    ),
                )
                for code, o in order:
                    pos = ",".join(map(str, o["pos"])) if o["pos"] else "位置看原页"
                    ins += [f"{code} [{pos}] {o['text'] or '看图'}", ""]
                    if code.startswith("T"):
                        if o["text"].strip() == str(int(n)) and len(order) > 1:
                            line = "skip " + code + " | 疑似页码，核实后改理由"
                        else:
                            line = ("## " if o["title"] else "") + code
                    elif code[0] in "BM":
                        line = code
                    elif not o["asset"] and o["pos"] == [0, 0, 0, 0]:
                        line = f"skip {code} | 零尺寸对象，原页不可见"
                    elif not o["asset"]:
                        line = f"待核对 {code} 无独立图，查看原页"
                    else:
                        width = (
                            round(
                                max(
                                    2, min(15, (o["pos"][2] - o["pos"][0]) * 16 / 1800)
                                ),
                                1,
                            )
                            if o["pos"]
                            else 9
                        )
                        line = f"pic {code} {width:g}"
                    ans.append(line)
                if not order:
                    ans += ["crop full 14 PAGE" + n]
                ans += [""]
            sheet.save(pack / "overview.jpg", quality=88)
            (pack / "input.md").write_text("\n".join(ins), "utf8")
            for file, s in [("answer.md", "\n".join(ans)), ("notes.md", "")]:
                if not (pack / file).exists():
                    (pack / file).write_text(s, "utf8")
        first = last + 1
    evidence = {
        f.relative_to(job).as_posix(): digest(f)
        for mask in [
            "original/*.png",
            "assets/*.png",
            "packs/*/overview.jpg",
            "packs/*/input.md",
        ]
        for f in job.glob(mask)
    }
    save(
        job / "index.json",
        dict(
            evidence=evidence,
            source=digest(job / "source.pptx"),
            title=config["title"],
            pages=pages,
            packs=packs,
        ),
    )
    (job / "index.sha256").write_text(digest(job / "index.json"), "ascii")
    print("完成", key, len(pages), len(packs))
