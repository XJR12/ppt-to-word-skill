import hashlib
import json
import re


def require(ok, msg):
    if not ok:
        raise ValueError(msg)


def read(path):
    return path.read_text("utf-8-sig")


def data(path):
    return json.loads(read(path))


def fingerprint(pack):
    h = hashlib.sha256()
    for f in ["answer.md", "notes.md"]:
        h.update((pack / f).read_bytes() + b"\x00")
    return h.hexdigest()


def parse(job, idx, numbers, source):
    pages = []
    seen = set()

    def finish():
        if not pages:
            return
        page = pages[-1]
        n = page["page"]
        missing = set(idx["pages"][n]["items"] or ["PAGE" + n]) - seen
        require(not missing, n + " 未处理 " + ", ".join(sorted(missing)))
        images = {pic["id"] for a in page["actions"] for pic in a.get("pics", [])}
        for key in page["flags"]:
            require(key in images, key + " 请标记实际图片或裁图的首个编号")

    def take(ids, types="TPGSMLFB"):
        require(ids, "缺少对象编号")
        for key in ids:
            require(key in items and key[0] in types, key + " 编号或类型错误")
            require(key not in seen, key + " 重复使用")
            seen.add(key)

    def width(s):
        w = float(s)
        require(0.3 <= w <= 16, "宽度应在 0.3–16 厘米")
        return w

    for ln, raw in enumerate(source.splitlines(), 1):
        try:
            s = raw.strip().replace(r"\|", "|")
            if not s or s.startswith("//"):
                continue
            require(not s.startswith("?"), s + " 仍未逐页核对")
            if s.startswith("@"):
                finish()
                require(re.fullmatch(r"@\d{3}( focus)?( new)?", s), "页标记错误")
                n = s[1:4]
                require(
                    len(pages) < len(numbers) and numbers[len(pages)] == n,
                    "页序或范围错误 " + s,
                )
                meta = idx["pages"][n]
                items = meta["items"] or {"PAGE" + n: {}}
                page = dict(
                    page=n,
                    focus="focus" in s,
                    new=s.endswith(" new"),
                    actions=[],
                    flags={},
                )
                pages.append(page)
                continue
            require(pages, "先写页号")
            left, _, body = s.partition("|")
            body = body.strip()
            words = left.split()
            op, *args = words
            require(
                not _
                or op
                in ["text", "skip", "flag", "latex", "head", "lead", "point", "more"],
                "此行不支持 |",
            )
            a = {"op": op}
            if op == "flag":
                require(len(args) == 1 and body, "flag 编号 | 原因")
                page["flags"][args[0]] = body
                continue
            if op in ["text", "skip", "latex", "head", "lead", "point", "more"]:
                require(body and "核实后改理由" not in body, "请补正文或具体原因")
                if op == "more":
                    require(
                        len(args) == 1
                        and any(
                            v["op"] == "text" and args[0] in v["ids"]
                            for v in page["actions"]
                        ),
                        "more 只能续排本页已拆开的 text",
                    )
                else:
                    take(args, {"skip": "TPGSMLFB", "latex": "FTPS"}.get(op, "T"))
                require(op != "latex" or len(args) == 1, "每行只写一个公式")
                a.update(ids=args, body=body)
                if op == "latex":
                    from render import mathxml

                    mathxml(body)
            elif op == "row":
                parts = []
                pics = []
                for v in args:
                    if v == "=":
                        parts.append(v)
                        continue
                    key, sep, size = v.partition("@")
                    take([key], "MF")
                    if key.startswith("F"):
                        require(items[key]["asset"] and sep, "旧公式要标宽度")
                        pics.append(dict(id=key, width=width(size)))
                    else:
                        require(not sep, "原生公式无须宽度")
                    parts.append(key)
                require(
                    1 <= len(parts) <= 6
                    and any(k != "=" for k in parts)
                    and sum(q["width"] for q in pics) <= 14,
                    "行内公式过多或太宽",
                )
                a.update(parts=parts, pics=pics)
            elif op == "pic":
                require(len(args) in [2, 4], "pic 编号 宽度 [编号 宽度]")
                take(args[::2], "PGSLF")
                pics = []
                for key, sz in zip(args[::2], args[1::2]):
                    require(
                        items[key].get("asset")
                        and (job / "assets" / (key[1:] + ".png")).is_file(),
                        key + " 无独立图，请裁原页",
                    )
                    pics.append(dict(id=key, width=width(sz)))
                require(
                    sum(x["width"] for x in pics) <= (15.4 if len(pics) > 1 else 16),
                    "并列图片过宽",
                )
                a.update(pics=pics)
            elif op == "crop":
                require(len(args) >= 3, "crop 左,上,右,下 宽度 编号…")
                box, sz, *ids = args
                take(ids)
                w, h = meta["size"]
                if box == "full":
                    bounds = [0, 0, w, h]
                elif box == "auto":
                    rects = [items[k].get("pos") for k in ids]
                    require(all(rects), "缺坐标，需手填")
                    bounds = [
                        max(0, min(v[0] for v in rects) - 6),
                        max(0, min(v[1] for v in rects) - 6),
                        min(w, max(v[2] for v in rects) + 6),
                        min(h, max(v[3] for v in rects) + 6),
                    ]
                else:
                    bounds = list(map(int, box.split(",")))
                l, t, r, b = bounds
                require(0 <= l < r <= w and 0 <= t < b <= h, "超出原页")
                require((job / "original" / (n + ".png")).exists(), "原页缺失")
                require(
                    not any(i[0] in "BM" for i in ids)
                    or any(i[0] in "LGS" for i in ids),
                    "原生表格或公式请保留为可编辑对象，确有叠线时连线一起裁",
                )
                a.update(
                    pics=[dict(id=ids[0], width=width(sz), bounds=bounds, ids=ids)]
                )
            else:
                style = op if op in ["##", "###", "-", "**", "!!"] else ""
                ids = args if style else words
                require(len(ids) == 1, "每行放一个原对象，合段请用 text")
                take(ids, "T" if style else "TMB")
                a.update(op="ref", style=style, id=ids[0])
            page["actions"].append(a)
        except Exception as e:
            raise ValueError(f"第 {ln} 行 {e}") from e
    finish()
    require(len(numbers) == len(pages), "缺少整页 " + str(numbers[len(pages) :]))
    return pages


def parsed(job, idx, pack):
    return parse(job, idx, idx["packs"][pack.name], read(pack / "answer.md"))
