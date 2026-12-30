"""Consolidated content and receipt checks for an initialized course."""

import re
from collections import Counter
from pathlib import Path

from docx import Document
from handoff import last, paths, verify_receipt
from pipeline import packages
from prepare import E, ZipFile, digest, kind, number, parts, save
from recipe import data, fingerprint, parse, read, require

import work


def norm(s):
    return "".join(s.split()).replace("\u200b", "")


def audit(w, final=False):
    counts = Counter()
    risk = []
    records = []

    sessions = {}
    allpacks = packages(w)
    counts["packs"] = len(allpacks)
    for k, c in data(w / "course.json").items():
        job = w / "jobs" / k
        require(digest(Path(c["original"])) == c["sha256"], "原件变动 " + k)
        if not (job / "index.json").exists():
            risk.append([k, "未初始化"])
            continue
        idx = data(job / "index.json")
        rec = data(w / "work/native" / (k + ".json"))
        require(len(idx["pages"]) == rec["pages"], "转换页数不符")
        counts["slides"] += len(idx["pages"])
        counts["samples"] += rec["samples"]
        if rec["different"]:
            risk.append([k, "转换有差异", rec["different"]])
        if (w / "work/native" / (k + ".pptx.vba.txt")).exists():
            risk.append([k, "原文件有 VBA，未执行，已从工作副本去除"])
        txt = ""
        expected = Counter()
        if final:
            with ZipFile(job / "source.pptx") as source:
                equations = {
                    f"{kind(x)}{i:03}-{number(x)}": len(x.findall(".//{*}oMath"))
                    for i, (_, xs, _) in enumerate(parts(source), 1)
                    for x in xs
                    if kind(x) in "MB"
                }
                source_text = {
                    f"T{i:03}-{number(x)}": [
                        norm("".join(t.text or "" for t in para.findall(".//{*}t")))
                        for para in x.findall(".//{*}txBody/{*}p")
                    ]
                    for i, (_, xs, _) in enumerate(parts(source), 1)
                    for x in xs
                    if kind(x) == "T"
                }
            dest = Path(data(w / "project.json")["output"]) / (
                k + " " + idx["title"] + ".docx"
            )
            require(
                data(w / "work/outputs.json").get(dest.name) == digest(dest),
                "Word 交付文件有变化",
            )
            doc = Document(dest)
            with ZipFile(dest) as z:
                require(z.testzip() is None, "文档损坏")
                tree = E.fromstring(z.read("word/document.xml"))
                txt = norm("".join(t.text or "" for t in tree.findall(".//{*}t")))
                require(
                    len(txt) > 0 and (len(doc.paragraphs) > 1 or doc.tables), "空文档"
                )
                require(
                    len(doc.inline_shapes)
                    == len(
                        [
                            r
                            for r in data(job / "review/images.json")
                            if not (job / "review/decisions.json").exists()
                            or data(job / "review/decisions.json")
                            .get(r["key"], {})
                            .get("action")
                            != "delete"
                        ]
                    ),
                    "图片数不一致",
                )
            counts["word_images"] += len(doc.inline_shapes)
            counts["word_tables"] += len(doc.tables)
            counts["word_files"] += 1

        for part, nums in idx["packs"].items():
            token = k + "/" + part
            a = last(w, k, part)
            p, tag, j, r = paths(w, k, part, a)
            row = {}
            if j.exists():
                require(r.exists(), "缺回执 " + token)
            if r.exists():
                row = verify_receipt(w, k, part, a)
                if row.get("session"):
                    sid = row["session"]
                    require(sid not in sessions, "会话重复 " + sid)
                    sessions[sid] = token
                counts[row["status"]] += 1

            if work.state(p) != "已交":
                risk.append([token, work.state(p)])
                if r.exists() and row["status"] == "returned":
                    try:
                        parse(job, idx, nums, read(j / "output/answer.md"))
                    except Exception as e:
                        risk.append([token, "返回错误", str(e)])
                    else:
                        risk.append([token, "待收回"])
                elif r.exists() and row["status"] != "running":
                    risk.append([token, row["status"]])
                continue
            counts["submitted"] += 1
            if r.exists():
                require(
                    row["status"] == "collected"
                    and row["submission"] == fingerprint(p)
                    and row["result"] == fingerprint(j / "output"),
                    "回执不符 " + token,
                )
                require(
                    data(p / "handoff.json")["session"] == row["session"],
                    "错包 " + token,
                )
            else:
                require(
                    not (p / "handoff.json").exists() and not j.exists(), "缺交接回执"
                )
                counts["local"] += 1
            notes = read(p / "notes.md")
            if notes.strip():
                records.append([token, notes.strip()])
            if row.get("textOnly") or re.search(
                "ARTIFACT_BUDGET_EXCEEDED|主管补看原图|图像读取额度|图片读取额度|无法看图|未能查看|无法读取|无法直接|不支持.*图|未能.*原图|未查看|无法查看",
                notes,
                re.I,
            ):
                risk.append([token, "读图限制", notes[:150]])
            for pg in work.parsed(job, idx, p):
                n = pg["page"]
                items = idx["pages"][n]["items"]
                counts["checked_pages"] += 1
                counts["objects"] += len(items)
                for flag, v in pg["flags"].items():
                    risk.append([token, flag, v])
                for act in pg["actions"]:
                    op = act["op"]
                    if final:
                        if op == "latex":
                            expected["formulas"] += 1
                        for code in (
                            act.get("parts", []) if op == "row" else [act.get("id")]
                        ):
                            expected["formulas"] += equations.get(code, 0)
                    if op == "ref":
                        code = act["id"]
                        if code.startswith("B"):
                            expected["tables"] += 1
                        if code.startswith("T") and final:
                            for s in source_text[code]:
                                if s not in txt:
                                    risk.append([token, code, "核对源文字", s[:55]])
                    if op == "skip":
                        for code in act["ids"]:
                            value = norm(items.get(code, {}).get("text", ""))
                            risk.append([token, code, "跳过", act["body"], value[:70]])
                    if op == "crop":
                        pic = act["pics"][0]
                        risk.append([token, n, "裁图", pic])
                    if op in ["text", "point", "head", "lead", "latex"]:
                        risk.append([token, n, "重排", op, act["ids"]])
        if final:
            require(len(doc.tables) == expected["tables"], "原生表格数不符 " + k)
            require(
                len(tree.findall(".//{*}oMath")) == expected["formulas"],
                "可编辑公式数不符 " + k,
            )
            counts["word_formulas"] += expected["formulas"]
    counts["distinct_handoffs"] = len(sessions)
    print(dict(counts), "复核记录", len(risk))
    save(w / "work/audit.json", dict(counts=counts, risk=risk, records=records))
    if final:
        require(
            counts["slides"] == counts["checked_pages"]
            and counts["submitted"]
            == counts["packs"]
            == len(sessions) + counts["local"]
            and counts["word_files"] == len(data(w / "course.json")),
            "有缺口",
        )
