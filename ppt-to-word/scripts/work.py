"""Single-workspace CLI. One owner file per packet, immutable submissions."""

import os
import re
import shutil

from prepare import digest, save
from recipe import data, fingerprint, parsed, read, require


def state(p):
    if (p / "done.json").exists():
        return "已交" if data(p / "done.json")["hash"] == fingerprint(p) else "已变更"
    if (p / "owner.txt").exists():
        return "在做 " + read(p / "owner.txt").strip()
    return "未领"


def lock(p, name):
    try:
        with (p / "owner.txt").open("x", encoding="utf8") as f:
            f.write(name)
        return True
    except FileExistsError:
        return False


def mine(p, who):
    require(
        (p / "owner.txt").exists()
        and read(p / "owner.txt") == who
        and not (p / "done.json").exists(),
        "请核实领取人及提交状态",
    )


def info(p):
    print(p.parent.parent.name + "/" + p.name, state(p), "\n", p)


def verified(job, idx):
    require(
        (job / "index.sha256").read_text("ascii") == digest(job / "index.json"),
        "索引已变动",
    )
    for name, sha in idx["evidence"].items():
        require(digest(job / name) == sha, "素材或输入已变动 " + name)
    require(digest(job / "source.pptx") == idx["source"], "快照有变动，暂停组装")


def assemble(job, idx, out, partial=False, scope=""):
    from render import render

    verified(job, idx)
    pages = []
    gaps = []
    log = []
    for k in select(idx, scope):
        p = job / "packs" / k
        if state(p) != "已交":
            gaps.append(k)
            continue
        bundle = parsed(job, idx, p)
        require(state(p) == "已交", "读取时有改动 " + k)
        pages.extend(bundle)
        log += ["\n## " + k, read(p / "notes.md")]
        for page in bundle:
            n = page["page"]
            if page["focus"]:
                log.append(n + " 小结前移")
            for a in page["actions"]:
                if "body" in a:
                    log.append(f"{n} {a['op']} {' '.join(a['ids'])} | {a['body']}")
                if a["op"] == "crop":
                    log.append(n + " 合图 " + str(a["pics"][0]))
            for x, reason in page["flags"].items():
                log.append(f"{n} 待看图 {x} {reason}")
    require(not gaps or partial, "未提交或有改动 " + ", ".join(gaps))
    require(pages, "还没有已交包")
    rev = job / "review"
    rev.mkdir(exist_ok=True)
    rdir = rev / scope if scope else rev
    rdir.mkdir(exist_ok=True)
    dec = data(rev / "decisions.json") if (rev / "decisions.json").exists() else {}
    dest = out / (
        (job.name + " " + idx["title"] + (" " + scope if scope else ""))
        + ("（阶段稿）" if partial else "")
        + ".docx"
    )
    for name in select(idx, scope):
        if name not in gaps:
            require(state(job / "packs" / name) == "已交", "提交有变更")
    book = render(job, idx, pages, dest, dec)
    save(rdir / "images.json", book)
    pending = [
        a["key"]
        for a in book
        if (a["flag"] and a["key"] not in dec)
        or dec.get(a["key"], {}).get("action") == "pending"
    ]
    (rdir / "复核.md").write_text(
        "\n\n".join(
            [
                "# " + idx["title"],
                "缺包 " + str(gaps),
                "待处理图片 " + str(pending),
                "图片决定 " + str(dec),
            ]
            + log
        ),
        "utf8",
    )
    print(
        dest,
        "\n复核记录",
        rdir / "复核.md",
        "\n图片",
        len(book),
        "待处理",
        len(pending),
    )


def select(idx, scope):
    if not scope:
        return list(idx["packs"])
    require(re.fullmatch("[0-9]{3}-[0-9]{3}", scope), "范围格式如 001-073")
    l, h = map(int, scope.split("-"))
    picks = [k for k in idx["packs"] if l <= int(k[:3]) and int(k[-3:]) <= h]
    require(
        picks and int(picks[0][:3]) == l and int(picks[-1][-3:]) == h,
        "范围必须对齐 status 显示的包边界",
    )
    return picks


def main(w, args):
    action = args[0] if args else "status"
    course = data(w / "course.json")
    token = args[1] if len(args) > 1 else ""
    raw, _, part = token.partition("/")
    key = next((k for k in course if k == raw or raw == k.lstrip("0")), None)
    if action == "status" and not token:
        for k in course:
            job = w / "jobs" / k
            if not (job / "index.json").exists():
                print(k, "未初始化")
                continue
            idx = data(job / "index.json")
            states = [state(job / "packs" / a) for a in idx["packs"]]
            print(
                k,
                idx["title"],
                len(idx["pages"]),
                "页",
                len(states),
                "包 | 已交",
                states.count("已交"),
                "在做",
                sum(v.startswith("在做") for v in states),
                "变更",
                states.count("已变更"),
            )
        return
    require(key, "请填写课件号，运行 ppt.py 项目 status 查看")
    job = w / "jobs" / key
    idx = data(job / "index.json")
    if action == "status":
        for k in idx["packs"]:
            print(key + "/" + k, state(job / "packs" / k))
        return
    if action in ["build", "draft"]:
        require(not part, "请用课件号")
        assemble(
            job,
            idx,
            w / ("Word" if action == "build" else "阶段稿"),
            action == "draft",
            args[2] if len(args) > 2 else "",
        )
        return
    if action == "review":
        from review import serve

        scope = args[2] if len(args) > 2 else ""
        select(idx, scope)
        serve(job, scope)
        return
    verified(job, idx)
    require(not part or part in idx["packs"], "没有该包")
    who = args[2] if len(args) >= 3 else ""
    if action != "check":
        require(re.fullmatch("[a-zA-Z0-9_-]{1,40}", who), "需要本人短代号")
    if action == "claim":
        scope = args[3] if len(args) >= 4 else ""
        require(len(args) <= 4, "用法 claim 课件号 代号 [起页-末页]")
        picks = [part] if part else list(idx["packs"])
        if scope:
            l, h = map(int, scope.split("-"))
            picks = [k for k in picks if l <= int(k[:3]) and int(k[-3:]) <= h]
            require(
                picks and int(picks[0][:3]) == l and int(picks[-1][-3:]) == h,
                "范围必须对齐 status 显示的包边界",
            )
        for k in picks:
            p = job / "packs" / k
            if state(p) == "在做 " + who:
                info(p)
                return
        for k in picks:
            p = job / "packs" / k
            if state(p) == "未领" and lock(p, who):
                if (p / "done.json").exists():
                    (p / "owner.txt").unlink()
                    continue
                info(p)
                print(
                    "请读 input.md、overview.jpg 及对应 original/*.png，只编辑本包 answer.md 和 notes.md"
                )
                return
        raise ValueError("范围内没有空闲包，查看 status 后停止")
    require(part, "请填完整包号，例如 01/001-012")
    p = job / "packs" / part
    owner = p / "owner.txt"
    done = p / "done.json"
    if action == "reopen":
        require(
            done.exists() and data(done)["owner"] == who and lock(p, who),
            "验收人须用原领取代号重开已交包",
        )
        done.unlink()
        info(p)
        return
    if action != "check":
        mine(p, who)
    if action == "release":
        owner.unlink()
        print("已释放，答案保留")
    elif action == "copy":
        verified(job, idx)
        scratch = p / "scratch"
        scratch.mkdir(exist_ok=True)
        target = scratch / "read-only.pptx"
        if not target.exists():
            shutil.copyfile(job / "source.pptx", target)
        require(digest(target) == idx["source"], "私有副本已变更，不覆盖")
        print(target)
    elif action in ["check", "preview", "submit"]:
        before = fingerprint(p)
        pages = parsed(job, idx, p)
        require(
            not any(pg["focus"] for pg in pages)
            or data(w / "project.json").get("focus"),
            "默认禁止前移重点",
        )
        if action == "submit":
            require(read(p / "notes.md").strip(), "请说明疑点和是否看图")
        print("结构检查通过", len(pages), "页，需人工核对原意及图文顺序")
        if action in ["preview", "submit"]:
            from render import render

            verified(job, idx)
            path = p / "scratch" / "preview.docx"
            render(job, idx, pages, path, title=idx["title"] + "　" + part)
            print(path)
            if action == "submit":
                mine(p, who)
                require(before == fingerprint(p), "生成时答案被修改，请重试")
                temp = p / "scratch" / "done.tmp"
                save(temp, dict(owner=who, hash=before))
                os.replace(temp, done)
                owner.unlink()
                copy = p / "scratch" / "read-only.pptx"
                if copy.is_file():
                    try:
                        if digest(copy) == idx["source"]:
                            copy.unlink()
                        else:
                            print("私有副本已改动，留在本包 scratch")
                    except OSError:
                        print("私有副本被占用，留在本包 scratch")
                print("已提交", token)
    else:
        raise ValueError("请查看 README.md 的命令表")
