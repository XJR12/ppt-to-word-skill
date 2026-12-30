"""One local supervisor. Never launch an executor implicitly."""

import argparse
import itertools
import os
import sys
from contextlib import contextmanager
from pathlib import Path

from doctor import check


@contextmanager
def supervisor(w):
    with (w / "pipeline.lock").open("a+b") as f:
        if os.name == "nt":
            import msvcrt

            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
        yield


def workspace(project):
    return project.expanduser().resolve() / "work/ppt-to-word"


def settings(w):
    from recipe import data, require

    require((w / "project.json").is_file(), "未找到本版工作区，旧工程请使用原入口")
    cfg = data(w / "project.json")
    require(
        cfg["format"] == "ppt-to-word/1" and Path(cfg["project"]) == w.parents[1],
        "工作区不匹配，禁止迁移覆盖",
    )
    return cfg


def validate(w):
    from prepare import digest
    from recipe import data, require

    settings(w)
    require((w / "course.json").is_file(), "清单尚未冻结，请指定有效课件重新 prepare")
    course = data(w / "course.json")
    for key, c in course.items():
        require(key.isdigit() and c["file"] == key + ".pptx", "工作区清单错误")
        require(digest(Path(c["original"])) == c["sha256"], "原件有变化 " + key)
        rec = w / "work/native" / (key + ".json")
        if rec.exists():
            native = data(rec)
            require(
                native["source"] == c["sha256"]
                and native["hash"] == digest(rec.with_suffix(".pptx")),
                "转换件不符",
            )
    return course


def packages(w):
    from recipe import data, require

    import work

    groups = []
    for key in validate(w):
        job = w / "jobs" / key
        if not (job / "index.json").exists():
            continue
        idx = data(job / "index.json")
        work.verified(job, idx)
        pages = [n for seq in idx["packs"].values() for n in seq]
        require(
            pages == list(idx["pages"]) == [f"{i + 1:03}" for i in range(len(pages))],
            "分包页序错 " + key,
        )
        groups.append([(key, part) for part in idx["packs"]])
    return [x for row in itertools.zip_longest(*groups) for x in row if x]


def build(w):
    from audit import audit
    from prepare import digest, save
    from recipe import data, require

    import work

    audit(w)
    out = Path(settings(w)["output"])
    ledger = w / "work/outputs.json"
    hashes = data(ledger) if ledger.exists() else {}
    for k in validate(w):
        job = w / "jobs" / k
        idx = data(job / "index.json")
        dest = out / (k + " " + idx["title"] + ".docx")
        require(
            not dest.exists() or hashes.get(dest.name) == digest(dest),
            "同名或改动过的文件，未覆盖 " + str(dest),
        )
        work.assemble(job, idx, out)
        hashes[dest.name] = digest(dest)
        save(ledger, hashes)
    audit(w, True)


def initialize(w, args):
    from course_init import TOOL, inventory, prepare_job, setup
    from prepare import save
    from recipe import data, require

    project = w.parents[1]
    if not (w / "project.json").exists():
        require(args.source, "新项目需提供一个或多个文件或目录")
        require(
            not w.exists() and not (project / "workers/ppt-to-word").exists(),
            "已有工作台或交接目录，禁止覆盖",
        )
        require(
            not any(
                (project / f).exists()
                for f in ["course.json", "jobs", "课件转Word", "work/course.json"]
            ),
            "旧工程请用原入口，或另选新项目",
        )
        output = (args.output or project / "outputs").expanduser().resolve()
        require(
            not output.is_relative_to(project / "work")
            and not output.is_relative_to(project / "workers")
            and not output.is_relative_to(TOOL.parent),
            "输出位置与工作区或安装目录重叠",
        )
        layout = data(args.layout) if args.layout else {}
        require(
            isinstance(layout, dict)
            and not set(layout) - {"zh", "en", "size", "spacing"}
            and 6 <= layout.get("size", 10.5) <= 32
            and 0.8 <= layout.get("spacing", 1) <= 3
            and all(isinstance(layout.get(k, ""), str) for k in ("zh", "en")),
            "版式参数不正确",
        )
        cfg = dict(
            format="ppt-to-word/1",
            project=str(project),
            output=str(output),
            clean=args.clean,
            layout=layout,
            focus=args.focus,
        )
        w.mkdir(parents=True)
        save(w / "project.json", cfg)
    cfg = settings(w)
    require(
        not args.output or str(args.output.expanduser().resolve()) == cfg["output"],
        "续做时不可切换输出位置",
    )
    require(
        (not args.clean or cfg["clean"])
        and (not args.focus or cfg["focus"])
        and (not args.layout or data(args.layout) == cfg["layout"]),
        "不能切换工作区设置",
    )
    setup(w)
    with supervisor(w):
        course = inventory(args.source, w) if args.source else validate(w)
        for k, row in course.items():
            prepare_job(w, k, row, cfg["clean"])
        packages(w)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "step",
        choices=[
            "doctor",
            "prepare",
            "status",
            "stage",
            "collect",
            "run",
            "repair",
            "resolve",
            "audit",
            "build",
            "verify",
        ],
    )
    parser.add_argument("project", type=Path, nargs="?")
    parser.add_argument("source", type=Path, nargs="*")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--layout", type=Path)
    parser.add_argument("--focus", action="store_true")
    parser.add_argument("--clean", action="store_true")
    parser.add_argument("--parallel", type=int, default=1)
    parser.add_argument("--count", type=int)
    parser.add_argument("--only", nargs="+")
    parser.add_argument("--worker", default="manual")
    parser.add_argument("--runner", type=Path)
    parser.add_argument("--reason")
    parser.add_argument("--confirmed", choices=["returned", "stopped"])
    args = parser.parse_args()
    step = args.step
    check(step == "doctor")
    if step == "doctor":
        return
    from handoff import collect, dispatch, last, paths, stage
    from prepare import save
    from recipe import data, fingerprint, require

    import work

    require(args.project, "请指定项目")
    w = workspace(args.project)
    require(
        not w.is_relative_to(Path(__file__).resolve().parents[1]),
        "请使用安装目录外的项目",
    )
    if step == "prepare":
        return initialize(w, args)
    require(
        not (args.clean or args.layout or args.output or args.focus),
        "版式与输出位置仅在 prepare 设置",
    )
    require(not args.source, "仅 prepare 接受输入路径")
    settings(w)
    with supervisor(w):
        indexed = packages(w)
        require(
            not args.only
            or step in ("run", "repair", "resolve", "collect", "stage", "status"),
            "此命令不支持限包，分段组装请用 ppt.py",
        )
        if step == "build":
            return build(w)
        if step in ["audit", "verify"]:
            from audit import audit

            return audit(w, step == "verify")
        if step == "status":
            work.main(w, ["status"])
        if step in ("run", "stage", "repair"):
            for k, b in indexed:
                p, tag, j, r = paths(w, k, b, last(w, k, b))
                require(not j.exists() or r.exists(), "缺交接回执，停止新派单")
                if r.exists():
                    require(
                        data(r)["status"]
                        in ("ready", "returned", "stopped", "collected"),
                        "存在未确认任务，请核实 " + str(r),
                    )
        require(
            args.parallel > 0 and (args.count is None or args.count > 0), "请输入正整数"
        )
        require(
            not args.only or set(args.only) <= {k + "/" + b for k, b in indexed},
            "未知包号",
        )
        if step in ("repair", "resolve"):
            require(len(args.only or []) == 1 and args.reason, "需指定一个包和原因")
        if step == "run":
            require(args.runner, "自动执行需要 --runner 指定已配置的 Python 适配器")
        if step == "collect":
            require(args.only, "只回收明确完成的包，请指定 --only")
        if step == "resolve":
            require(args.confirmed, "需先核实状态并指定 --confirmed")
        batch = []
        for k, b in indexed:
            token = k + "/" + b
            if args.only and token not in args.only:
                continue
            a = last(w, k, b)
            p, tag, j, r = paths(w, k, b, a)
            state = work.state(p)
            if step == "status":
                print(
                    token,
                    state,
                    data(r)["status"]
                    if r.exists()
                    else ("缺回执" if j.exists() else ""),
                    j if j.exists() else "",
                )
            elif step == "collect":
                collect(w, k, b, a, True)
            elif step == "resolve":
                rec = data(r)
                require(
                    rec["status"] in ("running", "unknown", "ready"), "状态不能手动确认"
                )
                if args.confirmed == "returned":
                    rec["result"] = fingerprint(j / "output")
                rec.update(status=args.confirmed, reason=args.reason)
                save(r, rec)
            elif step == "repair":
                batch.append((k, b, a + 1, args.reason, args.worker))
            elif state == "未领" and not j.exists() and not r.exists():
                batch.append((k, b, 0, "", args.worker))
            elif args.only:
                raise ValueError("已有派单或已领取 " + token)
        if step in ("stage", "repair", "run"):
            require(batch, "没有可派发的新包")
            batch = batch[: args.count]
            if step == "run" or (step == "repair" and args.runner):
                dispatch(w, batch, args.runner.resolve(), args.parallel)
            else:
                for item in batch:
                    stage(w, *item)


if __name__ == "__main__":
    try:
        main()
    except (Exception, KeyboardInterrupt) as e:
        sys.exit("停止 " + str(e))
