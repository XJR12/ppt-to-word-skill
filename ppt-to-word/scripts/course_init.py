"""Native input stage. Freeze the source inventory and never regenerate submitted packs."""

import os
import re
import shutil
import subprocess
from pathlib import Path

import indexer
from PIL import Image, ImageChops
from prepare import ZipFile, digest, kind, number, parts, save
from recipe import data, require

TOOL = Path(__file__).resolve().parent


def ps(script, *args):
    return subprocess.check_output(
        [
            "powershell.exe",
            "-NoProfile",
            "-NonInteractive",
            "-File",
            str(TOOL / script),
            *map(str, args),
        ],
        encoding="utf8",
        errors="replace",
    ).strip()


def inventory(inputs, w):
    cfg = data(w / "project.json")
    output = Path(cfg["output"])
    files = []
    blocked = [w, w.parents[1] / "workers", output]

    def add(p):
        p = p.resolve(strict=True)
        if (
            p not in files
            and p.suffix.lower() in (".ppt", ".pptx")
            and not p.name.startswith("~$")
        ):
            require(
                not any(p.is_relative_to(b) for b in blocked),
                "原件与工作区或输出目录重叠",
            )
            files.append(p)

    for value in inputs:
        src = Path(value).expanduser().resolve(strict=True)
        if src.is_file():
            require(src.suffix.lower() in (".ppt", ".pptx"), "请指定 PPT/PPTX")
            add(src)
            continue

        def onerror(exc):
            raise exc

        names = []
        for root, dirs, entries in os.walk(src, onerror=onerror):
            dirs[:] = [
                d
                for d in dirs
                if not any(
                    (Path(root) / d).resolve().is_relative_to(b)
                    for b in [*blocked, TOOL.parent]
                )
                and not (Path(root) / d / "work/ppt-to-word/project.json").exists()
            ]
            for name in entries:
                if name.lower().endswith((".ppt", ".pptx")):
                    names.append(Path(root) / name)
        for p in sorted(
            names,
            key=lambda p: (
                [
                    int(t) if t.isdigit() else t.casefold()
                    for t in re.split(r"(\d+)", str(p))
                ],
                str(p),
            ),
        ):
            add(p)
    require(files, "指定位置没有可用的 PPT / PPTX")
    mapped = {}
    for i, f in enumerate(files, 1):
        m = re.match(r"^第\s*(\d+)\s*章\s*(.+)", f.stem)
        k = f"{i:02}"
        mapped[k] = dict(
            title=m[2].strip() if m and int(m[1]) == i else f.stem,
            file=k + ".pptx",
            cut=[],
            focus=[],
            original=str(f),
            sha256=digest(f),
        )
    cp = w / "course.json"
    if cp.exists():
        old = data(cp)
        require(
            list(old) == list(mapped)
            and all(
                all(old[k].get(f) == v[f] for f in ["original", "sha256", "file"])
                for k, v in mapped.items()
            ),
            "课件清单或原件有变化，请另建工作台",
        )
        return old
    require(not (w / "jobs").exists(), "已有工作台未确认")
    save(cp, mapped)
    return mapped


def native(w, k, row):
    f = Path(row["original"])
    dest = w / "work/native" / row["file"]
    dest.parent.mkdir(parents=True, exist_ok=True)
    report = dest.with_suffix(".json")
    if report.exists():
        rec = data(report)
        require(
            rec["hash"] == digest(dest) and rec["source"] == row["sha256"],
            "转换件或源文件有变动",
        )
        return dest
    require(not dest.exists(), "有未确认转换件，请核实并另建工作区，保留现场")
    try:
        count = int(ps("convert.ps1", f, dest))
    except (OSError, subprocess.CalledProcessError) as e:
        raise ValueError(
            "PowerPoint 原生转换失败，请检查 Office，旧 PPT 请提供 PPTX 副本。" + str(e)
        ) from e
    require(digest(f) == row["sha256"], "原件在转换时发生变化")
    with ZipFile(dest) as z:
        require(sum(1 for _ in parts(z)) == count and count > 0, "页数错误")
    require(count <= 999, "单份文件超过 999 页，请提供分段副本")
    changes = []
    samples = list(dest.parent.glob(dest.name + ".before-*.png"))
    require(samples, "无抽查页")
    for p in samples:
        with (
            Image.open(p) as a,
            Image.open(p.with_name(p.name.replace(".before-", ".after-"))) as b,
        ):
            if ImageChops.difference(a.convert("RGB"), b.convert("RGB")).getbbox():
                changes.append(p.name)
    save(
        report,
        dict(
            source=row["sha256"],
            hash=digest(dest),
            pages=count,
            samples=len(samples),
            different=changes,
        ),
    )
    print(k, count, "抽查差异", changes, flush=True)
    return dest


def prepare_job(w, k, row, clean=False):
    job = w / "jobs" / k
    if (job / "index.json").exists():
        from work import verified

        verified(job, data(job / "index.json"))
        return
    from doctor import office

    require(
        office("PowerPoint"),
        "新建包需要 Windows 桌面 PowerPoint 与 Windows PowerShell，旧 PPT 请提供 PPTX。可在有 Office 的机器建包。",
    )
    src = native(w, k, row)
    job = w / "jobs" / k
    if clean:
        from master import simplified

        src = simplified(src, w / "work/clean" / row["file"])
    for sub in ["original", "assets", "packs"]:
        (job / sub).mkdir(parents=True, exist_ok=True)
    target = job / "source.pptx"
    if not target.exists():
        shutil.copyfile(src, target)
    require(digest(src) == digest(target), "快照不一致 " + k)

    with ZipFile(target) as z:
        objects = {
            f"{i:03}": [number(x) for x in xs if number(x) != None and kind(x) != "T"]
            for i, (_, xs, _) in enumerate(parts(z), 1)
        }
    save(job / "objects.json", objects)
    print(ps("export.ps1", job), flush=True)
    indexer.make(w, k, row)
    require((job / "index.json").exists(), "缺原页，不能分包")


def setup(w):
    temp = w / "work/temp"
    temp.mkdir(parents=True, exist_ok=True)
    (w / "work/print-source").touch(exist_ok=True)
    for name in ("TEMP", "TMP", "TMPDIR"):
        os.environ[name] = str(temp)
