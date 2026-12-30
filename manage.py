"""Package a known set of files, or install without replacing another version."""

import argparse
import hashlib
import os
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
NAME = "ppt-to-word"
FILES = ["SKILL.md", "LICENSE", "agents/openai.yaml"]
FILES += [
    "references/" + f + ".md"
    for f in ["acceptance", "dependencies", "handoff", "rules"]
]
FILES += [
    "scripts/" + f
    for f in """audit.py convert.ps1 course_init.py doctor.py export.ps1 handoff.py indexer.py master.py media.py pipeline.cmd pipeline.py ppt.cmd ppt.py prepare.py proof.py recipe.py render.py requirements.txt review.html review.py wordcheck.ps1 work.py""".split()
]
FILES += [
    "tests/" + f for f in ["example.pptx", "fixture.py", "regression.py", "runner.py"]
]


def payload(base):
    blobs = {}
    for name in FILES:
        f = base / name
        if not f.is_file() or f.resolve() != f.absolute() or f.stat().st_nlink != 1:
            raise ValueError(f"异常路径 {name}")
        blob = f.read_bytes()
        if not name.endswith(".pptx"):
            blob = blob.replace(b"\r\n", b"\n")
            if name.endswith(".cmd"):
                blob = blob.replace(b"\n", b"\r\n")
        blobs[name] = blob
    return blobs


def install(src):
    home = (
        Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex")
        .expanduser()
        .resolve()
    )
    target = home / "skills" / NAME
    if target.exists():
        if payload(target) != src:
            raise ValueError("已有其他版本，未覆盖")
        print("已安装相同版本", target)
        return
    target.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=target.parent) as tmp:
        folder = Path(tmp) / NAME
        for name, blob in src.items():
            path = folder / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(blob)
        if payload(folder) != src or target.exists():
            raise ValueError("安装校验失败")
        folder.rename(target)
    print("已安装", target)


def export(src, dest):
    dest = dest.resolve()
    if dest.suffix.lower() != ".zip" or dest.is_relative_to(ROOT / NAME):
        raise ValueError("请将 ZIP 放在技能目录外")
    dest.parent.mkdir(parents=True, exist_ok=True)
    entries = {NAME + "/" + name: blob for name, blob in src.items()}
    with zipfile.ZipFile(dest, "x") as z:
        for name, blob in sorted(entries.items()):
            z.writestr(zipfile.ZipInfo(name), blob, compress_type=zipfile.ZIP_DEFLATED)
    with zipfile.ZipFile(dest) as z:
        if z.testzip() or {name: z.read(name) for name in z.namelist()} != entries:
            raise ValueError("ZIP 校验失败")
    print(len(src), "files", hashlib.sha256(dest.read_bytes()).hexdigest(), dest)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("command", choices=["install", "export"])
    parser.add_argument(
        "--output", type=Path, default=ROOT / "dist/v1.0.0/ppt-to-word.zip"
    )
    args = parser.parse_args()
    src = payload(ROOT / NAME)
    if args.command == "install":
        install(src)
    else:
        export(src, args.output)
