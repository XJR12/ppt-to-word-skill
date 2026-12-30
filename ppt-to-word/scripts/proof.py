"""Run the optional Word print check using a bounded, separate shell."""

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

from doctor import office


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("directory", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--timeout", type=int, default=180)
    args = parser.parse_args()
    directory = args.directory.resolve(strict=True)
    if not office("Word"):
        raise ValueError("需要 Windows 桌面 Word，当前只能做结构复验")
    if args.timeout <= 0:
        raise ValueError("请指定正数秒")
    files = [
        p
        for p in directory.glob("*.docx")
        if p.is_file() and not p.name.startswith("~")
    ]
    if not files:
        raise ValueError("没有 DOCX")
    out = args.output.resolve()
    if out.exists() and any(out.iterdir()):
        raise ValueError("请指定新的空校样目录")
    shell = shutil.which("pwsh.exe") or shutil.which("powershell.exe")
    cmd = [
        shell,
        "-NoProfile",
        "-NonInteractive",
        "-File",
        str(Path(__file__).with_name("wordcheck.ps1")),
        "-Directory",
        str(directory),
        "-Output",
        str(out),
    ]
    try:
        subprocess.run(cmd, check=True, timeout=args.timeout)
    except subprocess.TimeoutExpired:
        raise ValueError(
            "校样超时，停止等待。检查 Word 对话框和后台实例，未完成的 PDF 不算通过。"
        )
    for doc in files:
        pdf = out / (doc.stem + ".pdf")
        with pdf.open("rb") as f:
            if f.read(5) != b"%PDF-":
                raise ValueError("无效 PDF " + pdf.name)
    print("已导出", len(files), "份校样，请目视检查", out)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        sys.exit(str(e))
