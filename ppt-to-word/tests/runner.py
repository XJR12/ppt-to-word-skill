"""Fixture-only adapter. Never use this on a user's material."""

import re
import sys
from pathlib import Path


def respond(j):
    src = j / "input"
    assert "示例一" in (src / "input.md").read_text("utf8")
    sid = (j / "task.txt").read_text("utf8").splitlines()[-1]
    assert re.fullmatch("[0-9a-f]{32}", sid)
    answer = (src / "answer.md").read_text("utf8")
    (j / "output/answer.md").write_text(re.sub(r"(?m)^\?", "@", answer), "utf8")
    (j / "output/notes.md").write_text(sid + "\n仅测试协议，未查看图片。", "utf8")


if __name__ == "__main__":
    respond(Path(sys.argv[1]))
