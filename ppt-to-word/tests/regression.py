"""Run with an unused test project path outside the installation. Windows Office required."""

import hashlib
import json
import re
import shutil
import subprocess
import sys
import urllib.request
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from fixture import make
from lxml import etree as E
from runner import respond

HERE = Path(__file__).resolve().parent
S = HERE.parent / "scripts"
PY = [sys.executable, "-B", "-X", "utf8"]


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(path):
    return path.read_text("utf8")


def load(path):
    return json.loads(read(path))


def review(project):
    server = subprocess.Popen(
        PY + [S / "ppt.py", project, "review", "01"],
        stdout=subprocess.PIPE,
        encoding="utf8",
    )
    try:
        url = re.search("http://[^ ]+", server.stdout.readline()).group()

        def req(path, body=None, headers=None):
            with urllib.request.urlopen(
                urllib.request.Request(url + path, data=body, headers=headers or {}),
                timeout=5,
            ) as res:
                return res.read()

        token = re.search("'X-Auth':'([^']+)'", req("/").decode()).group(1)
        key = json.loads(req("/list"))[0]["key"]
        thumb = req("/thumb/" + key)
        assert len(thumb) > 100
        for action in ["pending", "replace", "delete", "reset", "keep"]:
            req(
                "/" + action + "/" + key,
                thumb if action == "replace" else b"",
                {"X-Auth": token},
            )
            if action == "replace":
                assert req("/new/" + key)
            assert json.loads(req("/list"))[0]["decision"].get("action") == (
                None if action == "reset" else action
            )
    finally:
        server.terminate()
        server.wait()


def test(base, other=None):
    assert __debug__
    base = base.resolve()
    base.mkdir(parents=True)
    project = base / "课程 工程"
    out = base / "指定 输出"
    w = project / "work/ppt-to-word"
    src = base / "输入 文件"
    sub = src / "小节"
    sub.mkdir(parents=True)
    make(src / "单元 2.pptx", 13)
    shutil.copyfile(HERE / "example.pptx", src / "单元 10.pptx")
    make(sub / "图 表.pptx")
    (src / "~$临时.pptx").write_bytes(b"")
    extra = (other or base).resolve() / "独立 样例.pptx"
    make(extra)
    initial = {p: digest(p) for p in [*src.rglob("*.pptx"), extra]}

    def call(script, *args, bad=False):
        res = subprocess.run(
            PY + [S / script, *args], cwd=base, capture_output=True, encoding="utf8"
        )
        assert bool(res.returncode) == bad, (args, res.stdout, res.stderr)
        return res.stdout

    def pipe(step, *args, **kw):
        return call("pipeline.py", step, project, *args, **kw)

    def packet(*args, **kw):
        return call("ppt.py", project, *args, **kw)

    old = base / "旧工程"
    old.mkdir()
    marker = old / "course.json"
    marker.write_text("{}", "utf8")
    call("pipeline.py", "prepare", old, src, bad=True)
    assert list(old.iterdir()) == [marker] and read(marker) == "{}"
    pipe("prepare", src, extra, extra, "--output", out)
    course = load(w / "course.json")
    assert len(course) == 4 and course["01"]["original"].endswith("2.pptx")
    job = w / "jobs/01"
    idx = load(job / "index.json")
    assert list(idx["packs"]) == ["001-006", "007-013"]
    keys = ["01/" + k for k in idx["packs"]]
    p, q = [job / "packs" / k for k in idx["packs"]]

    def claim(who):
        packet("claim", "01", who)

    with ThreadPoolExecutor(2) as pool:
        list(pool.map(claim, ["A", "B"]))
    owner = read(p / "owner.txt")
    assert {owner, read(q / "owner.txt")} == {"A", "B"}
    packet("copy", keys[0], owner)
    packet("release", keys[0], owner)
    packet("claim", keys[0], owner)
    packet("submit", keys[0], "wrong", bad=True)
    pipe("build", bad=True)
    answer = read(p / "answer.md").replace("?", "@")
    sample = base / "sample.md"
    sample.write_text(answer.split("@002")[0], "utf8")
    packet("sample", "01", "1", sample)
    assert (w / "samples/01-1.docx").exists() and not (p / "done.json").exists()
    for wrong in (
        answer.replace("T001-2", ""),
        answer + "T001-2\n",
        answer.replace("@", "?"),
        answer.replace("@001", "@002"),
        answer.replace("9.1", "30"),
        answer.replace("P003-3", "P004-3"),
    ):
        (p / "answer.md").write_text(wrong, "utf8")
        packet("check", keys[0], bad=True)
    for token, folder in zip(keys, [p, q]):
        source = answer if folder == p else read(folder / "answer.md").replace("?", "@")
        (folder / "answer.md").write_text(source, "utf8")
        (folder / "notes.md").write_text("自动测试，未看图", "utf8")
        packet("submit", token, read(folder / "owner.txt"))
        if folder == p:
            packet("draft", "01")
    packet("build", "01", "001-006")
    saved = digest(p / "done.json")
    pipe("prepare", src, extra)
    assert digest(p / "done.json") == saved
    packet("reopen", keys[0], "wrong", bad=True)
    packet("reopen", keys[0], owner)
    packet("submit", keys[0], owner)
    print(
        "PASS concurrency, sample, page/object checks, preview, resume, reopen",
        flush=True,
    )
    b = "02/001-003"
    pipe("stage", "--only", b, "--worker", "B")
    pipe("stage", "--only", b, bad=True)
    j = project / "workers/ppt-to-word/agent_02_001-003"
    respond(j)
    for f in [j / "input/overview.jpg", j / "output/notes.md"]:
        raw = f.read_bytes()
        f.write_bytes(b"bad")
        pipe("collect", "--only", b, bad=True)
        f.write_bytes(raw)
    extra_file = j / "output/extra"
    extra_file.touch()
    pipe("collect", "--only", b, bad=True)
    extra_file.unlink()
    pipe("collect", "--only", b)
    pipe("collect", "--only", b, bad=True)
    runner = HERE / "runner.py"
    pipe("repair", "--only", b, "--reason", "重新核对", "--runner", runner)
    assert (j.parent / (j.name + "_r1") / "input/previous.md").exists()
    failure = base / "interrupt.py"
    failure.write_text("raise SystemExit(1)", "utf8")
    pipe("repair", "--only", b, "--reason", "模拟中断", "--runner", failure, bad=True)
    assert "unknown" in pipe("status")
    pipe("run", "--runner", runner, bad=True)
    pipe(
        "resolve",
        "--only",
        b,
        "--confirmed",
        "stopped",
        "--reason",
        "确认测试进程退出",
    )
    pipe("repair", "--only", b, "--reason", "恢复", "--runner", runner)
    pipe("run", "--parallel", "2", "--runner", runner)
    assert "collected" in pipe("status")
    pipe("build")
    pipe("verify")
    review(project)
    stats = load(w / "work/audit.json")["counts"]
    assert (
        stats["slides"] == stats["checked_pages"] == 22
        and stats["local"] == 2
        and stats["distinct_handoffs"] == 3
    )
    for doc in out.glob("*.docx"):
        with zipfile.ZipFile(doc) as z:
            assert z.testzip() is None
            tree = E.fromstring(z.read("word/document.xml"))
            text = "".join(tree.itertext())
            for word in [
                "示例一",
                "H2O",
                "± 0.1",
                "x+y=5",
                "−2.5 °C",
                "样本 A",
                "示例三",
            ]:
                assert word in text, word
            for tag in ["oMath", "tbl", "drawing", "gridSpan"]:
                assert len(tree.findall(".//{*}" + tag)) == 1, tag
            xml = z.read("word/document.xml")
            for val in [b"subscript", b"superscript", b"D00000", b"DAF1F1"]:
                assert val in xml
            with zipfile.ZipFile(HERE / "example.pptx") as source:
                assert source.read("ppt/media/bars.png") in [
                    z.read(n) for n in z.namelist() if n.startswith("word/media/")
                ]
    print(
        "PASS handoff, concurrent adapter, return validation, repair, review UI API, DOCX",
        stats,
        flush=True,
    )
    assert initial == {p: digest(p) for p in initial}
    for f in [
        p / "notes.md",
        job / "source.pptx",
        job / "assets/003-3.png",
        job / "index.json",
        next(out.glob("*.docx")),
    ]:
        raw = f.read_bytes()
        f.write_bytes(raw + b"x")
        pipe("verify", bad=True)
        if f.suffix == ".docx":
            pipe("build", bad=True)
            assert f.read_bytes() == raw + b"x"
        f.write_bytes(raw)
    assert initial == {p: digest(p) for p in initial}
    pipe("verify")
    print("PASS tamper detection, output protection and original hashes", flush=True)
    print(base)


if __name__ == "__main__":
    test(*map(Path, sys.argv[1:]))
