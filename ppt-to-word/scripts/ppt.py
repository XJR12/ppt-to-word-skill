"""Shared-folder packet operations. Use the project as first argument."""

import sys
from pathlib import Path

from doctor import check
from pipeline import validate, workspace


def main():
    check()
    from recipe import data, parse, read, require

    import work

    require(len(sys.argv) >= 2, "ppt.py PROJECT status")
    w = workspace(Path(sys.argv[1]))
    validate(w)
    args = sys.argv[2:]
    if args and args[0] == "sample":
        require(len(args) == 4, "sample 课件号 页号列表 独立答卷.md")
        from render import render

        _, k, nums, answer = args
        require(k.isdigit(), "请用完整课件号")
        job = w / "jobs" / k
        idx = data(job / "index.json")
        work.verified(job, idx)
        numbers = [f"{int(v):03}" for v in nums.split(",")]
        require(numbers == sorted(set(numbers)), "样稿页号应递增")
        pages = parse(job, idx, numbers, read(Path(answer)))
        require(not any(pg["focus"] for pg in pages), "样稿请保持页序")
        dest = w / "samples" / (k + "-" + nums + ".docx")
        require(not dest.exists(), "样稿已存在")
        render(job, idx, pages, dest)
        print(dest)
    else:
        work.main(w, args)


if __name__ == "__main__":
    try:
        main()
    except (Exception, KeyboardInterrupt) as e:
        sys.exit("停止 " + str(e))
