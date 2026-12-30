"""No third-party imports required to diagnose an installation."""

import importlib
import os
import shutil
import sys
from pathlib import Path


def stylesheet():
    if os.getenv("MML2OMML_XSL"):
        path = Path(os.environ["MML2OMML_XSL"]).expanduser()
        if path.is_file():
            return path.resolve()
        raise ValueError("MML2OMML_XSL 指向的文件不存在")
    roots = [
        Path(os.environ[key]) / "Microsoft Office"
        for key in ("ProgramFiles", "ProgramFiles(x86)", "ProgramW6432")
        if os.getenv(key)
    ]
    if sys.platform == "win32":
        import winreg

        for exe in ("WINWORD.EXE", "POWERPNT.EXE"):
            try:
                with winreg.OpenKey(
                    winreg.HKEY_LOCAL_MACHINE,
                    r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths" + "\\" + exe,
                ) as key:
                    roots.insert(
                        0, Path(winreg.QueryValue(key, None).strip('"')).parent
                    )
            except OSError:
                pass
    for root in roots:
        for pattern in (
            "MML2OMML.XSL",
            "root/Office*/MML2OMML.XSL",
            "Office*/MML2OMML.XSL",
        ):
            for path in sorted(root.glob(pattern), reverse=True):
                if path.is_file():
                    return path
    raise ValueError("未找到 Office MML2OMML.XSL，可设置 MML2OMML_XSL 指向本机授权副本")


def office(app):
    if sys.platform != "win32" or not shutil.which("powershell.exe"):
        return False
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, app + ".Application\\CLSID"):
            return True
    except OSError:
        return False


def check(verbose=False):
    if sys.version_info < (3, 10):
        raise ValueError("请使用 Python 3.10 或更新版")
    if verbose:
        print("Python", sys.version.split()[0], sys.executable)
    missing = []
    for module, name, minimum in [
        ("lxml.etree", "lxml", (5, 0)),
        ("PIL.Image", "Pillow", (10, 1)),
        ("docx", "python-docx", (1, 1)),
    ]:
        try:
            importlib.import_module(module)
            from importlib.metadata import version

            v = version(name)
            if tuple(map(int, v.split(".")[:2])) < minimum:
                missing.append(name)
            if verbose:
                print(name, v)
        except (ImportError, OSError, ValueError):
            missing.append(name)
    if verbose:
        for app in ["PowerPoint", "Word"]:
            print(
                app,
                "已注册，仍需实际运行验证"
                if office(app)
                else "未检测到可用的 Windows COM 或 Windows PowerShell",
            )
        try:
            importlib.import_module("latex2mathml.converter")

            print("latex2mathml 可导入")
        except ImportError:
            print("缺少可选 latex2mathml，无法转写 LaTeX")
        try:
            print("XSL", stylesheet())
        except ValueError as e:
            print(e)
    if missing:
        raise ValueError(
            "缺失或版本不满足 "
            + str(missing)
            + '，请使用当前 Python -m pip install -r "'
            + str(Path(__file__).with_name("requirements.txt"))
            + '"'
        )


if __name__ == "__main__":
    try:
        check(True)
    except ValueError as e:
        sys.exit(str(e))
