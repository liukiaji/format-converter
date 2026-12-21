# -*- coding: utf-8 -*-
"""
万能格式转换插件 · 命令行包装
---------------------------------
作用：自动定位本机转换引擎（插件自带的 app/engine.py、app/pdftools.py，
或环境变量 FC_ROOT 指定的目录，或常见的安装目录 D:\\格式转换工具），
并用“安装了转换依赖”的 Python 解释器执行，参数原样透传给引擎。

用法示例：
    python fc.py "D:\\资料\\报告.docx" -t pdf --json
    python fc.py "D:\\资料\\报告.docx" --list --json
    python fc.py "D:\\音乐\\a.wav" -t mp3 --quality high --json
    python fc.py tools                                        列出全部 PDF 工具
    python fc.py tool merge a.pdf b.pdf -o 合并.pdf --json      PDF 工具（合并/拆分/水印/加密…）
    python fc.py tool watermark a.pdf --opt text=内部资料 --opt opacity=0.25 --json
    python fc.py tool bates a.pdf --opt prefix=ABC- --opt digits=5 --json

环境变量：
    FC_ROOT     指定程序根目录（应包含 app/engine.py）
    FC_PYTHON   指定用于运行的 python.exe（需已安装 requirements.txt 中的依赖）
"""
import glob
import os
import shutil
import subprocess
import sys
from pathlib import Path

ENGINE_REL = Path("app") / "engine.py"
TOOLS_REL = Path("app") / "pdftools.py"
DEFAULT_ROOT = Path(r"D:\格式转换工具")
_DEPS_CODE = "import pymupdf, PIL, docx, openpyxl, win32com.client, pypandoc, imageio_ffmpeg"


def find_root():
    env_root = os.environ.get("FC_ROOT")
    if env_root and (Path(env_root) / ENGINE_REL).is_file():
        return Path(env_root)
    here = Path(__file__).resolve()
    # 1) 插件目录内自带 app/（GitHub 发行版即此结构）
    for p in here.parents:
        if (p / ENGINE_REL).is_file():
            return p
    # 2) 本机常见安装位置
    home = Path(os.environ.get("USERPROFILE") or str(Path.home()))
    cands = [
        DEFAULT_ROOT,
        home / "格式转换工具",
        home / "format-converter",
        Path(os.environ.get("LOCALAPPDATA") or (home / "AppData" / "Local")) / "FormatConverter",
    ]
    for cand in cands:
        if (cand / ENGINE_REL).is_file():
            return cand
    return None


def has_deps(exe):
    try:
        r = subprocess.run([str(exe), "-c", _DEPS_CODE], capture_output=True, timeout=60)
        return r.returncode == 0
    except Exception:
        return False


def _python_candidates(root=None):
    """按优先级列出可能装好依赖的 Python 解释器路径。"""
    out = []
    env_py = os.environ.get("FC_PYTHON")
    if env_py:
        out.append(env_py)
    out.append(sys.executable)
    home = Path(os.environ.get("USERPROFILE") or str(Path.home()))
    if root is not None:
        out += [str(root / ".venv" / "Scripts" / "python.exe"), str(root / ".venv" / "bin" / "python")]
    out += [
        str(home / ".workbuddy" / "binaries" / "python" / "envs" / "default" / "Scripts" / "python.exe"),
    ]
    # WorkBuddy 自带 Python 的其他版本
    for pat in (
        str(home / ".workbuddy" / "binaries" / "python" / "envs" / "*" / "Scripts" / "python.exe"),
        str(home / ".workbuddy" / "binaries" / "python" / "versions" / "*" / "python.exe"),
    ):
        out += sorted(glob.glob(pat), reverse=True)
    for name in ("python", "python3", "python3.13", "python3.12", "python3.11"):
        w = shutil.which(name)
        if w:
            out.append(w)
    # Windows 官方安装包默认目录
    local = os.environ.get("LOCALAPPDATA") or str(home / "AppData" / "Local")
    for pat in (os.path.join(local, "Programs", "Python", "Python3*", "python.exe"),):
        out += sorted(glob.glob(pat), reverse=True)
    seen = set()
    uniq = []
    for p in out:
        if p and p not in seen:
            seen.add(p)
            uniq.append(p)
    return uniq


def pick_python(root=None):
    for c in _python_candidates(root):
        if os.path.isfile(c) and has_deps(c):
            return c
    return None


def main(argv=None):
    args = list(sys.argv[1:] if argv is None else argv)
    root = find_root()
    if root is None:
        print(
            "未找到转换引擎：请确认插件目录或 D:\\格式转换工具 下存在 app\\engine.py（目录可能被移动或删除）。\n"
            "如果是通过 GitHub 安装的，请先在仓库根目录运行 install.bat 安装依赖与程序。",
            file=sys.stderr,
        )
        return 2
    script = root / ENGINE_REL
    if args and args[0] == "tool":
        script = root / TOOLS_REL
        args = args[1:]
    elif args and args[0] in ("tools", "--tools"):
        script = root / TOOLS_REL
        args = ["list"]
    if not script.is_file():
        print(f"未找到程序文件：{script}", file=sys.stderr)
        return 2
    py = pick_python(root)
    if py is None:
        print(
            "未找到安装好依赖的 Python 环境：请先在程序目录双击 install.bat 安装依赖，"
            "或设置环境变量 FC_PYTHON 指向装有 requirements.txt 依赖的 python.exe。",
            file=sys.stderr,
        )
        return 2
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    env["FC_ROOT"] = str(root)
    env["PATH"] = str(Path(py).parent) + os.pathsep + env.get("PATH", "")
    try:
        r = subprocess.run([py, str(script), *args], env=env)
        return r.returncode
    except Exception as e:  # pragma: no cover
        print(f"调用转换引擎失败：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
