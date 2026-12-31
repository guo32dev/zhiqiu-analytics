# -*- coding: utf-8 -*-
"""打免 Python 的单文件 exe（PyInstaller onefile）。

用法（项目根目录运行）：
  python tools\\build_exe.py
产物：
  dist\\经营分析Agent.exe        （单文件，双击即用，自动开浏览器）
  release\\exe\\经营分析Agent.exe （拷贝一份到发布目录）
说明：
  - 内置干净的 data/（演示数据 + 模板），不带 data/single 本地记录 / 备份 / 报告；
  - web/（含离线 ECharts）和 eval/（评测报告）打进 exe；
  - 首次运行会把 data/ 复制到 exe 旁边，并在 exe 旁创建「我的表格」文件夹；
  - 需要先安装：pip install pyinstaller openpyxl xlrd
"""
import os
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BUILD = os.path.join(ROOT, "build")
STAGE_DATA = os.path.join(BUILD, "stage_data")
OUT_NAME = "经营分析Agent"


def stage_data():
    src = os.path.join(ROOT, "data")
    if os.path.isdir(STAGE_DATA):
        shutil.rmtree(STAGE_DATA)
    os.makedirs(STAGE_DATA, exist_ok=True)
    skip_files = {"import_report.md", "gen_data.py"}
    for fn in os.listdir(src):
        full = os.path.join(src, fn)
        if os.path.isfile(full) and fn not in skip_files:
            shutil.copy2(full, os.path.join(STAGE_DATA, fn))
        elif os.path.isdir(full) and fn in ("template",):
            shutil.copytree(full, os.path.join(STAGE_DATA, fn),
                            ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))


def main():
    try:
        import PyInstaller  # noqa: F401
    except ImportError:
        print("未安装 PyInstaller，请先执行：python -m pip install pyinstaller")
        sys.exit(1)
    stage_data()
    os.chdir(ROOT)
    sep = ";" if os.name == "nt" else ":"
    args = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onefile",
        "--name", OUT_NAME,
        "--add-data", f"web{sep}web",
        "--add-data", f"eval{sep}eval",
        "--add-data", f"{STAGE_DATA}{sep}data",
        "--hidden-import", "xlrd",
        "--hidden-import", "openpyxl",
        "--collect-submodules", "openpyxl",
        "--collect-submodules", "xlrd",
        "app.py",
    ]
    print("开始打包 exe（约 1~3 分钟）...")
    subprocess.run(args, check=True)
    src = os.path.join(ROOT, "dist", OUT_NAME + (".exe" if os.name == "nt" else ""))
    rel_dir = os.path.join(ROOT, "release", "exe")
    os.makedirs(rel_dir, exist_ok=True)
    dst = os.path.join(rel_dir, os.path.basename(src))
    shutil.copy2(src, dst)
    print("打包完成：", src)
    print("已复制到：", dst, f"({os.path.getsize(dst) / 1024 / 1024:.1f} MB)")


if __name__ == "__main__":
    main()
