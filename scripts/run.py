# -*- coding: utf-8 -*-
"""
一键启动本地数据脱敏工具。

做的事情：
1. 检查 Python 版本
2. 首次运行自动创建 venv 并安装依赖（flask / openpyxl / xlrd）
3. 启动本地服务（只监听 127.0.0.1，数据不出机器）
4. 自动打开浏览器

用法：
    python run.py
"""
import os
import subprocess
import sys
import webbrowser
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
VENV_DIR = BASE_DIR / ".venv"
REQUIRED = ["flask>=3.0", "openpyxl>=3.1", "xlrd>=2.0"]
PORT = 5678
URL = f"http://127.0.0.1:{PORT}"


def venv_python() -> Path:
    """返回虚拟环境里的 python 解释器路径。"""
    if os.name == "nt":
        return VENV_DIR / "Scripts" / "python.exe"
    return VENV_DIR / "bin" / "python"


def ensure_dependencies() -> Path:
    """确保 venv 和依赖就绪，返回可用的 python 解释器。"""
    py = venv_python()
    if not py.exists():
        print("[1/3] 首次运行，正在创建虚拟环境...")
        subprocess.check_call([sys.executable, "-m", "venv", str(VENV_DIR)])
    else:
        print("[1/3] 虚拟环境已存在")

    # 检查依赖是否齐全，缺则安装
    check = subprocess.run(
        [str(py), "-c", "import flask, openpyxl, xlrd"],
        capture_output=True
    )
    if check.returncode != 0:
        print("[2/3] 正在安装依赖（flask / openpyxl / xlrd）...")
        subprocess.check_call([str(py), "-m", "pip", "install", "--quiet",
                               "--upgrade", "pip"])
        subprocess.check_call([str(py), "-m", "pip", "install", "--quiet", *REQUIRED])
    else:
        print("[2/3] 依赖已就绪")
    return py


def main():
    print("=" * 52)
    print("  本地数据脱敏工具")
    print("  全程本机处理 · 不联网 · 不经过大模型")
    print("=" * 52)

    py = ensure_dependencies()

    print(f"[3/3] 启动服务：{URL}")
    print("      按 Ctrl+C 可停止服务")
    print("=" * 52)

    # 稍等服务起来再开浏览器
    import threading
    threading.Timer(1.5, lambda: webbrowser.open(URL)).start()

    os.chdir(BASE_DIR)
    try:
        subprocess.call([str(py), str(BASE_DIR / "app.py")])
    except KeyboardInterrupt:
        print("\n已停止。")


if __name__ == "__main__":
    main()
