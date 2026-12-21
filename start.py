#!/usr/bin/env python3
"""bookSlice 本地启动器。

优先复用当前 Python 环境；缺少依赖时自动创建 .venv 并安装 requirements.txt。
启动后自动打开浏览器，默认只监听本机 127.0.0.1。
"""
from __future__ import annotations

import argparse
import hashlib
import importlib.util
import os
import socket
import subprocess
import sys
import threading
import time
import webbrowser
from pathlib import Path

ROOT = Path(__file__).resolve().parent
VENV_DIR = ROOT / ".venv"
REQUIREMENTS = ROOT / "requirements.txt"
CORE_MODULES = ("flask", "docx", "fitz", "psutil")


def _has_core_dependencies() -> bool:
    return all(importlib.util.find_spec(name) is not None for name in CORE_MODULES)


def _venv_python() -> Path:
    if os.name == "nt":
        return VENV_DIR / "Scripts" / "python.exe"
    return VENV_DIR / "bin" / "python"


def _requirements_hash() -> str:
    return hashlib.sha256(REQUIREMENTS.read_bytes()).hexdigest()


def _venv_has_dependencies(python_exe: Path) -> bool:
    if not python_exe.exists():
        return False
    code = (
        "import importlib.util as u; "
        "raise SystemExit(0 if all(u.find_spec(m) for m in "
        + repr(CORE_MODULES)
        + ") else 1)"
    )
    return subprocess.call(
        [str(python_exe), "-c", code],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    ) == 0


def _prepare_venv() -> Path:
    python_exe = _venv_python()
    marker = VENV_DIR / ".requirements.sha256"
    current_hash = _requirements_hash()
    installed_hash = marker.read_text(encoding="utf-8").strip() if marker.exists() else ""

    if not python_exe.exists():
        print(f"[bookSlice] 正在创建虚拟环境：{VENV_DIR}")
        subprocess.check_call([sys.executable, "-m", "venv", str(VENV_DIR)])

    if installed_hash != current_hash or not _venv_has_dependencies(python_exe):
        print("[bookSlice] 正在安装依赖（仅首次或 requirements.txt 变化时执行）…")
        subprocess.check_call([str(python_exe), "-m", "pip", "install", "--upgrade", "pip"])
        subprocess.check_call(
            [str(python_exe), "-m", "pip", "install", "-r", str(REQUIREMENTS)]
        )
        marker.write_text(current_hash, encoding="utf-8")
    return python_exe


def _port_available(host: str, port: int) -> bool:
    bind_host = "" if host in {"0.0.0.0", "::"} else host
    family = socket.AF_INET6 if ":" in bind_host else socket.AF_INET
    with socket.socket(family, socket.SOCK_STREAM) as sock:
        try:
            sock.bind((bind_host, port))
            return True
        except OSError:
            return False


def _open_browser_later(url: str) -> None:
    def worker() -> None:
        time.sleep(0.8)
        try:
            webbrowser.open(url)
        except Exception:
            pass

    threading.Thread(target=worker, daemon=True).start()


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="启动 bookSlice 本地电子书切片工具",
    )
    parser.add_argument("--host", default="127.0.0.1", help="监听地址，默认 127.0.0.1")
    parser.add_argument("--port", type=int, default=5000, help="监听端口，默认 5000")
    parser.add_argument("--no-browser", action="store_true", help="启动后不自动打开浏览器")
    parser.add_argument("--threads", type=int, default=4, help="Waitress 工作线程数")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)

    if not _has_core_dependencies():
        if os.environ.get("BOOKSLICE_BOOTSTRAPPED") == "1":
            print("[bookSlice] 虚拟环境依赖安装失败，请查看上面的 pip 输出。", file=sys.stderr)
            return 1
        try:
            python_exe = _prepare_venv()
        except (OSError, subprocess.CalledProcessError) as exc:
            print(f"[bookSlice] 自动准备依赖失败：{exc}", file=sys.stderr)
            print("请手动执行：python -m pip install -r requirements.txt", file=sys.stderr)
            return 1
        env = os.environ.copy()
        env["BOOKSLICE_BOOTSTRAPPED"] = "1"
        return subprocess.call(
            [str(python_exe), str(Path(__file__).resolve()), *(argv or sys.argv[1:])],
            env=env,
        )

    if not _port_available(args.host, args.port):
        print(
            f"[bookSlice] 端口 {args.port} 已被占用。可改用："
            f"python start.py --port {args.port + 1}",
            file=sys.stderr,
        )
        return 2

    sys.path.insert(0, str(ROOT))
    from app import app  # noqa: PLC0415

    display_host = "127.0.0.1" if args.host in {"0.0.0.0", "::"} else args.host
    url = f"http://{display_host}:{args.port}"
    print("=" * 58)
    print("bookSlice 已启动")
    print(f"访问地址：{url}")
    print("文件只在本机处理；按 Ctrl+C 停止服务")
    print("=" * 58)
    if not args.no_browser:
        _open_browser_later(url)

    try:
        from waitress import serve  # noqa: PLC0415
    except ImportError:
        app.run(
            host=args.host, port=args.port, debug=False,
            threaded=True, use_reloader=False,
        )
    else:
        serve(app, host=args.host, port=args.port, threads=max(1, args.threads))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
