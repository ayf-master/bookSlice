"""主进程侧渲染封装：subprocess 调 render_worker（Word COM）→ PyMuPDF 转 PNG。

COM 不进 Flask 进程：Word COM 必须运行在独立子进程主线程（STA 亲和），
Flask 请求线程随机轮转，直接在请求线程开 COM 会挂死/泄漏。
"""
import subprocess
import sys
import threading
from pathlib import Path

import fitz

from config import DPI, RENDER_TIMEOUT

# 不 import render_worker（其顶层导入 pywin32，未装时会导致主进程启动失败）
_WORKER = Path(__file__).resolve().parent / "render_worker.py"
_RENDER_LOCK = threading.Lock()


def _docx_to_pdf(src_docx: Path, dst_pdf: Path, timeout: int) -> None:
    with _RENDER_LOCK:  # 本地单用户，同时只跑一个渲染
        subprocess.run(
            [sys.executable, str(_WORKER), str(src_docx), str(dst_pdf)],
            timeout=timeout, check=True,
            capture_output=True, text=True)


def render_to_images(sliced_docx: Path, out_dir: Path,
                     dpi: int = DPI, timeout: int = RENDER_TIMEOUT) -> list[Path]:
    """切片 docx → PDF → PNG 列表。页码从 1 开始，天然对应章节页。"""
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / "slice.pdf"
    _docx_to_pdf(sliced_docx, pdf_path, timeout)
    pngs: list[Path] = []
    with fitz.open(pdf_path) as pdf:
        for i, page in enumerate(pdf):
            p = out_dir / f"p_{i + 1:04d}.png"
            page.get_pixmap(dpi=dpi).save(p)
            pngs.append(p)
    return pngs
