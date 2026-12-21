"""独立子进程：Word COM 把 docx 导出为 PDF。

用法：python render_worker.py <src.docx> <dst.pdf>

原则：
- DispatchEx 强制新实例，绝不绑定用户已打开的 Word（GetActiveObject）
- DisplayAlerts=0 + ConfirmConversions=False 压制模态对话框
- 兜底 kill 只针对本次启动后出现的 WINWORD 进程（按 pid 过滤），绝不全杀
"""
import gc
import sys

import psutil
import pythoncom
import win32com.client


def _word_pids() -> set[int]:
    return {p.info["pid"] for p in psutil.process_iter(["pid", "name"])
            if p.info["name"] and p.info["name"].lower() == "winword.exe"}


def main(src: str, dst: str) -> int:
    started = _word_pids()
    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        word.Options.ConfirmConversions = False
        doc = word.Documents.Open(
            str(src), ReadOnly=True, AddToRecentFiles=False,
            ConfirmConversions=False, Revert=True)
        doc.ExportAsFixedFormat(OutputFileName=str(dst), ExportFormat=17)  # 17 = wdFormatPDF
        return 0
    finally:
        for obj, closer in ((doc, lambda d: d.Close(SaveChanges=False)),
                            (word, lambda w: w.Quit())):
            try:
                if obj is not None:
                    closer(obj)
            except Exception:
                pass
        del doc, word
        gc.collect()
        # 兜底：只杀本次启动后出现的 WINWORD，绝不碰用户原有的
        for p in psutil.process_iter(["pid", "name"]):
            if (p.info["name"] and p.info["name"].lower() == "winword.exe"
                    and p.info["pid"] not in started):
                try:
                    p.kill()
                except Exception:
                    pass
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("用法: python render_worker.py <src.docx> <dst.pdf>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1], sys.argv[2]))
