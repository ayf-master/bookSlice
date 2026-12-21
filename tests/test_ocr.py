"""扫描版 PDF 的 OCR 支持测试（Windows 自带 OCR / WinRT）。

非 Windows 或 OCR 不可用时全部跳过（OCR 是 Windows 专属能力）。
fixture：book_ocr.pdf —— 封面 3 页无页码 + 目录 2 页 + 正文 8 页（页脚 1-8）。
"""
import sys
from pathlib import Path

import pytest
import fitz

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from services import pdf_ocr, test_gen

FIXTURES = Path(__file__).resolve().parent.parent / "out"

pytestmark = pytest.mark.skipif(
    not pdf_ocr.OCR_AVAILABLE,
    reason="WinRT OCR 不可用（非 Windows 或未安装 winrt 包）",
)


@pytest.fixture(scope="module", autouse=True)
def fixtures():
    FIXTURES.mkdir(exist_ok=True)
    if not (FIXTURES / "book_ocr.pdf").exists():
        test_gen.make_pdf_ocr_book(FIXTURES / "book_ocr.pdf")


def _open():
    return fitz.open(FIXTURES / "book_ocr.pdf")


def test_ocr_available():
    assert pdf_ocr.OCR_AVAILABLE


def test_build_page_map():
    with _open() as doc:
        table = pdf_ocr.build_page_map(doc)
    assert table is not None
    # 正文偏移 = 4（物理页 5 = 书内 1）；前 3 页无页码也不破坏映射
    assert table[4] == 0  # 物理页 5（0-based 4）→ 书内 1
    assert table[5] == 1
    assert table[12] == 8


def test_find_toc_cross_page():
    with _open() as doc:
        toc = pdf_ocr.find_toc(doc)
    assert toc is not None
    assert len(toc) == 6  # Chapter1+1.1+1.2 + Chapter2+2.1+2.2（跨 2 页目录）
    lvl1 = [(t, p) for l, t, p in toc if l == 1]
    assert lvl1 == [("Overview", 1), ("Deep", 5)]


def test_build_ocr_tree():
    with _open() as doc:
        tree = pdf_ocr.build_ocr_tree(doc, "OCR Test Book")
    assert tree is not None
    assert tree["mode"] == "styles"
    assert tree["ocr"] is True
    chapters = tree["chapters"]
    assert [c["title"] for c in chapters] == ["Overview", "Deep"]
    # 物理页区间（0-based 半开）：正文第一页 0-based 5，第一章 [5, 9)、第二章 [9, 13)
    assert chapters[0]["start"] == 5 and chapters[0]["end"] == 9
    assert chapters[1]["start"] == 9 and chapters[1]["end"] == 13
    # 子节
    c1 = chapters[0]["children"]
    assert [s["title"] for s in c1] == ["Background", "Method"]
    assert c1[0]["start"] == 5 and c1[0]["end"] == 7
    assert c1[1]["start"] == 7 and c1[1]["end"] == 9


def test_export_ocr_text_decompacts():
    with _open() as doc:
        text = pdf_ocr.export_ocr_text(doc, [(5, 7)])
    # OCR 可能把 "Body" 识别成 "B0dy"，用小写宽松断言
    assert "page 1" in text.lower() or "page 2" in text.lower()


def test_export_ocr_markdown():
    with _open() as doc:
        md = pdf_ocr.export_ocr_markdown(doc, [(5, 6)])
    assert "# 第 6 页" in md
    assert "page 1" in md.lower()  # "Body" 可能被 OCR 成 "B0dy"


def test_decompact():
    assert pdf_ocr._decompact("当 今 社 会 ， 数 据 体 现") == "当今社会，数据体现"
    assert pdf_ocr._decompact("Python 程序设计") == "Python 程序设计"  # 英文保留


def test_parse_pdf_ocr_integration():
    """parse_pdf 对"扫描版 + OCR 可用"应返回 OCR 树（合成书带文本不触发，
    直接验证 build_ocr_tree 分支的返回形态与 parse_pdf 的字段一致性）。"""
    with _open() as doc:
        tree = pdf_ocr.build_ocr_tree(doc, "测试")
        page_count = doc.page_count
    assert tree["scanned"] is True
    assert tree["total_pages"] == page_count
