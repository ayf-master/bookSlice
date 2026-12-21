"""text_exporter 测试。"""
import sys
from pathlib import Path

import pytest
from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from services import docx_parser, test_gen
from services import text_exporter as te

FIXTURES = Path(__file__).resolve().parent.parent / "out"


@pytest.fixture(scope="module", autouse=True)
def fixtures():
    FIXTURES.mkdir(exist_ok=True)
    std = FIXTURES / "book.docx"
    if not std.exists():
        std = test_gen.make_test_book(std)


def _ch1_ranges() -> list[tuple[int, int]]:
    tree = docx_parser.parse_docx(FIXTURES / "book.docx")

    def find(nodes, title):
        for n in nodes:
            if n["title"] == title:
                return (n["start"], n["end"])
            r = find(n["children"], title)
            if r:
                return r
        return None

    return [find(tree["chapters"], "第 1 章 概述")]


def test_export_txt_chapter1():
    txt = te.export_txt(FIXTURES / "book.docx", _ch1_ranges())
    assert "第 1 章 概述" in txt
    assert "1.3 数据" in txt
    assert "r0c0" in txt  # 表格 cell 文本也提取
    assert "图片之后的正文段落" in txt
    assert "第 2 章 原理" not in txt
    assert "第 3 章 结论" not in txt
    # 标题段前有空行（"1.3 数据" 不在文件开头）
    assert "\n\n1.3 数据" in txt


def test_export_markdown_chapter1():
    md = te.export_markdown(FIXTURES / "book.docx", _ch1_ranges())
    assert "# 第 1 章 概述" in md
    assert "## 1.1 背景" in md
    assert "## 1.3 数据" in md
    # md 表格
    assert "| r0c0 | r0c1 | r0c2 |" in md
    assert "|" + "---|" * 3 in md
    assert "第 2 章 原理" not in md


def test_export_empty_ranges():
    assert te.export_txt(FIXTURES / "book.docx", []) == ""
    assert te.export_markdown(FIXTURES / "book.docx", []) == ""


def test_export_txt_from_document_object():
    doc = Document(FIXTURES / "book.docx")
    txt = te.export_txt(doc, _ch1_ranges())
    assert "第 1 章 概述" in txt


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
