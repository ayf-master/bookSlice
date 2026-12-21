"""slicer 测试：区间合并 / sectPr 保留 / 表格 / 图片 / 空选区。"""
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from services import docx_parser, slicer, test_gen

FIXTURES = Path(__file__).resolve().parent.parent / "out"


@pytest.fixture(scope="module", autouse=True)
def fixtures():
    FIXTURES.mkdir(exist_ok=True)
    std = FIXTURES / "book.docx"
    if not std.exists():
        std = test_gen.make_test_book(std)


def _chapter_ranges(tree, *titles) -> list[tuple[int, int]]:
    """按标题取章节区间。"""
    result = []

    def walk(nodes):
        for n in nodes:
            if n["title"] in titles:
                result.append((n["start"], n["end"]))
            walk(n["children"])

    walk(tree)
    return result


def test_merge_ranges():
    assert slicer.merge_ranges([(5, 10), (8, 12), (0, 2)]) == [(0, 2), (5, 12)]
    assert slicer.merge_ranges([(3, 3), (1, 5)]) == [(1, 5)]
    assert slicer.merge_ranges([]) == []


def test_slice_empty_raises():
    with pytest.raises(ValueError):
        slicer.slice_docx(FIXTURES / "book.docx", [], "nope.docx")


def test_slice_chapter1(tmp_path):
    tree = docx_parser.parse_docx(FIXTURES / "book.docx")
    ranges = _chapter_ranges(tree["chapters"], "第 1 章 概述")
    dst = tmp_path / "ch1.docx"
    slicer.slice_docx(FIXTURES / "book.docx", ranges, dst)

    out = Document(dst)
    texts = [p.text for p in out.paragraphs]
    assert texts[0] == "第 1 章 概述"          # 首段是章节标题
    assert any("1.3 数据" == t for t in texts)  # 含子节
    assert all("第 2 章 原理" != t for t in texts)  # 不含后续章
    assert len(out.tables) == 1                # 表格完整
    assert out.tables[0].cell(0, 0).text == "r0c0"  # 表格内容完整
    assert len(out.sections) >= 1              # sectPr 未丢
    # 图片 part 仍在
    assert any("image" in part.partname for part in out.part.related_parts.values())


def test_slice_chapter2_no_pictures(tmp_path):
    tree = docx_parser.parse_docx(FIXTURES / "book.docx")
    ranges = _chapter_ranges(tree["chapters"], "第 2 章 原理")
    dst = tmp_path / "ch2.docx"
    slicer.slice_docx(FIXTURES / "book.docx", ranges, dst)
    out = Document(dst)
    texts = [p.text for p in out.paragraphs]
    assert texts[0] == "第 2 章 原理"
    assert any("2.2 原理二" == t for t in texts)
    # 2.2 有分页符后的段落，切片后仍在
    assert any("原理二正文第二段" in t for t in texts)


def test_slice_multi_chapters_merged(tmp_path):
    tree = docx_parser.parse_docx(FIXTURES / "book.docx")
    ranges = _chapter_ranges(tree["chapters"], "第 1 章 概述", "第 3 章 结论")
    dst = tmp_path / "multi.docx"
    slicer.slice_docx(FIXTURES / "book.docx", ranges, dst)
    out = Document(dst)
    texts = [p.text for p in out.paragraphs]
    assert texts[0] == "第 1 章 概述"
    assert any("第 3 章 结论" == t for t in texts)
    assert all("第 2 章 原理" != t for t in texts)


def test_slice_subsection(tmp_path):
    tree = docx_parser.parse_docx(FIXTURES / "book.docx")
    ranges = _chapter_ranges(tree["chapters"], "1.2 方法")
    dst = tmp_path / "sec.docx"
    slicer.slice_docx(FIXTURES / "book.docx", ranges, dst)
    out = Document(dst)
    texts = [p.text for p in out.paragraphs]
    assert texts[0] == "1.2 方法"
    assert len(out.tables) == 1
    assert all("1.1 背景" != t for t in texts)


def test_slice_ends_with_table_gets_trailing_para(tmp_path):
    """切片内容以表格结尾时必须补空段落（OOXML 约束）。"""
    src = tmp_path / "tbl_end.docx"
    doc = Document()
    doc.add_heading("章A", 1)
    doc.add_paragraph("正文")
    t = doc.add_table(rows=2, cols=2)
    for i in range(2):
        for j in range(2):
            t.cell(i, j).text = f"c{i}{j}"
    doc.save(src)

    # 全局段落序号：0=章A, 1=正文, 2..5=表格内 4 个 cell 段落
    dst = tmp_path / "tbl_end_out.docx"
    slicer.slice_docx(src, [(0, 6)], dst)
    out = Document(dst)
    body = out.element.body
    content = [e for e in body.iterchildren() if e.tag != qn("w:sectPr")]
    assert content[-1].tag == qn("w:p")  # 补了空段落
    assert content[-2].tag == qn("w:tbl")


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
