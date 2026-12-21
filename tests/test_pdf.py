"""PDF 支持测试：书签树 / 按页切片 / 文本导出 / 无书签降级 / 扫描版检测。"""
import sys
from pathlib import Path

import pytest
import fitz

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from services import pdf_tools, test_gen

FIXTURES = Path(__file__).resolve().parent.parent / "out"


@pytest.fixture(scope="module", autouse=True)
def fixtures():
    FIXTURES.mkdir(exist_ok=True)
    if not (FIXTURES / "book.pdf").exists():
        test_gen.make_test_pdf(FIXTURES / "book.pdf")
        test_gen.make_pdf_no_bookmarks(FIXTURES / "book_no_toc.pdf")
        test_gen.make_pdf_scanned(FIXTURES / "book_scanned.pdf")


def _chapters_ranges(tree, *titles):
    result = []

    def walk(nodes):
        for n in nodes:
            if n["title"] in titles:
                result.append((n["start"], n["end"]))
            walk(n["children"])

    walk(tree)
    return result


# ---------- 书签解析 ----------

def test_parse_bookmarks():
    result = pdf_tools.parse_pdf(FIXTURES / "book.pdf")
    assert result["mode"] == "styles"
    assert result["total_pages"] == 7
    assert not result["scanned"]
    chapters = result["chapters"]
    assert [c["title"] for c in chapters] == ["Chapter 1", "Chapter 2", "Chapter 3"]
    # 页码区间（0-based 半开）
    assert chapters[0]["start"] == 0 and chapters[0]["end"] == 3
    assert chapters[1]["start"] == 3 and chapters[1]["end"] == 5
    assert chapters[2]["start"] == 5 and chapters[2]["end"] == 7
    assert [c["title"] for c in chapters[0]["children"]] == ["Section 1.1", "Section 1.2"]
    assert chapters[0]["children"][0]["start"] == 1


def test_parse_no_bookmarks():
    result = pdf_tools.parse_pdf(FIXTURES / "book_no_toc.pdf")
    assert result["mode"] == "plain"
    assert result["total_pages"] == 4
    assert not result["scanned"]
    assert len(result["page_previews"]) == 4
    assert "Plain page 1" in result["page_previews"][0]


def test_parse_scanned():
    result = pdf_tools.parse_pdf(FIXTURES / "book_scanned.pdf")
    assert result["mode"] == "plain"
    assert result["scanned"] is True


# ---------- 切片 ----------

def test_slice_pdf_chapter1(tmp_path):
    tree = pdf_tools.parse_pdf(FIXTURES / "book.pdf")
    ranges = _chapters_ranges(tree["chapters"], "Chapter 1")
    dst = tmp_path / "ch1.pdf"
    pdf_tools.slice_pdf(FIXTURES / "book.pdf", ranges, dst)

    with fitz.open(dst) as out:
        assert out.page_count == 3
        texts = "".join(p.get_text() for p in out)
        assert "Section 1.1" in texts
        assert "Chapter 2" not in texts


def test_slice_pdf_multi_chapters(tmp_path):
    tree = pdf_tools.parse_pdf(FIXTURES / "book.pdf")
    ranges = _chapters_ranges(tree["chapters"], "Chapter 1", "Chapter 3")
    dst = tmp_path / "multi.pdf"
    pdf_tools.slice_pdf(FIXTURES / "book.pdf", ranges, dst)
    with fitz.open(dst) as out:
        assert out.page_count == 5
        texts = "".join(p.get_text() for p in out)
        assert "Chapter 3" in texts
        assert "Chapter 2" not in texts


def test_slice_pdf_empty_raises(tmp_path):
    with pytest.raises(ValueError):
        pdf_tools.slice_pdf(FIXTURES / "book.pdf", [], tmp_path / "x.pdf")


def test_slice_pdf_spans_crops_inside_same_page(tmp_path):
    src = tmp_path / "one.pdf"
    pdf = fitz.open()
    pdf.new_page(width=595, height=842)
    pdf.save(src)
    pdf.close()
    dst = tmp_path / "crop.pdf"
    pdf_tools.slice_pdf_spans(src, [{
        "start_page": 0, "start_y": 0.25,
        "end_page": 0, "end_y": 0.75,
    }], dst)
    with fitz.open(dst) as out:
        assert out.page_count == 1
        assert abs(out[0].rect.height - 842 * 0.5) < 3


# ---------- 文本导出 ----------

def test_export_pdf_text():
    tree = pdf_tools.parse_pdf(FIXTURES / "book.pdf")
    ranges = _chapters_ranges(tree["chapters"], "Section 1.1")
    txt = pdf_tools.export_pdf_text(FIXTURES / "book.pdf", ranges)
    assert "Section 1.1 body text." in txt
    assert "Chapter 2" not in txt


def test_export_pdf_markdown():
    tree = pdf_tools.parse_pdf(FIXTURES / "book.pdf")
    ranges = _chapters_ranges(tree["chapters"], "Chapter 1")
    with fitz.open(FIXTURES / "book.pdf") as doc:
        bookmarks = doc.get_toc(simple=True)
    md = pdf_tools.export_pdf_markdown(FIXTURES / "book.pdf", ranges, bookmarks)
    assert "# Chapter 1" in md
    assert "## Section 1.1" in md
    assert "## Section 1.2" in md
    assert "Chapter 2" not in md


def test_export_pdf_docx(tmp_path):
    """PDF 书导出 docx：章节标题用 Heading 样式，正文按行成段，页间分页。"""
    from docx import Document
    tree = pdf_tools.parse_pdf(FIXTURES / "book.pdf")
    ranges = _chapters_ranges(tree["chapters"], "Chapter 1")
    dst = tmp_path / "ch1.docx"
    pdf_tools.export_pdf_docx(
        FIXTURES / "book.pdf", ranges, dst,
        headings={0: [(1, "Chapter 1")], 1: [(2, "Section 1.1")]})
    doc = Document(dst)
    texts = [p.text for p in doc.paragraphs]
    assert "Chapter 1" in texts and "Section 1.1" in texts
    assert "Introduction paragraph." in texts
    assert "Section 1.1 body text." in texts
    assert "Chapter 2" not in texts
    # 章节标题是 Heading 样式
    assert any(p.style.name.startswith("Heading") for p in doc.paragraphs)
    # 页间分页符：正文页数与原 PDF 选区页数一致（3 页 → 3 个分页段）
    assert sum(1 for p in doc.paragraphs
               if p.runs and p.runs[0]._element.findall(
                   ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}br"
                   "[@{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type='page']")) == 2


# ---------- 图片渲染（无需 Word）----------

def test_render_pdf_to_images(tmp_path):
    tree = pdf_tools.parse_pdf(FIXTURES / "book.pdf")
    ranges = _chapters_ranges(tree["chapters"], "Chapter 1")
    dst = tmp_path / "ch1.pdf"
    pdf_tools.slice_pdf(FIXTURES / "book.pdf", ranges, dst)
    pngs = pdf_tools.render_pdf_to_images(dst, tmp_path / "pages", dpi=72)
    assert len(pngs) == 3
    for p in pngs:
        assert p.exists() and p.stat().st_size > 100


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
