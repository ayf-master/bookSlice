"""docx_parser 测试：标准书 / 中文样式 / 手动目录（降级链）。"""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from services import docx_parser as parser
from services import test_gen

FIXTURES = Path(__file__).resolve().parent.parent / "out"


def _ensure_fixtures():
    FIXTURES.mkdir(exist_ok=True)
    std = FIXTURES / "book.docx"
    if not std.exists():
        std = test_gen.make_test_book(std)
        test_gen.make_cn_style_book(std, FIXTURES / "book_cn_styles.docx")
        test_gen.make_manual_toc_book(FIXTURES / "book_manual_toc.docx")


@pytest.fixture(scope="module", autouse=True)
def fixtures():
    _ensure_fixtures()


# ---------- 样式匹配 ----------

@pytest.mark.parametrize("name,expected", [
    ("Heading 1", 1), ("heading 1", 1), ("heading1", 1), ("Heading2", 2),
    ("H1", 1), ("Title 3", 3), ("标题 1", 1), ("标题一", 1), ("一级标题", 1),
    ("标题 5", 5), ("Normal", None), ("Body Text", None), ("第 3 章", None),
])
def test_match_heading_level(name, expected):
    assert parser.match_heading_level(name) == expected


# ---------- 标准书 ----------

def test_standard_book_tree():
    result = parser.parse_docx(FIXTURES / "book.docx")
    assert result["mode"] == "styles"
    assert result["title"] == "第 1 章 概述"
    chapters = result["chapters"]
    assert len(chapters) == 3
    assert chapters[0]["title"] == "第 1 章 概述"
    assert chapters[0]["level"] == 1
    assert len(chapters[0]["children"]) == 3  # 1.1 / 1.2 / 1.3
    assert chapters[1]["children"][0]["title"] == "2.1 原理一"
    assert chapters[0]["start"] < chapters[0]["children"][0]["start"]
    # 章节区间：第 1 章 end 不越过第 2 章 start
    assert chapters[0]["end"] == chapters[1]["start"]
    assert chapters[2]["end"] == result["total_paragraphs"]


# ---------- 中文样式 ----------

def test_cn_styles_book():
    result = parser.parse_docx(FIXTURES / "book_cn_styles.docx")
    assert result["mode"] == "styles"
    chapters = result["chapters"]
    assert len(chapters) == 3
    assert chapters[0]["children"][0]["title"] == "1.1 背景"


# ---------- 手动目录（字号启发式降级）----------

def test_manual_toc_book_heuristic():
    result = parser.parse_docx(FIXTURES / "book_manual_toc.docx")
    assert result["mode"] == "heuristic"
    titles = [c["title"] for c in result["chapters"]]
    assert "第一章 起点" in titles
    assert "第二章 过程" in titles
    assert "第三章 终点" in titles
    # 启发式应滤掉 2 字的"目录"页标题
    assert not any("目录" == t for t in titles)
    # 二级标题：14pt 的过程细节
    ch2 = next(c for c in result["chapters"] if c["title"] == "第二章 过程")
    assert any("过程细节" in c["title"] for c in ch2["children"])


def test_build_tree_never_puts_child_before_parent():
    nodes = parser.build_tree(
        [(1, "章", 10), (2, "节A", 15), (2, "节B", 5)],
        total=20,
    )
    assert nodes[0].start == 10
    assert [child.start for child in nodes[0].children] == [15, 15]


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
