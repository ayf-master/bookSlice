"""扫描版正文多级标题发现与页内锚点测试。"""
import fitz

from services import pdf_docx_builder as doc_builder
from services import pdf_heading_discovery as discover


def _line(text, x0, y0, x1, y1, page=0):
    return doc_builder.OCRLine(
        text=doc_builder._normalize_ocr_text(text),
        raw=text, x0=x0, y0=y0, x1=x1, y1=y1, page=page,
    )


def test_candidate_parser_recognizes_all_numbering_styles():
    counts = {}
    height = 2339
    dotted = discover._parse_candidate(
        _line("3.1.1 个人信息及其保护", 200, 260, 900, 305),
        parent_number="3.1", deep_counts=counts,
        prev_gap=10_000, next_gap=20, width=1654, body_height=42, height=height,
    )
    assert dotted and dotted.kind == "dotted" and dotted.number == "3.1.1"

    seq = discover._parse_candidate(
        _line("-1·个人信息的概述", 200, 575, 600, 612),
        parent_number="3.1.1", deep_counts=counts,
        prev_gap=100, next_gap=25, width=1654, body_height=42, height=height,
    )
    assert seq and seq.kind == "seq" and seq.title == "1. 个人信息的概述"

    paren = discover._parse_candidate(
        _line("（1）个人信息注册时无意泄露", 200, 780, 700, 816),
        parent_number="3.1.1.3", deep_counts=counts,
        prev_gap=40, next_gap=20, width=1654, body_height=42, height=height,
    )
    assert paren and paren.kind == "paren"
    assert paren.title == "（1）个人信息注册时无意泄露"

    block = discover._parse_candidate(
        _line("是问题与讨论", 196, 844, 465, 886),
        parent_number="3.1", deep_counts=counts,
        prev_gap=90, next_gap=41, width=1654, body_height=36, height=height,
    )
    assert block and block.kind == "block" and block.title == "问题与讨论"

    # 以栏目标题开头的长正文不能当作标题吞掉。
    body = discover._parse_candidate(
        _line("开放源代码运动（OSS）起源于自由软件运动，随后不断发展。", 187, 1440, 1430, 1477),
        parent_number="3.1.2.2", deep_counts=counts,
        prev_gap=20, next_gap=13, width=1654, body_height=41, height=height,
    )
    assert body is None

    # OCR 把 3.2.1 的点号全部丢失，仍应结合父节编号恢复。
    contiguous = discover._parse_candidate(
        _line("321数据加密与安全", 170, 774, 800, 818),
        parent_number="3.2", deep_counts=counts,
        prev_gap=100, next_gap=25, width=1654, body_height=42, height=height,
    )
    assert contiguous and contiguous.number == "3.2.1"
    assert contiguous.title == "3.2.1 数据加密与安全"

    # 页眉“第三章”和伪代码碎片不能进入章节树。
    assert discover._parse_candidate(
        _line("第三章", 1450, 120, 1540, 150),
        parent_number="3.2", deep_counts=counts,
        prev_gap=100, next_gap=100, width=1654, body_height=42, height=height,
    ) is None
    assert discover._parse_candidate(
        _line("灭． COde newo", 500, 1400, 760, 1435),
        parent_number="3.2.1.1.3", deep_counts=counts,
        prev_gap=100, next_gap=100, width=1654, body_height=42, height=height,
    ) is None


def test_discover_builds_multi_level_tree_and_intra_page_anchors(monkeypatch):
    width, height = 1654, 2339
    layout = {
        "width": width, "height": height,
        "lines": [
            {"text": "3.1.1 个人信息及其保护", "x0": 200, "y0": 260, "x1": 900, "y1": 305},
            {"text": "1. 个人信息的概述", "x0": 220, "y0": 575, "x1": 650, "y1": 612},
            {"text": "（1）个人信息注册时无意泄露", "x0": 230, "y0": 780, "x1": 760, "y1": 816},
            {"text": "2. 个人信息泄露的危害", "x0": 220, "y0": 940, "x1": 650, "y1": 977},
            {"text": "3.1.2 信息社会责任", "x0": 200, "y0": 1830, "x1": 900, "y1": 1874},
        ],
    }
    monkeypatch.setattr(
        discover.pdf_ocr, "get_page_layout",
        lambda doc, page, cache_dir=None, dpi=200: layout,
    )
    pdf = fitz.open()
    pdf.new_page(width=595, height=842)
    parent = {
        "title": "信息安全与保护", "level": 2, "number": "3.1",
        "start": 0, "end": 1, "children_loaded": False,
    }
    children = discover.discover_descendant_headings(
        pdf, parent, cache_dir=None,
    )
    pdf.close()

    assert [node["title"] for node in children] == [
        "3.1.1 个人信息及其保护",
        "3.1.2 信息社会责任",
    ]
    first, second = children
    assert first["number"] == "3.1.1" and first["level"] == 3
    assert first["end_anchor"] == {"page": 0, "y": round(1830 / height, 6)}
    assert [node["title"] for node in first["children"]] == [
        "1. 个人信息的概述",
        "2. 个人信息泄露的危害",
    ]
    assert first["children"][0]["children"][0]["title"] == "（1）个人信息注册时无意泄露"
    assert first["children"][0]["level"] == 4
    assert first["children"][0]["children"][0]["level"] == 5
    assert first["children"][1]["level"] == 4
    # 3.1.1 与 3.1.2 共享第 0 页，但页内 y 锚点可以精确分开。
    assert second["start_anchor"]["page"] == 0
    assert second["start_anchor"]["y"] == round(1830 / height, 6)
    assert second["end_anchor"] == {"page": 1, "y": 0.0}


def test_node_span_is_half_open_in_page_coordinates():
    node = {
        "start": 105, "end": 111,
        "start_anchor": {"page": 105, "y": 0.78},
        "end_anchor": {"page": 111, "y": 0.0},
    }
    assert discover.node_span(node, 156) == {
        "start_page": 105, "start_y": 0.78,
        "end_page": 111, "end_y": 0.0,
    }
