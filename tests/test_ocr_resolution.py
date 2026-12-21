"""OCR 目录坐标解析与正文锚点校验的单元测试（不依赖 WinRT）。"""
import re

from services import pdf_ocr


def _w(text: str, x: float, y: float, width: float = 32.0):
    return (text, x, y, width)


def test_parse_toc_uses_page_column_not_row_tail():
    words = [
        # 章标题（无页码）
        _w("第", 252, 100), _w("信息系统的概述", 400, 100, 200),
        # 1.1：正常带页码
        _w("1", 412, 160, 10), _w("1", 443, 160, 10),
        _w("信息技术与信息系统", 493, 160, 300), _w("4", 996, 160, 16),
        # 1.2：OCR 丢失页码，不能拿下一节的 14 冒充
        _w("1", 412, 210, 10), _w("2", 440, 210, 18),
        _w("信息系统的组成与功能", 493, 210, 300),
        # 1.3：正常带页码
        _w("1", 412, 260, 10), _w("3", 441, 260, 18),
        _w("信息系统的应用", 493, 260, 220), _w("14", 982, 260, 30),
        # 3.2：右侧装饰性“9”不能粘到页码 104 后面
        _w("3", 412, 400, 18), _w("2", 442, 400, 18),
        _w("信息系统安全与防护", 495, 400, 300),
        _w("104", 968, 404, 46), _w("9", 1277, 394, 19),
        # 4.2：更右侧的“0”“00”不能粘到页码 130 后面
        _w("4", 412, 500, 18), _w("2", 444, 500, 18),
        _w("搭建信息系统", 496, 500, 200),
        _w("130", 969, 502, 46), _w("0", 1259, 504, 17),
        _w("00", 1280, 508, 23),
        # 4.3
        _w("4", 413, 560, 18), _w("3", 444, 560, 18),
        _w("完善信息系统", 498, 560, 200), _w("140", 969, 560, 47),
    ]
    entries = pdf_ocr._parse_toc_words(list(words), max_page=200)
    by_title = {title: (level, page) for level, title, page in entries}

    assert by_title["信息系统的概述"] == (1, None)
    assert by_title["信息系统的组成与功能"] == (2, None)
    assert by_title["信息系统安全与防护"] == (2, 104)
    assert by_title["搭建信息系统"] == (2, 130)
    assert all(not re.search(r"\d$", title) for _level, title, _page in entries)

    with_number = pdf_ocr._parse_toc_words(list(words), max_page=200, with_numbers=True)
    numbers = {title: number for _lvl, title, _page, number in with_number}
    assert numbers["信息系统安全与防护"] == "3.2"
    assert numbers["搭建信息系统"] == "4.2"


def test_resolve_toc_entries_searches_body_for_missing_anchors():
    entries = [
        (1, "信息系统概述", None),
        (2, "信息技术与信息系统", 4),
        (2, "信息系统的组成与功能", None),
        (2, "信息系统的应用", 14),
        (1, "信息系统的支撑技术", None),
        (2, "计算机硬件", 32),
    ]
    # 正文偏移：physical = printed + 7（0-based）
    page_map = {phys: phys - 7 for phys in range(0, 50)}
    pages = {
        8: "第一章 信息系统概述",
        11: "1.1 信息技术与信息系统",
        17: "1.2 信息系统的组成与功能",
        21: "1.3 信息系统的应用",
        36: "第二章 信息系统的支撑技术",
        39: "2.1 计算机硬件",
    }
    headings, warnings = pdf_ocr._resolve_toc_entries(
        entries, page_map, page_count=50, read_page=lambda i: pages.get(i, ""),
        toc_end=6,
    )
    assert [(title, phys) for _lvl, title, phys in headings] == [
        ("信息系统概述", 8),
        ("信息技术与信息系统", 11),
        ("信息系统的组成与功能", 17),
        ("信息系统的应用", 21),
        ("信息系统的支撑技术", 36),
        ("计算机硬件", 39),
    ]
    assert warnings == []


def test_resolve_toc_entries_rejects_wrong_printed_page():
    entries = [
        (2, "信息安全与保护", 94),
        (2, "信息系统安全与防护", 49),   # OCR 曾把 104 误写成 49
        (2, "搭建信息系统的前期准备", 124),
    ]
    page_map = {phys: phys - 7 for phys in range(0, 140)}
    pages = {
        56: "2.4 传感与控制",
        101: "3.1 信息安全与保护",
        111: "3.2 信息系统安全与防护",
        131: "4.1 搭建信息系统的前期准备",
    }
    headings, warnings = pdf_ocr._resolve_toc_entries(
        entries, page_map, page_count=140, read_page=lambda i: pages.get(i, ""),
        toc_end=6,
    )
    assert [phys for _lvl, _title, phys in headings] == [101, 111, 131]
    assert warnings == []


def test_chapter_start_uses_opener_not_first_section_or_running_header():
    entries = [
        (1, "信息系统安全", None),
        (2, "信息安全与保护", 94),
    ]
    page_map = {phys: phys - 7 for phys in range(0, 120)}
    pages = {
        98: "第三章 信息系统安全",
        99: "第三章 信息系统安全 内容概览",
        100: "第三章 信息系统安全 学习目标",
        101: "3.1 信息安全与保护 信息系统安全",
    }
    headings, warnings = pdf_ocr._resolve_toc_entries(
        entries, page_map, page_count=120, read_page=lambda i: pages.get(i, ""),
        toc_end=6,
    )
    assert [(title, phys) for _lvl, title, phys in headings] == [
        ("信息系统安全", 98),
        ("信息安全与保护", 101),
    ]
    assert warnings == []


def test_extract_footer_page_prefers_bottom_page_number_line():
    assert pdf_ocr._extract_page_number("页眉 2019\n49", max_page=156) == 49
    assert pdf_ocr._extract_page_number("- 104 -", max_page=156) == 104
    assert pdf_ocr._extract_page_number("Data and Computing - Page 12", max_page=156) == 12
    assert pdf_ocr._extract_page_number("第 23 页", max_page=156) == 23


def test_textbook_sample_boundaries_after_resolution_and_tree_build():
    from services.docx_parser import build_tree

    entries = [
        (1, "信息系统概述", None),
        (2, "信息技术与信息系统", 4),
        (2, "信息系统的组成与功能", None),
        (2, "信息系统的应用", 14),
        (2, "信息社会及其发展", 20),
        (1, "信息系统的支撑技术", None),
        (2, "计算机硬件", 32),
        (2, "计算机软件", 40),
        (2, "移动终端", 43),
        (2, "传感与控制", 50),
        (2, "网络系统", 65),
        (2, "网络应用软件开发", 77),
        (1, "信息系统安全", None),
        (2, "信息安全与保护", 94),
        (2, "信息系统安全与防护", 104),
        (1, "信息系统的搭建实例", None),
        (2, "搭建信息系统的前期准备", 124),
        (2, "搭建信息系统", 130),
        (2, "完善信息系统", 140),
    ]
    page_map = {phys: phys - 7 for phys in range(0, 156)}
    pages = {
        8: "第一章 信息系统概述",
        9: "第一章 信息系统概述 学习目标",
        10: "第一章 信息系统概述 内容概览",
        11: "1.1 信息技术与信息系统",
        17: "1.2 信息系统的组成与功能",
        21: "1.3 信息系统的应用",
        27: "1.4 信息社会及其发展",
        36: "第二章 信息系统的支撑技术",
        37: "第二章 信息系统的支撑技术 学习目标",
        38: "第二章 信息系统的支撑技术 内容概览",
        39: "2.1 计算机硬件",
        47: "2.2 计算机软件",
        50: "2.3 移动终端",
        57: "2.4 传感与控制",
        72: "2.5 网络系统",
        84: "2.6 网络应用软件开发",
        98: "第三章 信息系统安全",
        99: "第三章 信息系统安全 学习目标",
        100: "第三章 信息系统安全 内容概览",
        101: "3.1 信息安全与保护",
        111: "3.2 信息系统安全与防护",
        128: "第四章 信息系统的搭建实例",
        129: "第四章 信息系统的搭建实例 学习目标",
        130: "第四章 信息系统的搭建实例 内容概览",
        131: "4.1 搭建信息系统的前期准备",
        137: "4.2 搭建信息系统",
        147: "4.3 完善信息系统",
    }
    headings, warnings = pdf_ocr._resolve_toc_entries(
        entries, page_map, page_count=156,
        read_page=lambda i: pages.get(i, ""), toc_end=6,
    )
    assert warnings == []
    chapters = build_tree(headings, 156)
    assert [(c.title, c.start, c.end) for c in chapters] == [
        ("信息系统概述", 8, 36),
        ("信息系统的支撑技术", 36, 98),
        ("信息系统安全", 98, 128),
        ("信息系统的搭建实例", 128, 156),
    ]
    assert [
        (c.title, c.start, c.end) for c in chapters[0].children
    ] == [
        ("信息技术与信息系统", 11, 17),
        ("信息系统的组成与功能", 17, 21),
        ("信息系统的应用", 21, 27),
        ("信息社会及其发展", 27, 36),
    ]
    assert [
        (c.title, c.start, c.end) for c in chapters[2].children
    ] == [
        ("信息安全与保护", 101, 111),
        ("信息系统安全与防护", 111, 128),
    ]
    assert [
        (c.title, c.start, c.end) for c in chapters[3].children
    ] == [
        ("搭建信息系统的前期准备", 131, 137),
        ("搭建信息系统", 137, 147),
        ("完善信息系统", 147, 156),
    ]


def test_resolve_preserves_section_numbers_and_assigns_chapter_numbers():
    entries = [
        (1, "信息安全", None, None),
        (2, "信息安全与保护", 94, "3.1"),
        (2, "信息系统安全与防护", 104, "3.2"),
    ]
    page_map = {phys: phys - 7 for phys in range(0, 140)}
    pages = {
        98: "第三章 信息安全",
        101: "3.1 信息安全与保护",
        111: "3.2 信息系统安全与防护",
    }
    headings, warnings = pdf_ocr._resolve_toc_entries(
        entries, page_map, page_count=140,
        read_page=lambda i: pages.get(i, ""), toc_end=6,
    )
    assert warnings == []
    assert headings == [
        (1, "信息安全", 98, "1"),
        (2, "信息安全与保护", 101, "3.1"),
        (2, "信息系统安全与防护", 111, "3.2"),
    ]
