"""扫描版 PDF → 结构化 Word 的纯布局测试（不需要运行 WinRT OCR）。"""
import fitz
from docx import Document

from services import pdf_docx_builder as builder


def _line(text, x0, y0, x1, y1, page=0):
    return {
        "text": text, "x0": x0, "y0": y0, "x1": x1, "y1": y1,
    }


def test_normalize_ocr_text_and_quotes():
    text = builder._normalize_ocr_text(
        "Wi 一 Fi 与 图 3 ， 1.2 所示，遭遇 “ 泄密门 \" ，20 巧 年"
    )
    assert "Wi-Fi" in text
    assert "图3.1.2" in text
    assert "2015年" in text
    assert ' "' not in text
    assert builder._normalize_quotes('“泄密门 "') == '“泄密门”'
    assert builder._normalize_ocr_text("2 ， 下载软件") == "2. 下载软件"
    assert builder._normalize_ocr_text("（D国家立法") == "（1）国家立法"


def test_figure_region_removes_embedded_labels_and_furniture():
    width, height = 1654, 2339
    layout = {
        "width": width, "height": height,
        "lines": [
            _line("信息系统与社会", 170, 90, 420, 130),
            _line("信息安全与保护", 460, 300, 1120, 360),
            _line("正文第一行内容足够长，用于建立正文左边界和行高。", 180, 500, 1485, 536),
            _line("正文第二行继续说明问题，最后以句号结束。", 180, 552, 1200, 588),
            _line("1993年", 562, 1283, 631, 1306),
            _line("互联网上的一段画内文字", 401, 1321, 789, 1345),
            _line("甲", 608, 1786, 627, 1808),
            _line("图3.1.1互联网漫画", 709, 1871, 957, 1898),
            _line("根据以上材料试着讨论：", 313, 1922, 657, 1955),
            _line("94", 811, 2240, 852, 2269),
        ],
    }
    page = builder._analyze_page(0, layout)
    assert len(page.regions) == 1
    region = page.regions[0]
    assert region.kind == "figure"
    assert region.y0 < 1283 and region.y1 > 1898
    texts = [line.text for line in page.lines]
    assert "信息系统与社会" not in texts
    assert "94" not in texts
    assert "1993年" not in texts
    assert "图3.1.1互联网漫画" not in texts
    assert any("根据以上材料" in text for text in texts)


def test_side_figure_and_table_regions_keep_surrounding_text():
    width, height = 1654, 2339
    # 左侧正文 + 右侧图，再恢复通栏正文
    side_layout = {
        "width": width, "height": height,
        "lines": [
            _line("左侧正文第一步的内容较长，用来确定正文边界和行高。", 220, 400, 900, 440),
            _line("左侧正文第二步继续说明操作过程，并保持原有顺序。", 220, 452, 900, 492),
            _line("权限管理", 1038, 1183, 1118, 1203),
            _line("读取通话记录", 1035, 1576, 1122, 1590),
            _line("图3.1.2某品牌手机权限管理界面", 979, 1877, 1395, 1908),
            _line("右侧插图之后的通栏正文重新横跨整页。", 220, 1971, 1400, 2010),
        ],
    }
    side = builder._analyze_page(0, side_layout)
    assert len(side.regions) == 1 and side.regions[0].side
    assert side.regions[0].x0 >= 900
    side_texts = [line.text for line in side.lines]
    assert any("左侧正文第二步" in text for text in side_texts)
    assert not any("读取通话记录" == text for text in side_texts)
    assert any("重新横跨整页" in text for text in side_texts)

    # 上部正文 + 中间表格 + 下部正文
    table_layout = {
        "width": width, "height": height,
        "lines": [
            _line("表格上方的正文段落，长度足以确定为正文行。", 230, 300, 1400, 340),
            _line("序号", 257, 1300, 314, 1329),
            _line("信息泄露事件", 431, 1302, 604, 1331),
            _line("造成的影响", 978, 1307, 1121, 1335),
            _line("1", 281, 1395, 290, 1415),
            _line("2013年事件", 377, 1393, 656, 1421),
            _line("造成的影响描述", 711, 1376, 1387, 1444),
            _line("表格下方恢复一段较长的正文内容，继续讨论相关问题。", 297, 1855, 1401, 1894),
        ],
    }
    table = builder._analyze_page(0, table_layout)
    assert len(table.regions) == 1 and table.regions[0].kind == "table"
    assert table.regions[0].y0 > 1250 and table.regions[0].y1 < 1500
    table_texts = [line.text for line in table.lines]
    assert "信息泄露事件" not in table_texts
    assert any("表格上方" in text for text in table_texts)
    assert any("表格下方" in text for text in table_texts)


def test_heading_detection_and_numbering():
    counts = {}
    assert builder._heading_display("3 1个人信息及其保护", "3.1", counts) == (
        "3.1.1 个人信息及其保护", 3,
    )
    assert builder._heading_display("3 2信息社会责任", "3.1", counts) == (
        "3.1.2 信息社会责任", 3,
    )
    assert builder._heading_display("-1·个人信息的概述", "3.1", counts) == (
        "1. 个人信息的概述", 3,
    )
    assert builder._heading_display("冖4个人信息的保护", "3.1", counts) == (
        "4. 个人信息的保护", 3,
    )
    assert builder._heading_display("（1）个人信息注册时无意泄露", "3.1", counts) == (
        "（1）个人信息注册时无意泄露", 4,
    )
    # 正文以标题词开头时不能把整句话吞成标题。
    assert builder._heading_display(
        "开放源代码运动（OSS）起源于自由软件运动，随后不断发展。",
        "3.1", counts,
    ) is None
    assert builder._heading_display(
        "摘自《人民日报》（2015年4月16日23版）", "3.1", counts,
    ) is None


def test_paragraph_reflow_merges_wrapped_lines_and_splits_new_indent():
    width = 1654
    l1 = builder.OCRLine("第一段第一行，", "x", 200, 300, 1400, 336, 0)
    l2 = builder.OCRLine("第一段第二行结束。", "x", 130, 352, 900, 388, 0)
    l3 = builder.OCRLine("第二段重新缩进开始。", "x", 205, 404, 900, 440, 0)
    assert not builder._should_start_new_paragraph([l1], l2, 130, 36, width)
    assert builder._should_start_new_paragraph([l1, l2], l3, 130, 36, width)


def test_build_scanned_docx_end_to_end_with_fake_layout(monkeypatch, tmp_path):
    width, height = 1654, 2339
    layout = {
        "width": width, "height": height,
        "lines": [
            _line("页眉文字", 170, 80, 420, 120),
            _line("信息安全与保护", 460, 300, 1120, 360),
            _line("这是正文的第一行内容，用于验证跨行合并效果。", 180, 500, 1480, 540),
            _line("这是正文的第二行内容，应当并入同一个自然段。", 180, 550, 1300, 590),
            _line("甲", 700, 1140, 730, 1170),
            _line("图3.1.1测试插图", 700, 1200, 960, 1230),
            _line("94", 810, 2240, 850, 2270),
        ],
    }
    monkeypatch.setattr(
        builder.pdf_ocr, "ocr_page_layout",
        lambda doc, page, dpi: layout,
    )
    pdf = fitz.open()
    pdf.new_page(width=595, height=842)
    dst = tmp_path / "out.docx"
    builder.build_scanned_docx(
        pdf, [(0, 1)], dst,
        headings={0: [(2, "信息安全与保护")]},
    )
    doc = Document(dst)
    texts = [p.text for p in doc.paragraphs if p.text]
    assert texts[0] == "信息安全与保护"
    assert any("这是正文的第一行内容" in t and "应当并入同一个自然段" in t for t in texts)
    assert not any("页眉文字" in t for t in texts)
    assert not any("94" == t for t in texts)
    assert len(doc.inline_shapes) == 1
    pdf.close()


def test_scanned_document_respects_intra_page_span(monkeypatch):
    width, height = 1654, 2339
    layout = {
        "width": width, "height": height,
        "lines": [
            _line("3.1.1个人信息及其保护", 200, 260, 900, 305),
            _line("这是前一个小节的正文，不应该出现在后一个小节中。", 180, 500, 1450, 540),
            _line("3.1.2信息社会责任", 200, 1830, 900, 1874),
            _line("这是后一个小节的正文，应当从标题之后开始保留。", 180, 1900, 1450, 1940),
        ],
    }
    monkeypatch.setattr(
        builder.pdf_ocr, "get_page_layout",
        lambda doc, page, cache_dir=None, dpi=200: layout,
    )
    pdf = fitz.open()
    pdf.new_page(width=595, height=842)
    y_312 = round(1830 / height, 6)
    headings = {
        0: [
            (3, "3.1.1个人信息及其保护", round(260 / height, 6)),
            (3, "3.1.2信息社会责任", y_312),
        ],
    }
    rebuilt = builder.build_scanned_document(
        pdf, [(0, 1)], headings=headings,
        spans=[{
            "start_page": 0, "start_y": y_312,
            "end_page": 0, "end_y": 0.95,
        }],
    )
    pdf.close()
    texts = [p.text for p in rebuilt.paragraphs if p.text]
    assert texts[0] == "3.1.2信息社会责任"
    assert any("后一个小节" in text for text in texts)
    assert not any("前一个小节" in text for text in texts)
    assert not any(text == "3.1.1个人信息及其保护" for text in texts)
