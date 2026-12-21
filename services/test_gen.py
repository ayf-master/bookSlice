"""合成测试书生成器。

CLI: python -m services.test_gen [out_dir]

生成三个 fixture：
- book.docx            标准书：3 章 × 2-3 节 + 表格 + 图片 + 页眉页脚 + 分节符
- book_cn_styles.docx  中文标题样式版（styles.xml 的 w:name 改为"标题 1"）
- book_manual_toc.docx 手动目录版（无 Heading 样式，只有加粗大字）
"""
import base64
import io
import sys
import zipfile
from pathlib import Path

import fitz
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from lxml import etree

# 1x1 透明 PNG（不依赖 PIL）
PNG_1PX = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _add_cover(doc: Document, title: str) -> None:
    p = doc.add_paragraph(title)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in p.runs:
        run.font.size = Pt(28)
        run.font.bold = True


def _add_toc_page(doc: Document, entries: list[str]) -> None:
    """纯文本手动目录页（无 TOC 域、无 Heading 样式）。"""
    p = doc.add_paragraph("目录")
    for run in p.runs:
        run.font.bold = True
        run.font.size = Pt(16)
    for entry in entries:
        doc.add_paragraph(f"{entry}\t1")


def make_test_book(path: str | Path) -> Path:
    """标准书：Heading 样式 + 表格 + 图片 + 页眉页脚 + 分页符 + 分节符。"""
    path = Path(path)
    doc = Document()

    section = doc.sections[0]
    section.header.paragraphs[0].text = "《测试之书》· 测试页眉"
    section.footer.paragraphs[0].text = "第 1 页 / 测试页脚"

    _add_cover(doc, "测试之书")
    _add_toc_page(doc, ["第 1 章 概述", "第 2 章 原理", "第 3 章 结论"])
    doc.add_page_break()

    # ---- 第 1 章 ----
    doc.add_heading("第 1 章 概述", level=1)
    doc.add_paragraph("本章介绍测试书的目的与背景。")

    doc.add_heading("1.1 背景", level=2)
    doc.add_paragraph("这是 1.1 节的正文第一段。")
    p = doc.add_paragraph("混合格式段落：")
    r1 = p.add_run("加粗部分。")
    r1.font.bold = True
    p.add_run("普通部分。")
    doc.add_paragraph("这是 1.1 节的正文第三段，用于验证多段切片。")

    doc.add_heading("1.2 方法", level=2)
    doc.add_paragraph("1.2 节包含一个 3×3 表格：")
    table = doc.add_table(rows=3, cols=3)
    table.style = "Table Grid"
    for i in range(3):
        for j in range(3):
            table.cell(i, j).text = f"r{i}c{j}"
    doc.add_paragraph("表格之后的正文段落。")

    doc.add_heading("1.3 数据", level=2)
    doc.add_paragraph("1.3 节包含一张图片：")
    doc.add_picture(io.BytesIO(PNG_1PX), width=Inches(2.0))
    doc.add_paragraph("图片之后的正文段落。")

    # ---- 第 2 章 ----
    doc.add_heading("第 2 章 原理", level=1)
    doc.add_paragraph("第 2 章引言段。")

    doc.add_heading("2.1 原理一", level=2)
    doc.add_paragraph("原理一的正文。")

    doc.add_heading("2.2 原理二", level=2)
    doc.add_paragraph("原理二正文第一段。")
    doc.add_page_break()
    doc.add_paragraph("原理二正文第二段（分页符之后）。")

    # ---- 第 3 章（新 section，验证分节符）----
    doc.add_section()
    doc.sections[-1].header.paragraphs[0].text = "《测试之书》· 第 2 节页眉"
    doc.add_heading("第 3 章 结论", level=1)
    doc.add_paragraph("结论正文第一段。")
    doc.add_paragraph("结论正文第二段，结尾。")

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    return path


def make_cn_style_book(src: str | Path, dst: str | Path) -> Path:
    """把标准书的 Heading 样式 w:name 改写为中文"标题 N"，验证中文样式兼容。"""
    src, dst = Path(src), Path(dst)
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/styles.xml":
                root = etree.fromstring(data)
                for style in root.findall(f"{W}style"):
                    name_el = style.find(f"{W}name")
                    sid = style.get(f"{W}styleId") or ""
                    if name_el is None:
                        continue
                    val = name_el.get(f"{W}val") or ""
                    if "heading" in val.lower() and any(c.isdigit() for c in sid):
                        lvl = next((c for c in sid if c.isdigit()), "")
                        name_el.set(f"{W}val", f"标题 {lvl}")
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)
    return dst


def make_manual_toc_book(path: str | Path) -> Path:
    """手动目录版：无任何 Heading 样式，标题为加粗大字（验证降级链）。"""
    path = Path(path)
    doc = Document()

    _add_cover(doc, "无样式之书")
    _add_toc_page(doc, ["第一章 起点", "第二章 过程", "第三章 终点"])
    doc.add_page_break()

    def pseudo_heading(text: str, size: int) -> None:
        p = doc.add_paragraph(text)
        for run in p.runs:
            run.font.bold = True
            run.font.size = Pt(size)

    pseudo_heading("第一章 起点", 16)
    doc.add_paragraph("第一段正文，普通字号。")
    doc.add_paragraph("第二段正文。")

    pseudo_heading("第二章 过程", 16)
    doc.add_paragraph("过程正文第一段。")
    pseudo_heading("过程细节", 14)
    doc.add_paragraph("细节正文。")

    pseudo_heading("第三章 终点", 16)
    doc.add_paragraph("终点正文。")

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    return path


def make_test_pdf(path: str | Path) -> Path:
    """带书签的测试 PDF：3 章 × 若干节（英文文本，避免字体问题）。"""
    path = Path(path)
    doc = fitz.open()

    pages_content = [
        ("Test PDF Book", "Chapter 1\nIntroduction paragraph."),
        ("Section 1.1", "Section 1.1 body text."),
        ("Section 1.2", "Section 1.2 body text."),
        ("Chapter 2", "Chapter 2 body text."),
        ("Section 2.1", "Section 2.1 body text."),
        ("Chapter 3", "Chapter 3 body text."),
        ("Appendix", "Appendix body text."),
    ]
    for title, body in pages_content:
        page = doc.new_page()
        page.insert_text((72, 72), title, fontsize=18)
        page.insert_text((72, 110), body, fontsize=11)

    doc.set_toc([
        (1, "Chapter 1", 1),
        (2, "Section 1.1", 2),
        (2, "Section 1.2", 3),
        (1, "Chapter 2", 4),
        (2, "Section 2.1", 5),
        (1, "Chapter 3", 6),
    ])
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    doc.close()
    return path


def make_pdf_no_bookmarks(path: str | Path) -> Path:
    """无书签但有文本的 PDF（验证 plain 降级）。"""
    path = Path(path)
    doc = fitz.open()
    for i in range(4):
        page = doc.new_page()
        page.insert_text((72, 72), f"Plain page {i + 1} with some text.")
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    doc.close()
    return path


def make_pdf_scanned(path: str | Path) -> Path:
    """无文本层的扫描版 PDF（空文本，验证 scanned 检测）。"""
    path = Path(path)
    doc = fitz.open()
    for _ in range(3):
        doc.new_page()
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    doc.close()
    return path


def make_pdf_ocr_book(path: str | Path) -> Path:
    """带页脚页码和目录页的 PDF（模拟扫描版的书，OCR 测试用）。

    用英文文本（内置 helv 字体，OCR 识别稳定）。结构：
    封面/前言 3 页（无页码）→ 目录 2 页 → 正文 8 页（页脚 "Page N"，书内 1-8）。
    书内页码体系：正文第一页 = 书内 1（物理页 6，0-based 5），偏移 = 4。
    """
    path = Path(path)
    doc = fitz.open()
    w = 595  # A4 宽
    h = 842

    # 封面/前言（物理页 1-3，无页码）
    for i in range(3):
        page = doc.new_page(width=w, height=h)
        page.insert_text((72, 120), f"Preface page {i + 1}", fontsize=16)

    # 目录页 1（物理页 4）：Chapter 1 + 1.1/1.2；目录页 2（物理页 5）：Chapter 2 + 2.1/2.2
    toc_pages = [
        [("Chapter 1 Overview", 1), ("1.1 Background", 1), ("1.2 Method", 3)],
        [("Chapter 2 Deep", 5), ("2.1 Details", 5), ("2.2 Summary", 7)],
    ]
    for toc in toc_pages:
        page = doc.new_page(width=w, height=h)
        page.insert_text((72, 80), "CONTENTS", fontsize=22)
        y = 140
        for text, _pg in toc:
            page.insert_text((72, y), f"{text}  {_pg}", fontsize=18)
            y += 60

    # 正文 8 页（物理页 6-13），页脚 "Data and Computing - Page N"（书内页码 1-8）
    for i in range(8):
        page = doc.new_page(width=w, height=h)
        page.insert_text((72, 100), f"Body page {i + 1}:", fontsize=16)
        page.insert_text((72, 130),
                         "Data and computing is the first part of IT course.",
                         fontsize=16)
        page.insert_text((400, h - 40),
                         f"Data and Computing - Page {i + 1}", fontsize=14)

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    doc.close()
    return path


def main() -> None:
    out_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("out")
    out_dir.mkdir(parents=True, exist_ok=True)

    std = make_test_book(out_dir / "book.docx")
    print(f"标准书:        {std}")
    print(f"中文样式版:    {make_cn_style_book(std, out_dir / 'book_cn_styles.docx')}")
    print(f"手动目录版:    {make_manual_toc_book(out_dir / 'book_manual_toc.docx')}")
    print(f"PDF 书签版:    {make_test_pdf(out_dir / 'book.pdf')}")
    print(f"PDF 无书签:    {make_pdf_no_bookmarks(out_dir / 'book_no_toc.pdf')}")
    print(f"PDF 扫描版:    {make_pdf_scanned(out_dir / 'book_scanned.pdf')}")
    print(f"PDF OCR 版:    {make_pdf_ocr_book(out_dir / 'book_ocr.pdf')}")


if __name__ == "__main__":
    main()
