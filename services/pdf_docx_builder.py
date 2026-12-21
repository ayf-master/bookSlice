"""扫描版 PDF → 可读 Word 文档的结构化重建。

旧实现把每一行 OCR 文本当成一个 Word 段落，既保留页眉页码，也丢失
整页里的插图、表格和段落关系。本模块按 OCR 行坐标完成以下处理：

1. 清理页眉、页脚页码、侧边装饰字；
2. 识别图注和常见表格表头，把原页中的图/表区域裁成图片嵌入 Word；
3. 合并同一自然段内的断行，识别教材内部编号小标题；
4. 跨页合并未结束的句子，并保留可搜索、可编辑的文字。
"""
from __future__ import annotations

import io
import math
import re
import statistics
from dataclasses import dataclass, field
from pathlib import Path

import fitz
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from services import pdf_ocr


@dataclass
class OCRLine:
    text: str
    raw: str
    x0: float
    y0: float
    x1: float
    y1: float
    page: int

    @property
    def width(self) -> float:
        return self.x1 - self.x0

    @property
    def height(self) -> float:
        return self.y1 - self.y0

    @property
    def cx(self) -> float:
        return (self.x0 + self.x1) / 2


@dataclass
class VisualRegion:
    page: int
    x0: float
    y0: float
    x1: float
    y1: float
    kind: str                 # figure / table
    side: bool = False
    caption: str = ""
    anchor_y: float = 0.0


@dataclass
class PageData:
    page: int
    width: int
    height: int
    lines: list[OCRLine]
    regions: list[VisualRegion]
    body_left: float
    body_right: float
    body_height: float


def _compact(text: str) -> str:
    return re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]", "", text)


def _title_key(text: str) -> str:
    return _compact(text).lower()


def _normalize_ocr_text(text: str) -> str:
    """清理 OCR 在汉字间插入的空格，并修正少量高频识别噪声。"""
    value = pdf_ocr._decompact(text)
    # 数字/英文与汉字之间也不需要空格。
    value = re.sub(r"(?<=[0-9A-Za-z])\s+(?=[\u4e00-\u9fff])", "", value)
    value = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[0-9A-Za-z])", "", value)
    # 高频版式词与符号规范化。
    value = re.sub(r"Wi\s*[一—\-－]\s*Fi", "Wi-Fi", value, flags=re.IGNORECASE)
    value = re.sub(r"GNU\s*旧\s*nux", "GNU Linux", value, flags=re.IGNORECASE)
    value = value.replace("lnternet", "Internet")
    value = value.replace("20巧年", "2015年")
    value = value.replace("''", "”")
    # 这套 OCR 对“信息”的两种稳定误识别，替换掉明显不成词的字串。
    value = value.replace("佇自", "信息").replace("佇皂", "信息")
    value = value.replace("囗令", "口令").replace("漏氵同", "漏洞")
    value = re.sub(r"\s+([，。；：？！、）】》”’\"])", r"\1", value)
    value = re.sub(r"([（【《“‘\"])\s+", r"\1", value)
    value = re.sub(r"([图表])\s*(\d+)\s*[，,．·]\s*", r"\1\2.", value)
    value = re.sub(
        r"^([（(])\s*[DlI]\s*",
        lambda match: match.group(1) + "1）",
        value,
    )
    value = re.sub(r"^(\d{1,2})\s*[，,]\s*(?=[\u4e00-\u9fffA-Za-z])", r"\1. ", value)
    value = re.sub(r"^I\s*[.．、]\s*", "1. ", value)
    value = re.sub(r"[，,]{2,}", "，", value)
    value = re.sub(r"[。]{2,}", "。", value)
    value = re.sub(r"\s{2,}", " ", value)
    return value.strip()


def _normalize_quotes(text: str) -> str:
    """把 OCR 输出的半角双引号成对转换为中文引号。"""
    out: list[str] = []
    opening = True
    for ch in text:
        if ch == '"':
            if not opening and out and out[-1] == " ":
                out.pop()
            out.append("“" if opening else "”")
            opening = not opening
        elif ch == "“":
            out.append(ch)
            opening = False
        elif ch == "”":
            out.append(ch)
            opening = True
        else:
            out.append(ch)
    return "".join(out)


def _join_text(left: str, right: str) -> str:
    if not left:
        return right
    if not right:
        return left
    a, b = left[-1], right[0]
    cjk_or_punct = r"[\u4e00-\u9fff，。；：？！、）】》”’（【《“]"
    if re.match(cjk_or_punct, a) or re.match(cjk_or_punct, b):
        return left + right
    if a == "-" and b.isalpha():
        return left + right
    return left + " " + right


def _new_line(raw: dict, page: int) -> OCRLine:
    return OCRLine(
        text=_normalize_ocr_text(raw.get("text", "")),
        raw=raw.get("text", ""),
        x0=float(raw.get("x0", 0)),
        y0=float(raw.get("y0", 0)),
        x1=float(raw.get("x1", 0)),
        y1=float(raw.get("y1", 0)),
        page=page,
    )


def _remove_page_furniture(lines: list[OCRLine], width: int, height: int) -> list[OCRLine]:
    kept: list[OCRLine] = []
    for line in lines:
        compact = _compact(line.text)
        if not compact:
            continue
        # 页眉通常位于页面顶部 6.5% 以内；正文标题至少从页边距开始。
        if line.y1 < height * 0.065 and len(compact) <= 32:
            continue
        # 竖排章节标签和页面边缘装饰字。
        if line.x0 > width * 0.90 and len(compact) <= 8:
            continue
        if line.x1 < width * 0.10 and len(compact) <= 8:
            continue
        # 页脚页码（数字、短横线或 Page N）。
        if line.y0 > height * 0.90:
            if re.fullmatch(r"[\d\-—－()（）]+", compact):
                continue
            if re.search(r"page\s*\d+$", line.text, re.IGNORECASE):
                continue
        # 只有一两个字符且含大量装饰符号的 OCR 碎片。
        meaningful = len(re.findall(r"[0-9A-Za-z\u4e00-\u9fff]", line.text))
        if meaningful <= 4 and re.search(r"[、丨冖]", line.text):
            continue
        if meaningful <= 2 and re.search(r"[、·丨冖，。]{2,}", line.text):
            continue
        kept.append(line)
    return kept


def _body_metrics(lines: list[OCRLine], width: int) -> tuple[float, float, float]:
    wide = [
        line for line in lines
        if line.width >= width * 0.42 and len(_compact(line.text)) >= 12
    ]
    if wide:
        body_left = min(line.x0 for line in wide)
        body_right = max(line.x1 for line in wide)
    else:
        body_left = width * 0.12
        body_right = width * 0.88
    heights = [
        line.height for line in lines
        if len(_compact(line.text)) >= 8 and 8 <= line.height <= 90
    ]
    body_height = statistics.median(heights) if heights else 42.0
    return body_left, body_right, body_height


def _detect_tables(
    lines: list[OCRLine], width: int, height: int,
    body_left: float, body_height: float,
) -> list[VisualRegion]:
    """识别带“序号/项目”表头的常见教材表格区域。"""
    regions: list[VisualRegion] = []
    anchors = [line for line in lines if _compact(line.text) in {"序号", "项目"}]
    for anchor in anchors:
        band = [
            line for line in lines
            if abs(line.y0 - anchor.y0) <= max(24.0, body_height * 0.75)
        ]
        if len(band) < 3:
            continue
        band_x0 = min(line.x0 for line in band)
        band_x1 = max(line.x1 for line in band)
        if band_x1 - band_x0 < width * 0.35:
            continue
        band_top = min(line.y0 for line in band)
        band_bottom = max(line.y1 for line in band)
        last_bottom = band_bottom

        # 向下纳入表格内容，遇到恢复正文左边界或整行正文时停止。
        for line in sorted(lines, key=lambda item: (item.y0, item.x0)):
            if line.y0 <= band_bottom:
                continue
            is_main_paragraph = line.width > width * 0.55 and len(_compact(line.text)) >= 10
            is_left_heading = (
                line.x0 < max(width * 0.12, body_left - width * 0.025)
                and len(_compact(line.text)) >= 4
                and line.width < width * 0.50
            )
            if is_main_paragraph or is_left_heading:
                break
            last_bottom = max(last_bottom, line.y1)

        region_lines = [
            line for line in lines
            if band_top - 2 <= line.y0 <= last_bottom + 2
        ]
        if not region_lines:
            continue
        x0 = max(0.0, min(line.x0 for line in region_lines) - 45)
        x1 = min(float(width), max(line.x1 for line in region_lines) + 45)
        # 表头离上一段正文通常只有十几像素，顶部留白不能过大，否则会把
        # 上一段文字的下沿一起裁进图片。
        y0 = max(0.0, band_top - 18)
        y1 = min(float(height), last_bottom + 35)
        if x1 - x0 < width * 0.30 or y1 - y0 < 60:
            continue
        if any(abs(y0 - old.y0) < 60 and abs(x0 - old.x0) < 80 for old in regions):
            continue
        regions.append(VisualRegion(
            page=anchor.page, x0=x0, y0=y0, x1=x1, y1=y1,
            kind="table", caption=_compact(anchor.text), anchor_y=y0,
        ))
    return regions


def _detect_figures(
    lines: list[OCRLine], width: int, height: int,
    body_left: float, body_right: float, body_height: float,
    tables: list[VisualRegion],
) -> list[VisualRegion]:
    regions: list[VisualRegion] = []
    captions = [
        line for line in lines
        if re.match(r"^[图表]\d", _compact(line.text))
        and not any(t.y0 <= line.y0 <= t.y1 for t in tables)
    ]
    for caption in captions:
        if caption.cx > width * 0.52:
            side_x = width * 0.52
            visual = [
                line for line in lines
                if line.x0 >= side_x
                and line.y0 >= caption.y0 - height * 0.42
                and line.y1 <= caption.y1 + 4
            ]
            if len(visual) < 2:
                continue
            visual_top = min(line.y0 for line in visual)
            x0 = max(0.0, min(line.x0 for line in visual) - 30)
            x1 = min(width * 0.93, max(line.x1 for line in visual) + 75)
            y0 = max(0.0, visual_top - 25)
            y1 = min(float(height), caption.y1 + 25)
            regions.append(VisualRegion(
                caption.page, x0, y0, x1, y1, "figure", side=True,
                caption=_normalize_ocr_text(caption.text), anchor_y=y1,
            ))
            continue

        above = sorted(
            (
                line for line in lines
                if line.y1 <= caption.y0 + 8
                and line.y0 >= caption.y0 - height * 0.45
            ),
            key=lambda item: item.y0,
            reverse=True,
        )
        visual: list[OCRLine] = []
        next_top = caption.y0
        left_limit = body_left + width * 0.055
        for line in above:
            if line.x0 <= left_limit and (
                line.width >= width * 0.45
                or re.search(r"[。！？；][”’\"]?$", line.text)
            ):
                break
            visual.append(line)
            next_top = line.y0
        if not visual:
            continue
        visual_top = min(line.y0 for line in visual)
        x0 = max(0.0, min(body_left, min(line.x0 for line in visual)) - 30)
        x1 = min(float(width), max(body_right, max(line.x1 for line in visual)) + 30)
        y0 = max(0.0, visual_top - 25)
        y1 = min(float(height), caption.y1 + 25)
        regions.append(VisualRegion(
            caption.page, x0, y0, x1, y1, "figure", side=False,
            caption=_normalize_ocr_text(caption.text), anchor_y=y0,
        ))
    return regions


def _region_excludes_line(region: VisualRegion, line: OCRLine, width: int) -> bool:
    if region.side:
        return (
            line.x0 >= width * 0.52
            and region.y0 - 4 <= line.y0
            and line.y1 <= region.y1 + 6
        )
    return region.y0 - 2 <= line.y0 and line.y1 <= region.y1 + 6


def _analyze_page(page: int, raw_layout: dict) -> PageData:
    width = int(raw_layout["width"])
    height = int(raw_layout["height"])
    lines = [_new_line(item, page) for item in raw_layout.get("lines", [])]
    lines = _remove_page_furniture(lines, width, height)
    body_left, body_right, body_height = _body_metrics(lines, width)
    tables = _detect_tables(lines, width, height, body_left, body_height)
    figures = _detect_figures(
        lines, width, height, body_left, body_right, body_height, tables
    )
    regions = tables + figures
    active = [
        line for line in lines
        if not any(_region_excludes_line(region, line, width) for region in regions)
    ]
    active.sort(key=lambda item: (item.y0, item.x0))

    # 分栏插图在 Word 中顺序排版：放到与它并排的正文之后。
    for region in regions:
        if not region.side:
            continue
        nearby = [
            line.y1 for line in active
            if line.x0 < width * 0.52
            and region.y0 <= line.y0 <= region.y1
            and line.y1 <= region.y1 + height * 0.035
        ]
        region.anchor_y = max([region.y1] + nearby)
    return PageData(page, width, height, active, regions, body_left, body_right, body_height)


def _section_contexts(headings: dict | None, max_page: int) -> dict[int, str | None]:
    updates: dict[int, str] = {}
    chapter_no = 0
    section_no = 0
    current: str | None = None
    for page in sorted((headings or {}).keys()):
        for item in headings.get(page) or []:
            level, _title = item[0], item[1]
            if level == 1:
                chapter_no += 1
                section_no = 0
                current = str(chapter_no)
            elif level == 2:
                section_no += 1
                current = (
                    f"{chapter_no}.{section_no}" if chapter_no else str(section_no)
                )
        if current is not None:
            updates[page] = current
    result: dict[int, str | None] = {}
    current = None
    for page in range(max_page + 1):
        if page in updates:
            current = updates[page]
        result[page] = current
    return result


_LABELS = (
    "问题与讨论", "实践与体验", "实践内容", "实践步骤", "结果呈现",
    "思考与练习", "拓展链接", "开放源代码运动",
)


def _heading_display(
    text: str, section_no: str | None, deep_counts: dict[str, int],
) -> tuple[str, int] | None:
    """识别教材内部小标题并返回 (展示文本, Word 标题级别)。"""
    value = text.strip()
    compact = _compact(value)
    if not compact or compact.isdigit() or len(compact) > 42:
        return None

    # 两个数字组成的编号：3 1 个人信息… / 3 2 信息社会责任…
    m = re.match(r"^(\d{1,2})\s+(\d{1,2})\s*(.+)$", value)
    if m and len(m.group(3)) <= 20 and not re.search(r"[，。；？！]", m.group(3)):
        major, minor, title = m.groups()
        if section_no and "." in section_no:
            sec_major, sec_minor = section_no.split(".", 1)
            if major == sec_major and minor == sec_minor:
                deep_counts[section_no] = deep_counts.get(section_no, 0) + 1
                number = f"{section_no}.{deep_counts[section_no]}"
            elif major == sec_major:
                number = f"{section_no}.{minor}"
            else:
                number = f"{major}.{minor}"
        else:
            number = f"{major}.{minor}"
        return f"{number} {title}", 3

    # “-1 · 个人信息的概述”“冖4个人信息的保护”等 OCR 变体。
    # 开头只允许一个常见装饰符号，避免把“摘自《人民日报》…”误识别为标题。
    m = re.match(r"^[-—一冖](\d{1,2})\s*[·.、．]?\s*([\u4e00-\u9fff].{1,20})$", value)
    if (
        m and len(compact) <= 22
        and not re.search(r"[，。；？！]", value)
    ):
        number, title = m.groups()
        return f"{number}. {title}", 3

    # （1）个人信息注册时无意泄露 / OCR 把（1）读成 0）。
    m = re.match(r"^[（(]?\s*(\d{1,2})\s*[)）]\s*(.+)$", value)
    if m and len(m.group(2)) <= 26 and not re.search(r"[，。；？！]", m.group(2)):
        number = m.group(1)
        if number == "0":
            number = "1"
        return f"（{number}）{m.group(2)}", 4

    clean_label = re.sub(r"^[^0-9A-Za-z\u4e00-\u9fff]+", "", compact)
    for label in _LABELS:
        if clean_label.startswith(label) and len(clean_label) <= len(label) + 4:
            return label, 4
    for label in _LABELS:
        if label in clean_label and len(clean_label) <= len(label) + 2:
            return label, 4
    return None


def _is_list_item(text: str) -> bool:
    return bool(
        re.match(r"^[（(]?\s*\d{1,2}\s*[.、．)）]\s*", text)
        or re.match(r"^[IVX]+[.、]\s*", text)
        or re.match(r"^[-—·•]\s+", text)
    )


def _looks_like_short_heading(
    line: OCRLine, prev_gap: float, next_gap: float,
    width: int, body_height: float,
) -> bool:
    compact = _compact(line.text)
    if not (3 <= len(compact) <= 18):
        return False
    if re.search(r"[，。；：？！]", line.text):
        return False
    isolated = (
        (prev_gap > body_height * 0.65 or prev_gap > 10_000)
        and (next_gap > body_height * 0.55 or next_gap > 10_000)
    )
    return isolated


def _classify_lines(
    data: PageData, section_no: str | None, deep_counts: dict[str, int],
) -> tuple[list[dict], float]:
    ordered = data.lines
    events: list[dict] = []
    for i, line in enumerate(ordered):
        prev_gap = (
            line.y0 - ordered[i - 1].y1 if i > 0 else 10_000.0
        )
        next_gap = (
            ordered[i + 1].y0 - line.y1 if i + 1 < len(ordered) else 10_000.0
        )
        heading = _heading_display(line.text, section_no, deep_counts)
        if heading:
            events.append({
                "kind": "heading", "y": line.y0,
                "text": heading[0], "level": heading[1],
            })
            continue
        if _looks_like_short_heading(
            line, prev_gap, next_gap, data.width, data.body_height
        ):
            events.append({
                "kind": "heading", "y": line.y0,
                "text": line.text, "level": 4,
            })
            continue
        events.append({
            "kind": "list" if _is_list_item(line.text) else "body",
            "y": line.y0,
            "line": line,
        })
    return events, data.body_height


def _should_start_new_paragraph(
    current: list[OCRLine], line: OCRLine,
    body_left: float, body_height: float, width: int,
) -> bool:
    if not current:
        return True
    prev = current[-1]
    if _is_list_item(line.text):
        return True
    if prev.page != line.page:
        return bool(re.search(r"[。！？!?][”’\"]?$", prev.text))
    step = line.y0 - prev.y0
    ends_sentence = bool(re.search(r"[。！？!?][”’\"]?$", prev.text))
    indented = line.x0 > body_left + width * 0.03
    if step > body_height * 1.65:
        return True
    if indented and (ends_sentence or len(_compact(prev.text)) < 18):
        return True
    if ends_sentence and line.x0 > prev.x0 + width * 0.02:
        return True
    return False


def _set_style_font(style, name: str, size: float, bold: bool = False) -> None:
    style.font.name = name
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:eastAsia"), name)


def _configure_document(document: Document) -> None:
    _set_style_font(document.styles["Normal"], "宋体", 10.5)
    normal = document.styles["Normal"].paragraph_format
    normal.line_spacing = 1.35
    normal.space_after = Pt(3)
    sizes = {1: 16, 2: 14, 3: 12, 4: 11}
    for level, size in sizes.items():
        style = document.styles[f"Heading {level}"]
        _set_style_font(style, "微软雅黑", size, bold=True)
        style.paragraph_format.space_before = Pt(10 if level <= 2 else 7)
        style.paragraph_format.space_after = Pt(5)
        style.paragraph_format.keep_with_next = True


def _add_paragraph(document: Document, lines: list[OCRLine], is_list: bool = False) -> None:
    if not lines:
        return
    text = ""
    for line in lines:
        text = _join_text(text, line.text)
    text = _normalize_quotes(text)
    if not text.strip():
        return
    paragraph = document.add_paragraph()
    if not is_list:
        paragraph.paragraph_format.first_line_indent = Pt(21)
    paragraph.add_run(text)


def _insert_region_image(
    document: Document, page: fitz.Page,
    region: VisualRegion, dpi: int,
) -> None:
    scale = 72.0 / dpi
    clip = fitz.Rect(
        region.x0 * scale, region.y0 * scale,
        region.x1 * scale, region.y1 * scale,
    )
    clip = clip & page.rect
    if clip.is_empty or clip.width < 8 or clip.height < 8:
        return
    pix = page.get_pixmap(dpi=dpi, clip=clip, alpha=False)
    png = pix.tobytes("png")
    aspect = clip.width / max(clip.height, 1)
    max_width = 3.0 if region.side else 6.0
    width_in = min(max_width, 7.0 * aspect)
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(6)
    shape = paragraph.add_run().add_picture(io.BytesIO(png), width=Inches(width_in))
    descr = f"教材{'表格' if region.kind == 'table' else '插图'}"
    if region.caption:
        descr += f"：{region.caption}"
    shape._inline.docPr.set("descr", descr)


def _page_bounds(
    ranges: list[tuple[int, int]],
    spans: list[dict] | None,
    page_count: int,
) -> dict[int, list[tuple[float, float]]]:
    """把页范围/页内锚点范围整理成 {页: [(y0, y1), ...]}。"""
    raw: dict[int, list[tuple[float, float]]] = {}
    if spans:
        for span in spans:
            sp = max(0, min(int(span.get("start_page", 0)), page_count - 1))
            sy = max(0.0, min(float(span.get("start_y", 0.0)), 1.0))
            ep = max(0, min(int(span.get("end_page", page_count)), page_count))
            ey = max(0.0, min(float(span.get("end_y", 0.0)), 1.0))
            if ey <= 0.002 and ep > sp:
                last = ep - 1
                ey = 1.0
            else:
                last = min(ep, page_count - 1)
            for page in range(sp, last + 1):
                lo = sy if page == sp else 0.0
                hi = ey if page == last else 1.0
                if hi - lo > 0.001:
                    raw.setdefault(page, []).append((lo, hi))
    else:
        for start, end in ranges:
            for page in range(max(0, start), min(end, page_count)):
                raw.setdefault(page, []).append((0.0, 1.0))

    result: dict[int, list[tuple[float, float]]] = {}
    for page, bands in raw.items():
        bands.sort()
        merged: list[list[float]] = []
        for lo, hi in bands:
            if merged and lo <= merged[-1][1] + 0.002:
                merged[-1][1] = max(merged[-1][1], hi)
            else:
                merged.append([lo, hi])
        result[page] = [(lo, hi) for lo, hi in merged]
    return result


def _plain_heading_key(text: str) -> str:
    """去掉开头的编号，只保留标题文字，用于匹配 OCR 与章节树标题。"""
    plain = re.sub(r"^[\d\s.．、·,，()（）\-—一冖]+", "", text)
    return _title_key(plain)


def _line_in_bands(line: OCRLine, height: int, bands: list[tuple[float, float]]) -> bool:
    y = (line.y0 + line.y1) / 2 / max(height, 1)
    return any(lo - 0.002 <= y <= hi + 0.002 for lo, hi in bands)


def build_scanned_document(
    doc: fitz.Document,
    ranges: list[tuple[int, int]],
    headings: dict | None = None,
    spans: list[dict] | None = None,
    cache_dir: str | Path | None = None,
    dpi: int = pdf_ocr.OCR_DPI,
) -> Document:
    """把扫描版 PDF 的范围重建为 python-docx Document 对象。"""
    bounds = _page_bounds(ranges, spans, doc.page_count)
    pages = sorted(bounds)
    if not pages:
        raise ValueError("选区为空，无法生成 Word 文档")

    layouts = {
        page: pdf_ocr.get_page_layout(doc, page, cache_dir=cache_dir, dpi=dpi)
        for page in pages
    }
    analyses = {page: _analyze_page(page, layouts[page]) for page in pages}
    contexts = _section_contexts(headings or {}, doc.page_count - 1)
    deep_counts: dict[str, int] = {}

    output = Document()
    _configure_document(output)
    has_content = False
    current_para: list[OCRLine] = []

    def flush_paragraph() -> None:
        nonlocal current_para
        if current_para:
            is_list = _is_list_item(current_para[0].text)
            _add_paragraph(output, current_para, is_list=is_list)
            current_para = []

    for page_position, page_idx in enumerate(pages):
        data = analyses[page_idx]
        bands = bounds[page_idx]
        band_lines = [
            line for line in data.lines
            if _line_in_bands(line, data.height, bands)
        ]

        # 只保留与当前页内范围相交的图表区域，并裁掉区间外部分。
        clipped_regions: list[VisualRegion] = []
        for region in data.regions:
            intersections: list[VisualRegion] = []
            for lo, hi in bands:
                ry0 = max(region.y0, lo * data.height)
                ry1 = min(region.y1, hi * data.height)
                if ry1 - ry0 < 18:
                    continue
                anchor = region.anchor_y
                if region.side:
                    anchor = max(ry0, min(anchor, ry1))
                else:
                    anchor = ry0
                intersections.append(VisualRegion(
                    region.page, region.x0, ry0, region.x1, ry1,
                    region.kind, region.side, region.caption, anchor,
                ))
            clipped_regions.extend(intersections)
        data.regions = clipped_regions

        page_headings = list((headings or {}).get(page_idx) or [])
        events: list[dict] = []
        skipped_line_ids: set[int] = set()
        inserted_keys: set[str] = set()
        for item in page_headings:
            level, title = item[0], item[1]
            heading_y = item[2] if len(item) >= 3 else None
            title_key = _title_key(title)
            plain_key = _plain_heading_key(title)
            matched_line = None
            for line in band_lines:
                if id(line) in skipped_line_ids:
                    continue
                line_key = _title_key(line.text)
                if (
                    (title_key and (title_key in line_key or line_key in title_key)
                     and len(_compact(line.text)) <= len(_compact(title)) + 10)
                    or (plain_key and plain_key in line_key
                        and len(_compact(line.text)) <= len(plain_key) + 12)
                ):
                    matched_line = line
                    break
            if matched_line is not None:
                skipped_line_ids.add(id(matched_line))
                events.append({
                    "kind": "heading", "y": matched_line.y0 - 0.1,
                    "text": title, "level": level, "tree_heading": True,
                })
                inserted_keys.add(title_key)
                inserted_keys.add(plain_key)
            elif heading_y is not None and any(
                lo - 0.004 <= heading_y <= hi + 0.004 for lo, hi in bands
            ):
                # 树里已有页内锚点，但 OCR 没认出标题行：按锚点补回。
                events.append({
                    "kind": "heading",
                    "y": heading_y * data.height - 0.1,
                    "text": title, "level": level, "tree_heading": True,
                })
                inserted_keys.add(title_key)
                inserted_keys.add(plain_key)
            elif (
                heading_y is None
                and page_position == 0
                and not any(event.get("kind") == "heading" for event in events)
            ):
                # 旧版目录节点只有页锚点时的兜底。
                events.append({
                    "kind": "heading",
                    "y": bands[0][0] * data.height - 0.1,
                    "text": title, "level": level, "tree_heading": True,
                })
                inserted_keys.add(title_key)
                inserted_keys.add(plain_key)

        clean_lines: list[OCRLine] = []
        for line in band_lines:
            if id(line) in skipped_line_ids:
                continue
            clean_lines.append(line)
        cleaned_data = PageData(
            data.page, data.width, data.height, clean_lines,
            data.regions, data.body_left, data.body_right, data.body_height,
        )
        line_events, _body_h = _classify_lines(
            cleaned_data, contexts.get(page_idx), deep_counts
        )
        events.extend(line_events)
        events.extend({
            "kind": "image",
            "y": region.anchor_y if not region.side else region.anchor_y + 1,
            "region": region,
        } for region in data.regions)
        events.sort(key=lambda item: (item["y"], 0 if item["kind"] == "heading" else 1))

        for event in events:
            kind = event["kind"]
            if kind == "heading":
                flush_paragraph()
                level = max(1, min(int(event["level"]), 4))
                paragraph = output.add_heading(event["text"], level=level)
                if event.get("tree_heading") and has_content and level <= 2:
                    paragraph.paragraph_format.page_break_before = True
                has_content = True
            elif kind == "image":
                flush_paragraph()
                _insert_region_image(output, doc[page_idx], event["region"], dpi)
                has_content = True
            else:
                line = event["line"]
                if _should_start_new_paragraph(
                    current_para, line, data.body_left, data.body_height, data.width
                ):
                    flush_paragraph()
                    current_para = [line]
                else:
                    current_para.append(line)
                has_content = True

    flush_paragraph()
    return output


def build_scanned_docx(
    doc: fitz.Document,
    ranges: list[tuple[int, int]],
    dst: str | Path,
    headings: dict | None = None,
    spans: list[dict] | None = None,
    cache_dir: str | Path | None = None,
    dpi: int = pdf_ocr.OCR_DPI,
) -> Path:
    """把扫描版 PDF 的选定范围重建为结构化 Word 文档。"""
    output = build_scanned_document(
        doc, ranges, headings=headings, spans=spans,
        cache_dir=cache_dir, dpi=dpi,
    )
    output.save(dst)
    return Path(dst)


def document_to_text(document: Document, markdown: bool = False) -> str:
    """从重建后的 Word 结构提取 txt / markdown。"""
    blocks: list[str] = []
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue
        style_name = paragraph.style.name if paragraph.style is not None else ""
        match = re.match(r"Heading\s+(\d+)", style_name)
        if markdown and match:
            level = max(1, min(int(match.group(1)), 6))
            blocks.append(f"{'#' * level} {text}")
        else:
            blocks.append(text)
    if markdown:
        return "\n\n".join(blocks).rstrip() + ("\n" if blocks else "")
    return "\n\n".join(blocks).rstrip() + ("\n" if blocks else "")
