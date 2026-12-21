"""PDF 电子书支持：书签解析、按页切片、文本/markdown 导出。

与 docx 的差异：
- 目录来自书签（outline），无书签时降级为按页手动选择（mode="plain"）
- 章节区间单位为"页"（0-based 半开），非段落序号
- 图片渲染无需 Word（页面直接转 PNG）
- 扫描版 PDF（无文本层）txt 导出为空，解析时检测并标记
"""
from pathlib import Path

import fitz

from config import DPI
from services import pdf_ocr


def parse_pdf(path: str | Path) -> dict:
    """书签 → 章节树；无书签 → plain 模式（附每页摘要）。

    返回：{mode, title, total_pages, scanned, chapters, page_previews}
    """
    doc = fitz.open(path)
    try:
        total = doc.page_count
        bookmarks = doc.get_toc(simple=True)  # [(level, title, page1based)]
        # 扫描版检测：采样前 30 页，有文本页占比 < 10% 视为无文本层
        sampled = min(total, 30)
        pages_with_text = sum(1 for i in range(sampled)
                              if doc[i].get_text().strip())
        scanned = sampled > 0 and pages_with_text / sampled < 0.1

        if len(bookmarks) >= 2:
            # 书签 → 章节树；页码 1-based → 0-based 半开区间
            headings = [(lvl, title.strip(), max(page - 1, 0))
                        for lvl, title, page in bookmarks if title.strip()]
            from services.docx_parser import build_tree
            chapters = [c.to_dict() for c in build_tree(headings, total)]
            return {
                "mode": "styles",  # 前端语义：有目录结构
                "title": chapters[0]["title"] if chapters else Path(path).stem,
                "total_pages": total,
                "scanned": scanned,
                "chapters": chapters,
            }

        # 扫描版且 OCR 可用：识别目录页 + 页脚页码映射 → 章节树
        if scanned and pdf_ocr.OCR_AVAILABLE:
            tree = pdf_ocr.build_ocr_tree(doc, Path(path).stem)
            if tree:
                return tree

        # 无书签（且无 OCR 目录）：plain 模式，每页给摘要
        if total <= 200:  # 页数少时全量给摘要，否则只给前 200 页
            previews = [_page_preview(doc, i) for i in range(total)]
        else:
            previews = [_page_preview(doc, i) for i in range(200)]
        # OCR 可用时，扫描版前 10 页给 OCR 摘要（用户能看到内容而非"无文本"）
        if scanned and pdf_ocr.OCR_AVAILABLE:
            for i in range(min(10, len(previews))):
                if not doc[i].get_text().strip():
                    text = pdf_ocr.ocr_page(doc, i).strip().replace("\n", " ")
                    previews[i] = text[:60] if text else previews[i]
        return {
            "mode": "plain",
            "title": Path(path).stem,
            "total_pages": total,
            "scanned": scanned,
            "chapters": [],
            "page_previews": previews,
        }
    finally:
        doc.close()


def _page_preview(doc, i: int, max_len: int = 60) -> str:
    text = doc[i].get_text().strip().replace("\n", " ")
    return text[:max_len] if text else "（无文本，可能为图片页）"


def slice_pdf(src: str | Path, ranges: list[tuple[int, int]],
              dst: str | Path) -> None:
    """按页切片：保留选区覆盖的页（含跨页边界的页）。"""
    from services.slicer import merge_ranges
    ranges = merge_ranges(ranges)
    if not ranges:
        raise ValueError("选区为空，拒绝切片")
    page_count = _page_count(src)
    pages = set()
    for a, b in ranges:
        pages.update(range(max(a, 0), min(b, page_count)))
    if not pages:
        raise ValueError("选区超出文档范围")
    doc = fitz.open(src)
    try:
        doc.select(sorted(pages))  # 只保留选中页（in-place），随后 save
        doc.save(dst)
    finally:
        doc.close()


def slice_pdf_spans(src: str | Path, spans: list[dict], dst: str | Path) -> None:
    """按页内锚点裁切 PDF。

    spans 为半开范围：
    {start_page, start_y, end_page, end_y}，y 为页内 0~1 位置。
    通过 CropBox 只显示页内指定区域，底层原始扫描图不被重采样。
    """
    if not spans:
        raise ValueError("选区为空，拒绝切片")
    src_doc = fitz.open(src)
    out_doc = fitz.open()
    try:
        for span in spans:
            sp = max(0, min(int(span.get("start_page", 0)), src_doc.page_count - 1))
            ep = max(0, min(int(span.get("end_page", src_doc.page_count)), src_doc.page_count))
            sy = max(0.0, min(float(span.get("start_y", 0.0)), 1.0))
            ey = max(0.0, min(float(span.get("end_y", 0.0)), 1.0))
            if ey <= 0.002 and ep > sp:
                last = ep - 1
                ey = 1.0
            else:
                last = min(ep, src_doc.page_count - 1)
            if last < sp:
                continue
            for page_idx in range(sp, last + 1):
                out_doc.insert_pdf(src_doc, from_page=page_idx, to_page=page_idx)
                page = out_doc[-1]
                y0 = sy if page_idx == sp else 0.0
                y1 = ey if page_idx == last else 1.0
                if y0 <= 0.002 and y1 >= 0.998:
                    continue
                visual_rect = fitz.Rect(
                    page.rect.x0,
                    page.rect.y0 + page.rect.height * y0,
                    page.rect.x1,
                    page.rect.y0 + page.rect.height * y1,
                )
                # CropBox 使用未旋转页面坐标；derotation_matrix 把可视坐标
                # 转回 MediaBox 坐标系（扫描教材常见 rotation=270）。
                crop_box = visual_rect * page.derotation_matrix
                page.set_cropbox(crop_box)
        if out_doc.page_count == 0:
            raise ValueError("选区超出文档范围")
        out_doc.save(dst)
    finally:
        out_doc.close()
        src_doc.close()


def _page_count(path: str | Path) -> int:
    with fitz.open(path) as d:
        return d.page_count


def export_pdf_text(src: str | Path, ranges: list[tuple[int, int]]) -> str:
    """按页提取纯文本，页间空行分隔。"""
    from services.slicer import merge_ranges
    ranges = merge_ranges(ranges)
    parts: list[str] = []
    with fitz.open(src) as doc:
        for a, b in ranges:
            for i in range(a, min(b, doc.page_count)):
                text = doc[i].get_text().strip()
                if text:
                    parts.append(text)
    return "\n\n".join(parts) + ("\n" if parts else "")


def export_pdf_markdown(src: str | Path, ranges: list[tuple[int, int]],
                        bookmarks: list[tuple[int, str, int]]) -> str:
    """页文本 + 页首书签标题转 # 标题。书签页码 1-based。"""
    from services.slicer import merge_ranges
    ranges = merge_ranges(ranges)
    # 页 → 该页首的书签标题（同页多个书签取最深层级之前的顺序）
    page_titles: dict[int, list[tuple[int, str]]] = {}
    for lvl, title, page in bookmarks:
        page_titles.setdefault(page - 1, []).append((lvl, title))

    lines: list[str] = []
    with fitz.open(src) as doc:
        for a, b in ranges:
            for i in range(a, min(b, doc.page_count)):
                for lvl, title in page_titles.get(i, []):
                    lines.append(f"{'#' * min(lvl, 6)} {title}")
                text = doc[i].get_text().strip()
                if text:
                    lines.append(text)
    return "\n\n".join(lines).rstrip() + ("\n" if lines else "")


def export_pdf_docx(src: str | Path, ranges: list[tuple[int, int]],
                    dst: str | Path, scanned: bool = False,
                    headings: dict[int, list[tuple[int, str]]] | None = None,
                    spans: list[dict] | None = None,
                    cache_dir: str | Path | None = None) -> Path:
    """选区页 → docx（文本层或 OCR 内容，章节起始页标题用 Heading 样式）。

    headings: {页(0-based): [(level, title)]}，通常来自书签或 OCR 章节树。
    正文按行分段；页间用分页符。扫描版 scanned=True 时逐页 OCR。
    """
    from services.slicer import merge_ranges

    ranges = merge_ranges(ranges)
    headings = headings or {}
    if scanned:
        # 扫描版按 OCR 行坐标重建自然段、标题与图表区域，避免逐行成段
        # 以及页眉/页码/竖排装饰字进入 Word。
        from services.pdf_docx_builder import build_scanned_docx
        with fitz.open(src) as doc:
            return build_scanned_docx(
                doc, ranges, dst, headings=headings,
                spans=spans, cache_dir=cache_dir,
            )

    from docx import Document
    from docx.enum.text import WD_BREAK
    out = Document()
    first = True
    with fitz.open(src) as doc:
        for a, b in ranges:
            for i in range(a, min(b, doc.page_count)):
                if not first:
                    out.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
                first = False
                for item in headings.get(i, []):
                    lvl, title = item[0], item[1]
                    out.add_heading(title, level=min(lvl, 6))
                text = doc[i].get_text().strip()
                for line in text.split("\n"):
                    if line.strip():
                        out.add_paragraph(line.strip())
    out.save(dst)
    return Path(dst)


def render_pdf_to_images(src: str | Path, out_dir: Path,
                         dpi: int = DPI) -> list[Path]:
    """PDF 页面直接转 PNG（无需 Word）。页码从 1 开始。"""
    out_dir.mkdir(parents=True, exist_ok=True)
    pngs: list[Path] = []
    with fitz.open(src) as doc:
        for i, page in enumerate(doc):
            p = out_dir / f"p_{i + 1:04d}.png"
            page.get_pixmap(dpi=dpi).save(p)
            pngs.append(p)
    return pngs
