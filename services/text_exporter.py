"""文本导出：按全局段落区间提取 txt / markdown。

- txt：段落一行，标题段前插空行，空段落提供结构空行
- markdown：标题 → #×level；有 numPr 的列表段 → "- "；表格 → md 表格；图片 v1 跳过
"""
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from services import docx_parser


def _in_ranges(idx: int, ranges: list[tuple[int, int]]) -> bool:
    return any(a <= idx < b for a, b in ranges)


def _table_to_md(table) -> str:
    rows = []
    for row in table.rows:
        cells = [c.text.strip().replace("\n", " ") for c in row.cells]
        rows.append(cells)
    if not rows:
        return ""
    ncols = max(len(r) for r in rows)
    rows = [r + [""] * (ncols - len(r)) for r in rows]
    out = ["| " + " | ".join(rows[0]) + " |",
           "|" + "---|" * ncols]
    out += ["| " + " | ".join(r) + " |" for r in rows[1:]]
    return "\n".join(out)


def _has_numpr(p_el) -> bool:
    pPr = p_el.find(qn("w:pPr"))
    return pPr is not None and pPr.find(qn("w:numPr")) is not None


def _load(doc_or_path):
    """接受 Document 对象或路径。docx.Document 是工厂函数，isinstance 不可用。"""
    if hasattr(doc_or_path, "element") and hasattr(doc_or_path, "paragraphs"):
        return doc_or_path
    return Document(doc_or_path)


def export_txt(doc_or_path, ranges: list[tuple[int, int]]) -> str:
    doc = _load(doc_or_path)
    level_map = docx_parser.build_heading_level_map(doc)
    lines: list[str] = []
    for p_el, top, idx in docx_parser.all_paragraphs(doc):
        if not _in_ranges(idx, ranges):
            continue
        text = docx_parser.para_text(p_el).strip()
        if not text:
            if lines and lines[-1] != "":
                lines.append("")
            continue
        if docx_parser.is_heading_para(p_el, level_map) and lines and lines[-1] != "":
            lines.append("")  # 标题前空行
        lines.append(text)
    while lines and lines[0] == "":
        lines.pop(0)
    while lines and lines[-1] == "":
        lines.pop()
    return "\n".join(lines) + ("\n" if lines else "")


def export_markdown(doc_or_path, ranges: list[tuple[int, int]]) -> str:
    doc = _load(doc_or_path)
    level_map = docx_parser.build_heading_level_map(doc)
    paras = docx_parser.all_paragraphs(doc)
    first_idx = {}
    for p_el, top, idx in paras:
        first_idx.setdefault(top, idx)
    tables = {t._element: t for t in doc.tables}

    lines: list[str] = []
    for el in doc.element.body.iterchildren():
        idx = first_idx.get(el)
        if idx is None or not _in_ranges(idx, ranges):
            continue
        if el.tag == qn("w:tbl"):
            lines.append(_table_to_md(tables[el]))
        elif el.tag == qn("w:p"):
            lvl = docx_parser.is_heading_para(el, level_map)
            text = docx_parser.para_text(el).strip()
            if not text:
                continue
            if lvl:
                lines.append(f"{'#' * min(lvl, 6)} {text}")
            elif _has_numpr(el):
                lines.append(f"- {text}")
            else:
                lines.append(text)
        if lines:
            lines.append("")  # 元素间空行
    return ("\n".join(lines).rstrip() + "\n") if lines else ""
