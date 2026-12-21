"""扫描版 PDF 正文的多级标题发现与页内锚点。

印刷目录通常只有章、节两级，教材正文还会有 3.1.1、1.、 （1） 等更多
层级。本模块在用户展开某个节点时，只扫描该节点的页内范围，重用 OCR
缓存，返回完整的下级标题子树，并记录每个标题的页内位置。
"""
from __future__ import annotations

import re
import uuid
from dataclasses import dataclass, field
from pathlib import Path

import fitz

from services import pdf_docx_builder as doc_builder
from services import pdf_ocr


@dataclass
class Candidate:
    kind: str                  # dotted / seq / paren / block
    title: str                 # 展示标题，含编号
    raw_title: str
    number: str | None
    explicit_level: int | None
    page: int
    y_ratio: float
    y_px: float


@dataclass
class TempNode:
    level: int
    title: str
    number: str | None
    kind: str
    page: int
    y_ratio: float
    start_anchor: dict
    end_anchor: dict | None = None
    children: list["TempNode"] = field(default_factory=list)


def _span_for_node(node: dict, page_count: int) -> tuple[tuple[int, float], tuple[int, float]]:
    """返回节点的半开页内范围：[(start_page, start_y), (end_page, end_y))。"""
    start_anchor = node.get("start_anchor")
    if start_anchor:
        start = (int(start_anchor["page"]), float(start_anchor.get("y", 0.0)))
    else:
        start = (int(node.get("start", 0)), 0.0)

    end_anchor = node.get("end_anchor")
    if end_anchor:
        end = (int(end_anchor["page"]), float(end_anchor.get("y", 0.0)))
    else:
        end_page = int(node.get("end", page_count))
        end = (min(end_page, page_count), 0.0)
    return start, end


def node_span(node: dict, page_count: int) -> dict:
    """供导出层使用的节点页内范围描述。"""
    start, end = _span_for_node(node, page_count)
    return {
        "start_page": start[0],
        "start_y": start[1],
        "end_page": end[0],
        "end_y": end[1],
    }


def _line_in_span(
    page: int, line: doc_builder.OCRLine, height: int,
    start: tuple[int, float], end: tuple[int, float],
) -> bool:
    (sp, sy), (ep, ey) = start, end
    if page < sp or page > ep:
        return False
    y0 = line.y0 / max(height, 1)
    y1 = line.y1 / max(height, 1)
    if page == sp and y1 < sy - 0.002:
        return False
    if page == ep:
        if page > sp and ey <= 0.002:
            return False
        if y0 >= ey - 0.001:
            return False
    return True


def _parse_candidate(
    line: doc_builder.OCRLine,
    parent_number: str | None,
    deep_counts: dict[str, int],
    prev_gap: float,
    next_gap: float,
    width: int,
    body_height: float,
    height: int,
) -> Candidate | None:
    value = line.text.strip()
    compact = doc_builder._compact(value)
    if not compact or len(compact) > 42:
        return None
    # 页眉里的“第三章”不是正文标题。
    if re.fullmatch(r"第[一二三四五六七八九十0-9]+章", compact):
        return None

    # 把 OCR 的 “3 ． 1.1” 统一成 “3.1.1”。
    value = re.sub(r"(?<=\d)\s*[．·]\s*(?=\d)", ".", value)

    # 1) 明确的多级编号：3.1.1 / 3.2.4 / 3.1.1.2
    dotted = re.match(
        r"^(\d{1,2}(?:\.\d{1,2}){2,})\s*([\u4e00-\u9fffA-Za-z].*)$",
        value,
    )
    if dotted:
        number, raw_title = dotted.groups()
        if (
            2 <= len(doc_builder._compact(raw_title)) <= 34
            and not re.search(r"[，。；？！]", raw_title)
        ):
            return Candidate(
                "dotted", f"{number} {raw_title}", raw_title, number,
                len(number.split(".")), line.page, line.y0 / height, line.y0,
            )

    # 1.5) OCR 把点号整个丢掉：321 数据加密与安全 / 311 个人信息及其保护。
    contiguous = re.match(r"^(\d{2,4})([\u4e00-\u9fff].*)$", value)
    if contiguous:
        digits, raw_title = contiguous.groups()
        is_year = len(digits) == 4 and digits[:2] in {"19", "20"}
        if (
            not is_year
            and 2 <= len(doc_builder._compact(raw_title)) <= 30
            and not re.search(r"[，。；？！]", raw_title)
        ):
            if parent_number and "." in parent_number:
                parent_digits = parent_number.replace(".", "")
                if digits.startswith(parent_digits) and len(digits) > len(parent_digits):
                    suffix = digits[len(parent_digits):]
                    number = parent_number + "." + ".".join(suffix)
                elif (
                    len(digits) == len(parent_digits)
                    and digits[0] == parent_digits[0]
                    and digits != parent_digits
                ):
                    number = parent_number + "." + digits[-1]
                else:
                    number = ".".join(digits)
            else:
                number = ".".join(digits)
            return Candidate(
                "dotted", f"{number} {raw_title}", raw_title, number,
                len(number.split(".")), line.page, line.y0 / height, line.y0,
            )

    # 2) OCR 丢失点号的 “3 1 个人信息” / “3 2 信息社会责任”。
    two_nums = re.match(r"^(\d{1,2})\s+(\d{1,2})\s*(.+)$", value)
    if two_nums:
        major, minor, raw_title = two_nums.groups()
        if (
            2 <= len(doc_builder._compact(raw_title)) <= 26
            and not re.search(r"[，。；？！]", raw_title)
        ):
            if parent_number and "." in parent_number:
                parent_parts = parent_number.split(".")
                if major == parent_parts[0]:
                    if minor == parent_parts[-1]:
                        deep_counts[parent_number] = deep_counts.get(parent_number, 0) + 1
                        number = f"{parent_number}.{deep_counts[parent_number]}"
                    else:
                        number = f"{parent_number}.{minor}"
                else:
                    number = f"{major}.{minor}"
            else:
                number = f"{major}.{minor}"
            return Candidate(
                "dotted", f"{number} {raw_title}", raw_title, number,
                len(number.split(".")), line.page, line.y0 / height, line.y0,
            )

    # 3) 单级编号：1. 概述 / -1·概述 / 冖4概述。
    seq_title = None
    seq_num = None
    m = re.match(r"^[-—一冖]\s*(\d{1,2})\s*[.、．·]?\s*(.+)$", value)
    if m:
        seq_num, seq_title = int(m.group(1)), m.group(2)
    else:
        m = re.match(r"^(\d{1,2})\s*[.、．·]\s*(.+)$", value)
        if m:
            seq_num, seq_title = int(m.group(1)), m.group(2)
    if seq_title is not None:
        title_compact = doc_builder._compact(seq_title)
        if (
            2 <= len(title_compact) <= 24
            and not re.search(r"[，。；？！]", seq_title)
            and not seq_title.startswith(("年", "月", "日"))
        ):
            return Candidate(
                "seq", f"{seq_num}. {seq_title}", seq_title, str(seq_num),
                None, line.page, line.y0 / height, line.y0,
            )

    # 4) 括号编号：（1）标题 / OCR 把数字识别成 D、l、I、0。
    paren = re.match(r"^[（(]?\s*(\d{1,2}|[DlI])\s*[)）]\s*(.+)$", value)
    if paren:
        raw_no, raw_title = paren.groups()
        no = 1 if raw_no in {"D", "l", "I"} else int(raw_no)
        if no == 0:
            no = 1
        title_compact = doc_builder._compact(raw_title)
        if (
            2 <= len(title_compact) <= 28
            and not re.search(r"[，。；？！]", raw_title)
        ):
            return Candidate(
                "paren", f"（{no}）{raw_title}", raw_title, str(no),
                None, line.page, line.y0 / height, line.y0,
            )

    # 5) 教材栏目名或居中独立短标题（如“问题与讨论”“开放源代码运动”）。
    clean_label = re.sub(r"^[^0-9A-Za-z\u4e00-\u9fff]+", "", compact)
    for label in doc_builder._LABELS:
        if label in clean_label and len(clean_label) <= len(label) + 3:
            return Candidate(
                "block", label, label, None, None,
                line.page, line.y0 / height, line.y0,
            )
    if doc_builder._looks_like_short_heading(
        line, prev_gap, next_gap, width, body_height
    ):
        cjk_count = len(re.findall(r"[\u4e00-\u9fff]", compact))
        alnum_count = len(re.findall(r"[A-Za-z0-9]", compact)) + cjk_count
        # 排除 OCR 伪代码/公式碎片，要求标题以中文为主。
        if cjk_count < 2 or (alnum_count and cjk_count / alnum_count < 0.40):
            return None
        title = re.sub(r"^[^0-9A-Za-z\u4e00-\u9fff]+", "", value).strip()
        if len(doc_builder._compact(title)) >= 3:
            return Candidate(
                "block", title, title, None, None,
                line.page, line.y0 / height, line.y0,
            )
    return None


def _repair_paren_sequences(nodes: list[TempNode]) -> None:
    for parent in nodes:
        children = parent.children
        for i, child in enumerate(children):
            if (
                child.kind == "paren" and child.title.startswith("（2）")
                and i > 0 and children[i - 1].kind == "block"
            ):
                previous = children[i - 1]
                previous.kind = "paren"
                previous.number = f"{parent.number}.1" if parent.number else "1"
                previous.title = f"（1）{previous.title}"
        _repair_paren_sequences(children)


def _make_temp_nodes(
    candidates: list[Candidate], parent: dict,
) -> tuple[list[TempNode], dict]:
    parent_level = int(parent.get("level", 1))
    parent_number = parent.get("number")
    virtual = TempNode(
        level=parent_level,
        title=str(parent.get("title", "")),
        number=parent_number,
        kind="virtual",
        page=int(parent.get("start", 0)),
        y_ratio=0.0,
        start_anchor={},
    )
    stack: list[TempNode] = [virtual]

    for cand in candidates:
        if cand.kind == "dotted":
            level = cand.explicit_level or (parent_level + 1)
            if level <= parent_level:
                continue
            while len(stack) > 1:
                top = stack[-1]
                is_ancestor = (
                    top.level < level
                    and (
                        top.number is None
                        or (cand.number or "").startswith(top.number + ".")
                    )
                )
                if is_ancestor:
                    break
                stack.pop()
            if stack[-1].level >= level:
                continue
            node = TempNode(
                level=level, title=cand.title, number=cand.number,
                kind="numbered", page=cand.page, y_ratio=cand.y_ratio,
                start_anchor={"page": cand.page, "y": round(cand.y_ratio, 6)},
            )
            stack[-1].children.append(node)
            stack.append(node)
        elif cand.kind == "seq":
            while len(stack) > 1 and stack[-1].kind in {"seq", "paren"}:
                stack.pop()
            parent_node = stack[-1]
            number = (
                f"{parent_node.number}.{cand.number}"
                if parent_node.number and cand.number else None
            )
            node = TempNode(
                level=parent_node.level + 1,
                title=cand.title, number=number, kind="seq",
                page=cand.page, y_ratio=cand.y_ratio,
                start_anchor={"page": cand.page, "y": round(cand.y_ratio, 6)},
            )
            parent_node.children.append(node)
            stack.append(node)
        elif cand.kind == "paren":
            while len(stack) > 1 and stack[-1].kind == "paren":
                stack.pop()
            parent_node = stack[-1]
            number = (
                f"{parent_node.number}.{cand.number}"
                if parent_node.number and cand.number else None
            )
            node = TempNode(
                level=parent_node.level + 1,
                title=cand.title, number=number, kind="paren",
                page=cand.page, y_ratio=cand.y_ratio,
                start_anchor={"page": cand.page, "y": round(cand.y_ratio, 6)},
            )
            parent_node.children.append(node)
            stack.append(node)
        else:
            # 栏目块不挂在上一组（1）（2）末尾节点下面，而是挂到
            # 最近的稳定编号节点，如“4.”或“2.”。
            parent_pos = len(stack) - 1
            while parent_pos > 0 and stack[parent_pos].kind == "paren":
                parent_pos -= 1
            parent_node = stack[parent_pos]
            node = TempNode(
                level=parent_node.level + 1,
                title=cand.title, number=None, kind="block",
                page=cand.page, y_ratio=cand.y_ratio,
                start_anchor={"page": cand.page, "y": round(cand.y_ratio, 6)},
            )
            # 栏目块可单独选择，但不改变后续编号标题的父级关系。
            parent_node.children.append(node)
    return virtual.children, virtual


def _assign_ends(nodes: list[TempNode], parent_end: dict) -> None:
    for i, node in enumerate(nodes):
        if i + 1 < len(nodes):
            node.end_anchor = dict(nodes[i + 1].start_anchor)
        else:
            node.end_anchor = dict(parent_end)
        _assign_ends(node.children, node.end_anchor)


def _node_to_dict(node: TempNode, total_pages: int) -> dict:
    start_anchor = dict(node.start_anchor)
    end_anchor = dict(node.end_anchor or {"page": total_pages, "y": 0.0})
    start_page = int(start_anchor["page"])
    end_page = int(end_anchor["page"])
    end_y = float(end_anchor.get("y", 0.0))
    legacy_end = end_page if end_y <= 0.002 else end_page + 1
    legacy_end = max(start_page + 1, min(total_pages, legacy_end))
    return {
        "id": uuid.uuid4().hex,
        "title": node.title,
        "level": node.level,
        "start": start_page,
        "end": legacy_end,
        "number": node.number,
        "start_anchor": start_anchor,
        "end_anchor": end_anchor,
        "children_loaded": True,
        "children": [_node_to_dict(child, total_pages) for child in node.children],
    }


def discover_descendant_headings(
    doc: fitz.Document,
    parent: dict,
    cache_dir: str | Path | None = None,
    dpi: int = pdf_ocr.OCR_DPI,
) -> list[dict]:
    """扫描 parent 的页内范围，返回完整下级标题树。"""
    start, end = _span_for_node(parent, doc.page_count)
    sp, sy = start
    ep, ey = end
    last_page = ep if ey > 0.002 else ep - 1
    pages = list(range(max(0, sp), min(last_page, doc.page_count - 1) + 1))
    if not pages:
        return []

    parent_level = int(parent.get("level", 1))
    parent_number = parent.get("number")
    parent_title_key = doc_builder._title_key(str(parent.get("title", "")))
    parent_start = parent.get("start_anchor")
    deep_counts: dict[str, int] = {}
    candidates: list[Candidate] = []

    for page in pages:
        layout = pdf_ocr.get_page_layout(doc, page, cache_dir=cache_dir, dpi=dpi)
        data = doc_builder._analyze_page(page, layout)
        scoped: list[tuple[int, doc_builder.OCRLine]] = []
        for index, line in enumerate(data.lines):
            if not _line_in_span(page, line, data.height, start, end):
                continue
            scoped.append((index, line))
        for pos, (index, line) in enumerate(scoped):
            # 不把父节点自己的标题当成子节点。
            key = doc_builder._title_key(line.text)
            y_ratio = line.y0 / max(data.height, 1)
            if page == sp:
                near_start = y_ratio < (float(parent_start.get("y", 0.0)) + 0.045 if parent_start else 0.16)
                if near_start and parent_title_key and (
                    parent_title_key in key or key in parent_title_key
                ):
                    continue
            prev_gap = (
                line.y0 - scoped[pos - 1][1].y1 if pos > 0 else 10_000.0
            )
            next_gap = (
                scoped[pos + 1][1].y0 - line.y1
                if pos + 1 < len(scoped) else 10_000.0
            )
            cand = _parse_candidate(
                line, parent_number, deep_counts,
                prev_gap, next_gap, data.width, data.body_height, data.height,
            )
            if cand is None:
                continue
            # 连续 OCR 行可能重复识别同一个标题，按页内坐标去重。
            if any(
                old.page == cand.page
                and abs(old.y_px - cand.y_px) < 18
                and old.raw_title == cand.raw_title
                for old in candidates
            ):
                continue
            candidates.append(cand)

    roots, _virtual = _make_temp_nodes(candidates, parent)
    _repair_paren_sequences(roots)
    parent_end = {"page": ep, "y": round(ey, 6)}
    _assign_ends(roots, parent_end)
    return [_node_to_dict(node, doc.page_count) for node in roots]


def find_node(nodes: list[dict], node_id: str) -> dict | None:
    for node in nodes:
        if node.get("id") == node_id:
            return node
        found = find_node(node.get("children") or [], node_id)
        if found is not None:
            return found
    return None
