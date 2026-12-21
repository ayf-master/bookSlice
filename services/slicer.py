"""切片：复制原文件 → 删除选区外的 body 元素。

设计原则：不新建文档、不做元素 deepcopy，styles/media/relationships/
页眉页脚全部原样保留，排版零损失。

判定规则：
- 顶层 body 元素按其"第一个段落序号"是否落在选区决定保留/删除
- 表格整体保留/整体删除（不做单元格级操作）
- 铁律 1：body 末尾 sectPr 永不删（含页面尺寸/边距）
- 铁律 2：保留内容以 w:tbl 结尾时补一个空 w:p（OOXML 禁止 body 以表格结尾）
"""
import shutil
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from services import docx_parser


def merge_ranges(ranges: list[tuple[int, int]]) -> list[tuple[int, int]]:
    """合并/去重半开区间 [(start, end)]，返回排序后的合并结果。"""
    rs = sorted((a, b) for a, b in ranges if b > a)
    merged: list[list[int]] = []
    for a, b in rs:
        if merged and a <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], b)
        else:
            merged.append([a, b])
    return [(a, b) for a, b in merged]


def slice_docx(src: str | Path, ranges: list[tuple[int, int]],
               dst: str | Path) -> None:
    ranges = merge_ranges(ranges)
    if not ranges:
        raise ValueError("选区为空，拒绝切片")

    shutil.copy2(src, dst)
    doc = Document(dst)
    body = doc.element.body
    paras = docx_parser.all_paragraphs(doc)

    # 顶层元素 → 其第一个段落序号（无段落的杂项元素返回 None → 删除）
    first_idx = {}
    for p_el, top, idx in paras:
        if top not in first_idx:
            first_idx[top] = idx

    def in_range(idx: int) -> bool:
        return any(a <= idx < b for a, b in ranges)

    keep = []
    for el in list(body.iterchildren()):
        if el.tag == qn("w:sectPr"):
            keep.append(el)  # 铁律 1
            continue
        idx = first_idx.get(el)
        if idx is not None and in_range(idx):
            keep.append(el)

    keep_ids = {id(e) for e in keep}
    for el in list(body.iterchildren()):
        if id(el) not in keep_ids:
            body.remove(el)

    # 铁律 2：body 以表格结尾（排除 sectPr）时补空段落
    content = [e for e in body.iterchildren() if e.tag != qn("w:sectPr")]
    if content and content[-1].tag == qn("w:tbl"):
        body.add_p()

    doc.save(dst)
