"""目录解析：识别标题样式 → 章节树；无标题样式时走降级链。

降级链（mode 依次为 styles → toc → heuristic → plain）：
1. styles   标题样式（Heading N / 标题 N 等，读 XML 三字段匹配）
2. toc      TOC 域（fldSimple/fldChar 的 instr 含 TOC）→ 解析目录行 → 正文定位
3. heuristic 显式字号 > 正文基准且加粗，按字号分级
4. plain    全部失败，前端改为按段落区间手动选择
"""
import re
import uuid
from dataclasses import dataclass, field
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

# 中文数字 → 级别
CN_NUMS = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
TITLE_STYLE_PREFIXES = ("heading", "title", "h")  # 归一化后的前缀
HEURISTIC_MIN_LEN = 4  # 启发式标题的最短文本长度，滤掉"目录"等短词
# 字号分级阈值（pt）：> 阈值即归为该级
SIZE_LEVELS = [(15.5, 1), (13.5, 2), (11.5, 3), (0.0, 4)]


@dataclass
class ChapterNode:
    id: str
    title: str
    level: int
    start: int  # 全局段落序号，半开区间 [start, end)
    end: int
    children: list["ChapterNode"] = field(default_factory=list)
    number: str | None = None
    start_anchor: dict | None = None   # PDF: {page, y}，y 为页内 0~1 位置
    end_anchor: dict | None = None
    children_loaded: bool = True

    def to_dict(self) -> dict:
        return {
            "id": self.id,
            "title": self.title,
            "level": self.level,
            "start": self.start,
            "end": self.end,
            "number": self.number,
            "start_anchor": self.start_anchor,
            "end_anchor": self.end_anchor,
            "children_loaded": self.children_loaded,
            "children": [c.to_dict() for c in self.children],
        }


# ---------- 样式匹配 ----------

def normalize_style_name(name: str) -> str:
    s = re.sub(r"[一-鿿]", "", name.lower())  # 去掉所有中文字符
    return re.sub(r"[\s_\-\.]+", "", s)


def match_heading_level(name: str) -> int | None:
    """输入 w:name / w:altName 的原始值，返回标题级别 1-9 或 None。"""
    if not name:
        return None
    n = normalize_style_name(name)
    for prefix in TITLE_STYLE_PREFIXES:
        m = re.fullmatch(re.escape(prefix) + r"(\d{1,2})", n)
        if m:
            return int(m.group(1))
    if "标题" in name:
        for cn, num in CN_NUMS.items():
            if cn in name:
                return num
        m = re.search(r"\d+", name)
        if m:
            return int(m.group())
    return None


def build_heading_level_map(doc: Document) -> dict[str, int]:
    """style_id -> 标题级别。读 w:name 与 w:altName 两个字段。"""
    result = {}
    for style in doc.styles:
        el = style._element
        names = []
        name_el = el.find(qn("w:name"))
        alt_el = el.find(qn("w:altName"))
        if name_el is not None:
            names.append(name_el.get(qn("w:val")))
        if alt_el is not None:
            names.append(alt_el.get(qn("w:val")))
        lvl = next((match_heading_level(n) for n in names if n), None)
        if lvl:
            result[style.style_id] = lvl
    return result


# ---------- 段落遍历 ----------

def all_paragraphs(doc: Document) -> list[tuple[object, object, int]]:
    """深度遍历 body 内所有 w:p，返回 [(p元素, 所属顶层body元素, 全局序号)]。

    document.paragraphs 只含 body 直接子级段落，不含表格内的段落；
    全局序号用于切片定位，必须覆盖表格内段落。
    """
    body = doc.element.body
    items = []
    for el in body.iter(qn("w:p")):
        top = el
        while top.getparent() is not body:
            top = top.getparent()
        items.append((el, top, len(items)))
    return items


def para_text(p_el) -> str:
    return "".join(t.text or "" for t in p_el.iter(qn("w:t")))


def para_style_id(p_el) -> str | None:
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        return None
    pStyle = pPr.find(qn("w:pStyle"))
    if pStyle is None:
        return None
    return pStyle.get(qn("w:val"))


def is_heading_para(p_el, level_map: dict[str, int]) -> int | None:
    sid = para_style_id(p_el)
    return level_map.get(sid) if sid else None


def first_run_size(p_el) -> float | None:
    """第一个 run 的显式字号（pt），None 表示继承/无 run。"""
    r = p_el.find(qn("w:r"))
    if r is None:
        return None
    rPr = r.find(qn("w:rPr"))
    if rPr is None:
        return None
    sz = rPr.find(qn("w:sz"))
    if sz is None:
        return None
    try:
        return int(sz.get(qn("w:val"))) / 2.0
    except (TypeError, ValueError):
        return None


def first_run_bold(p_el) -> bool:
    r = p_el.find(qn("w:r"))
    if r is None:
        return False
    rPr = r.find(qn("w:rPr"))
    if rPr is None:
        return False
    b = rPr.find(qn("w:b"))
    return b is not None and b.get(qn("w:val"), "1") != "0"


# ---------- 降级链 ----------

def find_toc_entries(doc: Document) -> tuple[list[tuple[int, str, int]], int] | None:
    """扫描所有 pStyle 以 TOC 开头的段落（Word 目录域的产物）。

    不依赖 fldChar/fldSimple 的具体结构：Word 无论用哪种域变体，
    目录项段落样式必然是 TOC1/TOC2/...。返回 ([(level, title, idx)], 正文搜索起点)。
    """
    entries: list[tuple[int, str, int]] = []
    for p_el, top, idx in all_paragraphs(doc):
        sid = para_style_id(p_el) or ""
        if not sid.upper().startswith("TOC"):
            continue
        m = re.search(r"\d+", sid)
        lvl = int(m.group()) if m else 1
        entries.append((lvl, strip_page_number(para_text(p_el).strip()), idx))
    if not entries:
        return None
    after_idx = entries[-1][2]  # 正文搜索从最后一个目录项之后开始
    return entries, after_idx


def strip_page_number(text: str) -> str:
    """去掉目录行末尾的制表符 + 页码。"""
    # 去掉 \t\d+$ 或 \s+\d+$ 与尾随点
    m = re.match(r"^(.*?)(?:\t|\s+)?\d+\s*$", text)
    return (m.group(1) if m else text).strip().rstrip(".")


def locate_in_body(doc: Document, title: str, after_idx: int) -> int | None:
    """在正文中搜索第一个文本等于 title 的段落，返回全局序号。"""
    for p_el, top, idx in all_paragraphs(doc):
        if idx < after_idx:
            continue
        if para_text(p_el).strip() == title:
            return idx
    return None


def heuristic_headings(doc: Document, paras: list[tuple[object, object, int]],
                       base_pt: float = 11.0) -> list[tuple[int, str, int]]:
    """字号启发式：显式字号 > base 且加粗的段落视为标题，按字号分级。"""
    result = []
    for p_el, top, idx in paras:
        text = para_text(p_el).strip()
        size = first_run_size(p_el)
        if not text or len(text) < HEURISTIC_MIN_LEN:
            continue
        if not (size and size > base_pt and first_run_bold(p_el)):
            continue
        level = next((lv for th, lv in SIZE_LEVELS if size > th), 4)
        result.append((level, text, idx))
    return result


# ---------- 章节树 ----------

def build_tree(headings: list[tuple], total: int) -> list[ChapterNode]:
    """headings: [(level, title, start[, number])]，同级区间到下一标题 start。"""
    if total <= 0 or not headings:
        return []

    # 防御性整理：即使书签或 OCR 偶尔把后一个标题定位到前一页，也保持
    # “文档顺序中的起点单调不减”，不允许子节点倒挂到父章节之前。
    normalized: list[tuple[int, str, int, str | None]] = []
    last_start = -1
    for item in headings:
        level, title, start = item[0], item[1], item[2]
        number = item[3] if len(item) >= 4 else None
        safe_level = max(1, min(int(level), 9))
        safe_start = max(0, min(int(start), total - 1))
        if safe_start < last_start:
            safe_start = last_start
        normalized.append((safe_level, title, safe_start, number))
        last_start = safe_start

    roots: list[ChapterNode] = []
    stack: list[tuple[ChapterNode, int]] = []
    for level, title, start, number in normalized:
        node = ChapterNode(id=uuid.uuid4().hex, title=title, level=level,
                           start=start, end=total, number=number)
        while stack and level <= stack[-1][1]:
            stack.pop()
        if stack:
            stack[-1][0].children.append(node)
        else:
            roots.append(node)
        stack.append((node, level))

    def assign_ends(nodes: list[ChapterNode], parent_end: int) -> None:
        for i, n in enumerate(nodes):
            n.end = nodes[i + 1].start if i + 1 < len(nodes) else parent_end
            if n.end <= n.start:  # 防空区间（OCR 目录页码撞车等）
                n.end = min(total, n.start + 1)
            assign_ends(n.children, n.end)

    assign_ends(roots, total)
    return roots


# ---------- 主入口 ----------

def parse_docx(path: str | Path) -> dict:
    doc = Document(path)
    paras = all_paragraphs(doc)
    total = len(paras)

    # 主路径：标题样式
    level_map = build_heading_level_map(doc)
    headings = [(lvl, para_text(p_el).strip(), idx)
                for p_el, top, idx in paras
                if (lvl := is_heading_para(p_el, level_map)) and para_text(p_el).strip()]

    mode = "styles"
    if len(headings) < 2:
        # 次路径：TOC 域
        found = find_toc_entries(doc)
        if found:
            entries, after_idx = found
            located = []
            for lvl, title, _idx in entries:
                start = locate_in_body(doc, title, after_idx)
                if start is not None:
                    located.append((lvl, title, start))
            if len(located) >= 2:
                headings = located
                mode = "toc"
    if len(headings) < 2:
        # 三级：字号启发式
        headings = heuristic_headings(doc, paras)
        if len(headings) >= 2:
            mode = "heuristic"
    if len(headings) < 2:
        mode = "plain"
        headings = []

    chapters = build_tree(headings, total) if headings else []
    title = headings[0][1] if headings else Path(path).stem
    return {
        "mode": mode,
        "title": title,
        "total_paragraphs": total,
        "chapters": [c.to_dict() for c in chapters],
    }
