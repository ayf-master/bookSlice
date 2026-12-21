"""扫描版 PDF 的 OCR 支持（Windows 自带 OCR，WinRT 后端）。

能力：
- `ocr_page()`：单页渲染 + 识别 → 文本（导出 txt/md 用）
- `build_page_map()`：逐页识别页脚页码，建立 物理页 → 书内页码 映射
- `find_toc()`：在前部页面里找目录页（"目录"字样），解析出目录条目
- `build_ocr_tree()`：目录条目 + 页码映射 → 章节树（复用 docx_parser.build_tree）

要点：
- OCR 引擎用系统自带的 Windows.Media.Ocr（zh-CN），零额外安装；
  探测失败时 `OCR_AVAILABLE=False`，上层保持原有降级逻辑
- 目录页码是"书内页码"，与 PDF 物理页有偏移（封面/前言/目录占页），
  必须用页脚页码映射表换算；页脚识别率不足时放弃 OCR 目录（返回 None）
- 异步 WinRT API 用 asyncio.run 包装为同步调用，Flask 请求线程中可用
"""
from __future__ import annotations

import asyncio
import json
import re
import tempfile
from collections import Counter
from pathlib import Path

import fitz

from config import DPI

OCR_DPI = 200       # 整页识别分辨率
FOOTER_DPI = 300    # 页脚识别分辨率（小字）
FOOTER_RATIO = 0.13  # 页脚区域 = 页面底部 13%

try:  # 探测 WinRT OCR 可用性（仅 Windows）
    from winrt.windows.globalization import Language
    from winrt.windows.graphics.imaging import BitmapDecoder
    from winrt.windows.media.ocr import OcrEngine
    from winrt.windows.storage import FileAccessMode, StorageFile
    OCR_AVAILABLE = True
except ImportError:
    Language = BitmapDecoder = OcrEngine = FileAccessMode = StorageFile = None
    OCR_AVAILABLE = False

_tmp_png = Path(tempfile.gettempdir()) / "bookslice_ocr.png"


# ---------- 引擎 ----------

async def _recognize_async(png: Path, engine) -> str:
    f = await StorageFile.get_file_from_path_async(str(png.resolve()))
    stream = await f.open_async(FileAccessMode.READ)
    dec = await BitmapDecoder.create_async(stream)
    bmp = await dec.get_software_bitmap_async()
    res = await engine.recognize_async(bmp)
    return "\n".join(line.text for line in res.lines)


async def _lines_async(png: Path, engine):
    """返回 [(text, x, y, w)]，word 级坐标（目录解析用）。"""
    f = await StorageFile.get_file_from_path_async(str(png.resolve()))
    stream = await f.open_async(FileAccessMode.READ)
    dec = await BitmapDecoder.create_async(stream)
    bmp = await dec.get_software_bitmap_async()
    res = await engine.recognize_async(bmp)
    out = []
    for line in res.lines:
        for w in line.words:
            r = w.bounding_rect
            out.append((w.text, r.x, r.y, r.width))
    return out


async def _layout_async(png: Path, engine):
    """返回 OCR 行级布局：[{text, x0, y0, x1, y1}]。

    与 _lines_async 不同，这里保留 Windows OCR 自带的视觉行分组。
    后续重新按坐标聚类会把标点、跨栏文字拆开，反而不如直接使用行框稳定。
    """
    f = await StorageFile.get_file_from_path_async(str(png.resolve()))
    stream = await f.open_async(FileAccessMode.READ)
    dec = await BitmapDecoder.create_async(stream)
    bmp = await dec.get_software_bitmap_async()
    res = await engine.recognize_async(bmp)
    lines = []
    for line in res.lines:
        rects = [w.bounding_rect for w in line.words]
        if not rects:
            continue
        lines.append({
            "text": line.text,
            "x0": min(r.x for r in rects),
            "y0": min(r.y for r in rects),
            "x1": max(r.x + r.width for r in rects),
            "y1": max(r.y + r.height for r in rects),
        })
    return lines


def _engine():
    """创建（不缓存跨线程）中文 OCR 引擎；失败回退用户语言。"""
    eng = OcrEngine.try_create_from_language(Language("zh-CN"))
    if eng is not None:
        return eng
    return OcrEngine.try_create_from_user_profile_languages()


def ocr_png(png: Path, engine=None) -> str:
    """同步识别一张 PNG 图片。"""
    return asyncio.run(_recognize_async(png, engine or _engine()))


def ocr_page(doc: fitz.Document, idx: int, dpi: int = OCR_DPI,
             clip: fitz.Rect | None = None) -> str:
    """渲染页面（可选区域）并 OCR。"""
    page = doc[idx]
    pix = page.get_pixmap(dpi=dpi, clip=clip)
    pix.save(_tmp_png)
    return ocr_png(_tmp_png)


def ocr_page_layout(
    doc: fitz.Document, idx: int, dpi: int = OCR_DPI,
    clip: fitz.Rect | None = None,
) -> dict:
    """渲染一页并返回带像素坐标的 OCR 行布局。"""
    page = doc[idx]
    pix = page.get_pixmap(dpi=dpi, clip=clip)
    pix.save(_tmp_png)
    return {
        "width": pix.width,
        "height": pix.height,
        "lines": asyncio.run(_layout_async(_tmp_png, _engine())),
    }


def get_page_layout(
    doc: fitz.Document, idx: int, cache_dir: str | Path | None = None,
    dpi: int = OCR_DPI,
) -> dict:
    """读取带磁盘缓存的 OCR 行布局。

    章节展开和最终导出会反复访问同一页；缓存后只识别一次，后续直接复用
    行文字与坐标，确保章节树和切片边界使用同一份数据。
    """
    cache_path = None
    if cache_dir is not None:
        cache_dir = Path(cache_dir)
        cache_path = cache_dir / f"p_{idx + 1:04d}_{dpi}.json"
        if cache_path.exists():
            try:
                return json.loads(cache_path.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                pass
    data = ocr_page_layout(doc, idx, dpi=dpi)
    if cache_path is not None:
        try:
            cache_path.parent.mkdir(parents=True, exist_ok=True)
            cache_path.write_text(json.dumps(data, ensure_ascii=False),
                                  encoding="utf-8")
        except OSError:
            pass
    return data


def _footer_rect(page) -> fitz.Rect:
    r = page.rect
    return fitz.Rect(0, r.height * (1 - FOOTER_RATIO), r.width, r.height)


# ---------- 页脚页码映射 ----------

def _extract_page_number(text: str, max_page: int) -> int | None:
    """从页脚 OCR 文本提取书内页码。

    优先"纯数字行"（页脚页码通常单独成行）；否则取第一个合理范围数字。
    """
    def valid(v: int) -> bool:
        return 1 <= v <= max_page + 60

    # 先保留行结构。旧实现先删掉所有空白，compact.split("\n") 永远只有
    # 一行，导致“纯数字行优先”的分支实际上失效。
    lines = [
        re.sub(r"\s+", "", line)
        for line in text.splitlines()
        if line.strip()
    ]
    for line in reversed(lines):
        m = re.fullmatch(r"[\-—－·.,，、()（）\[\]【】]*(\d{1,3})"
                         r"[\-—－·.,，、()（）\[\]【】]*", line)
        if m and valid(int(m.group(1))):
            return int(m.group(1))
    for line in reversed(lines):
        m = re.search(r"(?<!\d)(?:page|第)?(\d{1,3})(?:页)?$", line, re.IGNORECASE)
        if m and valid(int(m.group(1))):
            return int(m.group(1))

    compact = re.sub(r"\s+", "", text)
    for m in re.finditer(r"\d{1,3}", compact):
        v = int(m.group())
        if valid(v):
            return v
    return None


def build_page_map(doc: fitz.Document) -> dict[int, int] | None:
    """逐页 OCR 页脚 → 建立 书内页码 → 物理页 映射表。

    页脚数字 = 书内页码，且 物理页 - 书内页 = 恒定偏移（书的正文前
    封面/前言/目录等占页数）。收集所有 (物理页, 书内页) 样本后取
    偏移众数换算，个别页脚识别失败无影响；偏移不恒定时回退插值。
    样本不足返回 None。
    """
    total = doc.page_count
    pairs: list[tuple[int, int]] = []
    for i in range(total):
        text = ocr_page(doc, i, dpi=FOOTER_DPI, clip=_footer_rect(doc[i]))
        n = _extract_page_number(text, total)
        if n is not None:
            pairs.append((i, n))
    if len(pairs) < max(3, total * 0.2):
        return None
    # 偏移众数：offset = 物理页 - 书内页
    offsets = Counter(i - n for i, n in pairs)
    offset, count = offsets.most_common(1)[0]
    if count >= len(pairs) * 0.5:
        return {i: i - offset for i in range(total)}
    # 偏移不恒定（书内分段编号）：用已知样本插值
    known = sorted(pairs)
    table: dict[int, int] = {}
    for i in range(total):
        before = [x for x in known if x[0] <= i]
        after = [x for x in known if x[0] >= i]
        if before and after:
            a, va = before[-1]
            b, vb = after[0]
            if a == b:
                table[i] = va
            else:
                table[i] = round(va + (vb - va) * (i - a) / (b - a))
        elif before:
            table[i] = before[-1][1] + (i - before[-1][0])
        else:
            table[i] = after[0][1] - (after[0][0] - i)
    return table


# ---------- 目录识别 ----------

_CN_NUM = "一二三四五六七八九十百"


def _group_lines(words) -> list[list[tuple[str, float, float]]]:
    """word 坐标按 y 聚类成视觉行，行内按 x 排序。words: [(text, x, y, w)]"""
    words.sort(key=lambda t: (t[2], t[1]))
    rows: list[list] = []
    for t in words:
        if rows and abs(t[2] - rows[-1][0][2]) < 15:
            rows[-1].append(t)
        else:
            rows.append([t])
    for r in rows:
        r.sort(key=lambda t: t[1])
    return rows


def _compact_ocr_text(text: str) -> str:
    """OCR 文本归一化：只保留中英文和数字。"""
    return re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]", "", text).lower()


def _title_match_score(title: str, page_text: str) -> float:
    """判断目录标题是否出现在某页正文中。

    扫描件的标题偶尔会有一两个错字，因此先用完整包含判断，再用双字组
    覆盖率兜底。返回 0~1，1 表示完整匹配。
    """
    target = _compact_ocr_text(title)
    source = _compact_ocr_text(page_text)
    if not target or not source:
        return 0.0
    if target in source:
        return 1.0
    if len(target) < 2:
        return 0.0
    bigrams = [target[i:i + 2] for i in range(len(target) - 1)]
    bigram_recall = sum(1 for gram in bigrams if gram in source) / len(bigrams)
    chars = set(target)
    char_recall = sum(1 for ch in chars if ch in source) / len(chars)
    return 0.75 * bigram_recall + 0.25 * char_recall


def _split_toc_row(row) -> tuple[list[tuple[str, float, float, float]], int | None]:
    """把一行目录拆成标题词和行末页码。

    只看“标题最后一个非数字词之后”的数字，不再看整行最右端：
    - 行首的 1.1 / 2.1 位于标题之前，不会误认为页码；
    - 右侧装饰数字在真正页码之后，取离标题最近的一组数字即可排除；
    - 页码与标题粘连或 OCR 多识别出 "0" 时，也只取第一组数字。
    """
    non_numeric = [
        t for t in row
        if not re.fullmatch(r"\d+", t[0])
        and re.search(r"[0-9A-Za-z\u4e00-\u9fff]", t[0])
    ]
    if not non_numeric:
        return row, None
    text_end = max(t[1] + t[3] for t in non_numeric)
    candidates = sorted(
        (t for t in row if re.fullmatch(r"\d+", t[0]) and t[1] >= text_end - 2),
        key=lambda t: t[1],
    )
    if not candidates:
        return row, None

    # 页码若被 OCR 拆成相邻的几个数字块，只合并间距很小的第一组。
    group = [candidates[0]]
    for token in candidates[1:]:
        prev = group[-1]
        if token[1] - (prev[1] + prev[3]) <= 28:
            group.append(token)
        else:
            break
    value = "".join(t[0] for t in group)
    # 极端情况下 OCR 把侧边数字和页码合成一个长数字串，取前 3 位页码。
    if len(value) > 4:
        value = value[:3]
    if not value or len(value) > 4:
        return row, None

    cutoff = group[0][1] - 4
    body = [t for t in row if t[1] < cutoff]
    return body, int(value)


_CN_CHAPTER_NUM = {
    "一": 1, "二": 2, "三": 3, "四": 4, "五": 5,
    "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
}


def _parse_toc_words(
    words, max_page: int, with_numbers: bool = False,
) -> list[tuple]:
    """解析一页目录 word 坐标 → [(level, title, 书内页码)]。

    OCR 会把行首的"第一章"拆成"第"+"一一"两行、章节行不印页码，
    因此用"行形态"识别：节行必须形如 "1.1 标题 页码"；章行形如
    "第X章 标题"（残缺可容忍）或"无编号标题"且下一行是节行。
    """
    rows = _group_lines(words)
    lines: list[str] = []
    row_pages: list[int | None] = []
    for row in rows:
        body_row, page = _split_toc_row(row)
        text = re.sub(r"\s+", "", "".join(t[0] for t in body_row))
        lines.append(text)
        row_pages.append(page)

    # 预过滤噪声行：目录字样 / 纯标点 / 纯数字 / 单字符（后续"下一行"判断要用）
    def clean(s: str) -> str | None:
        if not s or "目录" in s or "CONTENTS" in s.upper():
            return None
        stripped = re.sub(r"[^一-鿿A-Za-z0-9]", "", s)
        if not stripped or re.fullmatch(r"\d{1,3}", stripped) or len(stripped) < 2:
            return None
        return stripped

    cleaned = [clean(s) for s in lines]
    entries: list[tuple[int, str, int | None, str | None]] = []

    def is_sec_line(s: str) -> bool:
        # 容忍 OCR 把 "1.1" 的点号识别丢/拆行（"11感知数据4"）或识别为中点"·"
        return bool(re.match(r"^\d{1,2}[．.·]?\d{1,2}", s))

    for i, compact in enumerate(lines):
        stripped = clean(compact)
        if stripped is None:
            continue

        # 页码已经在 _split_toc_row 中按坐标从标题末尾剥离。
        page = row_pages[i]
        body = compact
        if page is not None and not (1 <= page <= max_page + 60):
            page = None
            body = compact

        # 级别识别
        if is_sec_line(body):
            lvl = 2
            number_match = re.match(r"^(\d{1,2})[．.·]?(\d{1,2})", body)
            number = (
                f"{number_match.group(1)}.{number_match.group(2)}"
                if number_match else None
            )
            title = re.sub(r"^\d{1,2}[．.·]?\d{1,2}", "",
                           re.sub(r"[^一-鿿A-Za-z0-9]", "", body))
            if len(title) < 2:
                continue
        elif re.match(rf"^第[{_CN_NUM}]*章?", body) or \
                re.match(r"^chapter\s*[0-9]+", body, re.IGNORECASE):
            lvl = 1
            number = None
            chapter_match = re.match(rf"^第([{_CN_NUM}\d]+)章?", body)
            if chapter_match:
                raw_no = chapter_match.group(1)
                if raw_no.isdigit():
                    number = raw_no
                elif raw_no in _CN_CHAPTER_NUM:
                    number = str(_CN_CHAPTER_NUM[raw_no])
            body_stripped = re.sub(r"[^一-鿿A-Za-z0-9]", "", body)
            title = re.sub(rf"^第[{_CN_NUM}]*章?", "", body_stripped)
            title = re.sub(r"^chapter\s*[0-9]+", "", title, flags=re.IGNORECASE)
            # 章行 OCR 可能把"章"字拆丢，标题本身不残缺即可
            if len(title) < 2:
                continue
        else:
            # 无编号行：下一行是节行 → 视为章标题（"第四章"前缀被 OCR 弄丢）
            nxt = next((c for c in cleaned[i + 1:] if c is not None), None)
            if nxt is None or not is_sec_line(nxt):
                continue
            if len(stripped) < 4:  # "一一"这类 OCR 残片
                continue
            lvl = 1
            number = None
            title = stripped
        entries.append((lvl, title, page, number))

    # 缺页码不能拿“下一节”的页码冒充：章行和小节行都保留 None，
    # 后续由正文标题匹配来定位真实物理页。
    if with_numbers:
        return entries
    return [(level, title, page) for level, title, page, _no in entries]


def _find_toc_details(
    doc: fitz.Document, scan_pages: int = 20
) -> tuple[list[tuple[int, str, int | None, str | None]], list[int]] | None:
    """OCR 前 scan_pages 页找目录页，返回 (条目, 目录物理页索引)。"""
    total = doc.page_count
    for i in range(min(scan_pages, total)):
        text = ocr_page(doc, i)
        compact = re.sub(r"\s+", "", text)
        if "目录" not in compact and "CONTENTS" not in compact.upper():
            continue
        # 目录起始页 + 其后连续出现的目录续页（节条目特征）
        entries: list[tuple[int, str, int | None, str | None]] = []
        toc_pages: list[int] = []
        for j in range(i, min(i + 8, total)):
            # 只渲染一次；直接取单词坐标，避免对同一页做两次完整 OCR。
            doc[j].get_pixmap(dpi=OCR_DPI).save(_tmp_png)
            words = asyncio.run(_lines_async(_tmp_png, _engine()))
            page_entries = _parse_toc_words(words, total, with_numbers=True)
            if page_entries:
                entries.extend(page_entries)
                toc_pages.append(j)
            elif j > i:
                break  # 续页无条目 → 目录结束
            else:
                break  # 起始页都无条目 → 不是目录页
        if entries:
            return entries, toc_pages
    return None


def find_toc(doc: fitz.Document, scan_pages: int = 20) -> list[tuple[int, str, int | None]] | None:
    """OCR 前 scan_pages 页找目录页；目录可能跨 2-3 页，合并解析。

    缺页码的条目保留 None，由 build_ocr_tree 在正文中定位。
    失败（无目录 / 无目录条目）返回 None。
    """
    details = _find_toc_details(doc, scan_pages)
    if not details:
        return None
    return [(level, title, page) for level, title, page, _no in details[0]]


def _cn_number(n: int) -> str:
    digits = "零一二三四五六七八九"
    if n <= 0:
        return str(n)
    if n < 10:
        return digits[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + digits[n - 10]
    if n < 100:
        tens, ones = divmod(n, 10)
        return digits[tens] + "十" + (digits[ones] if ones else "")
    return str(n)


def _inverse_page_map(page_map: dict[int, int]) -> dict[int, int]:
    inv: dict[int, int] = {}
    for phys, book in sorted(page_map.items()):
        inv.setdefault(book, phys)
    return inv


def _nearest_phys(inv: dict[int, int], book_page: int, max_delta: int = 3) -> int | None:
    exact = inv.get(book_page)
    if exact is not None:
        return exact
    if not inv:
        return None
    near = min(inv, key=lambda bp: abs(bp - book_page))
    return inv[near] if abs(near - book_page) <= max_delta else None


def _resolve_toc_entries(
    entries: list[tuple[int, str, int | None]],
    page_map: dict[int, int],
    page_count: int,
    read_page,
    toc_end: int = 0,
    max_lookback: int = 20,
) -> tuple[list[tuple[int, str, int]], list[str]]:
    """把目录条目解析成经过正文验证的物理页锚点。

    印刷页码只作提示；缺页码时回正文搜索。返回的物理页一定按目录顺序
    单调递增，防止子章节倒挂到父章节之前。
    """
    inv = _inverse_page_map(page_map)
    hints = [
        _nearest_phys(inv, entry[2]) if entry[2] is not None else None
        for entry in entries
    ]

    chapter_no: dict[int, int] = {}
    seq = 0
    for i, entry in enumerate(entries):
        if entry[0] == 1:
            seq += 1
            chapter_no[i] = seq

    def score(i: int, phys: int) -> float:
        lvl, title = entries[i][0], entries[i][1]
        text = read_page(phys)
        value = _title_match_score(title, text)
        if lvl == 1 and i in chapter_no:
            compact = _compact_ocr_text(text)
            no = chapter_no[i]
            if f"第{_cn_number(no)}章" in compact or f"第{no}章" in compact:
                value += 0.22
        return value

    resolved: list[int | None] = [None] * len(entries)
    warnings: list[str] = []
    validate_threshold = 0.62
    search_threshold = 0.64

    # 第一遍：检查带印刷页码的候选页，错页不能直接采用。
    for i in range(len(entries)):
        hint = hints[i]
        if hint is None or not (0 <= hint < page_count):
            continue
        if score(i, hint) >= validate_threshold:
            resolved[i] = hint

    def previous_bound(i: int) -> int | None:
        for j in range(i - 1, -1, -1):
            if resolved[j] is not None:
                return resolved[j]
            if hints[j] is not None:
                return hints[j]
        return None

    def next_bound(i: int) -> int | None:
        for j in range(i + 1, len(entries)):
            if resolved[j] is not None:
                return resolved[j]
            if hints[j] is not None:
                return hints[j]
        return None

    # 第二遍：在正文中定位缺页码或印刷页码无效的条目。
    for i, entry in enumerate(entries):
        lvl, title = entry[0], entry[1]
        if resolved[i] is not None:
            continue
        prev_phys = previous_bound(i)
        next_phys = next_bound(i)

        if lvl == 1:
            lower = max(
                toc_end + 1,
                prev_phys + 1 if prev_phys is not None else 0,
            )
            upper = next_phys if next_phys is not None else page_count
            upper = min(upper, page_count - 1)
            lower = max(lower, upper - max_lookback)
            hits: list[tuple[int, float]] = []
            # 从首个小节前一页开始回看（同一页同时有章标题和首节的情况
            # 由下面的 hint 兜底），避免把首节页面误当章首页。
            for phys in range(upper - 1, lower - 1, -1):
                s = score(i, phys)
                if s >= search_threshold:
                    hits.append((phys, s))
            if hits:
                # 章首页和后续页页眉都可能命中标题。带“第 X 章”标记的
                # 候选得分更高；在其中取最早一页，即真正的章首页。
                best_score = max(s for _phys, s in hits)
                resolved[i] = min(
                    phys for phys, s in hits if s >= best_score - 0.12
                )
            else:
                hint = hints[i]
                if hint is not None and lower <= hint <= upper:
                    fallback = hint
                else:
                    fallback = max(lower, min(upper, next_phys - 1 if next_phys is not None else upper))
                resolved[i] = fallback
                warnings.append(f"章标题未在正文中确认：{title}（暂用第 {fallback + 1} 页）")
        else:
            # 同一页可能同时出现两个小节标题，页级模型的上下界允许相等。
            lower = max(toc_end + 1, prev_phys if prev_phys is not None else 0)
            upper = next_phys if next_phys is not None else min(page_count - 1, lower + max_lookback)
            upper = min(upper, page_count - 1)
            best_phys: int | None = None
            best_score = 0.0
            for phys in range(lower, upper + 1):
                s = score(i, phys)
                if s > best_score:
                    best_phys, best_score = phys, s
                if s >= 0.80:
                    best_phys, best_score = phys, s
                    break
            if best_phys is not None and best_score >= search_threshold:
                resolved[i] = best_phys
            else:
                fallback = hints[i]
                if fallback is not None and lower <= fallback <= upper:
                    resolved[i] = fallback
                    warnings.append(f"节标题未在正文中确认：{title}（沿用印刷页码）")
                else:
                    warnings.append(f"无法定位目录条目：{title}")

    # 第三遍：强制物理页单调递增，避免子节点倒挂到父章节之前。
    preserve_numbers = any(len(entry) >= 4 for entry in entries)
    headings: list[tuple] = []
    last_phys = -1
    for i, entry in enumerate(entries):
        lvl, title = entry[0], entry[1]
        phys = resolved[i]
        if phys is None:
            continue
        if phys < last_phys:
            warnings.append(
                f"目录顺序与正文不一致：{title} 原定位第 {phys + 1} 页，"
                f"已限制到第 {last_phys + 1} 页"
            )
            phys = last_phys
        if preserve_numbers:
            number = entry[3] if len(entry) >= 4 else None
            if lvl == 1 and number is None:
                number = str(chapter_no[i])
            headings.append((lvl, title, phys, number))
        else:
            headings.append((lvl, title, phys))
        last_phys = phys
    return headings, warnings


# ---------- 章节树 ----------

def build_ocr_tree(doc: fitz.Document, title: str) -> dict | None:
    """扫描版 OCR 目录 → 章节树（物理页 0-based 半开区间）。

    返回 None 表示 OCR 目录不可用（页脚映射失败 / 找不到目录 / OCR 不可用）。
    """
    if not OCR_AVAILABLE:
        return None
    try:
        page_map = build_page_map(doc)
        if not page_map:
            return None
        details = _find_toc_details(doc)
        if not details:
            return None
        entries, toc_pages = details
        if not entries:
            return None

        cache: dict[int, str] = {}

        def read_page(phys: int) -> str:
            if phys not in cache:
                cache[phys] = ocr_page(doc, phys)
            return cache[phys]

        headings, warnings = _resolve_toc_entries(
            entries, page_map, doc.page_count, read_page,
            toc_end=toc_pages[-1] if toc_pages else 0,
        )
        if len(headings) < 2:
            return None
        from services.docx_parser import build_tree
        nodes = build_tree(headings, doc.page_count)

        def mark_lazy(items) -> None:
            for node in items:
                if node.children:
                    node.children_loaded = True
                    mark_lazy(node.children)
                else:
                    node.children_loaded = False

        mark_lazy(nodes)
        chapters = [c.to_dict() for c in nodes]
        return {
            "mode": "styles",
            "title": title,
            "total_pages": doc.page_count,
            "scanned": True,
            "ocr": True,
            "chapters": chapters,
            "warnings": warnings,
        }
    except Exception:
        return None


# ---------- 整页 OCR 导出 ----------

_CJK = "一-鿿　-〿＀-￯"


def _decompact(text: str) -> str:
    """去 OCR 在汉字间插入的单空格（"当 今 社 会" → "当今社会"）。"""
    return re.sub(rf"(?<=[{_CJK}]) (?=[{_CJK}])", "", text)


def export_ocr_text(doc: fitz.Document, ranges: list[tuple[int, int]]) -> str:
    """选区页逐页整页 OCR → 文本（页间空行分隔）。"""
    parts: list[str] = []
    for a, b in ranges:
        for i in range(a, min(b, doc.page_count)):
            text = _decompact(ocr_page(doc, i)).strip()
            if text:
                parts.append(text)
    return "\n\n".join(parts) + ("\n" if parts else "")


def export_ocr_markdown(doc: fitz.Document, ranges: list[tuple[int, int]]) -> str:
    """选区页逐页 OCR → markdown（每页前加 "# 第 N 页" 标题）。"""
    blocks: list[str] = []
    for a, b in ranges:
        for i in range(a, min(b, doc.page_count)):
            text = _decompact(ocr_page(doc, i)).strip()
            if text:
                blocks.append(f"# 第 {i + 1} 页\n\n{text}")
    return "\n\n".join(blocks).rstrip() + ("\n" if blocks else "")
