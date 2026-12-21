"""bookSlice：Word 电子书切片工具（本地 Web 应用）。

运行：python app.py  →  浏览器打开 http://127.0.0.1:5000
"""
import json
import re
import uuid
import zipfile
from pathlib import Path

import fitz
from flask import Flask, jsonify, render_template, request, send_file

from config import MAX_UPLOAD, TMP_DIR
from services import (
    cleanup, docx_parser, pdf_docx_builder, pdf_heading_discovery,
    pdf_ocr, pdf_tools, renderer, slicer, text_exporter,
)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD


@app.after_request
def no_cache(resp):
    """本地工具不做浏览器缓存：HTML/JS/CSS 每次回源校验，
    避免旧资源与新版页面混用（曾导致脚本中断、上传失效）。"""
    resp.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
    return resp

TMP_DIR.mkdir(exist_ok=True)
cleanup.sweep()
cleanup.start_cleanup_thread()


# ---------- 工具函数 ----------

def session_dir(sid: str) -> Path:
    return TMP_DIR / sid


def collect_selected_nodes(nodes: list[dict], ids: set[str], selected: list[dict]) -> None:
    for n in nodes:
        if n["id"] in ids:
            if n["end"] > n["start"]:
                selected.append(n)
                # 父章节已选中时直接采用父区间，不再叠加子节点。
                # 这样同时避免 OCR/目录误差导致的子区间把选区撑到父章节之外。
                continue
        collect_selected_nodes(n.get("children") or [], ids, selected)


def collect_ranges(nodes: list[dict], ids: set[str], ranges: list[tuple[int, int]]) -> None:
    selected: list[dict] = []
    collect_selected_nodes(nodes, ids, selected)
    ranges.extend((n["start"], n["end"]) for n in selected)


def _export_filename(original_name: str, ext: str) -> str:
    stem = Path(original_name).stem or "book"
    stem = re.sub(r'[\\/:*?"<>|]', "_", stem)
    return f"{stem}_切片{ext}"


def _make_zip(sdir: Path, zip_path: Path, filename: str,
              include: list[tuple[str, Path]]) -> Path:
    """打包 zip；include 为 (zip 内路径, 源文件) 列表。"""
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("README.txt",
                    f"本书切片\n原文：{filename}\n生成时间：见文件时间戳\n")
        for arcname, src in include:
            zf.write(src, arcname)
    return zip_path


# ---------- 路由 ----------

@app.get("/")
def index():
    return render_template("index.html")


@app.post("/api/parse")
def api_parse():
    f = request.files.get("file")
    if f is None or not f.filename:
        return jsonify({"error": "未收到文件"}), 400
    name = f.filename.lower()
    if not (name.endswith(".docx") or name.endswith(".pdf")):
        return jsonify({"error": "仅支持 .docx / .pdf 文件"}), 400
    kind = "pdf" if name.endswith(".pdf") else "docx"

    sid = uuid.uuid4().hex
    sdir = session_dir(sid)
    sdir.mkdir(parents=True, exist_ok=True)
    book_path = sdir / f"book.{kind}"
    f.save(book_path)

    tree = (pdf_tools.parse_pdf if kind == "pdf" else docx_parser.parse_docx)(book_path)
    tree["kind"] = kind
    tree["sid"] = sid
    tree["original_name"] = f.filename
    # 顶部书名用上传文件名（内部文件是固定名 book.xxx，直接 stem 会显示"book"）
    tree["title"] = Path(f.filename).stem or tree.get("title", "未命名")
    (sdir / "tree.json").write_text(
        json.dumps(tree, ensure_ascii=False), encoding="utf-8")
    return jsonify(tree)


@app.get("/api/book/<sid>")
def api_book(sid: str):
    sdir = session_dir(sid)
    tree_path = sdir / "tree.json"
    if not tree_path.exists():
        return jsonify({"error": "会话不存在或已过期"}), 404
    return jsonify(json.loads(tree_path.read_text(encoding="utf-8")))


@app.post("/api/chapter/<sid>/<node_id>/children")
def api_chapter_children(sid: str, node_id: str):
    """按需发现扫描版 PDF 的更深层标题，并更新会话章节树。"""
    sdir = session_dir(sid)
    tree_path = sdir / "tree.json"
    if not tree_path.exists():
        return jsonify({"error": "会话不存在或已过期，请重新上传"}), 404
    tree = json.loads(tree_path.read_text(encoding="utf-8"))
    node = pdf_heading_discovery.find_node(
        tree.get("chapters") or [], node_id
    )
    if node is None:
        return jsonify({"error": "章节不存在"}), 404
    if node.get("children_loaded", True):
        return jsonify({
            "children": node.get("children") or [],
            "loaded": True,
        })
    if tree.get("kind") != "pdf" or not (tree.get("scanned") and tree.get("ocr")):
        node["children_loaded"] = True
        return jsonify({"children": node.get("children") or [], "loaded": True})

    book_path = sdir / "book.pdf"
    try:
        with fitz.open(book_path) as doc:
            children = pdf_heading_discovery.discover_descendant_headings(
                doc, node, cache_dir=sdir / "layouts",
            )
    except Exception as e:
        app.logger.exception("发现子章节失败")
        return jsonify({"error": f"解析小节失败：{e}"}), 500

    node["children"] = children
    node["children_loaded"] = True
    tree_path.write_text(json.dumps(tree, ensure_ascii=False), encoding="utf-8")
    return jsonify({"children": children, "loaded": True})


def _load_ranges(data: dict, tree: dict) -> list[tuple[int, int]] | None:
    """从请求解析选区：章节 id 或区间（plain 模式）。返回 None 表示空选区。"""
    ranges, _nodes, _spans = _load_selection(data, tree)
    return ranges


def _load_selection(data: dict, tree: dict):
    """返回 (页范围, 顶层选中节点, 页内半开范围)。"""
    ranges: list[tuple[int, int]] = []
    selected: list[dict] = []
    spans: list[dict] = []
    page_count = int(tree.get("total_pages") or 0)
    chapter_ids = data.get("chapters") or []
    if chapter_ids:
        collect_selected_nodes(
            tree.get("chapters") or [], set(chapter_ids), selected
        )
        for node in selected:
            ranges.append((node["start"], node["end"]))
            if page_count:
                spans.append(pdf_heading_discovery.node_span(node, page_count))
    for r in data.get("ranges") or []:
        if len(r) == 2:
            start, end = int(r[0]), int(r[1])
            ranges.append((start, end))
            spans.append({
                "start_page": start, "start_y": 0.0,
                "end_page": end, "end_y": 0.0,
            })
    ranges = slicer.merge_ranges(ranges)
    if not ranges:
        return None, [], []
    spans = [
        span for span in spans
        if int(span.get("end_page", 0)) > int(span.get("start_page", 0))
        or (
            int(span.get("end_page", 0)) == int(span.get("start_page", 0))
            and float(span.get("end_y", 0)) > float(span.get("start_y", 0))
        )
    ]
    return ranges, selected, spans


def _chapter_headings(chapters: list[dict]) -> dict[int, list[tuple]]:
    """章节树 → {起始页(0-based): [(level, title, y)]}，供 Word 导出锚定标题。"""
    out: dict[int, list[tuple]] = {}

    def walk(nodes: list[dict]) -> None:
        for n in nodes or []:
            anchor = n.get("start_anchor") or {}
            y = anchor.get("y") if anchor.get("page") == n.get("start") else None
            out.setdefault(n["start"], []).append(
                (n.get("level", 1), n["title"], y)
            )
            walk(n.get("children") or [])

    walk(chapters)
    return out


def _make_slice_files(kind: str, book_path: Path, ranges, sdir: Path,
                      scanned: bool = False, need_docx: bool = False,
                      headings: dict | None = None,
                      spans: list[dict] | None = None) -> dict:
    """生成切片文件，返回 {out, docx, txt, md, bookmarks}。

    need_docx：PDF 书是否额外生成 docx（文本/OCR 内容转 Word 文档）；
    headings：{起始页: [(level, title)]}，docx 导出的章节标题用。
    """
    result = {"out": None, "docx": None, "txt": None, "md": None, "bookmarks": []}
    if kind == "pdf":
        out = sdir / "slice.pdf"
        if spans:
            pdf_tools.slice_pdf_spans(book_path, spans, out)
        else:
            pdf_tools.slice_pdf(book_path, ranges, out)
        result["out"] = out
        with fitz.open(book_path) as doc:
            result["bookmarks"] = doc.get_toc(simple=True)
            if scanned and pdf_ocr.OCR_AVAILABLE:
                rebuilt = pdf_docx_builder.build_scanned_document(
                    doc, ranges, headings=headings or {}, spans=spans,
                    cache_dir=sdir / "layouts",
                )
                result["txt"] = sdir / "slice.txt"
                result["txt"].write_text(
                    pdf_docx_builder.document_to_text(rebuilt, markdown=False),
                    encoding="utf-8",
                )
                result["md"] = sdir / "slice.md"
                result["md"].write_text(
                    pdf_docx_builder.document_to_text(rebuilt, markdown=True),
                    encoding="utf-8",
                )
                if need_docx:
                    result["docx"] = sdir / "slice.docx"
                    rebuilt.save(result["docx"])
        if result["txt"] is None:
            result["txt"] = sdir / "slice.txt"
            result["txt"].write_text(pdf_tools.export_pdf_text(book_path, ranges),
                                     encoding="utf-8")
            result["md"] = sdir / "slice.md"
            result["md"].write_text(
                pdf_tools.export_pdf_markdown(book_path, ranges, result["bookmarks"]),
                encoding="utf-8")
        if need_docx and result["docx"] is None:
            result["docx"] = sdir / "slice.docx"
            pdf_tools.export_pdf_docx(
                book_path, ranges, result["docx"], scanned=scanned,
                headings=headings or {}, spans=spans,
                cache_dir=sdir / "layouts")
    else:
        out = sdir / "slice.docx"
        slicer.slice_docx(book_path, ranges, out)
        result["out"] = out
        result["txt"] = sdir / "slice.txt"
        result["txt"].write_text(text_exporter.export_txt(book_path, ranges),
                                 encoding="utf-8")
        result["md"] = sdir / "slice.md"
        result["md"].write_text(text_exporter.export_markdown(book_path, ranges),
                                encoding="utf-8")
    return result


@app.post("/api/export")
def api_export():
    data = request.get_json(silent=True) or {}
    sid = data.get("sid", "")
    sdir = session_dir(sid)
    tree_path = sdir / "tree.json"
    if not tree_path.exists():
        return jsonify({"error": "会话不存在或已过期，请重新上传"}), 404

    tree = json.loads(tree_path.read_text(encoding="utf-8"))
    kind = tree.get("kind", "docx")
    book_path = sdir / f"book.{kind}"
    formats = [x for x in (data.get("formats") or [])
               if x in ("docx", "pdf", "txt", "md", "images")]
    # 格式与文档类型匹配：docx 书切 docx、pdf 书切 pdf；
    # pdf 书额外支持 docx（选中页文本/OCR 内容转 Word 文档）
    formats = [f for f in formats if f not in ("pdf",) or kind == "pdf"]
    if not formats:
        return jsonify({"error": "未指定导出格式"}), 400

    ranges, _selected, spans = _load_selection(data, tree)
    if ranges is None:
        return jsonify({"error": "未选择任何章节"}), 400

    name = tree.get("original_name", f"book.{kind}")
    ext = ".pdf" if kind == "pdf" else ".docx"
    one_format = len(formats) == 1

    files = _make_slice_files(kind, book_path, ranges, sdir,
                              scanned=bool(tree.get("scanned")),
                              need_docx="docx" in formats,
                              headings=_chapter_headings(tree.get("chapters") or []),
                              spans=spans)
    out, docx_path, txt_path, md_path = (files["out"], files["docx"],
                                          files["txt"], files["md"])

    if one_format and formats[0] in ("docx", "pdf", "txt", "md"):
        if formats[0] == "docx":
            # docx 书：切片 docx；pdf 书：文本/OCR 转 docx
            return send_file(docx_path or out, as_attachment=True,
                             download_name=_export_filename(name, ".docx"))
        target = {ext.lstrip("."): (out, ext), "txt": (txt_path, ".txt"),
                  "md": (md_path, ".md")}[formats[0]]
        return send_file(target[0], as_attachment=True,
                         download_name=_export_filename(name, target[1]))

    # images / 多格式打包 → zip（只打包请求的格式）
    include: list[tuple[str, Path]] = []
    if ext.lstrip(".") in formats:
        include.append((f"切片{ext}", out))
    if kind == "pdf" and "docx" in formats and docx_path is not None:
        include.append(("切片.docx", docx_path))
    if "txt" in formats and txt_path is not None:
        include.append(("切片.txt", txt_path))
    if "md" in formats and md_path is not None:
        include.append(("切片.md", md_path))
    if "images" in formats:
        try:
            if kind == "pdf":
                pages = pdf_tools.render_pdf_to_images(out, sdir / "pages")
            else:
                pages = renderer.render_to_images(out, sdir / "pages")
        except Exception as e:  # Word COM / 渲染失败
            app.logger.error("渲染失败: %s", e)
            return jsonify({"error": f"图片渲染失败：{e}"}), 500
        include.extend((f"pages/{p.name}", p) for p in pages)

    zip_path = _make_zip(sdir, sdir / "export.zip", name, include)
    stem = Path(name).stem or "book"
    return send_file(zip_path, as_attachment=True,
                     download_name=f"{stem}_切片打包.zip")


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)
