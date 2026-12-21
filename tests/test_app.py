"""API 层集成测试：书名显示上传原名、PDF 书导出 docx、格式白名单。"""
import io
import json
import shutil
import sys
import urllib.parse
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fitz
import app as app_module
from app import app
from app import collect_ranges
from app import _load_selection
from config import TMP_DIR
from services import test_gen

FIXTURES = Path(__file__).resolve().parent.parent / "out"


@pytest.fixture(scope="module", autouse=True)
def fixtures():
    FIXTURES.mkdir(exist_ok=True)
    if not (FIXTURES / "book.pdf").exists():
        test_gen.make_test_pdf(FIXTURES / "book.pdf")
        test_gen.make_test_book(FIXTURES / "book.docx")


@pytest.fixture()
def client():
    app.config["TESTING"] = True
    return app.test_client()


def _upload(client, real_name: str, upload_name: str | None = None):
    """real_name 是 out/ 下的真实文件，upload_name 是浏览器上传的文件名。"""
    data = (FIXTURES / real_name).read_bytes()
    return client.post("/api/parse",
                       data={"file": (io.BytesIO(data), upload_name or real_name)},
                       content_type="multipart/form-data")


def test_parse_title_uses_original_filename(client):
    """顶部书名必须是上传文件名（内部文件固定名 book.xxx，不能用它）。"""
    resp = _upload(client, "book.pdf", "信息技术必修1.pdf")
    assert resp.status_code == 200
    tree = resp.get_json()
    assert tree["kind"] == "pdf"
    assert tree["title"] == "信息技术必修1"


def test_export_pdf_book_docx(client):
    """PDF 书导出 docx：返回可打开的 docx，含选中章节文本。"""
    from docx import Document
    tree = _upload(client, "book.pdf").get_json()
    ch1 = tree["chapters"][0]
    resp = client.post("/api/export", json={
        "sid": tree["sid"], "formats": ["docx"], "chapters": [ch1["id"]]})
    assert resp.status_code == 200
    disp = urllib.parse.unquote(resp.headers.get("Content-Disposition", ""))
    assert "切片.docx" in disp
    doc = Document(io.BytesIO(resp.data))
    texts = [p.text for p in doc.paragraphs]
    assert "Chapter 1" in texts and "Introduction paragraph." in texts
    assert "Chapter 2" not in texts


def test_export_pdf_book_pdf_and_docx_zip(client):
    """PDF 书打包：pdf + docx 都在 zip 里。"""
    import zipfile
    tree = _upload(client, "book.pdf").get_json()
    ch1 = tree["chapters"][0]
    resp = client.post("/api/export", json={
        "sid": tree["sid"], "formats": ["pdf", "docx", "txt"],
        "chapters": [ch1["id"]]})
    assert resp.status_code == 200
    with zipfile.ZipFile(io.BytesIO(resp.data)) as zf:
        names = zf.namelist()
        assert "切片.pdf" in names and "切片.docx" in names and "切片.txt" in names


def test_docx_book_rejects_pdf_format(client):
    """docx 书请求 pdf 格式 → 被过滤（400 未指定格式）。"""
    tree = _upload(client, "book.docx").get_json()
    ch1 = tree["chapters"][0]
    resp = client.post("/api/export", json={
        "sid": tree["sid"], "formats": ["pdf"], "chapters": [ch1["id"]]})
    assert resp.status_code == 400


def test_collect_ranges_uses_topmost_selected_parent():
    tree = [{
        "id": "parent", "start": 10, "end": 20,
        "children": [{
            "id": "child", "start": 50, "end": 60, "children": [],
        }],
    }]
    ranges = []
    collect_ranges(tree, {"parent", "child"}, ranges)
    assert ranges == [(10, 20)]


def test_load_selection_returns_intra_page_span():
    tree = {
        "total_pages": 156,
        "chapters": [{
            "id": "sub312", "start": 105, "end": 111,
            "start_anchor": {"page": 105, "y": 0.782813},
            "end_anchor": {"page": 111, "y": 0.0},
            "children": [],
        }],
    }
    ranges, nodes, spans = _load_selection({"chapters": ["sub312"]}, tree)
    assert ranges == [(105, 111)]
    assert [n["id"] for n in nodes] == ["sub312"]
    assert spans == [{
        "start_page": 105, "start_y": 0.782813,
        "end_page": 111, "end_y": 0.0,
    }]


def test_lazy_children_endpoint_updates_tree(monkeypatch):
    sid = "test-lazy-children"
    sdir = TMP_DIR / sid
    if sdir.exists():
        shutil.rmtree(sdir)
    sdir.mkdir(parents=True)
    try:
        pdf = fitz.open()
        pdf.new_page(width=200, height=300)
        pdf.save(sdir / "book.pdf")
        pdf.close()
        tree = {
            "kind": "pdf", "scanned": True, "ocr": True, "total_pages": 1,
            "chapters": [{
                "id": "sec31", "title": "信息安全与保护", "level": 2,
                "number": "3.1", "start": 0, "end": 1,
                "children": [], "children_loaded": False,
            }],
        }
        (sdir / "tree.json").write_text(
            json.dumps(tree, ensure_ascii=False), encoding="utf-8"
        )
        child = {
            "id": "sub311", "title": "3.1.1 个人信息及其保护",
            "level": 3, "start": 0, "end": 1,
            "children": [], "children_loaded": True,
        }
        monkeypatch.setattr(
            app_module.pdf_heading_discovery,
            "discover_descendant_headings",
            lambda doc, node, cache_dir=None: [child],
        )
        client = app.test_client()
        resp = client.post("/api/chapter/test-lazy-children/sec31/children")
        assert resp.status_code == 200
        assert resp.get_json()["children"][0]["title"] == "3.1.1 个人信息及其保护"
        saved = json.loads((sdir / "tree.json").read_text(encoding="utf-8"))
        node = saved["chapters"][0]
        assert node["children_loaded"] is True
        assert node["children"][0]["id"] == "sub311"
    finally:
        if sdir.exists():
            shutil.rmtree(sdir)
