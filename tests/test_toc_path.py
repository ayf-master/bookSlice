"""TOC 域降级路径测试：构造带 fldChar TOC 域但无 Heading 样式的文档。

真实 Word 目录域结构：第一个目录项段落内嵌
fldChar begin + instrText "TOC ..." + separate + 目录文本 + 页码 + fldChar end，
后续目录项为独立的 TOC1/TOC2 样式段落。
"""
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from services import docx_parser

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

TOC_XML = """\
<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:pPr><w:pStyle w:val="TOC1"/></w:pPr>
  <w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>
  <w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>{title}</w:t></w:r>
  <w:r><w:tab/><w:t>3</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
</w:p>
"""

TOC_ITEM = """\
<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:pPr><w:pStyle w:val="{style}"/></w:pPr>
  <w:r><w:t>{title}</w:t></w:r>
  <w:r><w:tab/><w:t>{page}</w:t></w:r>
</w:p>
"""


def make_toc_field_book(path: Path) -> Path:
    """正文无 Heading 样式，但开头有 TOC 域 + TOC1/TOC2 目录项段落。"""
    doc = Document()
    doc.add_paragraph("前导段。")
    doc.add_paragraph("第一章 起点")      # 将被替换为 TOC 域段落
    doc.add_paragraph("过程细节")          # 将被替换为 TOC2 目录项
    doc.add_paragraph("第二章 过程")      # 将被替换为 TOC1 目录项
    doc.add_paragraph("第一章 起点")      # 正文标题（无样式）
    doc.add_paragraph("第一章 起点的正文内容。")
    doc.add_paragraph("第一章 起点正文第二段。")
    doc.add_paragraph("过程细节")          # 正文标题（无样式）
    doc.add_paragraph("过程细节的正文内容。")
    doc.add_paragraph("第二章 过程")      # 正文标题（无样式）
    doc.add_paragraph("第二章 过程的正文内容。")
    doc.save(path)

    # 改写 document.xml：把第 1-3 个段落替换为 TOC 域结构
    with zipfile.ZipFile(path) as zin:
        items = {i.filename: i for i in zin.infolist()}
        doc_xml = etree.fromstring(zin.read("word/document.xml"))

    body = doc_xml.find(f"{W}body")
    paras = [el for el in body.iterchildren() if el.tag == f"{W}p"]
    # paras[1] = 第一章 起点（含 TOC 域）、paras[2] = 过程细节、paras[3] = 第二章 过程
    assert len(paras) >= 4
    new_p1 = etree.fromstring(TOC_XML.format(title="第一章 起点"))
    new_p2 = etree.fromstring(TOC_ITEM.format(style="TOC2", title="过程细节", page=5))
    new_p3 = etree.fromstring(TOC_ITEM.format(style="TOC1", title="第二章 过程", page=8))
    for old, new in ((paras[1], new_p1), (paras[2], new_p2), (paras[3], new_p3)):
        body.replace(old, new)

    # 写回 zip（写 tmp 再替换，避免同路径读写冲突）
    with zipfile.ZipFile(path) as zin, \
            zipfile.ZipFile(path.with_suffix(".tmp.docx"), "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "word/document.xml":
                data = etree.tostring(doc_xml, xml_declaration=True,
                                      encoding="UTF-8", standalone=True)
            zout.writestr(info, data)
    path.with_suffix(".tmp.docx").replace(path)
    return path


@pytest.fixture(scope="module")
def toc_book(tmp_path_factory):
    return make_toc_field_book(tmp_path_factory.mktemp("toc") / "toc_book.docx")


def test_toc_field_detection(toc_book):
    result = docx_parser.parse_docx(toc_book)
    assert result["mode"] == "toc"
    titles = [c["title"] for c in result["chapters"]]
    assert titles == ["第一章 起点", "第二章 过程"]
    ch1 = result["chapters"][0]
    assert [c["title"] for c in ch1["children"]] == ["过程细节"]
    # 正文定位正确：起点章区间覆盖正文而不覆盖目录区
    assert result["chapters"][0]["start"] >= 4


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
