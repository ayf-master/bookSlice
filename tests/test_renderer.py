"""渲染端到端测试：切片 → Word COM → PDF → PNG。

依赖本机安装的 Microsoft Word，非 Windows 或无 Word 环境自动跳过。
"""
import os
import subprocess
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from services import slicer, test_gen
from services import renderer as rnd

FIXTURES = Path(__file__).resolve().parent.parent / "out"


def _word_available() -> bool:
    """检查 Word COM 是否注册（winword.exe 不在 PATH 中，COM 注册表更可靠）。"""
    if os.name != "nt":
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"):
            return True
    except (ImportError, OSError):
        return False


pytestmark = pytest.mark.skipif(not _word_available(),
                                reason="需要 Windows + Microsoft Word")


@pytest.fixture(scope="module", autouse=True)
def fixtures():
    FIXTURES.mkdir(exist_ok=True)
    std = FIXTURES / "book.docx"
    if not std.exists():
        test_gen.make_test_book(std)


def test_render_to_images(tmp_path):
    tree = None
    from services import docx_parser
    tree = docx_parser.parse_docx(FIXTURES / "book.docx")
    ch1 = tree["chapters"][0]
    sliced = tmp_path / "ch1.docx"
    slicer.slice_docx(FIXTURES / "book.docx", [(ch1["start"], ch1["end"])], sliced)

    out_dir = tmp_path / "pages"
    pngs = rnd.render_to_images(sliced, out_dir, dpi=100)
    assert len(pngs) >= 1
    for p in pngs:
        assert p.exists() and p.stat().st_size > 1000
    # 转换时生成的 PDF 存在
    assert (out_dir / "slice.pdf").exists()
