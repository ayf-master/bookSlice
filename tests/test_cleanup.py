"""cleanup TTL 清扫测试。"""
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from services import cleanup


def test_sweep_removes_stale(tmp_path):
    old = tmp_path / "old_session"
    fresh = tmp_path / "fresh_session"
    old.mkdir()
    fresh.mkdir()
    (old / "a.txt").write_text("x")
    (fresh / "b.txt").write_text("y")

    # 把 old 的 mtime 改到 2 小时前
    old_ts = time.time() - 2 * 3600
    for f in old.rglob("*"):
        f.touch()
    old.touch()
    os_old = old.stat()
    import os as _os
    _os.utime(old, (old_ts, old_ts))
    (old / "a.txt").touch()

    n = cleanup.sweep(ttl_hours=1, tmp_dir=tmp_path)
    assert n == 1
    assert not old.exists()
    assert fresh.exists()


def test_sweep_empty_dir(tmp_path):
    assert cleanup.sweep(ttl_hours=1, tmp_dir=tmp_path) == 0
