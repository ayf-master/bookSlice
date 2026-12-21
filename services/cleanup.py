"""临时 session 文件 TTL 清扫：删除 tmp/ 下超期的目录。"""
import shutil
import threading
import time

from config import TMP_DIR, TTL_HOURS


def sweep(ttl_hours: int = TTL_HOURS, tmp_dir=TMP_DIR) -> int:
    cutoff = time.time() - ttl_hours * 3600
    if not tmp_dir.exists():
        return 0
    n = 0
    for d in tmp_dir.iterdir():
        try:
            if d.is_dir() and d.stat().st_mtime < cutoff:
                shutil.rmtree(d, ignore_errors=True)
                n += 1
        except OSError:
            pass
    return n


def start_cleanup_thread(interval_seconds: int = 3600) -> threading.Thread:
    """后台 daemon 线程，每小时清扫一次。"""

    def loop():
        while True:
            time.sleep(interval_seconds)
            sweep()

    t = threading.Thread(target=loop, daemon=True, name="tmp-cleanup")
    t.start()
    return t
