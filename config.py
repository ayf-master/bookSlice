"""全局配置常量。"""
import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
TMP_DIR = BASE_DIR / "tmp"

MAX_UPLOAD = 200 * 1024 * 1024        # 200MB 上传上限
DPI = 150                             # 图片渲染 DPI
RENDER_TIMEOUT = 300                  # 渲染超时（秒）
TTL_HOURS = 24                        # 临时 session 文件保留时长

# 字号启发式降级用的正文基准（pt），显式字号大于此值且加粗视为标题
BODY_BASE_PT = 11.0
