
# bookSlice · 电子书切片工具

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)

[English](README.md) | 简体中文

把一本很长的电子书（.docx / .pdf）按目录切出你需要的章节，导出为：

- **独立切片文档**（docx 保留原排版、图片、表格、页眉页脚；PDF 按页切；PDF 书也可导出 docx：清理页眉页码、归并自然段、识别内部小标题，并把插图/表格区域保留为图片）
- **txt / markdown 纯文本**（方便直接喂给 AI；扫描版 PDF 自动 OCR 识别文字）
- **章节页面图片**（docx 由 Word 渲染，PDF 直接转 PNG，打包下载）

## 本地启动

### 推荐：跨平台启动器

```bash
python start.py
```

启动器会自动完成：

1. 检查当前 Python 环境是否已有运行依赖；
2. 缺少依赖时自动创建 `.venv` 并安装 `requirements.txt`；
3. 启动本地服务并自动打开浏览器；
4. 默认只监听 `127.0.0.1:5000`。

常用参数：

```bash
python start.py --port 5001      # 更换端口
python start.py --no-browser     # 不自动打开浏览器
python start.py --host 0.0.0.0   # 允许局域网访问（请自行确认网络环境）
```

### Windows 快捷启动

- 双击 `run.bat` 即可，它会调用同一个 `start.py` 启动器。
- 也可以在终端执行 `python start.py`，或为 `run.bat` / `python start.py` 创建桌面快捷方式。

### macOS / Linux

```bash
./start.sh
```

### 手动安装依赖

```bash
python -m pip install -r requirements.txt
python app.py
```

## 系统要求

- Python 3.10 或更高版本。
- Windows 10/11：完整支持扫描版 PDF OCR 和 Word 图片渲染。
- macOS / Linux：支持 Word 文档解析、切分、普通 PDF 和文本导出；Windows OCR 与 Word COM 图片渲染会自动跳过。
- Microsoft Word（Windows）仅在把 `.docx` 渲染为页面图片时需要；首次使用请先手动打开一次完成激活。

## 使用流程

1. 运行 `python start.py` 或双击 `run.bat`。
2. 浏览器打开提示的本地地址。
3. 上传 `.docx` 或 `.pdf`。
4. 在章节树中勾选章节；带 **＋** 的扫描版 PDF 节点可按需展开更深层标题。
5. 选择导出格式并下载。

## 测试

```bash
python -m pip install -r requirements-dev.txt
python -m pytest tests/ -q
```

测试使用合成文档，不依赖真实版权教材。

## 隐私与临时文件

- 服务默认只监听 `127.0.0.1`。
- 上传文件和处理结果保存在本地 `tmp/`，默认 24 小时后自动清理。
- 仓库不会提交 `tmp/`、`out/` 或任何用户上传的教材与切片文件。
- 请勿在 Issue 或 Pull Request 中上传受版权保护的整本教材。

## 目录识别

### Word（.docx）

| 模式 | 触发条件 |
|---|---|
| `styles` | 文档使用标题样式（Heading 1-9 / 标题 1-9 / 一级标题 等，兼容中英文） |
| `toc` | 无标题样式但有 Word 目录域（TOC1/TOC2 样式段落），按文本定位正文 |
| `heuristic` | 无标题样式：显式字号大于正文基准且加粗的段落按字号分级 |
| `plain` | 以上均失败：前端改为逐段选择 |

### PDF

| 情况 | 处理 |
|---|---|
| 有书签 | 直接读取书签构建章节树（正规电子书通常都有） |
| 无书签有文字层 | 改为按页选择（每页显示文本摘要） |
| 扫描版（无文本层） | **自动 OCR**（Windows 自带中文识别）：识别目录页 + 页脚页码换算物理页 → 章节树；节点展开和导出时识别正文与多级标题 |
| 扫描版且 OCR 目录失败 | 按页选择（前 10 页显示 OCR 摘要） |

OCR 说明：首次解析需 OCR 全部页脚页码，约 30-60 秒；导出时按选中页 OCR，页数多时较慢。OCR 文本可能有少量识别错误（如"与"识别为"0"）。

扫描版 PDF 的印刷目录通常只有章、节两级。章节树中带 **＋** 的节点可按需展开：系统只扫描该节的页面范围，继续识别正文里的 `3.1.1`、`1.`、`（1）` 等更深层标题，并记录每个标题的页内纵向位置。选择任意层级后，Word、TXT、Markdown 和 PDF 都会按起止锚点截取；当两个小节位于同一页时也会从页内准确分开。

## 已知限制

- docx 切片是"复制原文件后删除选区外内容"，指向被删内容的**交叉引用**会显示"未定义书签"（不影响阅读）
- 跨删除段的列表编号可能重新起号
- 扫描版 PDF 导出的 docx 是可编辑正文加原页图表区域图片；OCR 仍可能存在少量错字，复杂栏目的文字顺序也可能与教材版式略有差异
- 扫描版 PDF 的更深层标题在展开节点时识别，首次展开需要对该节页面做 OCR，之后会复用本地 OCR 布局缓存
- 支持 `.docx` 与 `.pdf`（docx 不支持旧版 `.doc`），单文件最大 200MB
- 上传的临时文件 24 小时后自动清理（`tmp/`）
- docx 图片渲染会临时启动一个**隐藏的 Word 进程**，绝不干扰、绝不影响你正在使用的 Word

## 项目结构

```text
start.py                       跨平台本地启动器（虚拟环境、依赖、等待服务、浏览器）
run.bat / start.sh             Windows / macOS / Linux 快捷入口
app.py                         Flask 路由、选区处理、按需展开接口
config.py                      上传限制、DPI、清理周期等配置
services/
  docx_parser.py               Word 目录解析与章节树
  pdf_tools.py                 PDF 书签、页范围与页内范围裁切、文本导出
  pdf_ocr.py                   Windows OCR、目录行解析、页脚页码映射、布局缓存
  pdf_heading_discovery.py     正文多级标题发现与页内锚点
  pdf_docx_builder.py          扫描版 PDF → 结构化 Word / TXT / Markdown
  slicer.py                    Word 切片
  text_exporter.py             Word → TXT / Markdown
  renderer.py / render_worker.py  Word COM 渲染为 PDF / PNG
  cleanup.py                   临时文件 TTL 清理
templates/ static/             前端页面
tests/                         合成文档与单元测试
```

## 参与贡献

欢迎提交 Issue 和 Pull Request。开发、测试和提交要求见 [CONTRIBUTING.md](CONTRIBUTING.md)。

## 许可证

本项目采用 [MIT License](LICENSE)。
