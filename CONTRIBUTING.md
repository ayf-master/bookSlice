# Contributing to bookSlice

感谢愿意改进 bookSlice。

## 开发环境

1. Fork 并克隆仓库。
2. 创建环境并安装开发依赖：

   ```bash
   python -m venv .venv
   .venv\Scripts\activate        # Windows
   # source .venv/bin/activate   # macOS / Linux
   python -m pip install -r requirements-dev.txt
   ```

3. 启动应用：

   ```bash
   python start.py
   ```

4. 运行测试：

   ```bash
   python -m pytest tests/ -q
   ```

## 提交前检查

- 新增解析、OCR 或切片规则时，请同时添加不依赖真实版权教材的合成回归测试。
- 不要提交 `tmp/`、`out/`、上传的教材、切出的正文或生成的 Word/PDF。
- 保持修改范围清晰；一个 Pull Request 尽量只解决一个主题。
- 提交信息建议使用 `feat:`、`fix:`、`docs:`、`test:` 等前缀。

## 跨平台说明

- Flask、Word 文档处理、普通 PDF 与文本导出可在 Windows、macOS 和 Linux 运行。
- 扫描版 PDF 的 Windows 自带 OCR 与 Word COM 图片渲染依赖 Windows；非 Windows 环境会自动跳过这些能力。
