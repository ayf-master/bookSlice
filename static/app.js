/* bookSlice 前端逻辑：上传 → 目录树（三态勾选）→ 导出 */
"use strict";

const $ = (sel) => document.querySelector(sel);

let state = {
  sid: null,
  tree: null,
  mode: null,
  kind: "docx", // "docx" | "pdf"
  plainSelected: new Set(), // plain 模式下选中的段落/页码
  checked: new Set(), // 已勾选章节 id；章节树重渲染时保持选区
  filter: "",
};

/* ---------- 通用 UI ---------- */

function showOverlay(text) {
  $("#overlay-text").textContent = text;
  $("#overlay").classList.remove("hidden");
}
function hideOverlay() {
  $("#overlay").classList.add("hidden");
}
function toast(msg, isError = false) {
  const el = $("#toast");
  el.textContent = msg;
  el.classList.toggle("error", isError);
  el.classList.remove("hidden");
  clearTimeout(el._t);
  el._t = setTimeout(() => el.classList.add("hidden"), 4000);
}

/* ---------- 上传 ---------- */

function setupUpload() {
  const zone = $("#drop-zone");
  const input = $("#file-input");

  input.addEventListener("change", () => input.files[0] && upload(input.files[0]));

  ["dragenter", "dragover"].forEach((ev) =>
    zone.addEventListener(ev, (e) => {
      e.preventDefault();
      zone.classList.add("dragging");
    })
  );
  ["dragleave", "drop"].forEach((ev) =>
    zone.addEventListener(ev, (e) => {
      e.preventDefault();
      zone.classList.remove("dragging");
    })
  );
  zone.addEventListener("drop", (e) => {
    const f = e.dataTransfer.files && e.dataTransfer.files[0];
    if (f) upload(f);
  });
}

async function upload(file) {
  const lower = file.name.toLowerCase();
  if (!lower.endsWith(".docx") && !lower.endsWith(".pdf")) {
    toast("仅支持 .docx / .pdf 文件", true);
    return;
  }
  showOverlay(lower.endsWith(".pdf")
    ? `正在解析「${file.name}」…\n（扫描版 PDF 需要 OCR 识别目录，约 30-60 秒）`
    : `正在解析「${file.name}」的目录…`);
  try {
    const fd = new FormData();
    fd.append("file", file);
    const resp = await fetch("/api/parse", { method: "POST", body: fd });
    const data = await resp.json();
    if (!resp.ok) throw new Error(data.error || "解析失败");

    state.sid = data.sid;
    state.tree = data.chapters;
    state.mode = data.mode;
    state.kind = data.kind || "docx";
    state.plainSelected.clear();
    state.checked.clear();
    renderBook(data);
  } catch (err) {
    toast(err.message, true);
  } finally {
    hideOverlay();
  }
}

/* ---------- 目录树渲染 ---------- */

function renderBook(data) {
  $("#book-title").textContent = data.title || "未命名";
  $("#toc-section").classList.remove("hidden");
  $("#export-section").classList.remove("hidden");

  const isPdf = state.kind === "pdf";
  const modeText = isPdf
    ? (data.mode === "plain"
        ? (data.scanned && data.ocr
            ? "扫描版，未找到目录页，请按页选择（文本可 OCR）"
            : "未检测到书签，改为按页选择（每页显示摘要）")
        : (data.scanned
            ? (data.ocr
                ? "扫描版，已通过 OCR 识别目录（文本由 OCR 生成，页码已自动换算）"
                : "已从书签识别章节（⚠ 扫描版，无文本层，文本类导出会 OCR 识别）")
            : "已从书签识别章节"))
    : ({
        styles: "已识别标题样式目录",
        toc: "已通过目录域识别章节（启发式）",
        heuristic: "未找到标题样式，已按字号启发式识别章节",
        plain: "未识别到章节结构，改为逐段选择",
      }[data.mode] || "");
  const warnings = Array.isArray(data.warnings) ? data.warnings : [];
  if (warnings.length) {
    $("#mode-hint").textContent =
      `${modeText} · ${warnings.length} 条定位提示：${warnings[0]}`;
    $("#mode-hint").title = warnings.join("\n");
  } else {
    $("#mode-hint").textContent = modeText;
    $("#mode-hint").title = "";
  }

  // PDF 模式：显示"下载 PDF"按钮；docx 按钮始终导出 docx
  // （PDF 书的 docx = 选中页文本/OCR 内容转 Word 文档）
  $("#btn-export-pdf")?.classList.toggle("hidden", !isPdf);

  const plain = data.mode === "plain";
  $("#tree").classList.toggle("hidden", plain);
  $("#plain-picker").classList.toggle("hidden", !plain);
  $("#btn-export-docx").disabled = plain && !state.plainSelected.size;
  if ($("#btn-export-pdf")) $("#btn-export-pdf").disabled = $("#btn-export-docx").disabled;
  $("#btn-export-txt").disabled = $("#btn-export-docx").disabled;
  $("#btn-export-images").disabled = $("#btn-export-docx").disabled;
  $("#btn-export-all").disabled = $("#btn-export-docx").disabled;

  if (plain) {
    renderPlainList(isPdf ? (data.page_previews || []) : (data.paragraphs || []),
                    isPdf);
  } else {
    renderTree();
  }
}

function renderTree() {
  const root = $("#tree");
  root.innerHTML = "";
  if (!state.tree.length) {
    root.innerHTML = '<p class="hint">未解析到章节，试试其他文档。</p>';
    return;
  }
  root.appendChild(buildUl(state.tree, 1));
  updateSelectionCount();
}

function buildUl(nodes, depth) {
  const ul = document.createElement("ul");
  for (const n of nodes) {
    const li = document.createElement("li");
    li.dataset.title = n.title;

    const row = document.createElement("div");
    row.className = "node-row";
    const hasChildren = Array.isArray(n.children) && n.children.length > 0;
    const canLoad = n.children_loaded === false;
    if (hasChildren || canLoad) {
      const toggle = document.createElement("button");
      toggle.type = "button";
      toggle.className = "tree-toggle";
      toggle.textContent = canLoad ? "＋" : (n._collapsed ? "▸" : "▾");
      toggle.title = canLoad ? "展开并识别更深层标题" : "展开 / 收起";
      toggle.setAttribute("aria-label", toggle.title);
      toggle.addEventListener("click", (e) => {
        e.preventDefault();
        e.stopPropagation();
        toggleNode(n);
      });
      row.appendChild(toggle);
    } else {
      const spacer = document.createElement("span");
      spacer.className = "tree-spacer";
      row.appendChild(spacer);
    }

    const label = document.createElement("label");
    label.className = "node";
    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.dataset.id = n.id;
    cb.checked = state.checked.has(n.id);
    cb.addEventListener("change", (e) => onCheck(e.target));
    const span = document.createElement("span");
    span.textContent = n.title;
    label.appendChild(cb);
    label.appendChild(span);
    row.appendChild(label);
    li.appendChild(row);

    if (n.children && n.children.length) {
      const childUl = buildUl(n.children, depth + 1);
      childUl.hidden = n._collapsed === true;
      li.appendChild(childUl);
    }
    ul.appendChild(li);
  }
  return ul;
}

async function toggleNode(node) {
  if (node.children_loaded === false) {
    showOverlay(`正在识别「${node.title}」的下级标题…`);
    try {
      await loadChildren(node);
      if (!node.children.length) {
        toast("这一节下面没有更深层标题");
      }
      renderTree();
    } catch (err) {
      toast(err.message, true);
    } finally {
      hideOverlay();
    }
    return;
  }
  node._collapsed = !node._collapsed;
  renderTree();
}

async function loadChildren(node) {
  if (node.children_loaded !== false) return;
  const resp = await fetch(`/api/chapter/${state.sid}/${node.id}/children`, {
    method: "POST",
  });
  const data = await resp.json();
  if (!resp.ok) throw new Error(data.error || "解析小节失败");
  node.children = data.children || [];
  node.children_loaded = true;
  node._collapsed = false;
  if (state.checked.has(node.id)) {
    markDescendantsChecked(node, state.checked);
  }
}

function pendingChildrenNodes(nodes, out = []) {
  for (const node of nodes || []) {
    if (node.children_loaded === false) {
      out.push(node);
    } else {
      pendingChildrenNodes(node.children, out);
    }
  }
  return out;
}

function markDescendantsChecked(node, ids) {
  for (const child of node.children || []) {
    ids.add(child.id);
    if (child.children && child.children.length) {
      markDescendantsChecked(child, ids);
    }
  }
}

function allCheckboxes() {
  return Array.from($("#tree").querySelectorAll('input[type="checkbox"]'));
}

function onCheck(cb) {
  const li = cb.closest("li");
  // 向下：子级全选/取消
  li.querySelectorAll('input[type="checkbox"]').forEach((c) => (c.checked = cb.checked));
  // 向上：父级三态
  let parent = li.parentElement && li.parentElement.closest("li");
  while (parent) {
    const pc = parent.querySelector(':scope > label > input[type="checkbox"]');
    const sibs = Array.from(parent.querySelectorAll(':scope > ul > li > label > input[type="checkbox"]'));
    if (sibs.length) {
      const all = sibs.every((c) => c.checked);
      const some = sibs.some((c) => c.checked);
      pc.checked = all;
      pc.indeterminate = !all && some;
    }
    parent = parent.parentElement && parent.parentElement.closest("li");
  }
  state.checked = new Set(
    allCheckboxes().filter((c) => c.checked).map((c) => c.dataset.id)
  );
  updateSelectionCount();
}

function selectedIds() {
  return allCheckboxes().filter((c) => c.checked).map((c) => c.dataset.id);
}

function updateSelectionCount() {
  const n = selectedIds().length;
  $("#selection-count").textContent = `已选 ${n} 个章节`;
  const plainEmpty = state.mode === "plain" && !state.plainSelected.size;
  const disabled = (state.mode !== "plain" && n === 0) || plainEmpty;
  $("#btn-export-docx").disabled = disabled;
  if ($("#btn-export-pdf")) $("#btn-export-pdf").disabled = disabled;
  $("#btn-export-txt").disabled = disabled;
  $("#btn-export-images").disabled = disabled;
  $("#btn-export-all").disabled = disabled;
}

/* ---------- plain 模式 ---------- */

function renderPlainList(items, isPdf = false) {
  const list = $("#plain-list");
  list.innerHTML = "";
  items.forEach((text, idx) => {
    const item = document.createElement("div");
    item.className = "plain-item";
    item.textContent = isPdf ? `第 ${idx + 1} 页：${text || "（无文本）"}` : (text || "（空段落）");
    item.dataset.idx = idx;
    item.addEventListener("click", () => {
      if (state.plainSelected.has(idx)) state.plainSelected.delete(idx);
      else state.plainSelected.add(idx);
      item.classList.toggle("selected", state.plainSelected.has(idx));
      updateSelectionCount();
    });
    list.appendChild(item);
  });
}

/* ---------- 搜索过滤 ---------- */

function applyFilter() {
  const q = state.filter.toLowerCase();
  document.querySelectorAll("#tree li").forEach((li) => {
    const title = (li.dataset.title || "").toLowerCase();
    const visible = !q || title.includes(q);
    li.classList.toggle("filtered", !visible);
    if (visible && li.parentElement) li.parentElement.classList.remove("filtered");
  });
}

/* ---------- 导出 ---------- */

function buildPayload(formats) {
  // docx / pdf 原样传给后端，由后端按文档类型匹配
  // （docx 书切 docx；pdf 书切 pdf 且额外支持 docx）
  if (state.mode === "plain") {
    const idxs = Array.from(state.plainSelected).sort((a, b) => a - b);
    const ranges = [];
    idxs.forEach((i) => ranges.push([i, i + 1]));
    return { sid: state.sid, formats, ranges };
  }
  return { sid: state.sid, formats, chapters: selectedIds() };
}

function parseFilename(header) {
  const m = /filename\*=UTF-8''([^;]+)/i.exec(header || "");
  if (m) return decodeURIComponent(m[1]);
  const m2 = /filename="?([^";]+)"?/i.exec(header || "");
  return m2 ? m2[1] : "切片.zip";
}

async function download(payload, defaultName) {
  showOverlay("正在生成切片…");
  try {
    const resp = await fetch("/api/export", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    if (!resp.ok) {
      const data = await resp.json().catch(() => ({}));
      throw new Error(data.error || "导出失败");
    }
    const blob = await resp.blob();
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = parseFilename(resp.headers.get("Content-Disposition")) || defaultName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
    toast("切片已生成");
  } catch (err) {
    toast(err.message, true);
  } finally {
    hideOverlay();
  }
}

/* ---------- 事件绑定 ---------- */

if ($("#btn-export-pdf")) $("#btn-export-pdf").addEventListener("click", () =>
  download(buildPayload(["pdf"]), "切片.pdf"));
$("#btn-export-docx").addEventListener("click", () =>
  download(buildPayload(["docx"]), "切片.docx"));
$("#btn-export-txt").addEventListener("click", () =>
  download(buildPayload(["txt"]), "切片.txt"));
$("#btn-export-images").addEventListener("click", () =>
  download(buildPayload(["images"]), "切片图片.zip"));
$("#btn-export-all").addEventListener("click", () =>
  download(buildPayload(state.kind === "pdf"
    ? ["pdf", "docx", "txt", "md", "images"]
    : ["docx", "txt", "md", "images"]), "切片打包.zip"));

$("#search-input").addEventListener("input", (e) => {
  state.filter = e.target.value.trim();
  applyFilter();
});
$("#btn-expand").addEventListener("click", () =>
{
  (async () => {
    const pending = pendingChildrenNodes(state.tree);
    const expandLoaded = (nodes) => (nodes || []).forEach((n) => {
      n._collapsed = false;
      expandLoaded(n.children);
    });
    expandLoaded(state.tree);
    try {
      for (let i = 0; i < pending.length; i += 1) {
        showOverlay(`正在识别更深层标题 ${i + 1}/${pending.length}…`);
        await loadChildren(pending[i]);
      }
      renderTree();
    } catch (err) {
      renderTree();
      toast(err.message, true);
    } finally {
      hideOverlay();
    }
  })();
});
$("#btn-collapse").addEventListener("click", () =>
{
  const collapseAll = (nodes) => (nodes || []).forEach((n) => {
    if (n.children && n.children.length) {
      n._collapsed = true;
      collapseAll(n.children);
    }
  });
  collapseAll(state.tree);
  renderTree();
});
$("#btn-select-all").addEventListener("click", () => {
  allCheckboxes().forEach((c) => (c.checked = true));
  state.checked = new Set(allCheckboxes().map((c) => c.dataset.id));
  updateSelectionCount();
});
$("#btn-clear").addEventListener("click", () => {
  allCheckboxes().forEach((c) => (c.checked = false));
  state.checked.clear();
  updateSelectionCount();
});

setupUpload();
