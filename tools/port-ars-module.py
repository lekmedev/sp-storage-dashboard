#!/usr/bin/env python3
"""port-ars-module.py — sinh extension/src/gx-ars.js từ userscript ARS gốc.

    python3 tools/port-ars-module.py [--src <file|url>]

Nguồn mặc định: userscript/ars-export-v5.1.user.js — bản gốc của Marshal, giữ
trong repo vì note p.8biz.net/raw/exportuser đã bị ghi đè bằng bản toolkit gộp
nên không còn là nguồn cắt được nữa. Script cắt nguyên văn phần logic + viewer
(không chép tay 70KB), thay khối "nút nổi" bằng một API công khai:

    window.GX_ARS = { run(setText, win), writeLoadingPage(win), emptyDataset(), escapeHtml() }

rồi áp các chỉnh UI đã chốt với Marshal (xem TEXT_PATCHES / DROP_BLOCKS). Nhờ vậy
UI do PanelHost của toolkit quản lý (dropdown cạnh nút quét SharePoint), còn
token/extract/viewer/Excel giữ y nguyên bản gốc.
"""
import argparse
import json
import os
import sys
import urllib.request

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "extension", "src", "gx-ars.js")
DEFAULT_SRC = os.path.join(ROOT, "userscript", "ars-export-v5.1.user.js")

HEADER = """// gx-ars.js — ARS & Deprovision Exporter (port nguyên văn từ userscript v5.1 của Marshal)
// Nguồn: {src}
// Sinh tự động bằng tools/port-ars-module.py — đừng sửa tay, sửa bản gốc (hoặc UI_PATCHES) rồi chạy lại.
// Định nghĩa: window.GX_ARS = {{ run(setText, win), writeLoadingPage(win), emptyDataset(), escapeHtml() }}
// Nạp TRƯỚC main.js. main.js mở tab viewer rồi gọi GX_ARS.run() từ item "Xuất ARS"
// trong dropdown của nút quét SharePoint. Bản gốc tự tạo nút nổi ở góc phải — bỏ, UI do toolkit lo.

"""

# Khối "nút nổi" của bản gốc (section 7) — thay bằng API ở cuối file.
BTN_START = """    /*************************************************
     * 7. Export button (popup Graph Explorer)
     *************************************************/"""
BTN_END = "    setTimeout(initExportButton, 1500);\n"

API_BLOCK = """
    /*************************************************
     * 8. PUBLIC API — toolkit gọi khi bấm "Xuất ARS"
     *************************************************/
    window.GX_ARS = {
        run: handleExportAll,        // (setText, win) -> { arsCount, deproCount }
        writeLoadingPage,
        emptyDataset,
        escapeHtml
    };
"""

OLD_ENSURE = """    async function ensureToken() {
        const token = await triggerSilentMeQuery();
        if (token) { capturedToken = token; return token; }
        return null;
    }"""

NEW_ENSURE = """    async function ensureToken() {
        // Ưu tiên token toolkit (main.js) đã bắt được — khỏi bắn thêm query /me
        if (window.GX_HOST && typeof window.GX_HOST.ensureToken === "function") {
            try {
                const hostToken = await window.GX_HOST.ensureToken();
                if (hostToken) { capturedToken = hostToken; return hostToken; }
            } catch (e) { /* rơi xuống cách tự bắt token */ }
        }
        const token = await triggerSilentMeQuery();
        if (token) { capturedToken = token; return token; }
        return null;
    }"""

# ---------------------------------------------------------------------------
# Chỉnh UI đã chốt với Marshal (2026-12-02)
#   - "All User ARS" -> "Active User" (tab, sheet Excel, tiêu đề summary, status, lead)
#   - bỏ header nhóm "Bộ lọc" + nút "Xoá bộ lọc"  (JS đã guard `if (els.filtersReset)`)
#   - bỏ nhóm "Ghi chú" ở sidebar
#   - bỏ footer "ARS & Deprovision Exporter · … vitepress.dev."
#   - empty-state trỏ đúng đường mới (menu ▼ → Xuất ARS) thay vì "popup userscript"
# ---------------------------------------------------------------------------
TEXT_PATCHES = [
    ("All User ARS", "Active User", 6),
    (
        "Mở popup của userscript trên trang Graph Explorer và bấm nút Xuất.",
        "Bấm mũi tên ▼ cạnh nút quét SharePoint rồi chọn Xuất ARS.",
        1,
    ),
]

# (marker dòng bắt đầu, marker dòng kết thúc) — xoá cả 2 dòng đầu/cuối.
DROP_BLOCKS = [
    (r'class=\"VPSidebar-group-head\"', r'"        </div>",'),
    (r'class=\"VPSidebar-group VPSidebar-group--note\"', r'"      </div>",'),
    (r'<footer class=\"VPFooter\">', r'"      </footer>",'),
]

# ---------------------------------------------------------------------------
# B + C (2026-12-02): sidebar ngang trên (mặc định) + ẩn/hiện cột bảng
#   B: .VPLayout thành column, sidebar thành dải ngang; html.layout-side trả về
#      kiểu dọc cũ. Nút #btn-layout trong nav bar + Ctrl+B, lưu localStorage.
#   C: nút "Cột" trong .VPTableBar -> popover #cols-menu (position:fixed, không
#      bị .VPTableCard{overflow:hidden} cắt), mỗi cột 1 checkbox, lưu theo
#      dataset; Excel KHÔNG đổi (luôn xuất đủ cột).
# ---------------------------------------------------------------------------

# HTML chèn vào buildViewerHtml — mỗi phần tử là 1 dòng nội dung (chưa có indent).
LAYOUT_BUTTON = [
    '<button id="btn-layout" class="VPNavIconBtn" type="button" aria-pressed="false"',
    '  title="Thanh bên: ngang / dọc (Ctrl+B)" aria-label="Đổi bố cục thanh bên">',
    '  <svg class="ico-top" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"',
    '    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 9h18"/></svg>',
    '  <svg class="ico-side" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"',
    '    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M9 4v16"/></svg>',
    "</button>",
]

TABLE_BAR = [
    '<div class="VPTableBar">',
    '  <button id="btn-columns" class="VPButton VPButton-alt" type="button"',
    '    aria-haspopup="true" aria-expanded="false" title="Ẩn / hiện cột của bảng">Cột</button>',
    "</div>",
]

COLS_MENU = [
    '<div id="cols-menu" class="VPColsMenu" role="menu" aria-label="Ẩn/hiện cột"></div>',
]

# CSS chèn vào VIEWER_CSS.
CSS_BLOCK = [
    "/* ---------- layout: sidebar ngang trên (mặc định) / dọc ---------- */",
    ".VPLayout{flex-direction:column;align-items:stretch}",
    ".VPSidebar{position:static;width:auto;flex:0 0 auto;height:auto;border-right:none;border-bottom:1px solid var(--vp-c-divider);padding:14px 32px;overflow:visible}",
    ".VPSidebar-nav{flex-direction:row;flex-wrap:wrap;align-items:flex-start;gap:28px}",
    ".VPSidebar-items{flex-direction:row;flex-wrap:wrap;margin-top:0}",
    ".VPSidebar-item{width:auto}",
    ".VPFilters{flex-direction:row;flex-wrap:wrap;gap:14px;margin-top:0}",
    ".VPFilter{flex:0 1 200px;min-width:160px}",
    ".VPPage{padding-top:24px}",
    ".VPTableScroll{max-height:calc(100vh - 250px)}",
    "html.layout-side .VPLayout{flex-direction:row;align-items:flex-start}",
    "html.layout-side .VPSidebar{position:sticky;top:var(--vp-nav-height);width:var(--vp-sidebar-width);flex:0 0 var(--vp-sidebar-width);height:calc(100vh - var(--vp-nav-height));overflow-y:auto;padding:32px 24px 48px 32px;border-right:1px solid var(--vp-c-divider);border-bottom:none}",
    "html.layout-side .VPSidebar-nav{flex-direction:column;align-items:stretch;gap:28px}",
    "html.layout-side .VPSidebar-items{flex-direction:column;margin-top:8px}",
    "html.layout-side .VPSidebar-item{width:100%}",
    "html.layout-side .VPFilters{flex-direction:column;gap:14px}",
    "html.layout-side .VPFilter{flex:1 1 auto}",
    "html.layout-side .VPPage{padding-top:40px}",
    "html.layout-side .VPTableScroll{max-height:calc(100vh - 300px)}",
    "/* ---------- nút đổi layout + popover cột ---------- */",
    ".VPNavIconBtn{width:32px;height:32px;display:inline-flex;align-items:center;justify-content:center;border:1px solid var(--vp-c-divider);border-radius:8px;background:transparent;color:var(--vp-c-text-2);cursor:pointer;transition:color .2s,border-color .2s,background-color .2s}",
    ".VPNavIconBtn:hover{color:var(--vp-c-text-1);border-color:var(--vp-c-border);background:var(--vp-c-bg-alt)}",
    ".VPNavIconBtn svg{width:16px;height:16px}",
    ".VPNavIconBtn .ico-side{display:none}",
    "html.layout-side .VPNavIconBtn .ico-top{display:none}",
    "html.layout-side .VPNavIconBtn .ico-side{display:block}",
    ".VPTableBar{display:flex;justify-content:flex-end;align-items:center;gap:8px;padding:8px 12px;border-bottom:1px solid var(--vp-c-divider)}",
    ".VPTableBar .VPButton{height:30px;padding:0 12px;border-radius:8px;font-size:13px}",
    ".VPColsMenu{position:fixed;z-index:60;min-width:250px;max-height:60vh;overflow:auto;padding:6px;border:1px solid var(--vp-c-divider);border-radius:10px;background:var(--vp-c-bg-elv);box-shadow:var(--vp-shadow-3);display:none}",
    ".VPColsMenu.show{display:block}",
    ".VPColsItem{display:flex;align-items:center;gap:8px;padding:6px 8px;border-radius:6px;font-size:13px;color:var(--vp-c-text-1);cursor:pointer}",
    ".VPColsItem:hover{background:var(--vp-c-bg-soft)}",
    ".VPColsItem input{accent-color:var(--vp-c-brand-1);margin:0}",
    ".VPColsFoot{display:flex;gap:6px;margin-top:4px;padding-top:6px;border-top:1px solid var(--vp-c-divider)}",
    ".VPColsAction{flex:1;padding:6px 8px;border:none;border-radius:6px;background:none;font-family:inherit;font-size:12px;font-weight:600;color:var(--vp-c-brand-1);cursor:pointer}",
    ".VPColsAction:hover{background:var(--vp-c-brand-soft)}",
    ".is-col-hidden{display:none!important}",
    "table.is-fit{table-layout:fixed;width:100%}",
    "table.is-fit th,table.is-fit td{max-width:none;overflow:hidden;text-overflow:ellipsis}",
    "@media(max-width:960px){",
    "  html.layout-side .VPLayout{flex-direction:column;align-items:stretch}",
    "  html.layout-side .VPSidebar{position:static;width:auto;flex:0 0 auto;height:auto;border-right:none;border-bottom:1px solid var(--vp-c-divider);padding:20px 20px 16px;overflow:visible}",
    "  html.layout-side .VPSidebar-nav{flex-direction:row;flex-wrap:wrap;gap:18px}",
    "  html.layout-side .VPSidebar-items{flex-direction:row;margin-top:0}",
    "  html.layout-side .VPSidebar-item{width:auto}",
    "  html.layout-side .VPFilters{flex-direction:row}",
    "  .VPNavIconBtn{display:none}",
    "}",
]

# JS chèn vào VIEWER_JS (trước function init()).
JS_BLOCK = [
    "/* ---------- layout thanh bên: ngang (mặc định) / dọc ---------- */",
    'var LAYOUT_KEY = "ars-viewer-layout";',
    "",
    "function initLayout() {",
    '  var mode = "top";',
    '  try { if (localStorage.getItem(LAYOUT_KEY) === "side") mode = "side"; } catch (e) {}',
    "  applyLayout(mode);",
    "  if (els.layoutBtn) {",
    '    els.layoutBtn.addEventListener("click", function () {',
    '      applyLayout(document.documentElement.classList.contains("layout-side") ? "top" : "side");',
    "    });",
    "  }",
    '  document.addEventListener("keydown", function (ev) {',
    "    if (!(ev.ctrlKey || ev.metaKey) || ev.altKey) return;",
    '    if (ev.key !== "b" && ev.key !== "B") return;',
    "    ev.preventDefault();",
    '    applyLayout(document.documentElement.classList.contains("layout-side") ? "top" : "side");',
    "  });",
    "}",
    "",
    "function applyLayout(mode) {",
    '  var side = mode === "side";',
    '  document.documentElement.classList.toggle("layout-side", side);',
    "  if (els.layoutBtn) {",
    '    els.layoutBtn.setAttribute("aria-pressed", side ? "true" : "false");',
    '    els.layoutBtn.title = side',
    '      ? "Thanh bên: dọc — bấm để chuyển ngang (Ctrl+B)"',
    '      : "Thanh bên: ngang — bấm để chuyển dọc (Ctrl+B)";',
    "  }",
    '  try { localStorage.setItem(LAYOUT_KEY, side ? "side" : "top"); } catch (e) {}',
    "}",
    "",
    "/* ---------- ẩn / hiện cột của bảng ---------- */",
    'var COLS_KEY = "ars-viewer-hidden-cols";',
    "var hiddenCols = loadHiddenCols();",
    "",
    "function loadHiddenCols() {",
    "  try {",
    "    var raw = localStorage.getItem(COLS_KEY);",
    "    var obj = raw ? JSON.parse(raw) : {};",
    "    return {",
    "      ars: Array.isArray(obj.ars) ? obj.ars : [],",
    "      deprovision: Array.isArray(obj.deprovision) ? obj.deprovision : []",
    "    };",
    "  } catch (e) {",
    "    return { ars: [], deprovision: [] };",
    "  }",
    "}",
    "",
    "function saveHiddenCols() {",
    "  try { localStorage.setItem(COLS_KEY, JSON.stringify(hiddenCols)); } catch (e) {}",
    "}",
    "",
    "function hiddenForCurrent() {",
    '  var key = (state && state.key) || "ars";',
    "  if (!hiddenCols[key]) hiddenCols[key] = [];",
    "  return hiddenCols[key];",
    "}",
    "",
    "function applyColumnVisibility() {",
    "  if (!state || !els.thead || !els.tbody) return;",
    "  var hidden = hiddenForCurrent();",
    '  var ths = els.thead.querySelectorAll("th");',
    "  for (var i = 0; i < ths.length; i++) {",
    '    ths[i].classList.toggle("is-col-hidden", hidden.indexOf(state.headers[i]) !== -1);',
    "  }",
    '  var trs = els.tbody.querySelectorAll("tr");',
    "  for (var r = 0; r < trs.length; r++) {",
    "    var cells = trs[r].children;",
    "    for (var c = 0; c < cells.length; c++) {",
    '      cells[c].classList.toggle("is-col-hidden", hidden.indexOf(state.headers[c]) !== -1);',
    "    }",
    "  }",
    "}",
    "",
    "function initColumns() {",
    "  if (els.colsBtn) {",
    '    els.colsBtn.addEventListener("click", function (ev) {',
    "      ev.stopPropagation();",
    '      var open = !els.colsMenu.classList.contains("show");',
    '      els.colsMenu.classList.toggle("show", open);',
    '      els.colsBtn.setAttribute("aria-expanded", open ? "true" : "false");',
    "      if (open) positionColsMenu();",
    "    });",
    "  }",
    "  if (els.colsMenu) {",
    '    els.colsMenu.addEventListener("click", function (ev) { ev.stopPropagation(); });',
    "  }",
    '  document.addEventListener("click", function () { closeColsMenu(); });',
    '  document.addEventListener("keydown", function (ev) { if (ev.key === "Escape") closeColsMenu(); });',
    '  window.addEventListener("resize", function () { closeColsMenu(); });',
    '  try { if (localStorage.getItem("ars-viewer-fit") === "1" && els.table) els.table.classList.add("is-fit"); } catch (e) {}',
    "}",
    "",
    "function positionColsMenu() {",
    "  if (!els.colsBtn || !els.colsMenu) return;",
    "  var r = els.colsBtn.getBoundingClientRect();",
    '  els.colsMenu.style.top = "0px";',
    "  var h = els.colsMenu.offsetHeight || 0;",
    "  var top = r.bottom + 6;",
    "  if (top + h > window.innerHeight - 12) top = Math.max(12, r.top - h - 6);",
    '  els.colsMenu.style.top = Math.round(top) + "px";',
    '  els.colsMenu.style.right = Math.max(12, Math.round(window.innerWidth - r.right)) + "px";',
    '  els.colsMenu.style.maxHeight = Math.max(160, Math.round(window.innerHeight - 24)) + "px";',
    "}",
    "",
    "function closeColsMenu() {",
    '  if (els.colsMenu) els.colsMenu.classList.remove("show");',
    '  if (els.colsBtn) els.colsBtn.setAttribute("aria-expanded", "false");',
    "}",
    "",
    "function renderColsMenu() {",
    "  if (!els.colsMenu || !state) return;",
    '  var menu = els.colsMenu;',
    '  menu.textContent = "";',
    "  var headers = state.headers || [];",
    "  var hidden = hiddenForCurrent();",
    "",
    "  headers.forEach(function (header) {",
    '    var item = document.createElement("label");',
    '    item.className = "VPColsItem";',
    '    var cb = document.createElement("input");',
    '    cb.type = "checkbox";',
    "    cb.checked = hidden.indexOf(header) === -1;",
    '    cb.addEventListener("change", function () {',
    "      var cur = hiddenForCurrent().slice();",
    "      var at = cur.indexOf(header);",
    "      if (cb.checked) {",
    "        if (at !== -1) cur.splice(at, 1);",
    "      } else {",
    "        if (cur.length >= headers.length - 1) {",
    "          cb.checked = true;",
    '          showToast("Phải giữ ít nhất 1 cột.");',
    "          return;",
    "        }",
    "        if (at === -1) cur.push(header);",
    "      }",
    "      hiddenCols[state.key] = cur;",
    "      saveHiddenCols();",
    "      applyColumnVisibility();",
    "      syncColsMenuState();",
    "    });",
    '    var text = document.createElement("span");',
    "    text.textContent = header;",
    "    item.appendChild(cb);",
    "    item.appendChild(text);",
    "    menu.appendChild(item);",
    "  });",
    "",
    '  var foot = document.createElement("div");',
    '  foot.className = "VPColsFoot";',
    '  var all = document.createElement("button");',
    '  all.type = "button";',
    '  all.className = "VPColsAction";',
    '  all.textContent = "Hiện tất cả";',
    '  all.addEventListener("click", function () {',
    "    hiddenCols[state.key] = [];",
    "    saveHiddenCols();",
    "    applyColumnVisibility();",
    "    syncColsMenuState();",
    "  });",
    '  var fit = document.createElement("button");',
    '  fit.type = "button";',
    '  fit.className = "VPColsAction";',
    '  fit.textContent = "Vừa màn hình";',
    '  fit.addEventListener("click", function () {',
    '    var on = !els.table.classList.contains("is-fit");',
    '    els.table.classList.toggle("is-fit", on);',
    '    try { localStorage.setItem("ars-viewer-fit", on ? "1" : "0"); } catch (e) {}',
    '    showToast(on ? "Bảng thu theo khung." : "Bảng trả về chiều rộng cột mặc định.");',
    "  });",
    "  foot.appendChild(all);",
    "  foot.appendChild(fit);",
    "  menu.appendChild(foot);",
    "",
    "  syncColsMenuState();",
    "}",
    "",
    "function syncColsMenuState() {",
    "  if (!els.colsBtn || !state) return;",
    "  var hiddenCount = hiddenForCurrent().length;",
    '  els.colsBtn.textContent = hiddenCount ? "Cột (" + hiddenCount + " ẩn)" : "Cột";',
    "}",
    "",
]

ELS_INSERT = [
    'layoutBtn: document.getElementById("btn-layout"),',
    'colsBtn: document.getElementById("btn-columns"),',
    'colsMenu: document.getElementById("cols-menu"),',
    'table: document.getElementById("data-table"),',
]

INIT_CALLS = ["initLayout();", "initColumns();"]

# marker (chuỗi con trong file sinh ra) -> (dòng chèn, indent, chèn sau/before)



def emit_lines(lines, literal_indent, base):
    """Biến list dòng nội dung thành các dòng literal trong mảng string của userscript."""
    return [literal_indent + json.dumps(" " * base + line, ensure_ascii=False) + "," for line in lines]


def _line_index(text, *subs):
    """Tìm đúng 1 dòng chứa TẤT CẢ các chuỗi con — tránh phải escape quote của userscript."""
    hits = [i for i, l in enumerate(text.split("\n")) if all(s in l for s in subs)]
    assert len(hits) == 1, f"marker không duy nhất ({len(hits)}): {subs}"
    return hits[0]


def insert_after(text, subs, new_lines):
    lines = text.split("\n")
    at = _line_index(text, *subs)
    return "\n".join(lines[: at + 1] + new_lines + lines[at + 1:])


def insert_before(text, subs, new_lines):
    lines = text.split("\n")
    at = _line_index(text, *subs)
    return "\n".join(lines[:at] + new_lines + lines[at:])


def insert_after_pair(text, first, second, new_lines):
    """Chèn sau dòng thứ 2 của cặp dòng liền nhau (first ở dòng i, second ở dòng i+1)."""
    lines = text.split("\n")
    hits = [i for i in range(len(lines) - 1) if first in lines[i] and second in lines[i + 1]]
    assert len(hits) == 1, f"cặp dòng không duy nhất ({len(hits)}): {first!r} / {second!r}"
    at = hits[0]
    return "\n".join(lines[: at + 2] + new_lines + lines[at + 2:])


def replace_once(text, old, new):
    assert text.count(old) == 1, f"chuỗi cần thay không duy nhất ({text.count(old)}): {old[:60]!r}"
    return text.replace(old, new, 1)


def apply_feature_patches(body):
    """B (sidebar ngang trên) + C (ẩn/hiện cột) — xem chú thích ở khối hằng số phía trên."""
    body = insert_after(body, ("VPNavBar-actions", "<div"),
                        emit_lines(LAYOUT_BUTTON, "            ", 6))
    body = insert_after(body, ("table-section", "<section"),
                        emit_lines(TABLE_BAR, "            ", 10))
    body = insert_before(body, ("VPToast", "<div"),
                         emit_lines(COLS_MENU, "            ", 12))
    body = insert_before(body, ("@media(max-width:960px){",),
                         emit_lines(CSS_BLOCK, "        ", 8))
    body = insert_before(body, ("function init() {",),
                         emit_lines(JS_BLOCK, "        ", 2))
    # els.toast là property CUỐI (không có dấu phẩy) -> chèn TRƯỚC nó
    body = insert_before(body, ("toast: document.getElementById",),
                         emit_lines(ELS_INSERT, "        ", 6))
    body = insert_after(body, ("initTheme();",),
                        emit_lines(INIT_CALLS, "        ", 4))
    body = replace_once(body,
                        "    renderStats(); renderTable();",
                        "    renderStats(); renderTable(); applyColumnVisibility(); syncColsMenuState();")
    body = insert_after_pair(body, "    renderTabs();", "    recompute();",
                             ['        "    renderColsMenu();",'])

    assert "btn-layout" in body and "btn-columns" in body and "applyColumnVisibility" in body
    return body



def load(src):
    if src.startswith(("http://", "https://")):
        req = urllib.request.Request(src, headers={"User-Agent": "Mozilla/5.0 (port-ars-module)"})
        with urllib.request.urlopen(req, timeout=30) as r:
            return r.read().decode("utf-8")
    with open(src, encoding="utf-8") as f:
        return f.read()


def cut(src, start_marker, end_marker):
    """Cắt [start_marker .. hết dòng chứa end_marker] — assert đúng 1 lần."""
    assert src.count(start_marker) == 1, f"marker không duy nhất: {start_marker[:40]!r}"
    a = src.index(start_marker)
    b = src.index(end_marker, a)
    b = src.index("\n", b) + 1
    return src[:a] + src[b:]


def drop_block(text, start_sub, end_sub):
    """Xoá các dòng từ dòng chứa start_sub tới dòng chứa end_sub (kể cả 2 dòng đó)."""
    lines = text.split("\n")
    starts = [i for i, l in enumerate(lines) if start_sub in l]
    assert len(starts) == 1, f"marker bắt đầu không duy nhất ({len(starts)}): {start_sub}"
    start = starts[0]
    end = next((i for i in range(start, len(lines)) if end_sub in lines[i]), None)
    assert end is not None, f"không thấy dòng kết thúc: {end_sub}"
    return "\n".join(lines[:start] + lines[end + 1:])


def apply_ui_patches(body):
    for old, new, expected in TEXT_PATCHES:
        assert body.count(old) == expected, f"{old!r}: mong {expected}, thấy {body.count(old)}"
        body = body.replace(old, new)
    for start_sub, end_sub in DROP_BLOCKS:
        body = drop_block(body, start_sub, end_sub)

    # Kiểm tra hậu điều kiện: markup phải biến mất, JS guard thì được phép còn.
    assert "All User ARS" not in body, "còn sót 'All User ARS'"
    assert r'id=\"filters-reset\"' not in body, "còn sót markup nút Xoá bộ lọc"
    assert "Ghi chú" not in body, "còn sót nhóm Ghi chú"
    assert "Giao diện lấy cảm hứng" not in body, "còn sót footer vitepress"
    return body


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default=DEFAULT_SRC)
    args = ap.parse_args()

    raw = load(args.src)

    body_start = raw.index("(function () {")
    body = raw[body_start:]

    body = cut(body, BTN_START, BTN_END)
    body = body.replace("     * 8. Viewer CSS (dark mode mặc định)",
                        "     * 7. Viewer CSS (dark mode mặc định)", 1)

    assert body.count(OLD_ENSURE) == 1, "ensureToken gốc không khớp"
    body = body.replace(OLD_ENSURE, NEW_ENSURE, 1)

    body = apply_ui_patches(body)
    body = apply_feature_patches(body)

    tail = "\n})();"
    assert body.rstrip().endswith(tail.strip()), "kết thúc IIFE không như mong đợi"
    body = body.rstrip()[: -len(tail)] + "\n" + API_BLOCK + "\n})();\n"

    out = HEADER.format(src=os.path.relpath(args.src, ROOT) if os.path.isabs(args.src) else args.src) + body
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        f.write(out)
    print(f"wrote {OUT} ({len(out)} bytes)")


if __name__ == "__main__":
    sys.exit(main())
