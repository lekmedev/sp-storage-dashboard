// gx-style.js — CSS tĩnh cho Graph Explorer Toolkit
// Nguồn: v8.5.4 — gồm BASE_CSS + tree connector lines (v8.5.2) + tinh chỉnh offset (v8.5.4)
// Dùng String.raw để giữ nguyên mọi backslash escape trong CSS.
// Nạp qua content script (extension) hoặc @require (userscript); main script đọc window.GX_STYLES.

window.GX_STYLES = String.raw`
/* ============================================================
   BASE — StyleManager.BASE_CSS
   ============================================================ */
.sp-tree-toggle {
    cursor: pointer !important;
    width: 16px;
    height: 16px;
    flex-shrink: 0;
    text-align: center;
    font-size: 11px;
    color: #6c757d;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    transition: transform 0.2s cubic-bezier(0.4, 0, 0.2, 1), color 0.2s ease;
    transform-origin: center center;
    transform: rotate(0deg);
    padding: 0;
}
.sp-tree-toggle:hover {
    background: #eef2f7;
    border-radius: 4px;
    color: #0f6cbd;
}
.sp-tree-toggle.sp-tree-toggle-expanded {
    color: #0f6cbd;
    transform: rotate(90deg);
}
#gx-toolbar-anchor { display: inline-flex; }
.gx-panel { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background:#f9fbfd; }
.gx-panel * { box-sizing: border-box; }
.disabledbtn { opacity: 0.6; cursor: not-allowed; }
.gx-panel { display:none; position:fixed; bottom:20px; right:20px; width:650px; height:580px;
    background:#fff; z-index:99999; border-radius:8px; border:1px solid #eaeaea;
    box-shadow: 0 10px 25px rgba(0,0,0,0.15); flex-direction: column;
    min-width: 400px; min-height: 350px; max-width: 95vw; max-height: 92vh; }
.gx-panel-header { display:flex; justify-content:space-between; align-items:center; padding:10px 16px;
    background-color:#0f6cbd; color:#fff; flex-shrink: 0; user-select: none; }
.gx-panel-title { display:flex; align-items:center; gap:10px; font-size:14px; font-weight:600; }
.gx-panel-actions { display:flex; align-items:center; gap:4px; }
.gx-panel-btn-min { cursor:pointer; font-size:16px; opacity:0.8; width:28px; height:28px;
    display:flex; align-items:center; justify-content:center; border-radius:4px; transition: all 0.2s; }
.gx-panel-btn-min:hover { opacity:1; background: rgba(255,255,255,0.2); }
.gx-panel-body { padding:20px; flex-grow: 1; overflow-y: auto; position: relative; }
.gx-minibar { position:fixed; bottom:20px; right:20px; height:40px; background:#0f6cbd; color:#fff;
    display:flex; align-items:center; gap:12px; padding:0 14px; border-radius:20px; z-index:99999;
    cursor:pointer; font-size:13px; font-weight:600; }
.gx-mini-dot { width:8px; height:8px; background:#52c41a; border-radius:50%; box-shadow: 0 0 8px #52c41a; }
.gx-mini-status { font-weight:400; opacity:0.9; max-width:150px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.gx-split-btn-container { position: relative; display: inline-flex; vertical-align: middle; margin-left: 8px; }
.gx-btn-main { border-top-right-radius: 0 !important; border-bottom-right-radius: 0 !important; border-right: none !important; background-color: var(--control-accent-color, #0f6cbd) !important; color: #fff !important; }
.gx-btn-main:hover { background-color: var(--control-accent-color-hover, #106ebe) !important; }
.gx-btn-dropdown-toggle { padding-left: 10px !important; padding-right: 10px !important; border-top-left-radius: 0 !important; border-bottom-left-radius: 0 !important; position: relative; display: flex; align-items: center; justify-content: center; background-color: var(--control-accent-color, #0f6cbd) !important; color: #fff !important; }
.gx-btn-dropdown-toggle:hover { background-color: var(--control-accent-color-hover, #106ebe) !important; }
.gx-btn-dropdown-toggle::before { content: ""; position: absolute; left: 0; top: 25%; height: 50%; width: 1px; background: rgba(255,255,255,0.3); }
.gx-toolbar-btn { display:inline-flex; align-items:center; gap:6px; font-weight:600; color: #fff; }
.gx-toolbar-setting { font-size:15px; cursor:pointer; margin-left:4px; display:inline-flex; align-items:center; justify-content:center; background-color: var(--control-accent-color, #0f6cbd) !important; color:#fff !important; border-radius: 4px !important; width: 32px; height: 32px; padding: 0 !important; }
.gx-toolbar-setting:hover { background-color: var(--control-accent-color-hover, #106ebe) !important; }
.gx-dropdown-menu { position: absolute; top: calc(100% + 4px); right: 0; z-index: 1000; display: none; min-width: 264px; padding: 6px; margin: 0; font-size: 13px; text-align: left; list-style: none; background-color: #fff; background-clip: padding-box; border: 1px solid #e3e8ef; border-radius: 10px; box-shadow: 0 12px 28px rgba(15,23,42,.14); }
.gx-dropdown-menu.show { display: block; }
.gx-dropdown-item { display: flex; align-items: center; gap: 10px; width: 100%; padding: 8px 10px; clear: both; font-weight: 400; color: #333; text-align: left; white-space: normal; background: none; border: none; border-radius: 8px; cursor: pointer; transition: background .15s ease; }
.gx-dropdown-item:hover { background-color: #f3f8fd; }
.gx-dd-badge { width: 32px; height: 32px; border-radius: 9px; display: flex; align-items: center; justify-content: center; flex-shrink: 0; font-size: 15px; background: linear-gradient(135deg,#fff4e4,#ffe6c7); box-shadow: inset 0 0 0 1px #ffd9ab; }
.gx-dd-text { display: flex; flex-direction: column; gap: 1px; min-width: 0; }
.gx-dd-title { font-size: 13px; font-weight: 600; color: #2b303a; line-height: 1.25; }
.gx-dd-desc { font-size: 11px; color: #8a93a3; line-height: 1.3; }
.gx-dropdown-item:hover .gx-dd-title { color: #0f6cbd; }
.gx-loading { display:flex; flex-direction:column; align-items:center; justify-content:center; gap:16px; padding:40px 0; color:#555; font-size:14px; }
.gx-spinner { width:32px; height:32px; border:3px solid #e3f3eb; border-top-color:#0f6cbd; border-radius:50%; animation: gx-spin 0.8s linear infinite; }
@keyframes gx-spin { to { transform: rotate(360deg); } }
.gx-error { display:flex; gap:12px; align-items:flex-start; padding:16px; background:#fdf3f3; border:1px solid #fbd6d6; border-radius:8px; }
.gx-error-title { font-weight:600; color:#c0392b; font-size:14px; }
.gx-error-desc { font-size:12px; color:#6c757d; }
.gx-progress-overlay { position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.4); z-index: 100000; display: flex; align-items: center; justify-content: center; }
.gx-progress-box { background: #fff; padding: 24px; border-radius: 8px; width: 420px; box-shadow: 0 4px 12px rgba(0,0,0,0.2); text-align: center; }
.gx-progress-title { font-weight: 600; font-size: 15px; margin-bottom: 12px; color: #2b303a; white-space: pre-line; }
.gx-progress-bar-bg { background: #eef2f7; height: 10px; border-radius: 5px; overflow: hidden; margin-bottom: 16px; }
.gx-progress-bar-fill { height: 100%; background: #0f6cbd; width: 0%; transition: width 0.1s ease; }
.gx-progress-btn-cancel { background: #fdf3f3; color: #c0392b; border: 1px solid #fbd6d6; padding: 6px 16px; border-radius: 6px; cursor: pointer; font-size: 13px; font-weight: 600; }
.gx-progress-btn-cancel:hover { background: #fbd6d6; }
.gx-prompt-box { background:#fff; border-radius:10px; width:580px; max-width:92vw; padding:18px 18px 14px; box-shadow:0 12px 32px rgba(0,0,0,.25); }
.gx-prompt-title { font-size:14px; font-weight:700; color:#2b303a; margin-bottom:4px; }
.gx-prompt-hint { font-size:12px; color:#6c757d; margin-bottom:10px; line-height:1.5; white-space:pre-line; }
.gx-prompt-textarea { width:100%; height:230px; resize:vertical; font-family:Consolas, "Cascadia Mono", monospace; font-size:12px; line-height:1.5; padding:10px 12px; border:1px solid #dbe4ee; border-radius:8px; outline:none; color:#2b303a; background:#fbfcfe; box-sizing:border-box; }
.gx-prompt-textarea:focus { border-color:#0f6cbd; box-shadow:0 0 0 3px rgba(15,108,189,.12); }
.gx-prompt-actions { display:flex; justify-content:flex-end; gap:10px; margin-top:12px; }
.gx-prompt-cancel { padding:7px 16px; border-radius:6px; border:1px solid #dbe4ee; background:#fff; color:#5b6676; font-size:13px; font-weight:600; cursor:pointer; }
.gx-prompt-cancel:hover { background:#f4f7fb; }
.gx-prompt-ok { padding:7px 16px; border-radius:6px; border:none; background:#0f6cbd; color:#fff; font-size:13px; font-weight:600; cursor:pointer; }
.gx-prompt-ok:hover { background:#106ebe; }
.gx-resizable-handle { position: absolute; background: transparent; z-index: 10000; }
.gx-handle-top { top: -3px; left: 0; width: 100%; height: 6px; cursor: n-resize; }
.gx-handle-left { top: 0; left: -3px; width: 6px; height: 100%; cursor: w-resize; }
.gx-handle-topleft { top: -4px; left: -4px; width: 8px; height: 8px; cursor: nw-resize; }
.sp-tree-row-wrapper-link { display: inline-flex; align-items: center; gap: 6px; text-decoration: none; color: inherit; max-width: calc(100% - 180px); }
.sp-tree-row-wrapper-link:hover .sp-tree-name { color: #0f6cbd; text-decoration: underline; }
.sp-tree-folder-arrow-link { text-decoration: none; color: #0f6cbd; font-size: 11px; margin-left: 6px; display: inline-flex; align-items: center; justify-content: center; width: 18px; height: 18px; border-radius: 4px; opacity: 0.3; transition: all 0.15s; }
.sp-tree-row:hover .sp-tree-folder-arrow-link { opacity: 1; background: #e0ebf7; }
.sp-tree-folder-arrow-link:hover { color: #0058ff; transform: scale(1.1); }

/* ============================================================
   SP FEATURE — StorageAnalyzerFeature.get styles() (.sp-*)
   ============================================================ */
.sp-view { display: flex; flex-direction: column; height: 100%; width: 100%; }
.sp-list-container { flex-grow: 1; overflow-y:auto; display:flex; flex-direction:column; gap:8px; padding-right: 4px; }
.sp-list-container::-webkit-scrollbar { width:5px; }
.sp-list-container::-webkit-scrollbar-thumb { background:#ddd; border-radius:10px; }
.sp-loading-text { white-space: pre-line; text-align: center; line-height: 1.45; }
.sp-card-row { display:flex; align-items:center; justify-content:space-between; padding:11px 14px; background:#fff; border:1px solid #eaeaea; border-radius:8px; }
.sp-card-row.sp-row-trash { position: relative; background: linear-gradient(135deg, #fffdf8 0%, #fff4e4 100%); border: 1px solid #ffdcb0; }
.sp-card-row.sp-row-trash::before { content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 4px; background: linear-gradient(180deg, #ffb25e, #ff8a3d); }
.sp-trash-icon { width: 32px; height: 32px; border-radius: 9px; display: flex; align-items: center; justify-content: center; flex-shrink: 0; font-size: 15px; background: linear-gradient(135deg,#ffe9cd,#ffd9a8); box-shadow: inset 0 0 0 1px rgba(255,138,61,.28); }
.sp-trash-title { font-size: 13px; font-weight: 600; color: #8a4b0f; line-height: 1.25; }
.sp-trash-sub { font-size: 11px; color: #b07a45; margin-top: 1px; }
.sp-card-info { display:flex; align-items:center; gap:10px; min-width:0; max-width: calc(100% - 140px); }
.sp-drive-icon { flex-shrink:0; }
.sp-drive-name { font-size:13px; font-weight:500; color:#2b303a; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; text-decoration:none; }
.sp-drive-link-anchor { text-decoration: none; display: inline-flex; align-items: center; gap: 8px; color: inherit; min-width: 0; width: 100%; }
.sp-drive-link-anchor:hover .sp-drive-name { color: #0f6cbd; text-decoration: underline; }
.sp-badge-size { font-size:13px; font-weight:600; color:#0f6cbd; background:#e6f4ea; padding:4px 10px; border-radius:6px; }
.sp-card-row.sp-row-trash .sp-badge-size { color: #b25e09; background: #ffe9cf; box-shadow: inset 0 0 0 1px #ffcf9d; }
.sp-footer { display:none; align-items:center; justify-content:space-between; margin-top:16px; padding-top:12px; border-top:1px solid #eee; flex-shrink: 0; }
.sp-total-label { font-size:13px; color:#6c757d; }
.sp-total-value { font-size:18px; font-weight:700; color:#0f6cbd; }
.sp-footer-actions { display: inline-flex; position: relative; }
.sp-copy-btn { display:inline-flex; align-items:center; gap:8px; padding:10px 18px; background:#0f6cbd; color:#fff; border:none; border-top-left-radius:8px; border-bottom-left-radius:8px; font-size:13px; font-weight:600; cursor:pointer; border-right: 1px solid rgba(255,255,255,0.2); }
.sp-copy-btn.sp-copy-success { background:#1e9e54; }
.sp-copy-dropdown-toggle { background:#0f6cbd; color:#fff; border:none; padding:0 10px; border-top-right-radius:8px; border-bottom-right-radius:8px; cursor:pointer; font-size:11px; display:flex; align-items:center; justify-content:center; }
.sp-copy-dropdown-menu { position: absolute; bottom: 100%; right: 0; background: #fff; border: 1px solid #eaeaea; border-radius: 6px; box-shadow: 0 -4px 12px rgba(0,0,0,0.1); min-width: 190px; padding: 4px 0; display: none; z-index: 1001; margin-bottom: 4px; }
.sp-copy-dropdown-menu.show { display: block; }
.sp-copy-dropdown-item { width: 100%; text-align: left; padding: 8px 14px; background: none; border: none; cursor: pointer; font-size: 13px; color: #333; }
.sp-copy-dropdown-item:hover { background: #f5f5f5; color: #0f6cbd; }
.sp-card-actions { display:flex; align-items:center; gap:8px; flex-shrink:0; }
.sp-tree-open-btn { border:none; background:#eef2f7; color:#0f6cbd; border-radius:6px; cursor:pointer; font-size:13px; padding:5px 8px; line-height:1; }
.sp-tree-open-btn:hover { background:#e1e9f5; }
.sp-view-tree { display:none; }
.sp-tree-loading { display:none; }
.sp-tree-header { display:flex; align-items:center; justify-content:space-between; gap:10px; margin-bottom:12px; flex-shrink: 0; flex-wrap:wrap; }
.sp-back-btn { background:none; border:none; color:#0f6cbd; font-weight:600; cursor:pointer; font-size:13px; padding:4px 0; flex-shrink:0; }
.sp-back-btn:hover { text-decoration:underline; }
.sp-tree-drive-name { font-weight:600; font-size:13.5px; color:#2b303a; text-align:right; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width: 60%; }
.sp-tree-container { flex-grow: 1; overflow-y:auto; overflow-x:auto; border: 1px solid #f0f0f0; border-radius: 6px; background: #fff; }
.sp-tree-container::-webkit-scrollbar { width:5px; height:6px; }
.sp-tree-container::-webkit-scrollbar-thumb { background:#ddd; border-radius:10px; }
.sp-tree-wrapper-inner { display: inline-block; min-width: 100%; width: max-content; padding: 6px; }
.sp-tree-row { display:flex; align-items:center; gap:6px; padding:6px 8px; padding-left:calc(var(--sp-depth) * 18px + 6px); border-radius:4px; white-space: nowrap; width: 100%; }
.sp-tree-row:hover { background:#f3f6fb; }
.sp-tree-icon { flex-shrink:0; font-size:13px; }
.sp-tree-name { font-size:13px; color:#2b303a; white-space: nowrap; }
.sp-tree-size { margin-left: auto; font-size:12px; color:#0f6cbd; font-weight:600; width:90px; text-align:right; flex-shrink: 0; }
.sp-tree-bar-wrap { width:60px; height:6px; background:#eef2f7; border-radius:3px; overflow:hidden; flex-shrink:0; margin-left: 10px; }
.sp-tree-bar { height:100%; background:#0f6cbd; border-radius:3px; }
.sp-tree-modified { font-size:11px; color:#8a93a3; width:108px; text-align:right; flex-shrink:0; margin-left:10px; white-space:nowrap; }
.col-hidden-date .sp-tree-modified { display:none !important; }
.col-hidden-size .sp-tree-size { display:none !important; }
.col-hidden-bar .sp-tree-bar-wrap { display:none !important; }
.sp-col-chips { display:flex; gap:5px; flex-shrink:0; margin-left:8px; }
.sp-col-chip { display:inline-flex; align-items:center; gap:4px; padding:2px 9px; font-size:11px; font-weight:600;
    border:1px solid #dbe4ee; background:#fff; color:#5b6676; border-radius:999px; cursor:pointer;
    transition:all .15s ease; user-select:none; white-space:nowrap; }
.sp-col-chip:hover { border-color:#0f6cbd; color:#0f6cbd; background:#f3f8fd; }
.sp-col-chip.active { background:#e6f1fa; border-color:#0f6cbd; color:#0f6cbd; }
.sp-toolbar-sep { width:1px; height:18px; background:#dbe4ee; flex-shrink:0; align-self:center; margin:0 2px; }
.sp-sort-group { display:inline-flex; align-items:center; gap:2px; flex-shrink:0;
    background:#f4f7fb; border:1px solid #dbe4ee; border-radius:9px; padding:2px; }
.sp-sort-chip { display:inline-flex; align-items:center; gap:5px; padding:3px 11px; font-size:11px; font-weight:600;
    color:#5b6676; background:transparent; border:none; border-radius:7px; cursor:pointer;
    transition:background .18s ease, color .18s ease, box-shadow .18s ease; user-select:none; white-space:nowrap; }
.sp-sort-chip:hover { color:#0f6cbd; background:#e8f1fa; }
.sp-sort-chip.active { background:#0f6cbd; color:#fff; box-shadow:0 2px 6px rgba(15,108,189,.35); }
.sp-sort-dir { display:inline-block; min-width:9px; text-align:center; font-size:10.5px; line-height:1;
    transform-origin:center; transition:transform .18s ease, opacity .18s ease; }
.sp-tree-node-loading { display:flex; align-items:center; gap:8px; padding:6px 8px 6px calc(var(--sp-depth) * 18px + 26px); color:#6c757d; font-size:12px; }
.sp-tree-node-loading .gx-spinner { width:16px; height:16px; border-width:2px; }

/* ============================================================
   TREE CONNECTOR LINES — đường nối cha ↔ con trong Tree view
   Thêm ở v8.5.1+ · thuần CSS, KHÔNG cần sửa main.user.js
   ------------------------------------------------------------
   Hình học: mỗi cấp thụt 18px (khớp padding-left của .sp-tree-row)
     depth d  → đường dọc của chính node tại x = d*18 - 3
     con của d → đường dọc tại x = (d+1)*18 - 3 = d*18 + 15
   .sp-tree-row cao cố định 30px => tâm dòng = 15px
   ============================================================ */
.sp-tree-row {
    height: 30px;
    padding-top: 0;
    padding-bottom: 0;
    position: relative;
}
.sp-tree-node { position: relative; }

/* 1. Đường dọc của chính node: nửa trên (khúc cua) + nửa dưới (nối sibling sau) */
.sp-tree-node::before,
.sp-tree-node::after {
    content: "";
    position: absolute;
    left: calc(var(--sp-depth) * 18px - 5px);
    width: 0;
    border-left: 1px solid #dbe3ec;
    pointer-events: none;
}
.sp-tree-node::before { top: 0; height: 15px; }
.sp-tree-node::after { top: 15px; bottom: 0; display: none; }
.sp-tree-node:not(:last-child)::after,
.sp-tree-node:has(> .sp-tree-node)::after,
.sp-tree-node:has(> .sp-tree-node-loading)::after { display: block; }

/* 2. Tick ngang: từ đường dọc vào mép nội dung dòng (x = d*18 - 3, dài 9px) */
.sp-tree-row::before {
    content: "";
    position: absolute;
    left: calc(var(--sp-depth) * 18px - 4px);
    top: 15px;
    width: 9px;
    height: 1px;
    background: #dbe3ec;
    pointer-events: none;
}

/* 3. Đoạn dọc 15px nối tâm dòng cha xuống đáy dòng (nơi con bắt đầu vẽ) */
.sp-tree-node:has(> .sp-tree-node) > .sp-tree-row::after,
.sp-tree-node:has(> .sp-tree-node-loading) > .sp-tree-row::after {
    content: "";
    position: absolute;
    left: calc(var(--sp-depth) * 18px + 12.5px);
    top: 18px;
    bottom: 0;
    width: 0;
    border-left: 1px solid #dbe3ec;
    pointer-events: none;
}

/* 4. Node gốc (depth 0) không cần đường nối */
.sp-tree-node[style*="--sp-depth:0"]::before,
.sp-tree-node[style*="--sp-depth:0"]::after,
.sp-tree-node[style*="--sp-depth:0"] > .sp-tree-row::before,
.sp-tree-node[style*="--sp-depth:0"] > .sp-tree-row::after { display: none; }

/* 5. Dòng "Đang tải..." của folder đang mở: khúc cua nối vào thân dọc của cha */
.sp-tree-node-loading {
    position: relative;
    padding-left: calc(var(--sp-depth) * 18px + 25px);
}
.sp-tree-node-loading::before {
    content: "";
    position: absolute;
    left: calc(var(--sp-depth) * 18px + 12.5px);
    top: 0;
    bottom: 50%;
    width: 12.5px;
    border-left: 1px solid #dbe3ec;
    border-bottom: 1px solid #dbe3ec;
    border-bottom-left-radius: 3px;
    pointer-events: none;
}

/* 6. Hover: đường nối đậm hơn một chút, không tranh sáng với nội dung */
.sp-tree-row:hover::before { background: #c9d6e4; }

/* 7. Fallback cho trình duyệt chưa hỗ trợ :has() (Chrome <105):
      luôn vẽ thân dọc, chỉ bỏ ở node cuối — chấp nhận hở nhẹ ở folder cuối đang mở */
@supports not selector(:has(*)) {
    .sp-tree-node::after { display: block; }
    .sp-tree-node:last-child::after { display: none; }
}
`;
