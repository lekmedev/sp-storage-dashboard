#!/usr/bin/env python3
"""port-ars-module.py — sinh extension/src/gx-ars.js từ userscript ARS gốc.

    python3 tools/port-ars-module.py [--src <file|url>]

Mặc định đọc https://p.8biz.net/raw/exportuser (userscript "ARS & Deprovision
Exporter (Viewer)" của Marshal, v5.1). Script cắt nguyên văn phần logic + viewer
(không chép tay 70KB) và thay khối "nút nổi" bằng một API công khai:

    window.GX_ARS = { run(setText, win), writeLoadingPage(win), emptyDataset(), escapeHtml() }

Nhờ vậy UI do PanelHost của toolkit quản lý (dropdown cạnh nút quét SharePoint),
còn token/extract/viewer/Excel giữ y nguyên bản gốc.
"""
import argparse
import os
import sys
import urllib.request

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "extension", "src", "gx-ars.js")
DEFAULT_SRC = "https://p.8biz.net/raw/exportuser"

HEADER = """// gx-ars.js — ARS & Deprovision Exporter (port nguyên văn từ userscript v5.1 của Marshal)
// Nguồn: {src}
// Sinh tự động bằng tools/port-ars-module.py — đừng sửa tay, sửa ở bản gốc rồi chạy lại.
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

    tail = "\n})();"
    assert body.rstrip().endswith(tail.strip()), "kết thúc IIFE không như mong đợi"
    body = body.rstrip()[: -len(tail)] + "\n" + API_BLOCK + "\n})();\n"

    out = HEADER.format(src=args.src) + body
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        f.write(out)
    print(f"wrote {OUT} ({len(out)} bytes)")


if __name__ == "__main__":
    sys.exit(main())
