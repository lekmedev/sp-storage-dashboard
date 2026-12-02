#!/usr/bin/env python3
"""build-userscript.py — dựng userscript standalone 1 file từ extension/src.

    python3 tools/build-userscript.py

Nguồn duy nhất là extension/src/{jszip.min.js, gx-style.js, gx-template.js, gx-html.js, gx-ars.js, main.js}
và version trong extension/manifest.json. Kết quả: userscript/gx-toolkit-standalone.user.js
(đã nhúng sẵn mọi module — không @require, không phụ thuộc mạng ngoài).
"""
import json
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "extension", "src")
OUT = os.path.join(ROOT, "userscript", "gx-toolkit-standalone.user.js")
DOWNLOAD_URL = "https://p.8biz.net/raw/gx-toolkit.user.js"

HEADER = """// ==UserScript==
// @name         SP Storage Dashboard (Graph Explorer)
// @namespace    https://github.com/lekmedev/sp-storage-dashboard
// @version      {version}
// @description  Quét dung lượng SharePoint theo phòng ban trên Graph Explorer: JSON batching, auto-retry 429/401, luôn kèm Thùng rác, so sánh mốc cũ (dán A4:E24), xuất Excel giữ nguyên chart + xuất All User ARS & Deprovision qua menu sổ xuống. Bản STANDALONE — mọi module nhúng sẵn, không cần @require.
// @downloadURL  {url}
// @updateURL    {url}
// @match        https://developer.microsoft.com/en-us/graph/graph-explorer*
// @match        https://developer.microsoft.com/graph/graph-explorer*
// @grant        none
// @run-at       document-start
// ==/UserScript==

/* =========================================================================
   MODULE NHÚNG SẴN (bản standalone — không cần @require)
   1. JSZip 3.10.1   2. gx-style (window.GX_STYLES)
   3. gx-template (window.GX_TEMPLATE_B64)   4. gx-html (window.GX_HTML)
   5. gx-ars (window.GX_ARS — xuất All User ARS + Deprovision)
   Sinh tự động bằng tools/build-userscript.py — đừng sửa tay file này.
   ========================================================================= */
"""

BANNER = """
/* ============================ {name} ============================ */
"""


def read(name):
    with open(os.path.join(SRC, name), encoding="utf-8") as f:
        return f.read().rstrip()


def main():
    version = json.load(open(os.path.join(ROOT, "extension", "manifest.json"), encoding="utf-8"))["version"]
    parts = [HEADER.format(version=version, url=DOWNLOAD_URL)]
    for name in ("jszip.min.js", "gx-style.js", "gx-template.js", "gx-html.js", "gx-ars.js"):
        parts.append(BANNER.format(name=name))
        parts.append(read(name) + "\n")
    parts.append(BANNER.format(name="main.js"))
    parts.append(read("main.js") + "\n")

    out = "\n".join(parts)
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        f.write(out)
    print(f"built {OUT}  ({len(out)} bytes, version {version})")


if __name__ == "__main__":
    main()
