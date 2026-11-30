#!/usr/bin/env python3
"""gen-repomap.py — sinh REPOMAP.md + repomap.json + skeleton.user.js cho GX Toolkit.

Chạy: python3 gen-repomap.py <thư mục chứa main.user.js, gx-style.js, gx-html.js>
Sửa DESC / EDIT / FLOW khi code đổi cấu trúc; phần còn lại tự sinh.
"""
import json, os, re, sys

ROOT = sys.argv[1] if len(sys.argv) > 1 else "."
MAIN = os.path.join(ROOT, "main.user.js")

DESC = {
    "TokenManager": "Hook window.fetch, bắt header Bearer của request graph.microsoft.com do Graph Explorer gửi; ensureToken() tự bắn GET /me nếu chưa có. Token chỉ trong RAM.",
    "ConfigStore": "Bọc localStorage (get/set) — nơi đọc/ghi sp_site_url, sp_tree_sort, sp_tree_hidden_cols.",
    "SnapshotManager": "Chuẩn hoá MỐC: {id, scannedAt, scannedDate, scannedTime, total, drives{CODE:gb}, recycle{count,gb}}. Dựng mốc mới từ kết quả quét và parse mốc cũ từ vùng Excel dán vào.",
    "parseStamp": "\"17:29 07/09\" → {date, time}",
    "idOf": "date+time → id kiểu ISO (YYYY-MM-DDTHH:MM)",
    "build": "driveSizes[] + stamp + recycle → object mốc",
    "valueOf": "Lấy GB của 1 code trong mốc (RECYCLE đọc từ nhánh recycle)",
    "inferYear": "Mốc chỉ có DD/MM: nếu vượt hôm nay thì coi là năm trước",
    "parseNumber": "Parse số kiểu Excel: 1,234.56 | 1.234,56 | 1 234,56",
    "parseTsvRows": "Tách TSV dán từ Excel, tôn trọng ô nhiều dòng trong ngoặc kép",
    "fromReportRange": "Vùng A4:E24 → mốc cũ; lấy CỘT D làm số liệu, tên drive ở cột B/A, map sang code qua DriveLabels",
    "DriveLabels": "19 dòng cố định row 5–23: code ↔ nhãn phòng ban. PHẢI khớp đúng số dòng của file Excel mẫu; đổi cấu trúc phải sửa cả 3 nơi.",
    "ExcelBuilder": "Vá XML bên trong file mẫu base64 rồi zip lại → chart/style giữ nguyên 100%.",
    "buildBlob": "Ghi C (mốc cũ) / D (mốc mới) / E (chênh lệch) / nhãn ngày, đổi tên tab, vá chart, thu hẹp vùng chart",
    "unhideColumn": "Bỏ hidden=1 của cột D trong template",
    "patchDeltaFormulas": "Sinh lại công thức E5:E24: ▲/▼ + diff, không đổi → \"–\", thiếu mốc → NO-DATA",
    "patchChart": "Đồng bộ title 'old vs new (GB)', legend 'Data at dd/mm' và numCache theo 2 mốc",
    "readSnapshots": "Đọc lịch sử mốc nhúng trong docProps/custom.xml của file đã xuất (hiện không dùng trong UI)",
    "download": "Tạo <a download> từ blob",
    "Utils": "Helper thuần: format thời gian, bytes→GB, formatBytes, escapeHtml, lọc item hệ thống _$…",
    "formatDateTime": "\"HH:MM dd/MM\" — chính là scanTimestamp",
    "bytesToGB": "bytes / 1024³",
    "isSystemItem": "Bỏ qua item hệ thống tên _$…",
    "GraphAPI": "Lớp gọi Graph: retry 429/503 theo Retry-After (tối đa 3), phát hiện 401 → invalidate token, JSON $batch 20 request.",
    "request": "GET + auto-retry; 401 → ném TOKEN_EXPIRED_MSG",
    "batchRequest": "POST /$batch với mảng requests",
    "resolveSiteId": "URL site → site id qua /sites/{host}:{path}",
    "getDrives": "/sites/{id}/drives, lọc drive hệ thống",
    "followPaging": "Đi hết @odata.nextLink, gộp value[]",
    "getFolderChildren": "Liệt kê children của 1 item ($top=200 + paging) — dùng cho Tree view",
    "StyleManager": "Chèn 1 thẻ <style> = window.GX_STYLES + CSS riêng từng feature.",
    "inject": "Chèn CSS 1 lần (id gx-toolkit-styles)",
    "PanelHost": "Khung UI: nút trên toolbar cạnh 'Access token', panel nổi kéo giãn được, minibar khi thu nhỏ, mount feature.",
    "mount": "Tạo nút + panel + minibar + bind sự kiện chung",
    "_createToolbarButton": "Chèn nút feature ngay sau nút 'Access token'",
    "_createPanel": "Panel .gx-panel + header + body (renderBody của feature)",
    "_injectResizeHandles": "3 tay nắm: cạnh trái, cạnh trên, góc trên-trái",
    "_createMinibar": "Thanh nhỏ hiện trạng thái khi panel thu nhỏ",
    "_bindCommonEvents": "click nút → show(); click — → minimize(); click minibar → show()",
    "_initResizeLogic": "Kéo giãn panel bằng chuột (mousedown/mousemove/mouseup)",
    "updateMiniStatus": "Cập nhật text trạng thái trên minibar",
    "StorageAnalyzerFeature": "FEATURE CHÍNH: quét drive + Thùng rác, list view / tree view, copy TSV, xuất báo cáo Excel. Toàn bộ state phiên nằm ở đây.",
    "isExcludedDrive": "Kiểm tra tên drive có nằm trong EXCLUDE_DRIVES không (không phân biệt hoa/thường, hỗ trợ wildcard \"ABC*\").",
    "loadColumnPrefs": "Đọc lựa chọn ẩn/hiện cột tree view (localStorage sp_tree_hidden_cols)",
    "saveColumnPrefs": "Ghi lựa chọn cột",
    "loadSortPrefs": "Đọc kiểu sắp xếp tree view (sp_tree_sort: key=size|date, dir=desc|asc)",
    "saveSortPrefs": "Ghi kiểu sắp xếp",
    "sortNodes": "Sắp node theo size hoặc ngày; item thiếu ngày luôn xuống cuối",
    "applyColumnVisibility": "Bật/tắt class ẩn cột + trạng thái chip sắp xếp",
    "renderBody": "Lấy skeleton HTML từ window.GX_HTML (gx-html.js)",
    "renderError": "Khối lỗi từ window.GX_HTML",
    "renderModernList": "Vẽ danh sách drive (giảm dần GB) + dòng Recycle Bin + nút 🌳",
    "onShow": "Mỗi lần mở panel → chạy startAnalyzing() (quét lại)",
    "bindEvents": "Gắn toàn bộ listener: copy, xuất Excel, mở tree, back, toggle folder, chip sort",
    "exportReportWorkflow": "Hỏi dán A4:E24 → parse mốc cũ → buildBlob(mốc cũ, mốc mới) → tải file + báo tổng chênh lệch",
    "promptMultiline": "Hộp textarea nhiều dòng (thay prompt() 1 dòng); Ctrl+Enter = OK, Esc = huỷ",
    "renderSnapshotBar": "Chỗ hiển thị mốc cũ/mới — hiện đã comment phần text",
    "startAnalyzing": "Quét chính: resolve site → getDrives → $batch 20 drive/lần (retry nhánh bị throttle) → quét Recycle Bin (beta, $top=999→200) → render list + tổng",
    "stashCurrentSnapshot": "Dựng mốc MỚI từ kết quả vừa quét, giữ trong RAM (SnapshotManager.currentSnapshot)",
    "copyResultsToClipboard": "Copy TSV: Scanned At / Tên Drive–GB / Recycle Bin / TỔNG CỘNG",
    "showListView": "Quay lại list view từ tree view",
    "openTreeView": "Tải children của root drive (cache theo driveId) và render cây",
    "mapItemsToNodes": "Item Graph → node cây {id,name,type,size,modified,webUrl,loaded,expanded}",
    "findNodeById": "DFS tìm node theo id",
    "toggleNode": "Mở/đóng folder, tải lazy lần đầu",
    "renderTree": "Render cả cây từ rootNodes",
    "renderNodes": "Render đệ quy: icon, tên (link SharePoint), size, thanh bar tương đối, ngày sửa",
    "showProgressModal": "Modal tiến trình % + nút Huỷ",
    "findAccessTokenButton": "Tìm nút 'Access token' trên UI Graph Explorer để neo panel vào",
    "createCustomUI": "Inject CSS + mount feature + đặt marker #gx-toolkit-mounted (chống mount 2 lần)",
}

# Điểm hay phải sửa: (việc, file, regex neo trong file, ghi chú) — dòng tự tính
EDIT = [
    ("Site SharePoint mặc định", "main.user.js", r"const DEFAULT_SITE_URL", "hoặc set localStorage sp_site_url, không cần sửa code"),
    ("Drive loại trừ khỏi lần quét", "main.user.js", r"const EXCLUDE_DRIVES", "điền tên drive (vd \"Site Assets\"), hỗ trợ \"DPT-*\"; bỏ library hệ thống để còn đúng 20 drive = 1 batch"),
    ("Danh sách phòng ban / drive", "main.user.js", r"const DriveLabels = \{", "DriveLabels.list, row 5–23 phải khớp file Excel mẫu"),
    ("Số drive mỗi batch", "main.user.js", r"const BATCH_SIZE = 20", "Graph giới hạn 20 request/batch"),
    ("Số lần retry 429/503", "main.user.js", r"MAX_RETRIES: 3", "GraphAPI.MAX_RETRIES"),
    ("Cách tính dung lượng drive", "main.user.js", r"used \+= item\.size", "cộng size root children, bỏ item _$…"),
    ("Endpoint Thùng rác", "main.user.js", r"beta/sites/", "recycleBin/items?$select=size&$top=999 → 200"),
    ("Công thức cột E (chênh lệch)", "main.user.js", r"patchDeltaFormulas\(xml\)\s*\{", "▲/▼/–/NO-DATA"),
    ("Tên file xuất", "main.user.js", r"SharePoint_Storage_Dashboard_", "…_YYYYMMDD.xlsx"),
    ("Tên/token định danh feature", "main.user.js", r"this\.id = \"sp-storage-analyzer\"", "id, title, buttonLabel, icon"),
    ("Text / nhãn UI", "gx-html.js", r".", "skeleton panel, nút Copy, chip sort — đọc cả file (63 dòng)"),
    ("Màu sắc / layout panel", "gx-style.js", r".", "toàn bộ CSS .gx-* và .sp-* — đọc cả file (182 dòng)"),
]

FLOW = """Mở panel (onShow)
  └─ startAnalyzing
       ├─ TokenManager.ensureToken (nếu chưa có token)
       ├─ GraphAPI.resolveSiteId(sp_site_url)
       ├─ GraphAPI.getDrives(siteId)
       ├─ lặp $batch 20 drive → getFolderChildren(root) → cộng size  (retry 429/503 x3)
       ├─ quét recycleBin (beta) → recycleBinCount/TotalBytes
       ├─ renderModernList + footer tổng (đã gồm thùng rác)
       └─ stashCurrentSnapshot → SnapshotManager.currentSnapshot

Bấm "Xuất báo cáo Excel" (exportReportWorkflow)
  ├─ promptMultiline: dán A4:E24 của file cũ
  ├─ SnapshotManager.fromReportRange → mốc CŨ (cột D)
  ├─ ExcelBuilder.buildBlob(mốc cũ, mốc mới)  → vá XML file mẫu → blob .xlsx
  └─ download + alert tổng chênh lệch

Bấm 🌳 trên 1 drive (openTreeView)
  └─ getFolderChildren(driveId, root) → mapItemsToNodes → renderNodes
       └─ bấm ▶ (toggleNode) → tải lazy children của folder"""


def spans(lines):
    out = []

    def end_of(i):
        d = 0
        started = False
        for j in range(i, len(lines)):
            d += lines[j].count("{") - lines[j].count("}")
            if "{" in lines[j]:
                started = True
            if started and d <= 0:
                return j + 1
        return len(lines)

    for i, l in enumerate(lines):
        m = re.match(r"\s*(?:async )?function (\w+)\(([^)]*)\)", l)
        if m:
            out.append(("fn", i + 1, end_of(i), f"{m.group(1)}({m.group(2)})", m.group(1)))
            continue
        m = re.match(r"\s*const (\w+) = (?:\(\(\) => \{|\{)", l)
        if m:
            out.append(("obj", i + 1, end_of(i), m.group(1), m.group(1)))
            continue
        m = re.match(r"\s*class (\w+)", l)
        if m:
            out.append(("class", i + 1, end_of(i), m.group(1), m.group(1)))
            continue
        m = re.match(r"\s{8,12}(?:async )?(\w+)\(([^)]*)\)\s*\{", l)
        if m and m.group(1) not in ("if", "for", "while", "switch", "catch", "return", "function"):
            out.append(("method", i + 1, end_of(i), f"{m.group(1)}({m.group(2)})", m.group(1)))
    # bỏ span trùng (cùng start/end) và span 1 dòng (không có thân để lược)
    out = [x for x in out if x[2] > x[1]]
    seen, uniq = set(), []
    for s in out:
        if (s[1], s[2]) in seen:
            continue
        seen.add((s[1], s[2]))
        uniq.append(s)
    return sorted(uniq, key=lambda s: (s[1], -s[2]))


def sections(lines):
    secs = []
    for i, l in enumerate(lines):
        if re.match(r"\s*// ={10,}", l) and i + 1 < len(lines):
            t = re.match(r"\s*// (\d+[a-z]?\.)\s*(.+)", lines[i + 1])
            if t:
                secs.append((i + 1, t.group(1), t.group(2).strip()))
    return secs


def skeleton(lines, sp):
    leaf = []
    for s in sp:
        if not any(o is not s and o[1] >= s[1] and o[2] <= s[2] and (o[1], o[2]) != (s[1], s[2]) for o in sp):
            leaf.append(s)

    def parent_of(s):
        cands = [o for o in sp if o is not s and o[1] <= s[1] and o[2] >= s[2] and (o[1], o[2]) != (s[1], s[2])]
        return min(cands, key=lambda o: o[2] - o[1]) if cands else None

    by_start = {s[1]: s for s in leaf}
    out, i = [], 1
    while i <= len(lines):
        s = by_start.get(i)
        if s and i == s[1]:
            head = lines[i - 1].rstrip()
            n = s[2] - s[1] - 1
            note = f"/* … {n} dòng: {s[4]} ({s[0]} L{s[1]}-{s[2]}) … */"
            p = parent_of(s)
            comma = "," if (p and p[0] == "obj") else ""  # object literal cần dấu phẩy giữa các member
            if "=> {" in head:  # IIFE: const X = (() => { … })();
                out.append(head + " " + note + " })();" + comma)
            elif head.endswith("{"):
                out.append(head[:-1].rstrip() + " { " + note + " }" + comma)
            else:
                out.append(head)
                out.append("    " + note)
            i = s[2] + 1
            continue
        out.append(lines[i - 1].rstrip())
        i += 1
    return out


def main():
    raw = open(MAIN, encoding="utf-8").read()
    lines = raw.split("\n")
    sp = spans(lines)
    secs = sections(lines)

    other = {}
    for f in ("gx-style.js", "gx-html.js"):
        p = os.path.join(ROOT, f)
        if os.path.exists(p):
            t = open(p, encoding="utf-8").read()
            other[f] = (len(t.split("\n")), len(t))

    # ---- neo dòng cho EDIT
    def line_of(fname, rx):
        path = os.path.join(ROOT, fname) if fname != "main.user.js" else MAIN
        if not os.path.exists(path):
            return "?"
        for i, l in enumerate(open(path, encoding="utf-8").read().split("\n"), 1):
            if re.search(rx, l):
                return str(i)
        return "?"

    edits = [(w, f, line_of(f, rx), note) for w, f, rx, note in EDIT]

    # ---- repomap.json
    idx = {
        "project": "GX Toolkit (Graph Explorer — SharePoint Storage Dashboard)",
        "version": "8.5.1",
        "files": {
            "main.user.js": {"lines": len(lines), "chars": len(raw), "role": "userscript chính: token, Graph, snapshot, Excel, UI panel"},
            **{k: {"lines": v[0], "chars": v[1]} for k, v in other.items()},
            "gx-template.js": {"role": "base64 file Excel mẫu — không cần đọc, chỉ cần tồn tại"},
        },
        "symbols": [
            {"kind": k, "start": a, "end": b, "sig": sig, "name": nm, "desc": DESC.get(nm, "")}
            for k, a, b, sig, nm in sp
        ],
        "sections": [{"line": ln, "num": n, "title": t} for ln, n, t in secs],
        "edit_points": [{"what": w, "file": f, "line": l, "note": note} for w, f, l, note in edits],
    }
    open(os.path.join(ROOT, "repomap.json"), "w", encoding="utf-8").write(json.dumps(idx, ensure_ascii=False, indent=1))

    # ---- skeleton
    sk = skeleton(lines, sp)
    open(os.path.join(ROOT, "skeleton.user.js"), "w", encoding="utf-8").write("\n".join(sk) + "\n")

    # ---- REPOMAP.md
    L = []
    A = L.append
    A("# REPOMAP — GX Toolkit v8.5.1 (Graph Explorer · SharePoint Storage Dashboard)\n")
    A("> Bản đồ để agent đọc thay vì đọc toàn bộ source. Đọc file này trước, chỉ mở đúng dòng cần khi sửa.")
    A("> Sinh tự động bằng `gen-repomap.py`; sửa code xong chạy lại script.\n")

    A("## 0. Tổng quan 4 file\n")
    A("| File | Dòng | Byte | Vai trò |")
    A("|---|---:|---:|---|")
    A(f"| main.user.js | {len(lines)} | {len(raw)} | Toàn bộ logic: token → Graph → mốc → Excel → panel UI |")
    for k, v in other.items():
        role = "CSS toàn bộ panel (.gx-*, .sp-*) — chỉ đọc khi sửa giao diện" if "style" in k else "Skeleton HTML của panel + text nút — chỉ đọc khi sửa UI"
        A(f"| {k} | {v[0]} | {v[1]} | {role} |")
    A("| gx-template.js | 4 | ~20k | base64 file .xlsx mẫu. KHÔNG đọc. Chỉ thay khi đổi layout báo cáo |\n")

    A("## 1. Luồng chạy\n")
    A("```")
    A(FLOW)
    A("```\n")

    A("## 2. Mục lục section (main.user.js)\n")
    A("| Dòng | Section |")
    A("|---:|---|")
    for ln, n, t in secs:
        A(f"| {ln} | {n} {t} |")
    A("")

    A("## 3. Symbol index — tên, dòng, việc nó làm\n")
    A("| Dòng | Kind | Symbol | Việc |")
    A("|---:|---|---|---|")
    for k, a, b, sig, nm in sp:
        rng = f"{a}" if b <= a else f"{a}–{b}"
        sig_s = sig.replace("|", "\\|")[:70]
        A(f"| {rng} | {k} | `{sig_s}` | {DESC.get(nm, '').replace('|', '/')} |")
    A("")

    A("## 4. Hợp đồng dữ liệu\n")
    A("```")
    A("Snapshot   = { id, scannedAt, scannedDate(dd/mm/yyyy), scannedTime(HH:MM),")
    A("               total(GB), drives{ 'DPT-HR': 12.34, ... }, recycle:{count,gb}|null }")
    A("driveSizes = [ { id, name, gb, bytes, webUrl } ]        // name = mã phòng ban")
    A("TreeNode   = { id, name, type:'folder'|'file', size, modified, modifiedRaw,")
    A("               webUrl, loaded, expanded, children[] }")
    A("Excel mẫu  = sheet 'Summary*': row 5–23 = 19 phòng ban; C=mốc cũ, D=mốc mới, E=chênh lệch")
    A("             C4/D4/E4 = nhãn 'Data At …', A2 = 'Updated: …', chart1.xml + drawing1.xml")
    A("localStorage keys: sp_site_url | sp_tree_sort | sp_tree_hidden_cols")
    A("```\n")

    A("## 5. Sửa gì thì mở đâu\n")
    A("| Việc | File | Dòng neo | Ghi chú |")
    A("|---|---|---:|---|")
    for w, f, l, note in edits:
        A(f"| {w} | {f} | {l} | {note} |")
    A("")

    A("## 6. Bất biến — đừng phá\n")
    A("- Chỉ đọc Graph, không ghi/xoá SharePoint.")
    A("- `DriveLabels.list` row 5–23 phải khớp đúng dòng của file Excel mẫu; lệch → `Không tìm thấy ô C…`.")
    A("- `@require` 3 file p.8biz.net phải còn sống, nếu không panel không mount (self-check ở section 0a, đầu file).")
    A("- Mốc mới chỉ trong RAM (`SnapshotManager.currentSnapshot`); refresh = mất.")
    A("- Tổng luôn gồm Thùng rác; footer ghi rõ “đã gồm Thùng rác”.")
    A("- Batch tối đa 20 request; retry 429/503 tối đa 3; 401 → yêu cầu bấm lại Access token.")
    A("- Không đổi thứ tự cột C/D/E trong file mẫu: công thức E và chart trỏ cứng vào chúng.\n")

    A("## 7. Cách đọc tiết kiệm token\n")
    A("1. Đọc `REPOMAP.md` (file này) — đủ để biết sửa ở đâu.")
    A("2. Cần hình dung code: đọc `skeleton.user.js` (signature + số dòng, không thân hàm).")
    A("3. Cần đúng 1 hàm: `read_file main.user.js offset=<start> limit=<end-start+1>`.")
    A("4. Chỉ đọc `gx-style.js` / `gx-html.js` khi yêu cầu liên quan giao diện; bỏ qua `gx-template.js` hoàn toàn.")
    A("5. Máy đọc: `repomap.json` có cùng dữ liệu ở dạng parse được (symbols[].start/end).\n")

    md = "\n".join(L) + "\n"
    open(os.path.join(ROOT, "REPOMAP.md"), "w", encoding="utf-8").write(md)

    # ---- stats
    total = len(raw) + sum(v[1] for v in other.values()) + 20194
    print(f"main={len(raw)}  other={sum(v[1] for v in other.values())}  total≈{total}")
    print(f"REPOMAP.md={len(md)}  skeleton={os.path.getsize(os.path.join(ROOT,'skeleton.user.js'))}  json={os.path.getsize(os.path.join(ROOT,'repomap.json'))}")
    print(f"symbols={len(sp)}  sections={len(secs)}")


if __name__ == "__main__":
    main()
