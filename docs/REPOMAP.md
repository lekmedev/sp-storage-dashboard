# REPOMAP — GX Toolkit v8.5.1 (Graph Explorer · SharePoint Storage Dashboard)

> Bản đồ để agent đọc thay vì đọc toàn bộ source. Đọc file này trước, chỉ mở đúng dòng cần khi sửa.
> Sinh tự động bằng `gen-repomap.py`; sửa code xong chạy lại script.

## 0. Tổng quan 4 file

| File | Dòng | Byte | Vai trò |
|---|---:|---:|---|
| main.user.js | 1780 | 80182 | Toàn bộ logic: token → Graph → mốc → Excel → panel UI |
| gx-style.js | 275 | 20197 | CSS toàn bộ panel (.gx-*, .sp-*) — chỉ đọc khi sửa giao diện |
| gx-html.js | 63 | 2832 | Skeleton HTML của panel + text nút — chỉ đọc khi sửa UI |
| gx-template.js | 4 | ~20k | base64 file .xlsx mẫu. KHÔNG đọc. Chỉ thay khi đổi layout báo cáo |

## 1. Luồng chạy

```
Mở panel (onShow)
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
       └─ bấm ▶ (toggleNode) → tải lazy children của folder
```

## 2. Mục lục section (main.user.js)

| Dòng | Section |
|---:|---|
| 19 | 0a. SELF-CHECK — các file gist @require có nạp được không? |
| 28 | 0. CẤU HÌNH CHUNG |
| 33 | 0b. DRIVE LOẠI TRỪ — không quét, không tính vào báo cáo |
| 50 | 1. TOKEN MANAGER |
| 89 | 2. CONFIG STORE |
| 102 | 2b. MỐC DUNG LƯỢNG — CŨ (dán vùng A4:E24) + MỚI (vừa quét) |
| 339 | 2c. EXCEL BUILDER — giữ nguyên chart/style bằng cách vá XML của mẫu |
| 546 | 3. UTILS |
| 593 | 4. GRAPH API (Bổ sung JSON Batching) |
| 709 | 5. STYLE MANAGER |
| 725 | 6. PANEL HOST |
| 885 | 7. FEATURE: SharePoint Storage Analyzer (Tích hợp JSON Batching) |
| 1734 | 8. ĐĂNG KÝ VÀ KHỞI CHẠY TOOLKIT |

## 3. Symbol index — tên, dòng, việc nó làm

| Dòng | Kind | Symbol | Việc |
|---:|---|---|---|
| 53–87 | obj | `TokenManager` | Hook window.fetch, bắt header Bearer của request graph.microsoft.com do Graph Explorer gửi; ensureToken() tự bắn GET /me nếu chưa có. Token chỉ trong RAM. |
| 80–85 | method | `ensureToken()` |  |
| 92–100 | obj | `ConfigStore` | Bọc localStorage (get/set) — nơi đọc/ghi sp_site_url, sp_tree_sort, sp_tree_hidden_cols. |
| 93–96 | method | `get(key, defaultValue)` |  |
| 97–99 | method | `set(key, value)` |  |
| 112–312 | obj | `SnapshotManager` | Chuẩn hoá MỐC: {id, scannedAt, scannedDate, scannedTime, total, drives{CODE:gb}, recycle{count,gb}}. Dựng mốc mới từ kết quả quét và parse mốc cũ từ vùng Excel dán vào. |
| 117–132 | method | `parseStamp(stamp, fallbackYear)` | "17:29 07/09" → {date, time} |
| 134–138 | method | `idOf(date, time)` | date+time → id kiểu ISO (YYYY-MM-DDTHH:MM) |
| 141–158 | method | `build(driveSizes, stamp, recycleCount, recycleGb)` | driveSizes[] + stamp + recycle → object mốc |
| 161–165 | method | `valueOf(snap, code)` | Lấy GB của 1 code trong mốc (RECYCLE đọc từ nhánh recycle) |
| 168–173 | method | `inferYear(day, month)` | Mốc chỉ có DD/MM: nếu vượt hôm nay thì coi là năm trước |
| 176–193 | method | `parseNumber(raw)` | Parse số kiểu Excel: 1,234.56 / 1.234,56 / 1 234,56 |
| 196–223 | method | `parseTsvRows(text)` | Tách TSV dán từ Excel, tôn trọng ô nhiều dòng trong ngoặc kép |
| 226–311 | method | `fromReportRange(text)` | Vùng A4:E24 → mốc cũ; lấy CỘT D làm số liệu, tên drive ở cột B/A, map sang code qua DriveLabels |
| 315–337 | obj | `DriveLabels` | 19 dòng cố định row 5–23: code ↔ nhãn phòng ban. PHẢI khớp đúng số dòng của file Excel mẫu; đổi cấu trúc phải sửa cả 3 nơi. |
| 343–348 | fn | `b64ToUint8(b64)` |  |
| 349–351 | fn | `escXml(s)` |  |
| 352–354 | fn | `unescXml(s)` |  |
| 355–359 | fn | `setNumericCell(xml, ref, value)` |  |
| 360–364 | fn | `getNumericCell(xml, ref)` |  |
| 365–369 | fn | `setTextCell(xml, ref, text)` |  |
| 370–374 | fn | `getTextCell(xml, ref)` |  |
| 375–379 | fn | `getCustomProperty(xml, name)` |  |
| 380–383 | fn | `shortDate(ddmmyyyy)` |  |
| 385–398 | fn | `findSummarySheetPath(zip)` |  |
| 400–544 | obj | `ExcelBuilder` | Vá XML bên trong file mẫu base64 rồi zip lại → chart/style giữ nguyên 100%. |
| 402–460 | method | `buildBlob(from, to)` | Ghi C (mốc cũ) / D (mốc mới) / E (chênh lệch) / nhãn ngày, đổi tên tab, vá chart, thu hẹp vùng chart |
| 463–466 | method | `unhideColumn(xml, colIndex)` | Bỏ hidden=1 của cột D trong template |
| 469–480 | method | `patchDeltaFormulas(xml)` | Sinh lại công thức E5:E24: ▲/▼ + diff, không đổi → "–", thiếu mốc → NO-DATA |
| 483–508 | method | `patchChart(xml, from, to)` | Đồng bộ title 'old vs new (GB)', legend 'Data at dd/mm' và numCache theo 2 mốc |
| 511–535 | method | `readSnapshots(arrayBuffer)` | Đọc lịch sử mốc nhúng trong docProps/custom.xml của file đã xuất (hiện không dùng trong UI) |
| 537–543 | method | `download(blob, filename)` | Tạo <a download> từ blob |
| 549–591 | obj | `Utils` | Helper thuần: format thời gian, bytes→GB, formatBytes, escapeHtml, lọc item hệ thống _$… |
| 550–554 | method | `formatDateTime()` | "HH:MM dd/MM" — chính là scanTimestamp |
| 555–557 | method | `bytesToGB(bytes)` | bytes / 1024³ |
| 558–560 | method | `isSystemItem(name)` | Bỏ qua item hệ thống tên _$… |
| 561–572 | method | `formatBytes(bytes)` |  |
| 573–580 | method | `escapeHtml(str)` |  |
| 581–590 | method | `formatIsoToVN(isoString)` |  |
| 596–707 | obj | `GraphAPI` | Lớp gọi Graph: retry 429/503 theo Retry-After (tối đa 3), phát hiện 401 → invalidate token, JSON $batch 20 request. |
| 601–626 | method | `request(url, options = {}, attempt = 0)` | GET + auto-retry; 401 → ném TOKEN_EXPIRED_MSG |
| 629–654 | method | `batchRequest(requests, options = {})` | POST /$batch với mảng requests |
| 656–665 | method | `resolveSiteId(siteUrl)` | URL site → site id qua /sites/{host}:{path} |
| 667–677 | method | `getDrives(siteId)` | /sites/{id}/drives, lọc drive hệ thống |
| 680–691 | method | `followPaging(firstBody)` | Đi hết @odata.nextLink, gộp value[] |
| 693–706 | method | `getFolderChildren(driveId, itemId, abortSignal = null)` | Liệt kê children của 1 item ($top=200 + paging) — dùng cho Tree view |
| 712–723 | obj | `StyleManager` | Chèn 1 thẻ <style> = window.GX_STYLES + CSS riêng từng feature. |
| 715–722 | method | `inject(features)` | Chèn CSS 1 lần (id gx-toolkit-styles) |
| 728–883 | class | `PanelHost` | Khung UI: nút trên toolbar cạnh 'Access token', panel nổi kéo giãn được, minibar khi thu nhỏ, mount feature. |
| 729–734 | method | `constructor(feature)` |  |
| 736–747 | method | `mount(anchorBtn)` | Tạo nút + panel + minibar + bind sự kiện chung |
| 749–765 | method | `_createToolbarButton(anchorBtn)` | Chèn nút feature ngay sau nút 'Access token' |
| 767–784 | method | `_createPanel()` | Panel .gx-panel + header + body (renderBody của feature) |
| 786–797 | method | `_injectResizeHandles()` | 3 tay nắm: cạnh trái, cạnh trên, góc trên-trái |
| 799–811 | method | `_createMinibar()` | Thanh nhỏ hiện trạng thái khi panel thu nhỏ |
| 813–824 | method | `_bindCommonEvents()` | click nút → show(); click — → minimize(); click minibar → show() |
| 826–867 | method | `_initResizeLogic()` | Kéo giãn panel bằng chuột (mousedown/mousemove/mouseup) |
| 869–872 | method | `show()` |  |
| 874–877 | method | `minimize()` |  |
| 879–882 | method | `updateMiniStatus(text)` | Cập nhật text trạng thái trên minibar |
| 888–1732 | class | `StorageAnalyzerFeature` | FEATURE CHÍNH: quét drive + Thùng rác, list view / tree view, copy TSV, xuất báo cáo Excel. Toàn bộ state phiên nằm ở đây. |
| 889–919 | method | `constructor()` |  |
| 922–930 | method | `isExcludedDrive(name)` | Kiểm tra tên drive có nằm trong EXCLUDE_DRIVES không (không phân biệt hoa/thường, hỗ trợ wildcard "ABC*"). |
| 932–943 | method | `loadColumnPrefs()` | Đọc lựa chọn ẩn/hiện cột tree view (localStorage sp_tree_hidden_cols) |
| 945–947 | method | `saveColumnPrefs()` | Ghi lựa chọn cột |
| 949–959 | method | `loadSortPrefs()` | Đọc kiểu sắp xếp tree view (sp_tree_sort: key=size/date, dir=desc/asc) |
| 961–963 | method | `saveSortPrefs()` | Ghi kiểu sắp xếp |
| 966–981 | method | `sortNodes(nodes)` | Sắp node theo size hoặc ngày; item thiếu ngày luôn xuống cuối |
| 983–999 | method | `applyColumnVisibility(treeViewEl)` | Bật/tắt class ẩn cột + trạng thái chip sắp xếp |
| 1012–1018 | method | `renderBody()` | Lấy skeleton HTML từ window.GX_HTML (gx-html.js) |
| 1020–1025 | method | `renderError(title, desc, icon)` | Khối lỗi từ window.GX_HTML |
| 1027–1074 | method | `renderModernList(container)` | Vẽ danh sách drive (giảm dần GB) + dòng Recycle Bin + nút 🌳 |
| 1076–1078 | method | `onShow(panelEl, minibarEl, host)` | Mỗi lần mở panel → chạy startAnalyzing() (quét lại) |
| 1080–1171 | method | `bindEvents(panelEl, minibarEl, host)` | Gắn toàn bộ listener: copy, xuất Excel, mở tree, back, toggle folder, chip sort |
| 1176–1246 | method | `exportReportWorkflow()` | Hỏi dán A4:E24 → parse mốc cũ → buildBlob(mốc cũ, mốc mới) → tải file + báo tổng chênh lệch |
| 1249–1279 | method | `promptMultiline(title, hint, prefill, okLabel)` | Hộp textarea nhiều dòng (thay prompt() 1 dòng); Ctrl+Enter = OK, Esc = huỷ |
| 1283–1299 | method | `renderSnapshotBar(panelEl)` | Chỗ hiển thị mốc cũ/mới — hiện đã comment phần text |
| 1302–1484 | method | `startAnalyzing(panelEl, minibarEl, host)` | Quét chính: resolve site → getDrives → $batch 20 drive/lần (retry nhánh bị throttle) → quét Recycle Bin (beta, $top=999→200) → render list + tổng |
| 1487–1506 | method | `stashCurrentSnapshot(updateStatus, includeRecycleBin)` | Dựng mốc MỚI từ kết quả vừa quét, giữ trong RAM (SnapshotManager.currentSnapshot) |
| 1508–1536 | method | `copyResultsToClipboard(panelEl)` | Copy TSV: Scanned At / Tên Drive–GB / Recycle Bin / TỔNG CỘNG |
| 1538–1542 | method | `showListView(panelEl)` | Quay lại list view từ tree view |
| 1544–1578 | method | `openTreeView(panelEl, driveId, driveName)` | Tải children của root drive (cache theo driveId) và render cây |
| 1580–1595 | method | `mapItemsToNodes(items)` | Item Graph → node cây {id,name,type,size,modified,webUrl,loaded,expanded} |
| 1597–1606 | method | `findNodeById(nodes, id)` | DFS tìm node theo id |
| 1608–1640 | method | `toggleNode(panelEl, itemId)` | Mở/đóng folder, tải lazy lần đầu |
| 1642–1644 | method | `renderTree(container, rootNodes)` | Render cả cây từ rootNodes |
| 1646–1703 | method | `renderNodes(nodes, depth)` | Render đệ quy: icon, tên (link SharePoint), size, thanh bar tương đối, ngày sửa |
| 1705–1730 | method | `showProgressModal(title, cancelCallback)` | Modal tiến trình % + nút Huỷ |
| 1741–1746 | fn | `findAccessTokenButton()` | Tìm nút 'Access token' trên UI Graph Explorer để neo panel vào |
| 1748–1768 | fn | `createCustomUI()` | Inject CSS + mount feature + đặt marker #gx-toolkit-mounted (chống mount 2 lần) |

## 4. Hợp đồng dữ liệu

```
Snapshot   = { id, scannedAt, scannedDate(dd/mm/yyyy), scannedTime(HH:MM),
               total(GB), drives{ 'DPT-HR': 12.34, ... }, recycle:{count,gb}|null }
driveSizes = [ { id, name, gb, bytes, webUrl } ]        // name = mã phòng ban
TreeNode   = { id, name, type:'folder'|'file', size, modified, modifiedRaw,
               webUrl, loaded, expanded, children[] }
Excel mẫu  = sheet 'Summary*': row 5–23 = 19 phòng ban; C=mốc cũ, D=mốc mới, E=chênh lệch
             C4/D4/E4 = nhãn 'Data At …', A2 = 'Updated: …', chart1.xml + drawing1.xml
localStorage keys: sp_site_url | sp_tree_sort | sp_tree_hidden_cols
```

## 5. Sửa gì thì mở đâu

| Việc | File | Dòng neo | Ghi chú |
|---|---|---:|---|
| Site SharePoint mặc định | main.user.js | 31 | hoặc set localStorage sp_site_url, không cần sửa code |
| Drive loại trừ khỏi lần quét | main.user.js | 40 | điền tên drive (vd "Site Assets"), hỗ trợ "DPT-*"; bỏ library hệ thống để còn đúng 20 drive = 1 batch |
| Danh sách phòng ban / drive | main.user.js | 315 | DriveLabels.list, row 5–23 phải khớp file Excel mẫu |
| Số drive mỗi batch | main.user.js | 1369 | Graph giới hạn 20 request/batch |
| Số lần retry 429/503 | main.user.js | 597 | GraphAPI.MAX_RETRIES |
| Cách tính dung lượng drive | main.user.js | 1403 | cộng size root children, bỏ item _$… |
| Endpoint Thùng rác | main.user.js | 1432 | recycleBin/items?$select=size&$top=999 → 200 |
| Công thức cột E (chênh lệch) | main.user.js | 469 | ▲/▼/–/NO-DATA |
| Tên file xuất | main.user.js | 1229 | …_YYYYMMDD.xlsx |
| Tên/token định danh feature | main.user.js | 890 | id, title, buttonLabel, icon |
| Text / nhãn UI | gx-html.js | 1 | skeleton panel, nút Copy, chip sort — đọc cả file (63 dòng) |
| Màu sắc / layout panel | gx-style.js | 1 | toàn bộ CSS .gx-* và .sp-* — đọc cả file (182 dòng) |

## 6. Bất biến — đừng phá

- Chỉ đọc Graph, không ghi/xoá SharePoint.
- `DriveLabels.list` row 5–23 phải khớp đúng dòng của file Excel mẫu; lệch → `Không tìm thấy ô C…`.
- `@require` 3 file p.8biz.net phải còn sống, nếu không panel không mount (self-check ở section 0a, đầu file).
- Mốc mới chỉ trong RAM (`SnapshotManager.currentSnapshot`); refresh = mất.
- Tổng luôn gồm Thùng rác; footer ghi rõ “đã gồm Thùng rác”.
- Batch tối đa 20 request; retry 429/503 tối đa 3; 401 → yêu cầu bấm lại Access token.
- Không đổi thứ tự cột C/D/E trong file mẫu: công thức E và chart trỏ cứng vào chúng.

## 7. Cách đọc tiết kiệm token

1. Đọc `REPOMAP.md` (file này) — đủ để biết sửa ở đâu.
2. Cần hình dung code: đọc `skeleton.user.js` (signature + số dòng, không thân hàm).
3. Cần đúng 1 hàm: `read_file main.user.js offset=<start> limit=<end-start+1>`.
4. Chỉ đọc `gx-style.js` / `gx-html.js` khi yêu cầu liên quan giao diện; bỏ qua `gx-template.js` hoàn toàn.
5. Máy đọc: `repomap.json` có cùng dữ liệu ở dạng parse được (symbols[].start/end).

