# REPOMAP — GX Toolkit v8.6.3 (Graph Explorer · SharePoint Storage Dashboard + ARS export)

> Bản đồ để agent đọc thay vì đọc toàn bộ source. Đọc file này trước, chỉ mở đúng dòng cần khi sửa.
> Sinh tự động bằng `gen-repomap.py`; sửa code xong chạy lại script.

## 0. Tổng quan 5 file

| File | Dòng | Byte | Vai trò |
|---|---:|---:|---|
| main.user.js | 1923 | ~86k | Toàn bộ logic: token → Graph → mốc → Excel → panel UI → split button + dropdown |
| gx-style.js | 274 | 20254 | CSS toàn bộ panel (.gx-*, .sp-*) — chỉ đọc khi sửa giao diện |
| gx-html.js | 63 | 2832 | Skeleton HTML của panel + text nút — chỉ đọc khi sửa UI |
| gx-template.js | 4 | ~20k | base64 file .xlsx mẫu. KHÔNG đọc. Chỉ thay khi đổi layout báo cáo |
| gx-ars.js | 1263 | 70k | Module ARS: token → Graph user → viewer tab (CSS/JS nhúng). Sinh bằng `tools/port-ars-module.py`, đừng sửa tay. Chỉ mở khi sửa viewer |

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

Bấm ▼ cạnh nút quét → item "Xuất ARS" (exportArsWorkflow)
  ├─ window.open("about:blank") + GX_ARS.writeLoadingPage(win)
  ├─ GX_ARS.run(setText, win)  (gx-ars.js)
  │    ├─ ensureToken → ưu tiên window.GX_HOST.ensureToken() của toolkit
  │    ├─ 2 query /users: ARS (accountEnabled eq true) + Deprovision (eq false), lọc + sort
  │    └─ buildDataset × 2 → buildViewerHtml(payload) → document.write
  └─ trạng thái ARS/Deprovision hiện ở title nút ▼ và minibar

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
| 51 | 1. TOKEN MANAGER |
| 90 | 2. CONFIG STORE |
| 103 | 2b. MỐC DUNG LƯỢNG — CŨ (dán vùng A4:E24) + MỚI (vừa quét) |
| 340 | 2c. EXCEL BUILDER — giữ nguyên chart/style bằng cách vá XML của mẫu |
| 547 | 3. UTILS |
| 594 | 4. GRAPH API (Bổ sung JSON Batching) |
| 710 | 5. STYLE MANAGER |
| 726 | 6. PANEL HOST |
| 886 | 7. FEATURE: SharePoint Storage Analyzer (Tích hợp JSON Batching) |
| 1735 | 8. ĐĂNG KÝ VÀ KHỞI CHẠY TOOLKIT |

## 3. Symbol index — tên, dòng, việc nó làm

| Dòng | Kind | Symbol | Việc |
|---:|---|---|---|
| 54–88 | obj | `TokenManager` | Hook window.fetch, bắt header Bearer của request graph.microsoft.com do Graph Explorer gửi; ensureToken() tự bắn GET /me nếu chưa có. Token chỉ trong RAM. |
| 81–86 | method | `ensureToken()` |  |
| 93–101 | obj | `ConfigStore` | Bọc localStorage (get/set) — nơi đọc/ghi sp_site_url, sp_tree_sort, sp_tree_hidden_cols. |
| 94–97 | method | `get(key, defaultValue)` |  |
| 98–100 | method | `set(key, value)` |  |
| 113–313 | obj | `SnapshotManager` | Chuẩn hoá MỐC: {id, scannedAt, scannedDate, scannedTime, total, drives{CODE:gb}, recycle{count,gb}}. Dựng mốc mới từ kết quả quét và parse mốc cũ từ vùng Excel dán vào. |
| 118–133 | method | `parseStamp(stamp, fallbackYear)` | "17:29 07/09" → {date, time} |
| 135–139 | method | `idOf(date, time)` | date+time → id kiểu ISO (YYYY-MM-DDTHH:MM) |
| 142–159 | method | `build(driveSizes, stamp, recycleCount, recycleGb)` | driveSizes[] + stamp + recycle → object mốc |
| 162–166 | method | `valueOf(snap, code)` | Lấy GB của 1 code trong mốc (RECYCLE đọc từ nhánh recycle) |
| 169–174 | method | `inferYear(day, month)` | Mốc chỉ có DD/MM: nếu vượt hôm nay thì coi là năm trước |
| 177–194 | method | `parseNumber(raw)` | Parse số kiểu Excel: 1,234.56 / 1.234,56 / 1 234,56 |
| 197–224 | method | `parseTsvRows(text)` | Tách TSV dán từ Excel, tôn trọng ô nhiều dòng trong ngoặc kép |
| 227–312 | method | `fromReportRange(text)` | Vùng A4:E24 → mốc cũ; lấy CỘT D làm số liệu, tên drive ở cột B/A, map sang code qua DriveLabels |
| 316–338 | obj | `DriveLabels` | 19 dòng cố định row 5–23: code ↔ nhãn phòng ban. PHẢI khớp đúng số dòng của file Excel mẫu; đổi cấu trúc phải sửa cả 3 nơi. |
| 344–349 | fn | `b64ToUint8(b64)` |  |
| 350–352 | fn | `escXml(s)` |  |
| 353–355 | fn | `unescXml(s)` |  |
| 356–360 | fn | `setNumericCell(xml, ref, value)` |  |
| 361–365 | fn | `getNumericCell(xml, ref)` |  |
| 366–370 | fn | `setTextCell(xml, ref, text)` |  |
| 371–375 | fn | `getTextCell(xml, ref)` |  |
| 376–380 | fn | `getCustomProperty(xml, name)` |  |
| 381–384 | fn | `shortDate(ddmmyyyy)` |  |
| 386–399 | fn | `findSummarySheetPath(zip)` |  |
| 401–545 | obj | `ExcelBuilder` | Vá XML bên trong file mẫu base64 rồi zip lại → chart/style giữ nguyên 100%. |
| 403–461 | method | `buildBlob(from, to)` | Ghi C (mốc cũ) / D (mốc mới) / E (chênh lệch) / nhãn ngày, đổi tên tab, vá chart, thu hẹp vùng chart |
| 464–467 | method | `unhideColumn(xml, colIndex)` | Bỏ hidden=1 của cột D trong template |
| 470–481 | method | `patchDeltaFormulas(xml)` | Sinh lại công thức E5:E24: ▲/▼ + diff, không đổi → "–", thiếu mốc → NO-DATA |
| 484–509 | method | `patchChart(xml, from, to)` | Đồng bộ title 'old vs new (GB)', legend 'Data at dd/mm' và numCache theo 2 mốc |
| 512–536 | method | `readSnapshots(arrayBuffer)` | Đọc lịch sử mốc nhúng trong docProps/custom.xml của file đã xuất (hiện không dùng trong UI) |
| 538–544 | method | `download(blob, filename)` | Tạo <a download> từ blob |
| 550–592 | obj | `Utils` | Helper thuần: format thời gian, bytes→GB, formatBytes, escapeHtml, lọc item hệ thống _$… |
| 551–555 | method | `formatDateTime()` | "HH:MM dd/MM" — chính là scanTimestamp |
| 556–558 | method | `bytesToGB(bytes)` | bytes / 1024³ |
| 559–561 | method | `isSystemItem(name)` | Bỏ qua item hệ thống tên _$… |
| 562–573 | method | `formatBytes(bytes)` |  |
| 574–581 | method | `escapeHtml(str)` |  |
| 582–591 | method | `formatIsoToVN(isoString)` |  |
| 597–708 | obj | `GraphAPI` | Lớp gọi Graph: retry 429/503 theo Retry-After (tối đa 3), phát hiện 401 → invalidate token, JSON $batch 20 request. |
| 602–627 | method | `request(url, options = {}, attempt = 0)` | GET + auto-retry; 401 → ném TOKEN_EXPIRED_MSG |
| 630–655 | method | `batchRequest(requests, options = {})` | POST /$batch với mảng requests |
| 657–666 | method | `resolveSiteId(siteUrl)` | URL site → site id qua /sites/{host}:{path} |
| 668–678 | method | `getDrives(siteId)` | /sites/{id}/drives, lọc drive hệ thống |
| 681–692 | method | `followPaging(firstBody)` | Đi hết @odata.nextLink, gộp value[] |
| 694–707 | method | `getFolderChildren(driveId, itemId, abortSignal = null)` | Liệt kê children của 1 item ($top=200 + paging) — dùng cho Tree view |
| 713–724 | obj | `StyleManager` | Chèn 1 thẻ <style> = window.GX_STYLES + CSS riêng từng feature. |
| 716–723 | method | `inject(features)` | Chèn CSS 1 lần (id gx-toolkit-styles) |
| 729–884 | class | `PanelHost` | Khung UI: nút trên toolbar cạnh 'Access token', panel nổi kéo giãn được, minibar khi thu nhỏ, mount feature. |
| 730–735 | method | `constructor(feature)` |  |
| 737–748 | method | `mount(anchorBtn)` | Tạo nút + panel + minibar + bind sự kiện chung |
| 761–812 | method | `_createToolbarButton(anchorBtn)` | Split button: nửa trái = hành động chính, nửa phải = `▼` mở `.gx-dropdown-menu` dựng từ `feature.dropdownItems` |
| 768–785 | method | `_createPanel()` | Panel .gx-panel + header + body (renderBody của feature) |
| 787–798 | method | `_injectResizeHandles()` | 3 tay nắm: cạnh trái, cạnh trên, góc trên-trái |
| 800–812 | method | `_createMinibar()` | Thanh nhỏ hiện trạng thái khi panel thu nhỏ |
| 866–903 | method | `_bindCommonEvents()` | click nút → show(); click — → minimize(); click minibar → show(); mở/đóng dropdown, chọn item, đóng khi click ngoài/Esc |
| 827–868 | method | `_initResizeLogic()` | Kéo giãn panel bằng chuột (mousedown/mousemove/mouseup) |
| 870–873 | method | `show()` |  |
| 875–878 | method | `minimize()` |  |
| 880–883 | method | `updateMiniStatus(text)` | Cập nhật text trạng thái trên minibar |
| 889–1733 | class | `StorageAnalyzerFeature` | FEATURE CHÍNH: quét drive + Thùng rác, list view / tree view, copy TSV, xuất báo cáo Excel. Toàn bộ state phiên nằm ở đây. |
| 890–920 | method | `constructor()` |  |
| 923–931 | method | `isExcludedDrive(name)` | Kiểm tra tên drive có nằm trong EXCLUDE_DRIVES không (không phân biệt hoa/thường, hỗ trợ wildcard "ABC*"). |
| 933–944 | method | `loadColumnPrefs()` | Đọc lựa chọn ẩn/hiện cột tree view (localStorage sp_tree_hidden_cols) |
| 946–948 | method | `saveColumnPrefs()` | Ghi lựa chọn cột |
| 950–960 | method | `loadSortPrefs()` | Đọc kiểu sắp xếp tree view (sp_tree_sort: key=size/date, dir=desc/asc) |
| 962–964 | method | `saveSortPrefs()` | Ghi kiểu sắp xếp |
| 967–982 | method | `sortNodes(nodes)` | Sắp node theo size hoặc ngày; item thiếu ngày luôn xuống cuối |
| 984–1000 | method | `applyColumnVisibility(treeViewEl)` | Bật/tắt class ẩn cột + trạng thái chip sắp xếp |
| 1013–1019 | method | `renderBody()` | Lấy skeleton HTML từ window.GX_HTML (gx-html.js) |
| 1021–1026 | method | `renderError(title, desc, icon)` | Khối lỗi từ window.GX_HTML |
| 1028–1075 | method | `renderModernList(container)` | Vẽ danh sách drive (giảm dần GB) + dòng Recycle Bin + nút 🌳 |
| 1077–1079 | method | `onShow(panelEl, minibarEl, host)` | Mỗi lần mở panel → chạy startAnalyzing() (quét lại) |
| 1081–1172 | method | `bindEvents(panelEl, minibarEl, host)` | Gắn toàn bộ listener: copy, xuất Excel, mở tree, back, toggle folder, chip sort |
| 1274–1319 | method | `exportArsWorkflow(host)` | Mở tab viewer, gọi `window.GX_ARS.run(setText, win)`, báo tiến độ qua minibar/title nút ▼, in lỗi vào tab viewer |
| 1177–1247 | method | `exportReportWorkflow()` | Hỏi dán A4:E24 → parse mốc cũ → buildBlob(mốc cũ, mốc mới) → tải file + báo tổng chênh lệch |
| 1250–1280 | method | `promptMultiline(title, hint, prefill, okLabel)` | Hộp textarea nhiều dòng (thay prompt() 1 dòng); Ctrl+Enter = OK, Esc = huỷ |
| 1284–1300 | method | `renderSnapshotBar(panelEl)` | Chỗ hiển thị mốc cũ/mới — hiện đã comment phần text |
| 1303–1485 | method | `startAnalyzing(panelEl, minibarEl, host)` | Quét chính: resolve site → getDrives → $batch 20 drive/lần (retry nhánh bị throttle) → quét Recycle Bin (beta, $top=999→200) → render list + tổng |
| 1488–1507 | method | `stashCurrentSnapshot(updateStatus, includeRecycleBin)` | Dựng mốc MỚI từ kết quả vừa quét, giữ trong RAM (SnapshotManager.currentSnapshot) |
| 1509–1537 | method | `copyResultsToClipboard(panelEl)` | Copy TSV: Scanned At / Tên Drive–GB / Recycle Bin / TỔNG CỘNG |
| 1539–1543 | method | `showListView(panelEl)` | Quay lại list view từ tree view |
| 1545–1579 | method | `openTreeView(panelEl, driveId, driveName)` | Tải children của root drive (cache theo driveId) và render cây |
| 1581–1596 | method | `mapItemsToNodes(items)` | Item Graph → node cây {id,name,type,size,modified,webUrl,loaded,expanded} |
| 1598–1607 | method | `findNodeById(nodes, id)` | DFS tìm node theo id |
| 1609–1641 | method | `toggleNode(panelEl, itemId)` | Mở/đóng folder, tải lazy lần đầu |
| 1643–1645 | method | `renderTree(container, rootNodes)` | Render cả cây từ rootNodes |
| 1647–1704 | method | `renderNodes(nodes, depth)` | Render đệ quy: icon, tên (link SharePoint), size, thanh bar tương đối, ngày sửa |
| 1706–1731 | method | `showProgressModal(title, cancelCallback)` | Modal tiến trình % + nút Huỷ |
| 1742–1747 | fn | `findAccessTokenButton()` | Tìm nút 'Access token' trên UI Graph Explorer để neo panel vào |
| 1749–1769 | fn | `createCustomUI()` | Inject CSS + mount feature + đặt marker #gx-toolkit-mounted (chống mount 2 lần) |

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
| Danh sách phòng ban / drive | main.user.js | 316 | DriveLabels.list, row 5–23 phải khớp file Excel mẫu |
| Số drive mỗi batch | main.user.js | 1370 | Graph giới hạn 20 request/batch |
| Số lần retry 429/503 | main.user.js | 598 | GraphAPI.MAX_RETRIES |
| Cách tính dung lượng drive | main.user.js | 1404 | cộng size root children, bỏ item _$… |
| Endpoint Thùng rác | main.user.js | 1433 | recycleBin/items?$select=size&$top=999 → 200 |
| Công thức cột E (chênh lệch) | main.user.js | 470 | ▲/▼/–/NO-DATA |
| Tên file xuất | main.user.js | 1230 | …_YYYYMMDD.xlsx |
| Tên/token định danh feature | main.user.js | 891 | id, title, buttonLabel, icon |
| Text / nhãn UI | gx-html.js | 1 | skeleton panel, nút Copy, chip sort — đọc cả file (63 dòng) |
| Item trong menu ▼ của nút quét | main.js | 981 | `this.dropdownItems` — `{icon, title, desc, action(host)}` |
| Logic/viewer xuất ARS | gx-ars.js | 1 | sinh lại bằng `python3 tools/port-ars-module.py`, đừng sửa tay |
| Màu sắc / layout panel | gx-style.js | 1 | toàn bộ CSS .gx-* và .sp-* — đọc cả file (182 dòng) |

## 6. Bất biến — đừng phá

- Chỉ đọc Graph, không ghi/xoá SharePoint.
- `DriveLabels.list` row 5–23 phải khớp đúng dòng của file Excel mẫu; lệch → `Không tìm thấy ô C…`.
- `@require` 3 file p.8biz.net phải còn sống, nếu không panel không mount (self-check ở section 0a, đầu file).
- Mốc mới chỉ trong RAM (`SnapshotManager.currentSnapshot`); refresh = mất.
- Tổng luôn gồm Thùng rác; footer ghi rõ “đã gồm Thùng rác”.
- Batch tối đa 20 request; retry 429/503 tối đa 3; 401 → yêu cầu bấm lại Access token.
- Không đổi thứ tự cột C/D/E trong file mẫu: công thức E và chart trỏ cứng vào chúng.
- `gx-ars.js` phải nạp TRƯỚC `main.js` (manifest `js[]` / thứ tự concat trong `build-userscript.py`) và phải export `window.GX_ARS.run`; thiếu → item "Xuất ARS" báo lỗi chứ không crash.
- Menu ▼ chỉ dựng từ `feature.dropdownItems`; `PanelHost` không biết gì về ARS — thêm hành động mới = thêm item, không sửa host.

## 7. Cách đọc tiết kiệm token

1. Đọc `REPOMAP.md` (file này) — đủ để biết sửa ở đâu.
2. Cần hình dung code: đọc `skeleton.user.js` (signature + số dòng, không thân hàm).
3. Cần đúng 1 hàm: `read_file main.user.js offset=<start> limit=<end-start+1>`.
4. Chỉ đọc `gx-style.js` / `gx-html.js` khi yêu cầu liên quan giao diện; bỏ qua `gx-template.js` hoàn toàn.
5. Máy đọc: `repomap.json` có cùng dữ liệu ở dạng parse được (symbols[].start/end).

