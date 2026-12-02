# SP Storage Dashboard — Hướng dẫn chi tiết

Bản đầy đủ của [README](../README.md): kiến trúc, cấu hình, xử lý sự cố, quy trình phát hành.

Báo cáo dung lượng SharePoint theo phòng ban — quét mọi document library của một site (kèm Thùng rác), so sánh với kỳ trước và xuất Excel **giữ nguyên chart**.

Phiên bản: **8.5.4** · Ngôn ngữ UI: Tiếng Việt · Bản ngắn: [README.md](../README.md)

---

## Mục lục

1. [Vấn đề & cách giải quyết](#1-vấn-đề--cách-giải-quyết)
2. [Có 2 cách cài — chọn 1](#2-có-2-cách-cài--chọn-1)
3. [Yêu cầu & quyền](#3-yêu-cầu--quyền)
4. [Quy trình chạy báo cáo hằng kỳ](#4-quy-trình-chạy-báo-cáo-hằng-kỳ)
5. [Đọc kết quả](#5-đọc-kết-quả)
6. [Báo cáo Excel hoạt động thế nào](#6-báo-cáo-excel-hoạt-động-thế-nào)
7. [Cấu hình](#7-cấu-hình)
8. [Kiến trúc code](#8-kiến-trúc-code)
9. [Xử lý sự cố](#9-xử-lý-sự-cố)
10. [Giới hạn & bất biến](#10-giới-hạn--bất-biến)
11. [Bảo mật & quyền riêng tư](#11-bảo-mật--quyền-riêng-tư)
12. [Build & phát hành](#12-build--phát-hành)
13. [Lịch sử phiên bản](#13-lịch-sử-phiên-bản)
14. [Checklist bàn giao](#14-checklist-bàn-giao)

---

## 1. Vấn đề & cách giải quyết

Báo cáo dung lượng SharePoint thủ công rất dễ sai: phải mở từng library, cộng tay, và gần như luôn **quên Thùng rác**. Tool này gắn một bảng điều khiển vào **Microsoft Graph Explorer** — nơi bạn đã đăng nhập sẵn bằng tài khoản Microsoft — rồi:

- Gọi Microsoft Graph để lấy dung lượng **tất cả drive** của site trong vài giây (JSON batching 20 drive/request).
- Luôn quét **Recycle Bin** và cộng vào tổng.
- Cho xem **cây thư mục** để biết file/folder nào chiếm chỗ.
- Xuất **file Excel mới** bằng cách vá số liệu vào một file mẫu có sẵn → chart, màu, định dạng không đổi; cột C là mốc cũ, D là mốc mới, E là chênh lệch ▲/▼.

Tool **chỉ đọc**. Không sửa, không xoá, không di chuyển dữ liệu SharePoint.

---

## 2. Có 2 cách cài — chọn 1

### 2A. Extension Chrome (khuyến nghị — không phụ thuộc mạng ngoài)

1. Tải `dist/sp-storage-dashboard-8.5.4.zip` và giải nén.
2. Mở `chrome://extensions` → bật **Developer mode**.
3. **Load unpacked** → chọn thư mục vừa giải nén (thư mục có `manifest.json`).
4. Mở `https://developer.microsoft.com/en-us/graph/graph-explorer` và đăng nhập.

Mọi thứ (JSZip, CSS, HTML, file Excel mẫu) đã đóng gói trong extension — không tải gì từ internet, không bị cache `@require`.

### 2B. Userscript standalone (Tampermonkey — 1 file, không `@require`)

1. Cài extension **Tampermonkey**.
2. Mở https://p.8biz.net/raw/gx-toolkit.user.js → Tampermonkey hiện trang cài → **Install**.
   Không hiện trang cài: copy toàn bộ nội dung file → Tampermonkey → **Create a new script** → dán đè → `Ctrl+S`.
3. Mở Graph Explorer, đăng nhập, chạy 1 truy vấn bất kỳ (`GET /me`) để trang sinh token.

File `userscript/gx-toolkit-standalone.user.js` (~220 KB) đã nhúng sẵn JSZip + CSS + HTML + file Excel mẫu → **không phụ thuộc mạng ngoài, không bao giờ bị cache CSS cũ**. `@downloadURL`/`@updateURL` trỏ về p.8biz.net nên Tampermonkey tự báo cập nhật khi `@version` tăng.

### 2C. Userscript modular (dành cho dev)

`userscript/gx-toolkit.user.js` giữ 4 file tách rời, nạp qua `@require` từ `p.8biz.net/raw/gx-style`, `gx-template`, `gx-html`. Nhẹ và dễ sửa CSS riêng, nhưng **Tampermonkey cache `@require`**: sau khi sửa CSS phải thêm `?v=N` vào URL `@require` rồi `Ctrl+S`, hoặc dán lại toàn bộ script, rồi `Ctrl+Shift+R`.

---

## 3. Yêu cầu & quyền

| Hạng mục | Yêu cầu |
|---|---|
| Trình duyệt | Chrome / Edge / Coccoc bản desktop (extension: Chrome 111+ vì dùng `world: MAIN`) |
| Tài khoản | Microsoft 365 có quyền **đọc site** cần báo cáo (Site Admin hoặc quyền xem toàn bộ library). Xuất ARS cần thêm quyền đọc user (`User.Read.All`) — Graph Explorer tự xin khi chạy query user lần đầu |
| Site mặc định | `https://accor.sharepoint.com/sites/HB4V5_SPOF` — đổi được, xem mục 7 |
| Quyền extension | Chỉ chạy trên `developer.microsoft.com/…/graph-explorer`. Không xin quyền mạng, tab, storage |

Tool **không có tài khoản riêng**: nó dùng đúng tài khoản đang đăng nhập Graph Explorer, bằng cách đọc header `Authorization` của request Graph do chính trang gửi (token ~1 giờ, chỉ nằm trong RAM tab).

Nên dùng **tài khoản chuyên dụng có quyền đọc site** thay vì tài khoản admin cá nhân.

---

## 4. Quy trình chạy báo cáo hằng kỳ

1. Mở Graph Explorer, đăng nhập tài khoản có quyền.
2. Bấm **Access token** (hoặc Run query 1 lần). Token hết hạn sau ~1 giờ — tool phát hiện 401 và nhắc bạn làm lại bước này.
3. Bấm **Tính Dung Lượng SP** trên thanh công cụ (cạnh nút Access token). Panel **📊 Dung Lượng SharePoint** mở ra và tự quét.
4. Chờ quét. Trạng thái hiện từng bước:
   - `Quét Batch ổ đĩa (1 - 20 / 25)` — mỗi batch 20 drive.
   - `⏳ x drive bị giới hạn tốc độ, chờ 3s rồi thử lại...` — tự retry 429/503 tối đa 3 lần.
   - `Đang quét Thùng rác...` — lỗi bước này không làm hỏng kết quả drive.
   - Kết thúc: `Đã quét xong (gồm Thùng rác)! · bỏ qua N drive`
5. Xem kết quả (mục 5), rồi:
   - **📋 Copy Dữ Liệu** → bảng TSV dán vào Excel/chat.
   - **📊 Xuất báo cáo Excel** → mục 6.
6. Lưu file Excel vào thư mục báo cáo tháng. Lần sau, chính file này là "mốc cũ".

**Nhánh ARS (không liên quan dung lượng):** bấm mũi tên **▼** cạnh nút *Tính Dung Lượng SP* → **👥 Xuất ARS**. Tool tải *All User ARS* + *Deprovision User* bằng cùng token đó, rồi mở tab **ARS & Deprovision viewer** (tìm kiếm, lọc theo cột, sắp xếp, xuất Excel 3 sheet: Summary + 2 tab dữ liệu). Không cần quét SharePoint trước; đóng tab viewer là xong.

Thời gian thực tế: site ~20 drive thường 1–3 phút; đang bị throttle có thể 5–10 phút. Không đóng tab khi đang quét.

---

## 5. Đọc kết quả

**Danh sách drive** — sắp giảm dần theo GB; mỗi dòng có badge dung lượng và nút 🌳. Bấm tên drive để mở trên SharePoint.

**Dòng Recycle Bin** — số mục + GB, nền vàng để không bị bỏ qua.

**Footer** — `Tổng cộng (đã gồm Thùng rác): x.xx GB`.

**Tree view** (bấm 🌳):
- Mở folder lazy (chỉ tải khi bấm ▶).
- Mỗi dòng: dung lượng, thanh so sánh tương đối, ngày sửa cuối.
- Đường nối cha–con để nhìn được cấu trúc.
- Chip **⇅ Dung lượng / ⇅ Ngày** đổi kiểu sắp xếp, bấm lại để đảo chiều; lựa chọn được ghi nhớ.
- Bấm tên file/folder để mở trên SharePoint. **← Quay lại danh sách Drive** để thoát.

**Thu nhỏ**: nút `—` ở góc panel → minibar vẫn hiện trạng thái; bấm minibar để mở lại. Panel kéo giãn được bằng cạnh trái/trên.

---

## 6. Báo cáo Excel hoạt động thế nào

Tool **không tạo file mới từ đầu**. Nó mở file mẫu (`extension/src/gx-template.js`, base64 của một `.xlsx`), vá XML bên trong rồi zip lại → chart, màu, style giữ nguyên 100%.

Khi bấm **📊 Xuất báo cáo Excel**, tool hỏi **mốc quét CŨ**:

1. Mở file báo cáo kỳ trước.
2. Bôi đen **đúng vùng `A4:E24`** của sheet Summary → `Ctrl+C`.
3. Dán vào hộp thoại của tool (`Ctrl+V`) → bấm **Xuất báo cáo** (hoặc `Ctrl+Enter`).

Tool đọc **cột D (Data At)** của vùng dán làm số liệu mốc cũ; tên drive lấy từ cột B (hoặc A) và map sang mã phòng ban. Dán sai vùng → lỗi *"Không tìm thấy số liệu ở cột D"*.

File nhận được: `SharePoint_Storage_Dashboard_YYYYMMDD.xlsx`, trong đó:

| Ô | Nội dung |
|---|---|
| `C5:C24` | mốc cũ (dán vào) |
| `D5:D24` | mốc mới (vừa quét), cột D được tự bỏ ẩn |
| `E5:E24` | chênh lệch: `số GB ▲ x.xx` / `số GB ▼ x.xx` / `–` nếu không đổi / `NO-DATA` nếu thiếu mốc cũ |
| `C4` / `D4` / `E4` | nhãn "Data At …" theo ngày quét |
| `A2` | `Updated: ngày giờ` |
| Tab | đổi tên `Summary_dd_mm_yyyy`; chart cập nhật title `Department Storage: <cũ> vs <mới> (GB)`, legend và cache số liệu |

Sau khi tải, tool hiện tổng chênh lệch để bạn kiểm tra nhanh trước khi gửi.

> **Mốc mới chỉ nằm trong RAM.** Refresh trang là mất, phải quét lại. Lịch sử chính là các file Excel đã xuất.

---

## 7. Cấu hình

### 7.1. Đổi site SharePoint

Mặc định `https://accor.sharepoint.com/sites/HB4V5_SPOF`. Không cần sửa code — mở Console (F12) trên trang Graph Explorer:

```js
localStorage.setItem('sp_site_url', 'https://accor.sharepoint.com/sites/TEN_SITE');
location.reload();
```

Xoá để về mặc định: `localStorage.removeItem('sp_site_url')`.

### 7.2. Loại trừ drive không cần quét — `EXCLUDE_DRIVES`

Sửa trong `extension/src/main.js` (userscript: cùng vị trí, dòng ~40):

```js
const EXCLUDE_DRIVES = [
    "DPT-HOD",
    "DPT-CC",
    "DPT-CR",
    "DPT-AC",
    "DPT-Reception",
    "DPT-EL",
];
```

Danh sách trên là cấu hình đang dùng (6 drive của site hiện tại): 25 drive nguồn − 6 = **19 drive** → quét 1 batch. Thêm library hệ thống nếu site khác có (`"Site Assets"`, `"Style Library"`, `"Form Templates"`, `"_catalogs"`).

- Khớp **tên drive**, không phân biệt hoa/thường, tự bỏ khoảng trắng đầu/cuối.
- Hỗ trợ wildcard ở cuối: `"DPT-*"` bỏ mọi drive bắt đầu bằng `DPT-`.
- Lọc **trước khi chia batch** → drive bị loại không tốn request nào.
- Mục đích thực dụng: bỏ các library hệ thống để số drive còn lại đúng 20 → quét 1 batch thay vì 2.
- Nếu drive bị loại lại có dòng trong báo cáo (thuộc 19 mã phòng ban), cột D **giữ số liệu mốc cũ** thay vì về 0.

### 7.3. Bảng phòng ban — `DriveLabels`

19 dòng cố định, `row` 5–23 khớp đúng số dòng của file Excel mẫu:

```
FORUM, DPT-HR, DPT-FB, DPT-PU, DPT-RE, DPT-FO, DPT-TE, DPT-HK, DPT-SE,
DPT-RM, DPT-GM, DPT-SM, DPT-KC, DPT-TH, DPT-EXCOM, DPT-GL, DPT-DU, DPT-OP, RECYCLE
```

**Tên drive trên SharePoint phải trùng mã** (ví dụ drive tên `DPT-HR`). Đổi cấu trúc phòng ban phải sửa đồng thời: `DriveLabels` trong code, file Excel mẫu, và layout báo cáo cũ.

### 7.4. Tham số kỹ thuật

| Biến | Mặc định | Ý nghĩa |
|---|---|---|
| `BATCH_SIZE` | 20 | số drive mỗi `$batch` (Graph giới hạn 20 request/batch) |
| `GraphAPI.MAX_RETRIES` | 3 | số lần retry khi 429/503 |
| `$top` Recycle Bin | 999 → 200 | tự hạ nếu tenant trả 400 |

---

## 8. Kiến trúc code

```
extension/
├── manifest.json          MV3, content_scripts chạy world:MAIN trên trang Graph Explorer
├── icons/                 16/32/48/128
└── src/
    ├── jszip.min.js       thư viện zip (đọc/ghi .xlsx)
    ├── gx-style.js        toàn bộ CSS panel (window.GX_STYLES)
    ├── gx-template.js     base64 file Excel mẫu (window.GX_TEMPLATE_B64)
    ├── gx-html.js         skeleton HTML panel (window.GX_HTML)
    ├── gx-ars.js          xuất All User ARS + Deprovision → tab viewer (window.GX_ARS)
    └── main.js            toàn bộ logic
```

`main.js` gồm 9 khối:

| Khối | Vai trò |
|---|---|
| `TokenManager` | hook `window.fetch`, bắt `Authorization` của request Graph do trang gửi |
| `ConfigStore` | bọc `localStorage` (`sp_site_url`, `sp_tree_sort`, `sp_tree_hidden_cols`) |
| `SnapshotManager` | chuẩn hoá "mốc" `{drives{CODE:gb}, recycle{count,gb}, scannedAt…}`; parse vùng A4:E24 |
| `DriveLabels` | bảng 19 mã phòng ban ↔ dòng Excel |
| `ExcelBuilder` | vá XML file mẫu: cột C/D/E, tên tab, chart, vùng chart |
| `Utils` | format bytes/ngày, escape HTML, lọc item `_$…` |
| `GraphAPI` | REST + retry 429/503 + `$batch` + paging |
| `PanelHost` | nút toolbar dạng **split button** (nút chính + mũi tên ▼ mở `dropdownItems`), panel nổi kéo giãn, minibar |
| `StorageAnalyzerFeature` | feature chính: quét, list/tree view, copy TSV, xuất Excel, và `exportArsWorkflow()` gọi `window.GX_ARS.run()` |

**Vì sao `world: "MAIN"`?** Content script chạy trong isolated world có `window.fetch` riêng — hook ở đó sẽ **không** thấy request của trang, nên không lấy được token. Chạy ở MAIN world mới hook đúng.

Bản đồ chi tiết (index 90 symbol + dòng neo + luồng chạy): **`docs/REPOMAP.md`** — đọc file này trước khi sửa code, đừng đọc toàn bộ `main.js` (80 KB ≈ 20k token).

---

## 9. Xử lý sự cố

| Hiện tượng | Nguyên nhân | Cách xử lý |
|---|---|---|
| Không thấy nút "Tính Dung Lượng SP" | Chưa đăng nhập / trang chưa render / extension chưa bật | Đăng nhập + Run query 1 lần rồi F5; kiểm tra `chrome://extensions` |
| Panel báo `Token đã hết hạn hoặc chưa hợp lệ (401)` | Token quá ~1 giờ | Bấm **Access token** rồi quét lại |
| `Tài khoản không có quyền truy cập Site này (403)` | Thiếu quyền trên site | Xin quyền Site Admin/Read hoặc đổi `sp_site_url` |
| Quét chậm, nhiều dòng `⏳ … bị giới hạn tốc độ` | Graph throttle | Để yên, tool tự retry; tránh chạy giờ cao điểm |
| Thiếu drive trong kết quả | Drive lỗi 429 quá 3 lần hoặc 403 | F12 → Console xem `Thất bại tại nhánh đĩa <tên>`; chạy lại |
| `Không đọc được vùng A4:E24: Không tìm thấy số liệu ở cột D` | Dán sai vùng | Chọn đúng `A4:E24` sheet Summary |
| `Xuất báo cáo thất bại: Không tìm thấy ô C5 trong file` | File mẫu bị thay/hỏng | Khôi phục `gx-template.js` gốc |
| `Chưa có dữ liệu quét` | Bấm Xuất trước khi quét (hoặc vừa F5) | Quét lại trước |
| Recycle Bin = 0 GB | Thùng rác trống, hoặc tenant chặn endpoint `beta/recycleBin` | Xem Console; báo cáo phần drive vẫn dùng được |
| Userscript không nhận CSS mới | Tampermonkey cache `@require` | Thêm `?v=N` vào URL `@require` rồi `Ctrl+S`, hoặc dán lại script |
| Extension không nhận bản mới | Load unpacked không tự cập nhật | Xoá extension cũ → Load unpacked lại thư mục mới |
| Link `/raw/...` trả về bản cũ | Cloudflare edge cache | Mở kèm `?v=<version>` để bỏ qua cache |

---

## 10. Giới hạn & bất biến

- Chỉ tính **item cấp 1 của root mỗi drive** (có follow `@odata.nextLink`); size của folder trên SharePoint đã bao gồm con.
- Bỏ qua item hệ thống (`_$…`). Drive có tổng 0 byte không xuất hiện trong danh sách.
- Dung lượng: GB = bytes / 1024³, làm tròn 2 chữ số.
- Không có nút lưu mốc; lịch sử = các file Excel đã xuất.
- Chỉ chạy trên trang Graph Explorer (`@match`/`matches`), không chạy nơi khác.
- `DriveLabels` row 5–23 phải khớp file Excel mẫu; lệch → `Không tìm thấy ô C…`.
- Tổng luôn gồm Thùng rác và footer ghi rõ điều đó.
- Batch ≤ 20 request; retry ≤ 3; 401 → yêu cầu bấm lại Access token.
- Không đổi thứ tự cột C/D/E trong file mẫu (công thức và chart trỏ cứng).

---

## 11. Bảo mật & quyền riêng tư

- Chỉ đọc. Không sửa/xoá/di chuyển dữ liệu SharePoint.
- Không có server, không analytics, không thu thập dữ liệu. Extension không tải mã từ xa.
- Token chỉ nằm trong RAM tab, chỉ gửi tới `graph.microsoft.com`, mất khi đóng tab.
- `localStorage` của trang Graph Explorer chỉ lưu 3 giá trị cấu hình nhỏ (site, kiểu sắp xếp, ẩn cột).
- Chính sách đầy đủ: `docs/PRIVACY.md`.

---

## 12. Build & phát hành

### Đóng gói extension

```bash
cd extension
zip -X ../dist/sp-storage-dashboard-<version>.zip \
  manifest.json icons/icon16.png icons/icon32.png icons/icon48.png icons/icon128.png \
  src/jszip.min.js src/gx-style.js src/gx-template.js src/gx-html.js src/gx-ars.js src/main.js
```

Chỉ 11 file — không kèm file test/demo (`tools/mock-toolbar.html` để ngoài `extension/` đúng vì lý do này).

### Nguồn duy nhất & sinh userscript

`extension/src/` là **nguồn duy nhất**. Userscript standalone được sinh ra từ đó:

```bash
python3 tools/build-userscript.py   # -> userscript/gx-toolkit-standalone.user.js
```

Script đọc version từ `extension/manifest.json` và nhúng jszip + gx-style + gx-template + gx-html + gx-ars + main. **Đừng sửa tay file userscript** — sửa `extension/src` rồi chạy lại.

Riêng `gx-ars.js` được sinh từ userscript ARS gốc của Marshal:

```bash
python3 tools/port-ars-module.py            # mặc định đọc https://p.8biz.net/raw/exportuser
python3 tools/port-ars-module.py --src ./exportuser.user.js
```

Kiểm tra sau khi sửa UI/ARS: `cd tools && npm i jsdom && node test-ars-merge.js` (37 assertion: split button + dropdown, pipeline ARS với Graph giả, bundle standalone boot).

### Checklist khi ra bản mới

1. Sửa `extension/src/main.js`; nếu CSS đổi thì sửa `extension/src/gx-style.js`.
2. Bump `version` trong `manifest.json` (nguồn duy nhất cho cả extension và userscript).
3. `node --check extension/src/main.js` và `python3 tools/build-userscript.py`.
4. Test: mở `extension/test-logic.html` qua http server → 10 assertion PASS (mount, token, quét, tree + đường nối, xuất Excel).
5. Đóng gói zip, đổi tên theo version.
6. Chrome Web Store: upload zip ở [dev console](https://chrome.google.com/webstore/devconsole); nội dung listing lấy từ `docs/STORE-LISTING.md`.
7. Regenerate repo map: `python3 tools/gen-repomap.py .` (cần `main.user.js`, `gx-style.js`, `gx-html.js` cùng thư mục) → cập nhật `docs/REPOMAP.md`.

> **Cloudflare cache:** `p.8biz.net/raw/*` bị cache ở edge (thấy `cf-cache-status: HIT`). Sau khi POST nội dung mới, link cũ có thể vẫn trả bản cũ vài chục phút. Khi cần bản mới ngay, dùng link kèm query: `https://p.8biz.net/raw/gx-toolkit.user.js?v=<version>`.

### Phát hành Chrome Web Store

Cần tài khoản developer (phí một lần 5 USD) và đăng nhập bằng tài khoản Google của chủ sở hữu — không chia sẻ mật khẩu. Sau khi upload: điền listing, khai **No data collected**, dán URL privacy policy, chọn visibility (Unlisted nếu chỉ chia link nội bộ), Submit → review 1–3 ngày.

---

## 13. Lịch sử phiên bản

| Bản | Thay đổi |
|---|---|
| 8.3.1 | Tách module: CSS / HTML / template Excel ra 3 file riêng |
| 8.5.1 | Bản gốc nhận bàn giao: JSON batching, retry 429/401, luôn quét Thùng rác, xuất Excel vá template |
| 8.5.2 | Thêm **đường nối cha–con** trong Tree view (thuần CSS, có fallback cho trình duyệt không hỗ trợ `:has()`); thêm `?v=` cache-bust cho `@require` |
| 8.5.3 | Thêm **`EXCLUDE_DRIVES`** (lọc drive trước khi chia batch, hỗ trợ wildcard); giữ số liệu mốc cũ cho drive bị loại; đóng gói **Chrome extension MV3** + **userscript standalone 1 file** |
| 8.6.3 | Viewer ARS: **sidebar thành dải ngang trên** (mặc định) + nút đổi về kiểu dọc (`#btn-layout`, `Ctrl+B`, lưu `ars-viewer-layout`); nút **Cột** + popover ẩn/hiện từng cột theo dataset (lưu `ars-viewer-hidden-cols`), chặn ẩn cột cuối, "Vừa màn hình"; Excel vẫn xuất đủ cột |
| 8.6.2 | Nút tách tự chứa style (không clone class `fui-Tab` của Graph Explorer: `display:grid`, `min-width:96px`, `padding:6px` làm 2 nửa lệch nhau) — 2 nửa cùng 32px, cùng viền accent, ▼ rộng 30px, khớp tuyệt đối |
| 8.6.1 | Viewer ARS: tab **Active User** (thay "All User ARS", cả tiêu đề Excel); bỏ header "Bộ lọc" + nút "Xoá bộ lọc", bỏ nhóm "Ghi chú", bỏ footer; empty-state trỏ đúng menu ▼ |
| 8.6.0 | Gộp userscript **ARS & Deprovision Exporter v5.1** thành module `gx-ars.js`; nút quét SharePoint thành **split button** có mũi tên ▼, menu thêm mục **👥 Xuất ARS**; `tools/port-ars-module.py` sinh lại module từ bản gốc |
| 8.5.4 | Tinh chỉnh offset đường nối thư mục (dịch trái 2px, khớp mắt nhìn trên UI thật); **sửa khúc cua dòng "Đang tải…"** bị hở 3.5px; điền `EXCLUDE_DRIVES` thật (6 drive); thêm `tools/build-userscript.py` để sinh userscript từ `extension/src` |

---

## 14. Checklist bàn giao

- [ ] Người nhận cài được extension (hoặc userscript) và thấy nút **Tính Dung Lượng SP**.
- [ ] Quét thành công 1 lần: thấy danh sách drive, dòng Recycle Bin, tổng GB.
- [ ] Xuất được 1 file `SharePoint_Storage_Dashboard_*.xlsx`, mở thấy chart + cột C/D/E đúng.
- [ ] Biết đổi site bằng `sp_site_url`.
- [ ] Biết thêm drive vào `EXCLUDE_DRIVES` và rebuild.
- [ ] Biết 3 lỗi phổ biến: 401 → Access token; 403 → xin quyền; sai vùng dán → chọn lại `A4:E24`.
- [ ] Biết đọc `docs/REPOMAP.md` trước khi sửa code.

---

*Không liên kết với Microsoft. "SharePoint", "Microsoft Graph" là nhãn hiệu của Microsoft Corporation.*
