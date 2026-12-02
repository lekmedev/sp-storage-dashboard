# SP Storage Dashboard for Graph Explorer

Báo cáo dung lượng SharePoint theo phòng ban — quét mọi document library của một site (kèm Thùng rác), so sánh với kỳ trước và xuất Excel **giữ nguyên chart**. Kèm xuất **All User ARS + Deprovision** sang tab viewer (search / filter / sort / Excel 3 sheet). Chỉ đọc, không sửa dữ liệu.

`v8.6.3` · Chrome extension (MV3) + userscript Tampermonkey

> 📖 **Cần bản chi tiết?** → **[docs/GUIDE.md](docs/GUIDE.md)** — kiến trúc code, toàn bộ cấu hình, xử lý sự cố, quy trình build & phát hành Chrome Web Store.

---

## Cài (1 lần, ~2 phút)

**Cách 1 — Extension (khuyến nghị):**

1. Giải nén `dist/sp-storage-dashboard-8.6.3.zip`.
2. Mở `chrome://extensions` → bật **Developer mode** → **Load unpacked** → chọn thư mục vừa giải nén.
3. Mở `https://developer.microsoft.com/en-us/graph/graph-explorer` và đăng nhập tài khoản Microsoft có quyền đọc site.

**Cách 2 — Tampermonkey (1 file, không cần `@require`):**

Mở https://p.8biz.net/raw/gx-toolkit.user.js?v=8.6.3 → Tampermonkey hiện trang cài → **Install**.
(Không hiện: copy toàn bộ nội dung → Tampermonkey → *Create a new script* → dán đè → `Ctrl+S`.)

---

## Dùng

1. Trên Graph Explorer, bấm **Access token** (token sống ~1 giờ).
2. Bấm **Tính Dung Lượng SP** → chờ quét (20 drive/batch, tự retry khi bị chặn tốc độ, luôn quét Thùng rác).
3. Xem kết quả: danh sách drive + GB, dòng Recycle Bin, tổng cộng. Bấm 🌳 để xem cây thư mục.
4. Xuất báo cáo: **📊 Xuất báo cáo Excel** → mở file Excel kỳ trước → bôi đen **A4:E24** → `Ctrl+C` → dán vào hộp thoại → **Xuất báo cáo**.

Nhận file `SharePoint_Storage_Dashboard_YYYYMMDD.xlsx`: cột **C** = mốc cũ, **D** = mốc mới, **E** = ▲/▼ chênh lệch.
Muốn bảng nhanh để dán chat/Excel: **📋 Copy Dữ Liệu**.

**Xuất ARS:** bấm mũi tên **▼** ngay phải nút *Tính Dung Lượng SP* → **👥 Xuất ARS** → tool tải *Active User* + *Deprovision User* rồi mở tab viewer (tìm kiếm, lọc, sắp xếp, xuất Excel 3 sheet). Không cần quét SharePoint trước.

Trong viewer: thanh bên mặc định nằm **ngang trên** để bảng rộng tối đa; nút layout (hoặc `Ctrl+B`) đổi về kiểu dọc. Nút **Cột** ẩn/hiện từng cột (nhớ theo từng dataset); Excel luôn xuất đủ cột.

---

## 3 chỗ cần sửa

| Cần gì | Ở đâu |
|---|---|
| Đổi site SharePoint | Console (F12): `localStorage.setItem('sp_site_url','https://accor.sharepoint.com/sites/TEN_SITE')` → F5 |
| Bỏ drive không cần quét | `extension/src/main.js` → `EXCLUDE_DRIVES` (đang loại 6 drive: `DPT-HOD`, `DPT-CC`, `DPT-CR`, `DPT-AC`, `DPT-Reception`, `DPT-EL`) |
| Đổi số drive mỗi batch | `BATCH_SIZE = 20` (Graph tối đa 20 request/batch) |
| Sửa/thêm item trong menu ▼ của nút quét | `extension/src/main.js` → `this.dropdownItems` trong `StorageAnalyzerFeature` |

Sau khi sửa: bump `version` trong `manifest.json` → `python3 tools/build-userscript.py` → đóng gói zip ([GUIDE mục 12](docs/GUIDE.md#12-build--phát-hành)) → xoá extension cũ, Load unpacked lại.

---

## Lỗi thường gặp

- **401 / token hết hạn** → bấm *Access token* rồi quét lại.
- **403** → tài khoản không có quyền site; xin quyền hoặc đổi site.
- **Không thấy nút "Tính Dung Lượng SP"** → chưa đăng nhập / chưa bật extension / chưa Run query lần nào.
- **"Không tìm thấy số liệu ở cột D"** → dán sai vùng, chọn lại đúng `A4:E24`.
- **Quét chậm, nhiều dòng ⏳** → Graph đang throttle, để tool tự retry.

---

## Nhớ

- Refresh trang là **mất mốc vừa quét** — phải quét lại. Lịch sử nằm ở các file Excel đã xuất.
- Tên drive trên SharePoint phải trùng mã phòng ban (`DPT-HR`, `DPT-FB`, …) thì báo cáo mới khớp.
- Cần sửa code? Đọc **[docs/GUIDE.md](docs/GUIDE.md)** và **[docs/REPOMAP.md](docs/REPOMAP.md)** — đừng đọc hết `main.js`.

---

📖 [Hướng dẫn chi tiết](docs/GUIDE.md) · 🗺 [Bản đồ code](docs/REPOMAP.md) · 🖼 [Screenshot](docs/screenshots) · 🏪 [Nội dung listing Chrome Web Store](docs/STORE-LISTING.md) · 🔒 [Quyền riêng tư](docs/PRIVACY.md)
