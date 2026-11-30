# SP Storage Dashboard — Hướng dẫn nhanh (1 trang)

Báo cáo dung lượng SharePoint theo phòng ban, kèm Thùng rác, xuất Excel giữ nguyên chart. **Chỉ đọc**, không sửa dữ liệu.

## Cài (1 lần, ~2 phút)

1. Giải nén `dist/sp-storage-dashboard-8.5.4.zip`.
2. `chrome://extensions` → bật **Developer mode** → **Load unpacked** → chọn thư mục vừa giải nén.
3. Mở `https://developer.microsoft.com/en-us/graph/graph-explorer`, đăng nhập tài khoản Microsoft có quyền đọc site.

> Không dùng được extension (bị chặn)? Cài bản Tampermonkey 1 file: mở https://p.8biz.net/raw/gx-toolkit.user.js → **Install** (không cần `@require` gì thêm).

## Chạy báo cáo

1. Bấm **Access token** trên Graph Explorer (token sống ~1 giờ).
2. Bấm **Tính Dung Lượng SP** → chờ quét (20 drive/batch, tự retry khi bị chặn tốc độ, luôn quét Thùng rác).
3. Xem kết quả: danh sách drive + GB, dòng Recycle Bin, tổng cộng. Bấm 🌳 để xem cây thư mục.
4. Xuất báo cáo: **📊 Xuất báo cáo Excel** → mở file Excel kỳ trước → bôi đen **A4:E24** → `Ctrl+C` → dán vào hộp thoại → **Xuất báo cáo**.

Nhận file `SharePoint_Storage_Dashboard_YYYYMMDD.xlsx`: cột **C** = mốc cũ, **D** = mốc mới, **E** = ▲/▼ chênh lệch.

Muốn bảng nhanh để dán chat/Excel: **📋 Copy Dữ Liệu**.

## 3 chỗ cần biết để sửa

| Cần gì | Ở đâu |
|---|---|
| Đổi site SharePoint | Console: `localStorage.setItem('sp_site_url','https://accor.sharepoint.com/sites/TEN_SITE')` → F5 |
| Bỏ drive không cần quét | `extension/src/main.js` → `EXCLUDE_DRIVES` (đang loại 6 drive: `DPT-HOD`, `DPT-CC`, `DPT-CR`, `DPT-AC`, `DPT-Reception`, `DPT-EL`) |
| Đổi số drive mỗi batch | `BATCH_SIZE = 20` (Graph tối đa 20) |

Sau khi sửa: bump `version` trong `manifest.json` → `python3 tools/build-userscript.py` → đóng gói zip (README mục 12) → xoá extension cũ, Load unpacked lại.

## Lỗi thường gặp

- **401 / token hết hạn** → bấm *Access token* rồi quét lại.
- **403** → tài khoản không có quyền site; xin quyền hoặc đổi site.
- **Không thấy nút** → chưa đăng nhập / chưa bật extension / chưa Run query lần nào.
- **"Không tìm thấy số liệu ở cột D"** → dán sai vùng, chọn lại đúng `A4:E24`.
- **Quét chậm, nhiều dòng ⏳** → Graph đang throttle, để tool tự retry.

## Nhớ

- Refresh trang là **mất mốc vừa quét** — phải quét lại. Lịch sử nằm ở các file Excel đã xuất.
- Tên drive trên SharePoint phải trùng mã phòng ban (`DPT-HR`, `DPT-FB`, …) thì báo cáo mới khớp.
- Cần sửa code? Đọc `docs/REPOMAP.md` trước — đừng đọc hết `main.js`.

Chi tiết đầy đủ: **README.md**
