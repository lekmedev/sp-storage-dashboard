# Chrome Web Store — nội dung listing (v8.6.3)

## Thông tin cơ bản

- **Tên** (39/45 ký tự): `SP Storage Dashboard for Graph Explorer`
- **Short description** (127/132 — trùng `description` trong manifest, Chrome Web Store giới hạn 132 ký tự): `Quét dung lượng SharePoint theo phòng ban, so sánh mốc trước, xuất Excel giữ nguyên chart + xuất Active User ARS & Deprovision.`
- **Category**: Productivity → Workflow & Planning (hoặc Developer Tools)
- **Ngôn ngữ chính**: Tiếng Việt (thêm English nếu muốn)
- **Trang chủ / Support**: https://p.8biz.net/gx-extension
- **Privacy policy**: https://p.8biz.net/gx-extension-privacy

## Detailed description (VI)

```
SP Storage Dashboard thêm một bảng điều khiển vào Microsoft Graph Explorer để trả lời câu hỏi: "Site SharePoint của tôi đang tốn bao nhiêu dung lượng, phòng ban nào chiếm nhiều nhất, và tháng này tăng/giảm bao nhiêu?"

TÍNH NĂNG
• Quét toàn bộ drive (document library) của một site trong một lần bấm, dùng JSON batching 20 drive mỗi request nên nhanh hơn nhiều so với gọi lẻ.
• Luôn quét kèm Recycle Bin và cộng vào tổng — phần dung lượng thường bị bỏ sót khi báo cáo thủ công.
• Tự retry khi Microsoft Graph giới hạn tốc độ (429/503), có thông báo tiến trình từng bước.
• Danh sách drive kèm dung lượng GB, thanh so sánh tương đối, tổng cộng.
• Xem cây thư mục/file bên trong từng drive: dung lượng từng mục, ngày sửa cuối, sắp xếp theo dung lượng hoặc ngày, đường nối cha–con, bấm để mở thẳng trên SharePoint.
• Copy bảng số liệu dạng TSV để dán vào Excel/chat.
• Xuất báo cáo Excel: vá số liệu vào file mẫu có sẵn nên chart, màu và định dạng giữ nguyên; cột C là mốc cũ, cột D là mốc mới, cột E là chênh lệch ▲/▼.
• Xuất ARS: từ menu ▼ cạnh nút quét, tải Active User + Deprovision User qua Microsoft Graph và mở tab viewer riêng (tìm kiếm, lọc, sắp xếp, xuất Excel 3 sheet). Không đụng dữ liệu SharePoint.
• Viewer có thanh bên nằm ngang trên (đổi được sang dọc, Ctrl+B) và nút Cột để ẩn/hiện từng cột.

CÁCH DÙNG
1. Mở https://developer.microsoft.com/graph/graph-explorer và đăng nhập tài khoản Microsoft có quyền đọc site.
2. Bấm "Access token" (hoặc chạy một truy vấn bất kỳ) để trang sinh token.
3. Bấm nút "Tính Dung Lượng SP" trên thanh công cụ, chờ quét xong. (Menu ▼ cùng nút có mục "Xuất ARS" nếu cần danh sách user.)
4. Bấm "Xuất báo cáo Excel", dán vùng A4:E24 của báo cáo kỳ trước, nhận file .xlsx mới.

QUYỀN RIÊNG TƯ
• Chỉ đọc. Không sửa, không xoá, không di chuyển dữ liệu SharePoint.
• Toàn bộ xử lý chạy trong trình duyệt. Không có máy chủ, không thu thập dữ liệu, không analytics.
• Token đăng nhập chỉ nằm trong bộ nhớ của tab và chỉ dùng để gọi Microsoft Graph — không gửi tới bất kỳ đâu khác.
• Mọi mã nguồn đóng gói sẵn trong tiện ích; không tải mã từ xa.

GHI CHÚ
Tiện ích chạy trên trang Graph Explorer của Microsoft, không phải sản phẩm của Microsoft. Bạn cần tài khoản Microsoft 365/SharePoint có quyền truy cập site cần báo cáo.
```

## Detailed description (EN, optional)

```
Adds a storage dashboard to Microsoft Graph Explorer: how much each SharePoint document library (drive) uses, which department takes the most space, and how much it changed since last month.

• Scans every drive of a site in one click using Graph JSON batching (20 drives per request).
• Always includes the Recycle Bin and adds it to the total.
• Auto-retries on 429/503 throttling with live progress.
• Drive list with GB, relative bars and total; folder tree with per-item size, last-modified, sort by size/date and parent–child connector lines.
• Copy results as TSV.
• Export an Excel report by patching a template, so charts and formatting are preserved (column C = previous snapshot, D = current, E = delta ▲/▼).
• ARS export: from the ▼ menu next to the scan button, fetch Active User + Deprovision User from Microsoft Graph into a separate viewer tab (search, filter, sort, 3-sheet Excel). Read-only.
• The viewer's sidebar sits on top by default (toggle to a vertical rail with Ctrl+B) and a Columns button hides/shows individual columns.

Read-only. No server, no analytics, no data collection; the sign-in token stays in the tab's memory and is only used to call Microsoft Graph. All code is bundled — nothing is loaded remotely.

Not affiliated with Microsoft.
```

## Single purpose statement (bắt buộc khi submit)

```
Report SharePoint storage usage per document library for the site currently open in Microsoft Graph Explorer: scan drive sizes including the Recycle Bin, show a folder tree, and export the numbers into a prepared Excel report template.
```

## Permission justification

- `content_scripts.matches: https://developer.microsoft.com/graph/graph-explorer*`
  → Tiện ích chỉ chạy trên đúng trang Graph Explorer, vì đó là nơi người dùng đã đăng nhập Microsoft Graph và trang cung cấp access token. Không chạy trên trang nào khác.
- Không yêu cầu `permissions`, `host_permissions`, `storage`, `tabs`, `scripting` hay quyền mạng nào.
- `world: "MAIN"` — cần chạy trong ngữ cảnh trang để đọc header Authorization của chính request Graph do Graph Explorer gửi (không đọc cookie, không đọc mật khẩu).

## Data usage (mục Privacy practices trong dashboard)

- Thu thập dữ liệu người dùng? **Không.**
- Bán/chuyển dữ liệu? **Không.**
- Dùng cho mục đích không liên quan? **Không.**
- Đọc nội dung trang? Chỉ đọc DOM của trang Graph Explorer để gắn nút/panel; chỉ đọc token trong header request Graph.
- Không dùng remote code (mọi JS đóng gói trong gói).

## Screenshots (1280×800)

1. `shot-list.png` — danh sách drive + tổng cộng (đã gồm Thùng rác).
2. `shot-tree.png` — cây thư mục với đường nối cha–con.
3. `shot-ars-viewer.png` — tab viewer ARS: thanh bên ngang trên, bảng Active User, nút Cột.

> Ảnh 1–2 chụp từ v8.5.x (chưa có nút tách ▼ / mục Xuất ARS). Nên chụp lại trên Graph Explorer bản 8.6.3 trước khi submit: 1280×800, thấy rõ nút "Tính Dung Lượng SP" + ▼.

## Checklist trước khi bấm Submit

- [ ] Tài khoản Chrome Web Store developer (phí một lần 5 USD) đã đăng ký và xác thực email.
- [ ] Upload `dist/sp-storage-dashboard-8.6.3.zip` (11 file, manifest ở gốc zip).
- [ ] Điền name/short description/detailed description như trên.
- [ ] Upload 3 screenshot (1280×800) + icon 128 (lấy từ zip).
- [ ] Privacy: khai "No data collected" + dán URL privacy policy.
- [ ] Chọn visibility: **Unlisted** (chỉ ai có link cài) hoặc **Private** (chỉ người trong tổ chức) nếu chưa muốn public.
- [ ] Submit → review thường 1–3 ngày làm việc.
