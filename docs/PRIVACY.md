# Chính sách quyền riêng tư — SP Storage Dashboard for Graph Explorer

Cập nhật: 30/11/2026 · Phiên bản tiện ích: 8.5.2

## Tóm tắt

Tiện ích **không thu thập, không lưu trữ và không truyền dữ liệu của bạn cho bất kỳ ai**. Toàn bộ xử lý diễn ra trong trình duyệt của bạn.

## Tiện ích làm gì với dữ liệu

- **Đọc token đăng nhập tạm thời** mà trang Microsoft Graph Explorer đã tạo, chỉ để gọi Microsoft Graph API thay bạn. Token nằm trong bộ nhớ của tab, mất khi bạn đóng/refresh tab, và **chỉ được gửi tới `graph.microsoft.com`**.
- **Đọc tên và dung lượng** các document library, thư mục, tệp và Thùng rác của site SharePoint mà tài khoản của bạn có quyền xem — để hiển thị bảng/cây và tạo báo cáo.
- **Đọc DOM của trang Graph Explorer** để gắn nút và bảng điều khiển vào giao diện.

## Tiện ích KHÔNG làm gì

- Không có máy chủ, không có API riêng, không analytics, không quảng cáo.
- Không bán, không chia sẻ, không chuyển dữ liệu cho bên thứ ba.
- Không đọc mật khẩu, cookie của trang khác, lịch sử duyệt web, hay dữ liệu trên tab khác.
- Không sửa, xoá hoặc di chuyển dữ liệu SharePoint (chỉ đọc).
- Không tải mã từ xa: toàn bộ JavaScript được đóng gói trong tiện ích.

## Nơi dữ liệu được lưu

- Trong RAM của tab đang mở (kết quả quét, token). Đóng tab là mất.
- Trong `localStorage` của chính trang Graph Explorer: chỉ 3 giá trị cấu hình nhỏ (`sp_site_url`, `sp_tree_sort`, `sp_tree_hidden_cols`) — địa chỉ site cần báo cáo và lựa chọn sắp xếp/ẩn cột.
- File Excel bạn tự xuất được tải về máy bạn.

## Quyền được yêu cầu

Chỉ một quyền: chạy trên `https://developer.microsoft.com/graph/graph-explorer*`. Tiện ích không chạy trên bất kỳ trang nào khác và không yêu cầu quyền truy cập mạng, tab, hay lưu trữ nào khác.

## Trách nhiệm của người dùng

Bạn tự chịu trách nhiệm về tài khoản Microsoft dùng để đăng nhập và về dữ liệu bạn xuất ra. Tiện ích không phải sản phẩm của Microsoft và không được Microsoft bảo trợ.

## Thay đổi chính sách

Nếu chính sách thay đổi, phiên bản mới sẽ được công bố tại chính URL này kèm ngày cập nhật.

## Liên hệ

Mở issue tại trang hỗ trợ: https://p.8biz.net/gx-extension
