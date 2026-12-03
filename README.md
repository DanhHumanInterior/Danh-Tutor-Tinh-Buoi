# Danh Tutor Tính Buổi

Ứng dụng web chấm buổi dạy gia sư đơn giản, tối ưu cho điện thoại khi đến nhà phụ huynh:

- **Tự động định vị GPS** khi mở web và gợi ý đúng lớp đang dạy (kết hợp khoảng cách GPS + lịch dạy trong tuần để tránh nhầm buổi).
- **Chấm buổi 1 chạm**: tự động lưu vị trí (`lat, lng`, link Google Maps, khoảng cách tới nhà phụ huynh), ngày giờ, học phí và ghi chú.
- **Quản lý lớp học & học phí**: nhập tên lớp, học sinh/phụ huynh, học phí/buổi, lịch dạy từng thứ trong tuần và vị trí (lấy GPS trực tiếp hoặc dán link Google Maps).
- **Tổng kết tháng & Xuất CSV**: thống kê số buổi và tổng học phí theo từng lớp trong tháng.
- **Lưu trữ trên Google Drive (`danhxaynha@gmail.com`)**: đồng bộ trực tiếp với Google Sheet thông qua Google Apps Script (`google-apps-script/Code.gs`), kèm bộ nhớ tạm offline trên trình duyệt.
- **Giao diện thân thiện**: sử dụng font **Nunito** và **Be Vietnam Pro**.

## Cấu trúc dự án

- `index.html` — Giao diện chính (Chấm buổi, Lớp & Lịch dạy, Lịch sử & Học phí, Cài đặt kết nối).
- `styles.css` — Giao diện responsive mobile-first.
- `app.js` — Logic định vị GPS, ghép lớp theo vị trí + lịch dạy, tính học phí và đồng bộ Google Sheets.
- `google-apps-script/Code.gs` — Mã Apps Script gắn vào Google Sheet trên tài khoản `danhxaynha@gmail.com`.

## Kết nối với Google Sheet (`danhxaynha@gmail.com`)

1. Mở Google Sheet **Danh Tutor Tính Buổi** trên tài khoản `danhxaynha@gmail.com`.
2. Chọn **Tiện ích mở rộng (Extensions) → Apps Script**.
3. Dán nội dung file `google-apps-script/Code.gs` vào và Lưu.
4. Chọn **Triển khai (Deploy) → Tùy chọn triển khai mới → Ứng dụng web**:
   - Thực thi với tư cách: **Tôi (`danhxaynha@gmail.com`)**
   - Ai có quyền truy cập: **Bất kỳ ai (Anyone)**
5. Sao chép URL Web App và dán vào biểu tượng Cài đặt trên web app.
