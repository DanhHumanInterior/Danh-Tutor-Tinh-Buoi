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
- `app.js` — Logic định vị GPS, ghép lớp theo vị trí + lịch dạy, tính học phí, tự động đồng bộ Google Sheets và tự kiểm tra cập nhật.
- `sw.js` & `manifest.json` — Service Worker (chiến lược Network-First) và PWA manifest giúp cài app ra màn hình chính điện thoại và luôn nhận bản mới nhất khi có mạng.
- `version.json` — Tệp khai báo phiên bản để trình duyệt/điện thoại tự phát hiện bản cập nhật mới sau khi GitHub Pages deploy.
- `google-apps-script/Code.gs` — Mã Apps Script gắn vào Google Sheet trên tài khoản `danhxaynha@gmail.com`.

## Tự động đồng bộ dữ liệu & Tự động cập nhật app

1. **Tự động đồng bộ Google Sheet:**
   - Tự động lưu ngay lên Google Sheet khi thêm/sửa/xoá lớp và khi bấm chấm buổi.
   - Nếu đang mất mạng, thao tác được xếp hàng đợi trên máy và **tự động đẩy lên ngay khi có mạng trở lại**.
   - Tự động kéo dữ liệu mới nhất khi mở app, khi chuyển quay lại tab/app trên điện thoại, và định kỳ mỗi 60 giây.
2. **Tự động cập nhật khi cải tiến app:**
   - Khi bạn chỉnh sửa code và đẩy (commit/push) lên nhánh `main` của GitHub, **GitHub Pages** tự động build và phát hành bản mới trong ~30–40 giây.
   - Nếu bạn tăng số phiên bản trong `version.json` và `APP_VERSION` trong `app.js` (cùng `CACHE_NAME` trong `sw.js`), điện thoại/trình duyệt của bạn sẽ tự kiểm tra `version.json` (không cache), tự xoá cache cũ và cập nhật lên phiên bản mới nhất.

## Kết nối với Google Sheet (`danhxaynha@gmail.com`)

1. Mở Google Sheet **Danh Tutor Tính Buổi** trên tài khoản `danhxaynha@gmail.com`.
2. Chọn **Tiện ích mở rộng (Extensions) → Apps Script**.
3. Dán nội dung file `google-apps-script/Code.gs` vào và Lưu.
4. Chọn **Triển khai (Deploy) → Tùy chọn triển khai mới → Ứng dụng web**:
   - Thực thi với tư cách: **Tôi (`danhxaynha@gmail.com`)**
   - Ai có quyền truy cập: **Bất kỳ ai (Anyone)**
5. Sao chép URL Web App và dán vào biểu tượng Cài đặt trên web app.
