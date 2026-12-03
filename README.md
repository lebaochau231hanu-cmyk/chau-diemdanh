# Châu's Điểm Danh

Web điểm danh học sinh. *Designed by Le Bao Chau.*

Link web (sau khi bật GitHub Pages): https://lebaochau231hanu-cmyk.github.io/chau-diemdanh/

- `index.html`: toàn bộ web
  - **Điểm danh**: chọn lớp, ngày; đánh dấu Có / Muộn / P (vắng có phép) / K (vắng không phép), ghi chú
  - **Lịch sử**: bảng theo tháng, tổng số buổi, xuất Excel (CSV)
  - **Lớp & học sinh**: thêm lớp, dán danh sách tên, sắp xếp, sao lưu / khôi phục (file .json), mở Google Sheet
- `apps-script.gs`: đoạn code dán vào Google Sheet để web lưu điểm danh vào đó

Khi đã nối Google Sheet: mọi lần điểm danh được ghi vào Google Sheet, mở web trên máy nào cũng thấy kết quả cũ.
Mất mạng vẫn điểm danh được, web tự gửi lại khi có mạng. Chưa nối thì web chỉ lưu trong trình duyệt của máy đang dùng.

## Cài đặt lần đầu

### 1. Tạo Google Sheet và dán code
1. Vào https://sheets.new tạo Google Sheet mới, đặt tên ví dụ **Điểm danh**.
2. Menu **Tiện ích mở rộng → Apps Script**. Xoá hết code có sẵn, dán toàn bộ nội dung file `apps-script.gs`, bấm **Lưu** (biểu tượng đĩa).
   - Muốn có mật khẩu (chỉ ai biết mới điểm danh/xem được): điền vào dòng `var PASSWORD = '';`, ví dụ `var PASSWORD = 'lop6a1';`
3. Bấm **Triển khai → Tùy chọn triển khai mới**. Ở "Chọn loại" (bánh răng) chọn **Ứng dụng web**.
   - Thực thi với tư cách: **Tôi**
   - Người có quyền truy cập: **Bất kỳ ai**
4. Bấm **Triển khai**, cấp quyền cho tài khoản Google (nếu hiện "Google chưa xác minh ứng dụng này" thì bấm *Nâng cao → Đi tới … (không an toàn)*, vì đây là code của chính bạn).
5. Copy **URL ứng dụng web** (dạng `https://script.google.com/macros/s/…/exec`).

### 2. Dán URL vào web
Mở `index.html`, tìm dòng `const SHEET_URL = '';` và dán URL vào giữa hai dấu `''`.

### 3. Bật GitHub Pages
Repo **Settings → Pages** → *Source*: **Deploy from a branch** → Branch: **main**, thư mục **/ (root)** → **Save**.
Đợi 1–2 phút, web có ở link phía trên.

## Xem trên Excel
Trong Google Sheet có 3 trang: **Điểm danh** (mỗi dòng là 1 học sinh trong 1 ngày), **Học sinh**, **Lớp**.
Muốn file Excel: **Tệp → Tải xuống → Microsoft Excel (.xlsx)**. Hoặc dùng nút "Xuất Excel" ở mục Lịch sử trên web để có bảng tổng hợp theo tháng.

Lưu ý: đừng sửa các cột *Mã lớp*, *Mã HS* trong Google Sheet. Muốn sửa tên lớp/học sinh thì sửa trên web.

## Khi sửa `apps-script.gs`
Sau khi dán code mới: **Triển khai → Quản lý các lượt triển khai → ✏️ → Phiên bản: Phiên bản mới → Triển khai**. URL giữ nguyên.
