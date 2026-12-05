# Ms. Chau English Lab · Attendance

Web điểm danh học sinh (giao diện tiếng Anh). *Designed by Le Bao Chau.*

Link web (sau khi bật GitHub Pages): https://lebaochau231hanu-cmyk.github.io/chau-diemdanh/

- `index.html`: toàn bộ web
  - **Take attendance**: chọn lớp, ngày; đánh dấu Present / Excused / Unexcused, ghi chú, rồi bấm **Save** để lưu vào Google Sheet. Ngày đã lưu sẽ khoá lại, bấm **Edit** để sửa
  - **History**: bảng theo tháng có số thứ tự; nút **Summary** ra bảng tổng hợp (ngày × học sinh, dòng tổng mỗi tháng), tải về dạng ảnh để gửi phụ huynh, tổng số buổi, bấm **Edit** để sửa ngay trong bảng, xuất Excel (CSV)
  - **Classes & students**: thêm lớp, dán danh sách tên, sắp xếp, sao lưu / khôi phục (file .json), mở Google Sheet
- `apps-script.gs`: đoạn code dán vào Google Sheet để web lưu điểm danh vào đó

Khi đã nối Google Sheet: mỗi lần bấm Save, điểm danh được ghi vào Google Sheet (lớp và học sinh thì lưu ngay), mở web trên máy nào cũng thấy kết quả cũ.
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
Trong Google Sheet có 3 trang: **Attendance** (mỗi dòng là 1 học sinh trong 1 ngày), **Students**, **Classes**.
Muốn file Excel: **Tệp → Tải xuống → Microsoft Excel (.xlsx)**. Hoặc dùng nút "Export (Excel)" ở mục History trên web để có bảng tổng hợp theo tháng.

Lớp và học sinh được nhận diện theo tên (không có cột mã). Muốn đổi tên lớp/học sinh thì đổi trên web để web cập nhật luôn các dòng điểm danh cũ. Hai học sinh trùng tên trong cùng lớp thì thêm chữ cái để phân biệt, ví dụ "Nguyen Van An B".

## Khi sửa `apps-script.gs`
Sau khi dán code mới: **Triển khai → Quản lý các lượt triển khai → ✏️ → Phiên bản: Phiên bản mới → Triển khai**. URL giữ nguyên.

## Đăng nhập
Tên đăng nhập và mật khẩu đặt trong Apps Script (dòng `var USERNAME` và `var PASSWORD`), **không** để trong `index.html` vì code web công khai. Google Sheet kiểm tra tài khoản ở mỗi lần đọc/ghi, nên người không có mật khẩu không xem hay sửa được dữ liệu. Đổi mật khẩu: sửa 2 dòng đó trong Apps Script rồi triển khai *Phiên bản mới*.
