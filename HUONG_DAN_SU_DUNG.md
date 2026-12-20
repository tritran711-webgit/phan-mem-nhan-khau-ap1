# HƯỚNG DẪN SỬ DỤNG PHẦN MỀM QUẢN LÝ NHÂN KHẨU (WINDOWS 11 LOCAL)

Phần mềm Quản lý Nhân khẩu được thiết kế chạy cục bộ (local) trên Windows 11, thao tác trực tiếp trên file dữ liệu Excel hiện có mà không cần Internet, không cần máy chủ, không cần đăng nhập.

---

## 🚀 1. CÁCH KHỞI ĐỘNG PHẦN MỀM

Bạn có 2 cách chạy phần mềm:

### Cách 1: Chạy file .EXE độc lập (Khuyên dùng)
- Mở thư mục: `D:\0.AI\2.PHAN MEM NHAN KHAU\dist\`
- Nhấp đôi chuột vào file `PhanMemNhanKhau.exe` để mở ứng dụng ngay mà không cần cài đặt Python.

### Cách 2: Chạy trực tiếp từ Source Code Python
- Mở PowerShell / Command Prompt tại thư mục `D:\0.AI\2.PHAN MEM NHAN KHAU\`
- Chạy lệnh:
  ```cmd
  python main.py
  ```

---

## 💻 2. CÁCH SỬ DỤNG CÁC CHỨC NĂNG CHÍNH

### A. Chọn và Nạp File Excel Dữ Liệu
1. Nhấp nút `[ 📁 CHỌN FILE EXCEL ]` ở góc trên bên trái.
2. Chọn file Excel dữ liệu (mặc định mở file `NhanKhau_ AP1 (16-9).xlsx`).
3. Phần mềm lập tức nạp 4,076 nhân khẩu và hiển thị 4 thẻ thống kê ở góc trên:
   - **TỔNG NHÂN KHẨU**
   - **TỔNG SỐ HỘ** (Tự động nhóm theo địa chỉ chuẩn hóa)
   - **SỐ NAM**
   - **SỐ NỮ**
4. Phần mềm tự động **ghi nhớ file Excel sử dụng gần nhất** cho các lần mở sau.

---

### B. Tìm Kiếm & Lọc Dữ Liệu
- **Ô tìm kiếm**: Nhập Họ tên (có thể nhập 1 phần tên, ví dụ: `NGUYỄN VĂN`), Số CCCD, hoặc Địa chỉ. Bảng dữ liệu sẽ tự động lọc theo thời gian thực.
- **Bộ lọc Ấp**: Chọn một Ấp cụ thể (ví dụ: `Ấp Bến Cỏ`, `Ấp Bến Cỏ 2`, `Ấp Phú Bình`...).
- **Bộ lọc Giới tính**: Chọn `Nam` hoặc `Nữ`.
- **Số liệu Thống kê**: Tự động nhảy số liệu Nam/Nữ/Số hộ tương ứng chính xác với kết quả đang lọc.
- **Nút [ 🔄 LÀM MỚI ]**: Nạp lại dữ liệu trực tiếp từ file Excel gốc.

---

### C. Xem Thành Viên Cùng Hộ Gia Đình
- Nhấp chọn 1 dòng nhân khẩu bất kỳ trong bảng danh sách.
- Khu vực **THÀNH VIÊN CÙNG HỘ GIA ĐÌNH** bên dưới lập tức hiển thị tiêu đề `HỘ: <Địa chỉ>` và liệt kê danh sách toàn bộ các thành viên sống cùng địa chỉ đó (Họ tên, Giới tính, Ngày sinh, CCCD).

---

### D. Thêm Nhân Khẩu Mới
1. Nhấp nút `[ ➕ THÊM NHÂN KHẨU ]`.
2. Nhập thông tin nhân khẩu:
   - **Họ và tên** (Bắt buộc)
   - **Ngày sinh** (Định dạng: `DD/MM/YYYY`)
   - **Giới tính** (Nam / Nữ)
   - **Số CCCD/CMND** (Bắt buộc - Tự động bảo toàn các số `0` ở đầu)
   - **Địa chỉ cư trú** (Bắt buộc): **Có tính năng Gợi ý tự động (Autocomplete)**. Khi bắt đầu gõ (ví dụ `43 Nguyễn`), danh sách gợi ý các địa chỉ có sẵn trong file Excel sẽ hiện ra bên dưới để bạn chọn nhanh, tránh gõ sai chính tả.
   - **Ấp**, **Loại cư trú**, **Trạng thái khám**, **Đối tượng / Ghi chú**...
3. Nhấp `[ LƯU DỮ LIỆU ]`.
   - Hệ thống tự động tạo 1 file sao lưu backup dạng `<TênFile>_backup_YYYYMMDD_HHMMSS.xlsx`.
   - Ghi nhân khẩu mới vào dòng tiếp theo của Sheet1 trong file Excel gốc.
   - Cập nhật lại giao diện và danh sách hiển thị ngay lập tức.

---

### E. Sửa Thông Tin Nhân Khẩu
1. Chọn 1 nhân khẩu trong bảng danh sách.
2. Nhấp nút `[ ✏️ SỬA NHÂN KHẨU ]` (hoặc nhấp đôi chuột vào dòng nhân khẩu đó).
3. Chỉnh sửa các trường thông tin cần thiết.
4. Nhấp `[ LƯU DỮ LIỆU ]`. Phần mềm sẽ tạo bản sao lưu backup và cập nhật đúng dòng tương ứng trong file Excel gốc mà không làm xáo trộn các cột khác hay tạo bản ghi mới.

---

## 🛡️ 3. CƠ CHẾ AN TOÀN DỮ LIỆU & BẢO TRÌ

1. **Bảo tồn File Excel Gốc**: Phần mềm ghi trực tiếp vào file Excel hiện có, bảo toàn thứ tự dòng gốc và 100% 13 cột dữ liệu.
2. **Tự động Backup**: Mỗi khi thực hiện Thêm hoặc Sửa, hệ thống tự động tạo file backup ví dụ `NhanKhau_ AP1 (16-9)_backup_20260920_153000.xlsx` ngay trong thư mục chứa file Excel để dự phòng an toàn tuyệt đối.
3. **Cảnh báo khi Khóa File**: Nếu file Excel đang mở trong phần mềm Microsoft Excel, ứng dụng sẽ cảnh báo và yêu cầu bạn ĐÓNG FILE EXCEL trước khi lưu để tránh xung đột file.
