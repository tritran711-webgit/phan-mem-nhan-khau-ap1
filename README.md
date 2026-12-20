# Phần Mềm Quản Lý Nhân Khẩu Ấp 1 — Xã Phú Hòa Đông

Hệ thống quản lý nhân khẩu, hộ gia đình, phiếu thu tin hàng tháng (Ô 1–8) và báo cáo tổng hợp **15 chỉ tiêu** gồm:
- **Phiên bản Web / Mobile App (PWA)** tại thư mục `web/` — triển khai online qua **GitHub Private + Vercel + Supabase**, hỗ trợ ghim biểu tượng ra màn hình chính điện thoại (iPhone / Android) mở toàn màn hình như ứng dụng thật.
- **Phiên bản Desktop Windows (Python Tkinter)** tại thư mục gốc (`main.py`, `excel_handler.py`, ...).

> **BẢO MẬT DỮ LIỆU CÔNG DÂN:**
> Kho mã nguồn này **TUYỆT ĐỐI KHÔNG chứa dữ liệu công dân thật**. File `.gitignore` đã chặn toàn bộ `1.Data/`, `*.xlsx`, `*.xlsm`, `*.pdf`, `*.db`, `config.json`, `*phieu_thu_tin.json`, `.env`, `QUAN_LY_TAI_CHINH/`.

## Các Tính Năng Đã Hoàn Thiện (Module 1 → Module 5)
1. **Module 1 — Giao diện Web & PWA (Chính Quyền Số)**: Tối ưu cho cả máy tính (Sidebar trái + Drawer hộ) và điện thoại (Bottom Tab + Thẻ nhân khẩu), hiển thị đầy đủ CCCD/BHYT/SĐT sau khi đăng nhập.
2. **Module 2 — Tra cứu, Lọc đa chiều & CRUD**: Tìm có/không dấu, lọc theo Ấp / Cư trú (7 nhóm) / Giới tính / CTV Y tế / Nhóm tuổi / Khoảng tuổi / Ngày sinh / Ẩn người đã mất, tích chọn nhiều dòng, phân trang `50/100/200`, gợi ý địa chỉ tự động, tự tính TĐVH, xác nhận xóa.
3. **Module 3 — Đọc/Xuất Excel gốc & Báo cáo 15 chỉ tiêu**: Nạp file Excel gốc ngay trên trình duyệt (SheetJS cục bộ, bảo toàn số `0` đầu CCCD & ngày `DD/MM/YYYY`), xuất danh sách tùy chọn cột (`.xlsx`/PDF), xuất file chuẩn gốc mở lại trên bản Desktop, và **Bảng tổng hợp 16 cột (`A..P`)**.
4. **Module 4 — Phiếu thu tin (Ô 1–8) & PDF A0/CTV, P0/CTV**: Ràng buộc hợp lệ theo tuổi/giới tính, hỗ trợ 5 giai đoạn BPTT mới (`6.1–6.5`) & 3 giai đoạn thôi (`7.1–7.3`), tự tính lưới BPTT 5 năm × 12 tháng, xem & in PDF A4 ngang chuẩn Thông tư 01/2022/TT-BYT.
5. **Module 5 — Mã hóa AES-256-GCM & Cloud Supabase**:
   - Sao lưu / khôi phục tệp mã hóa `.nkenc` (`PBKDF2-SHA256`, 250.000 vòng) trực tiếp trên trình duyệt.
   - Đăng nhập Supabase Auth (tắt tự đăng ký công khai), phân quyền **RLS (`admin` / `ctv` / `viewer`)**, lưu bản mã hóa trên bảng `encrypted_vaults` và ghi nhật ký `audit_logs`.

## Chạy Thử Cục Bộ (Local)
```powershell
python -m http.server 8088 --directory web --bind 127.0.0.1
```
Mở trình duyệt tại: `http://127.0.0.1:8088`

## Triển Khai Online Miễn Phí 100% Bằng GitHub Pages
- Đã tích hợp sẵn workflow `.github/workflows/deploy-pages.yml` tự động xuất bản thư mục `web/` (kèm `web/.nojekyll`).
1. Đẩy nhánh `main` lên GitHub (`Push origin` trên GitHub Desktop).
2. Trên trang repo GitHub → **Settings** → **Danger Zone** → **Change repository visibility → Public** *(an toàn vì repo chỉ chứa mã nguồn & 18 hồ sơ giả lập, không có dữ liệu công dân thật)*.
3. Vẫn trong **Settings → Pages** → ở mục *Source* chọn **GitHub Actions** → đợi ~30 giây.
4. Đường dẫn online chính thức (có HTTPS): `https://tritran711-webgit.github.io/phan-mem-nhan-khau-ap1/`
5. **Cài biểu tượng App trên điện thoại**: Mở đường dẫn trên bằng **Safari (iPhone)** chọn *Chia sẻ → Thêm vào MH chính*, hoặc **Chrome (Android)** chọn *⋮ → Cài đặt ứng dụng*.
6. **Đồng bộ nhiều người (tùy chọn, miễn phí)**: Tạo project miễn phí tại https://supabase.com → tắt *Allow new users to sign up* → chạy file `web/supabase/schema.sql` trong SQL Editor → tạo tài khoản Admin → nhập `Supabase URL` & `Anon Key` ngay trong app (không commit khóa bí mật lên GitHub).

*(Dự phòng nếu muốn giữ kho ở chế độ Private: dùng **Vercel Hobby** hoặc **Cloudflare Pages** miễn phí — file `vercel.json` đã cấu hình sẵn `outputDirectory: "web"`.)*
