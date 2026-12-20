/**
 * DỮ LIỆU MẪU GIẢ LẬP 100% (MOCK DATA) CHO MODULE 1
 * Lưu ý bảo mật: Toàn bộ họ tên, CCCD, BHYT, địa chỉ dưới đây là GIẢ LẬP
 * để kiểm thử giao diện, tuyệt đối không chứa dữ liệu công dân thật.
 */

export const OFFICIAL_HAMLETS = ["Bến Cỏ", "Bến Cỏ 2", "Phú Bình"];

export const MARK_SECTIONS = [
  { code: "1", label: "Ô 1: Trẻ mới sinh", short: "Trẻ sinh", color: "emerald" },
  { code: "2", label: "Ô 2: Người chết", short: "Người chết", color: "rose" },
  { code: "3", label: "Ô 3: Chuyển đến", short: "Chuyển đến", color: "sky" },
  { code: "4", label: "Ô 4: Chuyển đi", short: "Chuyển đi", color: "gold" },
  { code: "5", label: "Ô 5: Thay đổi TT cơ bản", short: "Thay đổi TT", color: "blue" },
  { code: "6.1", label: "Ô 6: Mới sử dụng BPTT", short: "Mới BPTT", color: "emerald" },
  { code: "7.1", label: "Ô 7: Thôi sử dụng BPTT", short: "Thôi BPTT", color: "slate" },
  { code: "8", label: "Ô 8: Sự kiện thai sản", short: "Thai sản", color: "rose" }
];

export const DEMO_ACCOUNTS = {
  admin: {
    id: "admin-ap1",
    name: "Trần Văn Trí",
    initials: "VT",
    role: "admin",
    roleLabel: "Quản trị viên Ấp 1",
    scopeHamlet: null, // Xem toàn bộ Ấp 1
    email: "admin.ap1@phuhoadong.demo"
  },
  ctv: {
    id: "ctv-to1",
    name: "Nguyễn Thị Lan",
    initials: "TL",
    role: "ctv",
    roleLabel: "CTV Y tế — Ấp Bến Cỏ",
    scopeHamlet: "Bến Cỏ", // Minh họa phân quyền RLS chỉ xem đúng khu vực được giao
    email: "ctv.benco@phuhoadong.demo"
  }
};

export const INITIAL_MOCK_CITIZENS = [
  // Hộ 1 — Bến Cỏ
  {
    id: 1, maHo: "AP1-0001", hoTen: "NGUYỄN VĂN MINH", quanHe: "Chủ hộ",
    ngaySinh: "14/05/1978", gioiTinh: "Nam", cccd: "079078012345",
    diaChi: "45/2 Đường Nguyễn Thị Rành", ap: "Bến Cỏ", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 1 - Cô Lan", sdt: "0903112233", bhyt: "GD4790123456789",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: ["5"], ghiChu: "Cập nhật số nhà mới"
  },
  {
    id: 2, maHo: "AP1-0001", hoTen: "TRẦN THỊ HỒNG", quanHe: "Vợ",
    ngaySinh: "22/08/1981", gioiTinh: "Nữ", cccd: "079181054321",
    diaChi: "45/2 Đường Nguyễn Thị Rành", ap: "Bến Cỏ", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 1 - Cô Lan", sdt: "0908445566", bhyt: "GD4790987654321",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: ["6.1"], ghiChu: "BPTT: Đặt vòng"
  },
  {
    id: 3, maHo: "AP1-0001", hoTen: "NGUYỄN MINH KHÔI", quanHe: "Con",
    ngaySinh: "10/03/2008", gioiTinh: "Nam", cccd: "079208001122",
    diaChi: "45/2 Đường Nguyễn Thị Rành", ap: "Bến Cỏ", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 1 - Cô Lan", sdt: "", bhyt: "HS4790011223344",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Chưa kết hôn",
    marks: [], ghiChu: "Học sinh THPT"
  },
  {
    id: 4, maHo: "AP1-0001", hoTen: "NGUYỄN NGỌC AN", quanHe: "Con",
    ngaySinh: "05/11/2015", gioiTinh: "Nữ", cccd: "",
    diaChi: "45/2 Đường Nguyễn Thị Rành", ap: "Bến Cỏ", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 1 - Cô Lan", sdt: "", bhyt: "HS4790011229988",
    danToc: "Kinh", tdvh: "CS", tinhTrangHonNhan: "Chưa kết hôn",
    marks: [], ghiChu: ""
  },

  // Hộ 2 — Bến Cỏ
  {
    id: 5, maHo: "AP1-0002", hoTen: "PHẠM QUỐC HÙNG", quanHe: "Chủ hộ",
    ngaySinh: "02/02/1972", gioiTinh: "Nam", cccd: "079072066778",
    diaChi: "88/4 Hẻm Cây Xoài", ap: "Bến Cỏ", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 1 - Cô Lan", sdt: "0913778899", bhyt: "GD4790667788990",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: [], ghiChu: ""
  },
  {
    id: 6, maHo: "AP1-0002", hoTen: "LÊ THỊ KIM OANH", quanHe: "Vợ",
    ngaySinh: "17/09/1975", gioiTinh: "Nữ", cccd: "079175044556",
    diaChi: "88/4 Hẻm Cây Xoài", ap: "Bến Cỏ", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 1 - Cô Lan", sdt: "0918223344", bhyt: "GD4790445566778",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: [], ghiChu: ""
  },
  {
    id: 7, maHo: "AP1-0002", hoTen: "PHẠM VĂN TÀI", quanHe: "Cha - Mẹ",
    ngaySinh: "12/06/1946", gioiTinh: "Nam", cccd: "079046009988",
    diaChi: "88/4 Hẻm Cây Xoài", ap: "Bến Cỏ", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 1 - Cô Lan", sdt: "", bhyt: "HT3790099887766",
    danToc: "Kinh", tdvh: "TH", tinhTrangHonNhan: "Góa",
    marks: [], ghiChu: "Người cao tuổi trên 80"
  },

  // Hộ 3 — Bến Cỏ 2
  {
    id: 8, maHo: "AP1-0015", hoTen: "LÊ HOÀNG NAM", quanHe: "Chủ hộ",
    ngaySinh: "03/11/1965", gioiTinh: "Nam", cccd: "079065088776",
    diaChi: "112 Tỉnh Lộ 15", ap: "Bến Cỏ 2", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 2 - Chú Tư", sdt: "0982123456", bhyt: "GD4790555666777",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: [], ghiChu: ""
  },
  {
    id: 9, maHo: "AP1-0015", hoTen: "PHẠM THỊ MAI", quanHe: "Vợ",
    ngaySinh: "19/04/1968", gioiTinh: "Nữ", cccd: "079168033221",
    diaChi: "112 Tỉnh Lộ 15", ap: "Bến Cỏ 2", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 2 - Chú Tư", sdt: "0982654321", bhyt: "GD4790444333222",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: [], ghiChu: ""
  },
  {
    id: 10, maHo: "AP1-0015", hoTen: "LÊ HOÀNG PHÚC", quanHe: "Con",
    ngaySinh: "28/07/1995", gioiTinh: "Nam", cccd: "079095011223",
    diaChi: "112 Tỉnh Lộ 15", ap: "Bến Cỏ 2", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 2 - Chú Tư", sdt: "0937998811", bhyt: "DN4790112233445",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: [], ghiChu: ""
  },
  {
    id: 11, maHo: "AP1-0015", hoTen: "ĐẶNG THỊ NGỌC HIỀN", quanHe: "Dâu",
    ngaySinh: "11/10/1997", gioiTinh: "Nữ", cccd: "079197077441",
    diaChi: "112 Tỉnh Lộ 15", ap: "Bến Cỏ 2", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 2 - Chú Tư", sdt: "0937445511", bhyt: "DN4790774411223",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: ["8"], ghiChu: "Mang thai lần 1"
  },

  // Hộ 4 — Bến Cỏ 2 (Nhà trọ)
  {
    id: 12, maHo: "AP1-0029", hoTen: "BÙI QUANG VINH", quanHe: "Chủ hộ",
    ngaySinh: "16/01/1991", gioiTinh: "Nam", cccd: "080091022334",
    diaChi: "Nhà trọ Ánh Dương - Phòng 04", ap: "Bến Cỏ 2", loaiCuTru: "Tạm trú",
    ctvYt: "Tổ 2 - Chú Tư", sdt: "0975334455", bhyt: "DN4790223344556",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: ["3"], ghiChu: "Chuyển đến từ Tây Ninh"
  },
  {
    id: 13, maHo: "AP1-0029", hoTen: "NGUYỄN THỊ BÍCH NGỌC", quanHe: "Vợ",
    ngaySinh: "09/12/1993", gioiTinh: "Nữ", cccd: "080193055667",
    diaChi: "Nhà trọ Ánh Dương - Phòng 04", ap: "Bến Cỏ 2", loaiCuTru: "Tạm trú",
    ctvYt: "Tổ 2 - Chú Tư", sdt: "0975667788", bhyt: "DN4790556677889",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: ["3", "6.1"], ghiChu: "Thuốc uống tránh thai"
  },

  // Hộ 5 — Phú Bình (Nhà trọ có trẻ mới sinh)
  {
    id: 14, maHo: "AP1-0041", hoTen: "VÕ THỊ THANH TRÚC", quanHe: "Chủ hộ",
    ngaySinh: "27/09/1994", gioiTinh: "Nữ", cccd: "079194099887",
    diaChi: "Nhà trọ Số 8 - Hẻm 14", ap: "Phú Bình", loaiCuTru: "Tạm trú",
    ctvYt: "Tổ 3 - Chị Hạnh", sdt: "0966889900", bhyt: "DN4790111999888",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: ["8"], ghiChu: "Sinh con thứ 1 tại BV Củ Chi"
  },
  {
    id: 15, maHo: "AP1-0041", hoTen: "VÕ GIA BẢO", quanHe: "Con",
    ngaySinh: "15/09/2026", gioiTinh: "Nam", cccd: "",
    diaChi: "Nhà trọ Số 8 - Hẻm 14", ap: "Phú Bình", loaiCuTru: "Tạm trú",
    ctvYt: "Tổ 3 - Chị Hạnh", sdt: "", bhyt: "TE1790001234567",
    danToc: "Kinh", tdvh: "", tinhTrangHonNhan: "Chưa kết hôn",
    marks: ["1"], ghiChu: "Trẻ mới sinh tháng 09/2026"
  },

  // Hộ 6 — Phú Bình
  {
    id: 16, maHo: "AP1-0048", hoTen: "HUỲNH TẤN PHÁT", quanHe: "Chủ hộ",
    ngaySinh: "08/01/1989", gioiTinh: "Nam", cccd: "079089077665",
    diaChi: "78 Đường Cây Bài", ap: "Phú Bình", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 3 - Chị Hạnh", sdt: "0909556677", bhyt: "GD4790777888999",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: [], ghiChu: ""
  },
  {
    id: 17, maHo: "AP1-0048", hoTen: "ĐỖ THỊ THÚY VY", quanHe: "Vợ",
    ngaySinh: "24/05/1991", gioiTinh: "Nữ", cccd: "079191088990",
    diaChi: "78 Đường Cây Bài", ap: "Phú Bình", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 3 - Chị Hạnh", sdt: "0909887766", bhyt: "GD4790888999000",
    danToc: "Kinh", tdvh: "PT", tinhTrangHonNhan: "Có vợ/chồng",
    marks: ["7.1"], ghiChu: "Thôi dùng BPTT chuẩn bị sinh con thứ 2"
  },
  {
    id: 18, maHo: "AP1-0048", hoTen: "HUỲNH NGỌC HÂN", quanHe: "Con",
    ngaySinh: "14/02/2021", gioiTinh: "Nữ", cccd: "",
    diaChi: "78 Đường Cây Bài", ap: "Phú Bình", loaiCuTru: "Thường trú",
    ctvYt: "Tổ 3 - Chị Hạnh", sdt: "", bhyt: "TE1790055443322",
    danToc: "Kinh", tdvh: "", tinhTrangHonNhan: "Chưa kết hôn",
    marks: [], ghiChu: "Mầm non Phú Hòa Đông"
  }
];
