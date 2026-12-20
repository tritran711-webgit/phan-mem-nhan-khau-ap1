/**
 * Hàm tiện ích nghiệp vụ Nhân khẩu (chuẩn hóa từ excel_handler.py)
 */

export function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

/** Bỏ dấu tiếng Việt để tìm kiếm nhanh không phân biệt hoa/thường và dấu */
export function normalizeVN(str) {
  return String(str ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d")
    .replace(/Đ/g, "D")
    .toLowerCase()
    .trim();
}

/** Chuẩn hóa địa chỉ để gom nhóm hộ gia đình */
export function normalizeAddress(addr) {
  return String(addr ?? "").trim().replace(/\s+/g, " ").toUpperCase();
}

/** Chuyển DD/MM/YYYY, YYYY-MM-DD, DD-MM-YYYY hoặc Date thành Date local (00:00:00) */
export function parseDob(dobStr) {
  if (!dobStr) return null;
  if (dobStr instanceof Date && !Number.isNaN(dobStr.getTime())) {
    return new Date(dobStr.getFullYear(), dobStr.getMonth(), dobStr.getDate());
  }
  const s = String(dobStr).trim();
  if (!s) return null;
  let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (m) {
    let year = Number(m[3]);
    if (year < 100) year += year >= 30 ? 1900 : 2000;
    const d = new Date(year, Number(m[2]) - 1, Number(m[1]));
    return Number.isNaN(d.getTime()) ? null : d;
  }
  m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m) {
    const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    return Number.isNaN(d.getTime()) ? null : d;
  }
  const y = s.match(/\b(19\d\d|20\d\d)\b/);
  if (y) return new Date(Number(y[1]), 0, 1);
  return null;
}

/** Phân tích ô ngày do người dùng nhập lọc (chỉ chấp nhận ngày đầy đủ DD/MM/YYYY, YYYY-MM-DD, DD-MM-YYYY) */
export function parseUserDateInput(dateStr) {
  if (!dateStr || !String(dateStr).trim()) return null;
  const s = String(dateStr).trim();
  let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (m) {
    const day = Number(m[1]);
    const month = Number(m[2]);
    let year = Number(m[3]);
    if (year < 100) year += year >= 30 ? 1900 : 2000;
    const d = new Date(year, month - 1, day);
    if (d.getFullYear() === year && d.getMonth() === month - 1 && d.getDate() === day) {
      return d;
    }
    return null;
  }
  m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
  if (m) {
    const year = Number(m[1]);
    const month = Number(m[2]);
    const day = Number(m[3]);
    const d = new Date(year, month - 1, day);
    if (d.getFullYear() === year && d.getMonth() === month - 1 && d.getDate() === day) {
      return d;
    }
  }
  return null;
}

/** Chuyển Date / chuỗi ISO / chuỗi ngày thành DD/MM/YYYY để hiển thị chuẩn Việt Nam */
export function formatDateDDMMYYYY(val) {
  if (val === null || val === undefined || val === "") return "";
  const pad = (n) => String(n).padStart(2, "0");
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return `${pad(val.getDate())}/${pad(val.getMonth() + 1)}/${val.getFullYear()}`;
  }
  const s = String(val).trim();
  if (!s) return "";
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (iso) {
    return `${pad(iso[3])}/${pad(iso[2])}/${iso[1]}`;
  }
  return s;
}

/** Tính tuổi nguyên theo ngày hiện tại */
export function calculateAge(dobStr) {
  const dob = parseDob(dobStr);
  if (!dob) return null;
  const today = new Date();
  let age = today.getFullYear() - dob.getFullYear();
  const mDiff = today.getMonth() - dob.getMonth();
  if (mDiff < 0 || (mDiff === 0 && today.getDate() < dob.getDate())) {
    age--;
  }
  return Math.max(0, age);
}

/**
 * Tự động tính Trình độ văn hóa (TĐVH) khớp 100% calculate_tdvh() trong excel_handler.py:
 * - < 6 tuổi: ""
 * - 6..10 tuổi: "TH"
 * - 11..14 tuổi: "CS"
 * - >= 15 tuổi: "PT"
 */
export function calculateTdvh(dobStr, refYear = null) {
  const dob = parseDob(dobStr);
  if (!dob) return "";
  const year = Number(refYear || new Date().getFullYear());
  const ageByYear = year - dob.getFullYear();
  if (ageByYear < 6) return "";
  if (ageByYear <= 10) return "TH";
  if (ageByYear <= 14) return "CS";
  return "PT";
}

/**
 * Thứ tự ưu tiên sắp xếp thành viên trong Hộ gia đình
 * (khớp 100% get_relationship_priority trong excel_handler.py)
 */
export function getRelationshipPriority(quanHe) {
  const qh = normalizeVN(quanHe);
  if (!qh) return 12;
  if (qh.includes("chu ho")) return 0;
  if (qh.includes("vo")) return 1;
  if (qh.includes("chong")) return 2;
  if (qh.includes("dau")) return 4;
  if (qh.includes("re")) return 5;
  if (qh.includes("con")) return 3;
  if (qh.includes("chau noi")) return 6;
  if (qh.includes("chau ngoai")) return 7;
  if (qh.includes("cha") || qh.includes("me")) return 8;
  if (qh.includes("anh")) return 9;
  if (qh.includes("chi")) return 10;
  if (qh.includes("em")) return 11;
  return 12;
}

/** Hiển thị đầy đủ số CCCD (sau khi đã đăng nhập) */
export function formatCCCD(cccd) {
  const s = String(cccd ?? "").trim();
  return s || "—";
}

/** Hiển thị đầy đủ số thẻ BHYT / SĐT (sau khi đã đăng nhập) */
export function formatSensitive(val) {
  const s = String(val ?? "").trim();
  return s || "—";
}

export function formatNumber(n) {
  return Number(n || 0).toLocaleString("vi-VN");
}
