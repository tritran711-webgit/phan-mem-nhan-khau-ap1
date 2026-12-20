/**
 * MÔ-ĐUN NGHIỆP VỤ PHIẾU HỘ DÂN CƯ (A0/CTV) & PHIẾU THU TIN DÂN SỐ (P0/CTV) — MODULE 4
 * Port chính xác logic từ household_form_export.py và ui_components.py
 */
import { isChet, isChuHo } from "./report-engine.js";
import {
  calculateAge,
  calculateTdvh,
  formatDateDDMMYYYY,
  getRelationshipPriority,
  normalizeVN,
  parseDob
} from "./utils.js";

export const BPTT_OPTIONS = [
  "0 – Không sử dụng",
  "1 – Vòng tránh thai",
  "2 – Triệt sản nam",
  "3 – Triệt sản nữ",
  "4 – Bao cao su",
  "5 – Thuốc uống tránh thai",
  "6 – Thuốc tiêm tránh thai",
  "7 – Thuốc cấy tránh thai",
  "8 – Biện pháp tránh thai khác",
  "1/1 – Thay vòng tránh thai",
  "7/7 – Thay thuốc cấy tránh thai",
  "19 – Thôi sử dụng vòng tránh thai",
  "79 – Thôi sử dụng thuốc cấy tránh thai",
  "T – Mang thai",
  "N – Phá thai / sảy thai / thai chết lưu",
  "S – Sinh con"
];

export const BPTT_MALE_OPTIONS = ["2 – Triệt sản nam"];

export const BPTT_START_SLOTS = [
  { sub: "6.1", dateKey: "ngay_su_dung", dateCol: "Ngày sử dụng", bpttKey: "bptt_moi", bpttCol: "BPTT mới sử dụng" },
  { sub: "6.2", dateKey: "ngay_su_dung_2", dateCol: "Ngày sử dụng 2", bpttKey: "bptt_moi_2", bpttCol: "BPTT mới sử dụng 2" },
  { sub: "6.3", dateKey: "ngay_su_dung_3", dateCol: "Ngày sử dụng 3", bpttKey: "bptt_moi_3", bpttCol: "BPTT mới sử dụng 3" },
  { sub: "6.4", dateKey: "ngay_su_dung_4", dateCol: "Ngày sử dụng 4", bpttKey: "bptt_moi_4", bpttCol: "BPTT mới sử dụng 4" },
  { sub: "6.5", dateKey: "ngay_su_dung_5", dateCol: "Ngày sử dụng 5", bpttKey: "bptt_moi_5", bpttCol: "BPTT mới sử dụng 5" }
];

export const BPTT_STOP_SLOTS = [
  { sub: "7.1", dateKey: "ngay_thoi_su_dung", dateCol: "Ngày thôi sử dụng", bpttKey: "bptt_thoi", bpttCol: "BPTT thôi sử dụng" },
  { sub: "7.2", dateKey: "ngay_thoi_su_dung_2", dateCol: "Ngày thôi sử dụng 2", bpttKey: "bptt_thoi_2", bpttCol: "BPTT thôi sử dụng 2" },
  { sub: "7.3", dateKey: "ngay_thoi_su_dung_3", dateCol: "Ngày thôi sử dụng 3", bpttKey: "bptt_thoi_3", bpttCol: "BPTT thôi sử dụng 3" }
];

export const SECTION_META = [
  { num: 1, short: "Ô 1", label: "1. Trẻ sinh ra", color: "emerald" },
  { num: 2, short: "Ô 2", label: "2. Người chết", color: "rose" },
  { num: 3, short: "Ô 3", label: "3. Chuyển đến", color: "sky" },
  { num: 4, short: "Ô 4", label: "4. Chuyển đi", color: "gold" },
  { num: 5, short: "Ô 5", label: "5. Thay đổi TT", color: "blue" },
  { num: 6, short: "Ô 6", label: "6. Mới dùng BPTT", color: "emerald" },
  { num: 7, short: "Ô 7", label: "7. Thôi dùng BPTT", color: "slate" },
  { num: 8, short: "Ô 8", label: "8. Thai sản", color: "rose" }
];

export const SECTION_FIELDS = {
  1: [
    { key: "noi_de", label: "Nơi đẻ", colTitle: "Nơi đẻ", isDate: false, isBptt: false },
    { key: "con_thu_may", label: "Con thứ mấy", colTitle: "Con thứ mấy", isDate: false, isBptt: false }
  ],
  2: [
    { key: "ngay_chet", label: "Ngày chết (DD/MM/YYYY)", colTitle: "Ngày chết", isDate: true, isBptt: false },
    { key: "ghi_chu_chet", label: "Ghi chú chết", colTitle: "Ghi chú chết", isDate: false, isBptt: false }
  ],
  3: [
    { key: "ngay_di_3", label: "Ngày đến (DD/MM/YYYY)", colTitle: "Ngày đi", isDate: true, isBptt: false },
    { key: "noi_di", label: "Nơi đi", colTitle: "Nơi đi", isDate: false, isBptt: false }
  ],
  4: [
    { key: "ngay_di", label: "Ngày đi (DD/MM/YYYY)", colTitle: "Ngày đi", isDate: true, isBptt: false },
    { key: "noi_den", label: "Nơi đến", colTitle: "Nơi đến", isDate: false, isBptt: false },
    { key: "ghi_chu_di", label: "Ghi chú", colTitle: "Ghi chú", isDate: false, isBptt: false }
  ],
  5: [
    { key: "thong_tin_cu", label: "Thông tin cũ", colTitle: "Thông tin cũ", isDate: false, isBptt: false },
    { key: "thong_tin_moi", label: "Thông tin mới", colTitle: "Thông tin mới", isDate: false, isBptt: false }
  ],
  "6.1": [
    { key: "ngay_su_dung", label: "Ngày sử dụng (GĐ 1)", colTitle: "Ngày sử dụng", isDate: true, isBptt: false },
    { key: "bptt_moi", label: "BPTT mới sử dụng (GĐ 1)", colTitle: "BPTT mới sử dụng", isDate: false, isBptt: true }
  ],
  "6.2": [
    { key: "ngay_su_dung_2", label: "Ngày sử dụng (GĐ 2)", colTitle: "Ngày sử dụng 2", isDate: true, isBptt: false },
    { key: "bptt_moi_2", label: "BPTT mới sử dụng (GĐ 2)", colTitle: "BPTT mới sử dụng 2", isDate: false, isBptt: true }
  ],
  "6.3": [
    { key: "ngay_su_dung_3", label: "Ngày sử dụng (GĐ 3)", colTitle: "Ngày sử dụng 3", isDate: true, isBptt: false },
    { key: "bptt_moi_3", label: "BPTT mới sử dụng (GĐ 3)", colTitle: "BPTT mới sử dụng 3", isDate: false, isBptt: true }
  ],
  "6.4": [
    { key: "ngay_su_dung_4", label: "Ngày sử dụng (GĐ 4)", colTitle: "Ngày sử dụng 4", isDate: true, isBptt: false },
    { key: "bptt_moi_4", label: "BPTT mới sử dụng (GĐ 4)", colTitle: "BPTT mới sử dụng 4", isDate: false, isBptt: true }
  ],
  "6.5": [
    { key: "ngay_su_dung_5", label: "Ngày sử dụng (GĐ 5)", colTitle: "Ngày sử dụng 5", isDate: true, isBptt: false },
    { key: "bptt_moi_5", label: "BPTT mới sử dụng (GĐ 5)", colTitle: "BPTT mới sử dụng 5", isDate: false, isBptt: true }
  ],
  "7.1": [
    { key: "ngay_thoi_su_dung", label: "Ngày thôi sử dụng (GĐ 1)", colTitle: "Ngày thôi sử dụng", isDate: true, isBptt: false },
    { key: "bptt_thoi", label: "BPTT thôi sử dụng (GĐ 1)", colTitle: "BPTT thôi sử dụng", isDate: false, isBptt: true }
  ],
  "7.2": [
    { key: "ngay_thoi_su_dung_2", label: "Ngày thôi sử dụng (GĐ 2)", colTitle: "Ngày thôi sử dụng 2", isDate: true, isBptt: false },
    { key: "bptt_thoi_2", label: "BPTT thôi sử dụng (GĐ 2)", colTitle: "BPTT thôi sử dụng 2", isDate: false, isBptt: true }
  ],
  "7.3": [
    { key: "ngay_thoi_su_dung_3", label: "Ngày thôi sử dụng (GĐ 3)", colTitle: "Ngày thôi sử dụng 3", isDate: true, isBptt: false },
    { key: "bptt_thoi_3", label: "BPTT thôi sử dụng (GĐ 3)", colTitle: "BPTT thôi sử dụng 3", isDate: false, isBptt: true }
  ],
  8: [
    { key: "ngay_co_su_kien", label: "Ngày có sự kiện (DD/MM/YYYY)", colTitle: "Ngày có sự kiện", isDate: true, isBptt: false },
    { key: "su_kien_thai_san", label: "Sự kiện thai sản", colTitle: "Sự kiện thai sản", isDate: false, isBptt: false },
    { key: "mang_thai_lan_thu", label: "Mang thai lần thứ", colTitle: "Mang thai lần thứ", isDate: false, isBptt: false },
    { key: "cong_so_nguoi_co_su_kien", label: "Cộng số người có sự kiện", colTitle: "Cộng số người có sự kiện", isDate: false, isBptt: false }
  ]
};

export const REPORT_HEADER_DEFAULTS = {
  nguoi_bao_cao: "Trần Văn Trí",
  noi_nhan: "Xã Phú Hòa Đông",
  dia_ban: "",
  khu_pho: "Ấp 1",
  xa: "Phú Hòa Đông"
};

const HEADER_STORAGE_KEY = "nk_ap1_report_header_v1";

export function loadReportHeader() {
  const hdr = { ...REPORT_HEADER_DEFAULTS };
  try {
    if (typeof localStorage !== "undefined") {
      const raw = localStorage.getItem(HEADER_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        for (const k of Object.keys(hdr)) {
          if (parsed && typeof parsed[k] === "string") hdr[k] = parsed[k];
        }
      }
    }
  } catch {}
  return hdr;
}

export function saveReportHeader(hdr) {
  try {
    if (typeof localStorage !== "undefined") {
      const clean = {};
      for (const k of Object.keys(REPORT_HEADER_DEFAULTS)) {
        clean[k] = String(hdr?.[k] ?? "").trim();
      }
      localStorage.setItem(HEADER_STORAGE_KEY, JSON.stringify(clean));
    }
  } catch {}
}

export function memberKey(m) {
  const cccd = String(m?.cccd ?? "").trim();
  if (cccd) return cccd;
  return `${normalizeVN(m?.hoTen || "")}|${String(m?.ngaySinh || "").trim()}`;
}

export function monthKey(month, year) {
  return `${String(Number(year)).padStart(4, "0")}-${String(Number(month)).padStart(2, "0")}`;
}

export function extractBpttCode(rawVal) {
  const s = String(rawVal ?? "").trim();
  if (!s) return "";
  for (const sep of ["–", "—", "-"]) {
    if (s.includes(sep)) {
      return s.split(sep, 1)[0].trim();
    }
  }
  const sLow = s.toLowerCase();
  for (const opt of BPTT_OPTIONS) {
    const [code, desc] = opt.split("–").map((p) => p.trim());
    if (sLow === desc.toLowerCase() || sLow === code.toLowerCase()) {
      return code;
    }
  }
  return s;
}

export function parseMonthYear(dateStr) {
  const s = String(dateStr ?? "").trim();
  if (!s) return null;
  let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
  if (m) {
    const month = Number(m[2]);
    let year = Number(m[3]);
    if (year < 100) year += 2000;
    if (month >= 1 && month <= 12 && year >= 1900 && year <= 2100) {
      return { year, month };
    }
  }
  m = s.match(/^(\d{1,2})[\/\-.](\d{4})$/);
  if (m) {
    const month = Number(m[1]);
    const year = Number(m[2]);
    if (month >= 1 && month <= 12 && year >= 1900 && year <= 2100) {
      return { year, month };
    }
  }
  m = s.match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})$/);
  if (m) {
    const year = Number(m[1]);
    const month = Number(m[2]);
    if (month >= 1 && month <= 12 && year >= 1900 && year <= 2100) {
      return { year, month };
    }
  }
  m = s.match(/^(\d{4})$/);
  if (m) {
    const year = Number(m[1]);
    if (year >= 1900 && year <= 2100) {
      return { year, month: 1 };
    }
  }
  return null;
}

export function isFemaleReproductiveAge(m) {
  const gt = String(m?.gioiTinh ?? "").trim().toLowerCase();
  if (gt !== "nữ" && gt !== "nu") return false;
  const age = calculateAge(m?.ngaySinh);
  return age !== null && age >= 15 && age <= 49;
}

export function isMale18Plus(m) {
  const gt = String(m?.gioiTinh ?? "").trim().toLowerCase();
  if (gt !== "nam") return false;
  const age = calculateAge(m?.ngaySinh);
  return age !== null && age >= 18;
}

/**
 * Ràng buộc ô hợp lệ (khớp 100% get_allowed_sections trong household_form_export.py):
 * - Ô 1 (Trẻ sinh ra): chỉ hiện khi tháng & năm sinh trùng với tháng & năm báo cáo.
 * - Nữ 15–49 tuổi: Ô 2..8.
 * - Nam ≥ 18 tuổi: Ô 2..6 (riêng Ô 6 chỉ có Triệt sản nam).
 * - Đối tượng khác: Ô 2..5.
 */
export function getAllowedSections(m, month = null, year = null) {
  const today = new Date();
  const refM = month !== null ? Number(month) : today.getMonth() + 1;
  const refY = year !== null ? Number(year) : today.getFullYear();
  const dob = parseDob(m?.ngaySinh);
  const prefix = dob && dob.getMonth() + 1 === refM && dob.getFullYear() === refY ? [1] : [];

  if (isFemaleReproductiveAge(m)) return [...prefix, 2, 3, 4, 5, 6, 7, 8];
  if (isMale18Plus(m)) return [...prefix, 2, 3, 4, 5, 6];
  return [...prefix, 2, 3, 4, 5];
}

export function guessMother(child, members) {
  if (!child || !Array.isArray(members)) return null;
  const childDob = parseDob(child.ngaySinh);
  const candidates = members.filter((x) => {
    if (x.id === child.id) return false;
    const gt = String(x.gioiTinh ?? "").trim().toLowerCase();
    if (gt !== "nữ" && gt !== "nu") return false;
    const xDob = parseDob(x.ngaySinh);
    if (childDob && xDob && childDob.getFullYear() - xDob.getFullYear() < 15) return false;
    return true;
  });
  if (!candidates.length) return null;
  const rank = (x) => {
    const qh = normalizeVN(x.quanHe || "");
    if (qh.includes("vo")) return 0;
    if (qh.includes("dau")) return 1;
    if (qh.includes("chu ho")) return 2;
    return 3;
  };
  return [...candidates].sort((a, b) => rank(a) - rank(b))[0];
}

// ============================================================================
// MARKS STORE (Lưu trạng thái tích chọn & thông tin chi tiết Ô 1–8 theo tháng)
// ============================================================================
export function createEmptyMarksStore() {
  return { marks: {}, fields: {} };
}

export function normalizeMarksStore(raw) {
  const store = createEmptyMarksStore();
  if (!raw || typeof raw !== "object") return store;
  if (raw.marks && typeof raw.marks === "object" && !Array.isArray(raw.marks)) {
    for (const [mk, bucket] of Object.entries(raw.marks)) {
      if (bucket && typeof bucket === "object" && !Array.isArray(bucket)) {
        store.marks[mk] = {};
        for (const [mkey, arr] of Object.entries(bucket)) {
          if (Array.isArray(arr)) {
            const nums = [...new Set(arr.map((x) => Number(x)).filter((n) => Number.isInteger(n) && n >= 1 && n <= 8))].sort((a, b) => a - b);
            if (nums.length) store.marks[mk][mkey] = nums;
          }
        }
        if (!Object.keys(store.marks[mk]).length) delete store.marks[mk];
      }
    }
  }
  if (raw.fields && typeof raw.fields === "object" && !Array.isArray(raw.fields)) {
    for (const [mk, bucket] of Object.entries(raw.fields)) {
      if (bucket && typeof bucket === "object" && !Array.isArray(bucket)) {
        store.fields[mk] = {};
        for (const [mkey, fobj] of Object.entries(bucket)) {
          if (fobj && typeof fobj === "object" && !Array.isArray(fobj)) {
            const clean = {};
            for (const [fk, fv] of Object.entries(fobj)) {
              const s = String(fv ?? "").trim();
              if (s) clean[fk] = s;
            }
            if (Object.keys(clean).length) store.fields[mk][mkey] = clean;
          }
        }
        if (!Object.keys(store.fields[mk]).length) delete store.fields[mk];
      }
    }
  }
  return store;
}

export function seedMarksStoreFromCitizens(citizens, month, year) {
  const store = createEmptyMarksStore();
  const mk = monthKey(month, year);
  for (const c of citizens || []) {
    if (!Array.isArray(c.marks) || !c.marks.length) continue;
    const allowed = new Set(getAllowedSections(c, month, year));
    const nums = [];
    for (const rawM of c.marks) {
      const n = parseInt(String(rawM), 10);
      if (allowed.has(n) && !nums.includes(n)) nums.push(n);
    }
    if (nums.length) {
      store.marks[mk] = store.marks[mk] || {};
      store.marks[mk][memberKey(c)] = nums.sort((a, b) => a - b);
    }
  }
  return store;
}

export function getMemberMarks(store, m, month, year) {
  const mk = monthKey(month, year);
  const key = memberKey(m);
  const arr = store?.marks?.[mk]?.[key];
  return Array.isArray(arr) ? [...arr].sort((a, b) => a - b) : [];
}

export function setMemberMark(store, m, secNum, checked, month, year) {
  if (!store.marks || typeof store.marks !== "object") store.marks = {};
  const mk = monthKey(month, year);
  const key = memberKey(m);
  const cur = new Set(store.marks[mk]?.[key] || []);
  if (checked) cur.add(Number(secNum));
  else cur.delete(Number(secNum));
  store.marks[mk] = store.marks[mk] || {};
  if (cur.size > 0) {
    store.marks[mk][key] = [...cur].sort((a, b) => a - b);
  } else {
    delete store.marks[mk][key];
  }
}

export function toggleMemberMark(store, m, secNum, month, year) {
  const existing = getMemberMarks(store, m, month, year);
  const next = !existing.includes(Number(secNum));
  setMemberMark(store, m, secNum, next, month, year);
  return next;
}

function findExtraColKey(excelMeta, colTitle) {
  if (!excelMeta?.columnDefs?.length || !colTitle) return null;
  const target = String(colTitle).normalize("NFC").trim().toLowerCase();
  const stdLimit = excelMeta.hasQuanHe ? 14 : 12;
  for (const cd of excelMeta.columnDefs) {
    if (cd.colIdx > stdLimit && cd.title.normalize("NFC").trim().toLowerCase() === target) {
      return cd.key;
    }
  }
  for (const cd of excelMeta.columnDefs) {
    if (cd.title.normalize("NFC").trim().toLowerCase() === target) {
      return cd.key;
    }
  }
  return null;
}

export function getMemberFieldValue(store, m, fieldKey, colTitle, month, year, excelMeta = null) {
  const mk = monthKey(month, year);
  const key = memberKey(m);
  const savedVal = String(store?.fields?.[mk]?.[key]?.[fieldKey] ?? "").trim();

  let colVal = "";
  const ck = findExtraColKey(excelMeta, colTitle);
  if (ck && m?.colValues) {
    colVal = String(m.colValues[ck] ?? "").trim();
  }

  if (fieldKey === "ngay_di_3" && savedVal) return savedVal;
  if (savedVal) return savedVal;
  if (colVal) return colVal;

  // Fallback sang tháng gần nhất trước đó nếu có lưu trong store.fields
  const allMonthKeys = Object.keys(store?.fields || {}).sort().reverse();
  for (const k of allMonthKeys) {
    const v = String(store.fields[k]?.[key]?.[fieldKey] ?? "").trim();
    if (v) return v;
  }
  return "";
}

export function saveMemberSectionFields(store, m, fieldsObj, month, year, excelMeta = null) {
  if (!store.fields || typeof store.fields !== "object") store.fields = {};
  const mk = monthKey(month, year);
  const key = memberKey(m);
  store.fields[mk] = store.fields[mk] || {};
  const cur = { ...(store.fields[mk][key] || {}) };

  const titleByKey = {};
  for (const list of Object.values(SECTION_FIELDS)) {
    for (const f of list) titleByKey[f.key] = f.colTitle;
  }

  for (const [fk, rawV] of Object.entries(fieldsObj || {})) {
    const val = String(rawV ?? "").trim();
    if (val) cur[fk] = val;
    else delete cur[fk];

    const colTitle = titleByKey[fk];
    const ck = findExtraColKey(excelMeta, colTitle);
    if (ck) {
      m.colValues = m.colValues || {};
      m.colValues[ck] = val;
    }
  }

  if (Object.keys(cur).length) {
    store.fields[mk][key] = cur;
  } else {
    delete store.fields[mk][key];
  }
}

// ============================================================================
// PREPARE DATA: PHIẾU HỘ DÂN CƯ (A0/CTV) — BAO GỒM LƯỚI BPTT 5 NĂM × 12 THÁNG
// ============================================================================
function ymCmp(a, b) {
  if (a.year !== b.year) return a.year - b.year;
  return a.month - b.month;
}

function nextYm(ym) {
  return ym.month < 12 ? { year: ym.year, month: ym.month + 1 } : { year: ym.year + 1, month: 1 };
}

function prevYm(ym) {
  return ym.month > 1 ? { year: ym.year, month: ym.month - 1 } : { year: ym.year - 1, month: 12 };
}

function ymKey(ym) {
  return `${ym.year}-${ym.month}`;
}

function formatCuTruForA0(rawVal) {
  const s = String(rawVal ?? "").trim();
  const norm = s.normalize("NFC").toLowerCase();
  if (norm === "thường trú" || norm === "thuong tru" || norm === "thường trú thực tế") return "";
  return s;
}

export function prepareFormData(members, store, excelMeta = null) {
  const sorted = [...(members || [])].sort((a, b) => {
    const pDiff = getRelationshipPriority(a.quanHe) - getRelationshipPriority(b.quanHe);
    if (pDiff !== 0) return pDiff;
    return (a.rowIdx ?? a.id ?? 0) - (b.rowIdx ?? b.id ?? 0);
  });

  const living = sorted.filter((m) => !isChet(m));
  const deceased = sorted.filter((m) => isChet(m));
  const today = new Date();
  const refM = today.getMonth() + 1;
  const refY = today.getFullYear();
  const years = [refY - 4, refY - 3, refY - 2, refY - 1, refY];

  const first = sorted[0] || {};
  const maHo = first.maHo || "";
  const diaChi = first.diaChi || "";
  const ap = first.ap || "";
  const diaChiFull = ap && !diaChi.toLowerCase().includes(ap.toLowerCase())
    ? (diaChi ? `${diaChi} (${ap})` : ap)
    : diaChi;
  const chuHoRec = sorted.find((m) => isChuHo(m)) || sorted[0];
  const chuHo = chuHoRec ? chuHoRec.hoTen || "" : "";

  const xval = (m, fk, colTitle) => getMemberFieldValue(store, m, fk, colTitle, refM, refY, excelMeta);

  const rows = living.map((m, i) => [
    `${i + 1}.`,
    m.hoTen || "",
    m.bhyt || "",
    m.quanHe || "",
    m.gioiTinh || "",
    formatDateDDMMYYYY(parseDob(m.ngaySinh)) || m.ngaySinh || "",
    m.danToc || "",
    m.tdvh || calculateTdvh(m.ngaySinh),
    m.tinhTrangHonNhan || "",
    formatCuTruForA0(m.loaiCuTru || m.ghiChu)
  ]);

  const newbornDetails = [];
  for (const m of living) {
    const dob = parseDob(m.ngaySinh);
    const dobStr = dob ? formatDateDDMMYYYY(dob) : (m.ngaySinh || "");
    const noiDe = xval(m, "noi_de", "Nơi đẻ");
    const conThu = xval(m, "con_thu_may", "Con thứ mấy");
    const diffDays = dob ? (today.getTime() - dob.getTime()) / 86400000 : 9999;
    if ((dob && diffDays >= 0 && diffDays <= 365) || noiDe || conThu) {
      newbornDetails.push([m.hoTen || "", dobStr, noiDe, conThu]);
    }
  }

  const deceasedDetails = [];
  const seenDec = new Set();
  for (const m of [...deceased, ...sorted.filter((x) => xval(x, "ngay_chet", "Ngày chết") || xval(x, "ghi_chu_chet", "Ghi chú chết"))]) {
    if (!seenDec.has(m.id)) {
      seenDec.add(m.id);
      deceasedDetails.push([m.hoTen || "", xval(m, "ngay_chet", "Ngày chết")]);
    }
  }

  const pregnant = living
    .filter((m) => xval(m, "mang_thai_lan_thu", "Mang thai lần thứ") || xval(m, "su_kien_thai_san", "Sự kiện thai sản") || xval(m, "ngay_co_su_kien", "Ngày có sự kiện"))
    .map((m) => [m.hoTen || "", xval(m, "mang_thai_lan_thu", "Mang thai lần thứ"), xval(m, "ngay_co_su_kien", "Ngày có sự kiện")]);

  const moveOut = sorted
    .filter((m) => xval(m, "noi_den", "Nơi đến"))
    .map((m) => [m.hoTen || "", xval(m, "ngay_di", "Ngày đi"), xval(m, "noi_den", "Nơi đến")]);

  const moveIn = sorted
    .filter((m) => xval(m, "noi_di", "Nơi đi"))
    .map((m) => [m.hoTen || "", xval(m, "ngay_di_3", "Ngày đi"), xval(m, "noi_di", "Nơi đi")]);

  const changes = sorted
    .filter((m) => xval(m, "thong_tin_cu", "Thông tin cũ") || xval(m, "thong_tin_moi", "Thông tin mới"))
    .map((m) => [
      m.hoTen || "",
      `${xval(m, "thong_tin_cu", "Thông tin cũ")} → ${xval(m, "thong_tin_moi", "Thông tin mới")}`.replace(/^ → | → $/g, "")
    ]);

  // Phần II: Theo dõi sử dụng BPTT (ưu tiên phụ nữ 15-49 có dữ liệu)
  const hasBpttData = (m) => {
    for (const sl of [...BPTT_START_SLOTS, ...BPTT_STOP_SLOTS]) {
      if (xval(m, sl.dateKey, sl.dateCol) || xval(m, sl.bpttKey, sl.bpttCol)) return true;
    }
    const skDate = xval(m, "ngay_co_su_kien", "Ngày có sự kiện");
    const skCode = extractBpttCode(xval(m, "su_kien_thai_san", "Sự kiện thai sản"));
    return Boolean(skDate && ["T", "N", "S"].includes(skCode));
  };

  const bpttCandidates = living.filter((m) => (isFemaleReproductiveAge(m) || isMale18Plus(m)) && hasBpttData(m));
  const bpttMember = bpttCandidates.find((m) => isFemaleReproductiveAge(m)) || bpttCandidates[0] || null;

  let bpttInfo = null;
  if (bpttMember) {
    const dobB = parseDob(bpttMember.ngaySinh);
    const events = [];
    let firstNgaySd = "";
    let firstBpttMoi = "";

    BPTT_START_SLOTS.forEach((sl, idx) => {
      const dRaw = xval(bpttMember, sl.dateKey, sl.dateCol);
      const bRaw = xval(bpttMember, sl.bpttKey, sl.bpttCol);
      if (!firstNgaySd && dRaw) firstNgaySd = dRaw;
      if (!firstBpttMoi && bRaw) firstBpttMoi = bRaw;
      const ym = parseMonthYear(dRaw);
      const code = extractBpttCode(bRaw);
      if (ym && code !== "") {
        events.push({ ym, order: 0, idx, isStop: false, code, dRaw, bRaw });
      }
    });

    BPTT_STOP_SLOTS.forEach((sl, idx) => {
      const dRaw = xval(bpttMember, sl.dateKey, sl.dateCol);
      const bRaw = xval(bpttMember, sl.bpttKey, sl.bpttCol);
      const ym = parseMonthYear(dRaw);
      const code = extractBpttCode(bRaw);
      if (ym) {
        events.push({ ym, order: 1, idx, isStop: true, code: code !== "" ? code : "0", dRaw, bRaw });
      }
    });

    const skDate = xval(bpttMember, "ngay_co_su_kien", "Ngày có sự kiện");
    const skRaw = xval(bpttMember, "su_kien_thai_san", "Sự kiện thai sản");
    const skYm = parseMonthYear(skDate);
    const skCode = extractBpttCode(skRaw);
    if (skYm && ["T", "N", "S"].includes(skCode)) {
      events.push({ ym: skYm, order: 2, idx: 0, isStop: skCode === "S" || skCode === "N", code: skCode, dRaw: skDate, bRaw: skRaw });
    }

    // Tự động chèn sự kiện S (Sinh con) vào tháng sinh con của mẹ
    const existingS = new Set(events.filter((e) => e.code === "S").map((e) => ymKey(e.ym)));
    const earliestYm = events.length ? [...events].sort((a, b) => ymCmp(a.ym, b.ym))[0].ym : null;
    for (const ch of living) {
      if (guessMother(ch, sorted) === bpttMember) {
        const chDob = parseDob(ch.ngaySinh);
        if (chDob) {
          const chYm = { year: chDob.getFullYear(), month: chDob.getMonth() + 1 };
          const hasSec1 = Boolean(xval(ch, "noi_de", "Nơi đẻ") || xval(ch, "con_thu_may", "Con thứ mấy"));
          if (!existingS.has(ymKey(chYm)) && (hasSec1 || (earliestYm && ymCmp(chYm, earliestYm) >= 0))) {
            events.push({ ym: chYm, order: 2, idx: 1, isStop: true, code: "S", dRaw: formatDateDDMMYYYY(chDob), bRaw: "S – Sinh con" });
            existingS.add(ymKey(chYm));
          }
        }
      }
    }

    events.sort((a, b) => ymCmp(a.ym, b.ym) || a.order - b.order || a.idx - b.idx);

    const grid = {};
    const curYm = { year: refY, month: refM };
    for (let i = 0; i < events.length; i++) {
      const ev = events[i];
      if (years.includes(ev.ym.year)) {
        grid[ymKey(ev.ym)] = ev.code;
      }

      let contCode = ev.code;
      if (["S", "N", "19", "79", "0"].includes(ev.code) || ev.isStop) {
        contCode = "0";
      } else if (ev.code === "1/1") {
        contCode = "1";
      } else if (ev.code === "7/7") {
        contCode = "7";
      }

      const nextEv = events[i + 1];
      const fillStart = nextYm(ev.ym);
      let fillEnd;
      if (nextEv) {
        if (ymCmp(nextEv.ym, ev.ym) <= 0) continue;
        fillEnd = prevYm(nextEv.ym);
      } else {
        fillEnd = ymCmp(curYm, ev.ym) >= 0 ? curYm : ev.ym;
      }

      if (ymCmp(fillStart, fillEnd) <= 0) {
        for (const yv of years) {
          for (let mth = 1; mth <= 12; mth++) {
            const p = { year: yv, month: mth };
            if (ymCmp(p, fillStart) >= 0 && ymCmp(p, fillEnd) <= 0) {
              grid[ymKey(p)] = contCode;
            }
          }
        }
      }
    }

    bpttInfo = {
      ho_ten: bpttMember.hoTen || "",
      nam_sinh: dobB ? String(dobB.getFullYear()) : (bpttMember.ngaySinh || ""),
      ngay_su_dung: firstNgaySd,
      bptt_moi: firstBpttMoi,
      bptt_code: extractBpttCode(firstBpttMoi),
      grid
    };
  }

  return {
    ma_ho: maHo,
    dia_chi: diaChiFull,
    ap,
    chu_ho: chuHo,
    rows,
    newborn_details: newbornDetails.slice(0, 2),
    deceased_details: deceasedDetails.slice(0, 2),
    pregnant: pregnant.slice(0, 1),
    move_out: moveOut.slice(0, 2),
    move_in: moveIn.slice(0, 2),
    changes,
    bptt_info: bpttInfo,
    years
  };
}

// ============================================================================
// PREPARE DATA: PHIẾU THU TIN VỀ DÂN SỐ (P0/CTV TỜ 1 & TỜ 2)
// ============================================================================
export function prepareReportData(members, month, year, store, excelMeta = null) {
  const mNum = Number(month);
  const yNum = Number(year);
  const sorted = [...(members || [])].sort((a, b) => {
    const pDiff = getRelationshipPriority(a.quanHe) - getRelationshipPriority(b.quanHe);
    if (pDiff !== 0) return pDiff;
    return (a.rowIdx ?? a.id ?? 0) - (b.rowIdx ?? b.id ?? 0);
  });

  const fmtDob = (m) => {
    const d = parseDob(m.ngaySinh);
    return d ? formatDateDDMMYYYY(d) : (m.ngaySinh || "");
  };
  const fval = (m, fk, colTitle) => getMemberFieldValue(store, m, fk, colTitle, mNum, yNum, excelMeta);

  const ticked = (sec) =>
    sorted.filter((m) => {
      const allowed = getAllowedSections(m, mNum, yNum);
      const mks = getMemberMarks(store, m, mNum, yNum);
      return allowed.includes(sec) && mks.includes(sec);
    });

  // 1. Trẻ sinh ra
  const births = ticked(1).map((m) => {
    const mother = guessMother(m, sorted);
    let conThu = fval(m, "con_thu_may", "Con thứ mấy");
    if (!conThu && mother && String(m.quanHe || "").toLowerCase().startsWith("con")) {
      const sibs = sorted
        .filter((x) => {
          const qh = String(x.quanHe || "").toLowerCase();
          return (qh === "con" || qh === "con đẻ") && parseDob(x.ngaySinh);
        })
        .sort((a, b) => parseDob(a.ngaySinh).getTime() - parseDob(b.ngaySinh).getTime());
      const idx = sibs.findIndex((x) => x.id === m.id);
      if (idx >= 0) conThu = String(idx + 1);
    }
    return {
      memberId: m.id,
      cols: [
        m.diaChi || "", m.maHo || "", m.hoTen || "", m.gioiTinh || "", fmtDob(m), m.danToc || "",
        mother?.hoTen || "", mother?.bhyt || "", mother ? fmtDob(mother) : "",
        fval(m, "noi_de", "Nơi đẻ"), conThu
      ]
    };
  });

  // 2. Người chết
  const deaths = ticked(2).map((m) => ({
    memberId: m.id,
    cols: [
      m.diaChi || "", m.maHo || "", m.hoTen || "", m.bhyt || "", m.quanHe || "",
      m.gioiTinh || "", fmtDob(m), fval(m, "ngay_chet", "Ngày chết"), fval(m, "ghi_chu_chet", "Ghi chú chết")
    ]
  }));

  // 3. Chuyển đến
  const move_in = ticked(3).map((m) => ({
    memberId: m.id,
    cols: [
      m.diaChi || "", m.maHo || "", m.hoTen || "", m.bhyt || "", m.quanHe || "", m.gioiTinh || "",
      fmtDob(m), m.danToc || "", m.tdvh || calculateTdvh(m.ngaySinh), m.tinhTrangHonNhan || "",
      fval(m, "ngay_di_3", "Ngày đi"), fval(m, "noi_di", "Nơi đi")
    ]
  }));

  // 4. Chuyển đi
  const move_out = ticked(4).map((m) => ({
    memberId: m.id,
    cols: [
      m.diaChi || "", m.maHo || "", m.hoTen || "", m.bhyt || "", m.quanHe || "", m.gioiTinh || "",
      fmtDob(m), fval(m, "ngay_di", "Ngày đi"), fval(m, "noi_den", "Nơi đến"), fval(m, "ghi_chu_di", "Ghi chú")
    ]
  }));

  // 5. Thay đổi thông tin cơ bản
  const changes = ticked(5).map((m) => ({
    memberId: m.id,
    cols: [
      m.diaChi || "", m.maHo || "", m.hoTen || "", m.bhyt || "", m.gioiTinh || "", fmtDob(m),
      fval(m, "thong_tin_cu", "Thông tin cũ"), fval(m, "thong_tin_moi", "Thông tin mới"), ""
    ]
  }));

  // 6. Mới sử dụng BPTT
  const targetMatch = (ym) => ym && ym.year === yNum && ym.month === mNum;
  const ticked6Set = new Set(ticked(6).map((m) => memberKey(m)));
  const bptt_new = [];
  for (const m of sorted) {
    if (!isFemaleReproductiveAge(m) && !isMale18Plus(m)) continue;
    const maleOnly = isMale18Plus(m);
    const activeSlots = maleOnly ? BPTT_START_SLOTS.slice(0, 1) : BPTT_START_SLOTS;
    const filled = [];
    for (const sl of activeSlots) {
      const ds = fval(m, sl.dateKey, sl.dateCol);
      let bs = extractBpttCode(fval(m, sl.bpttKey, sl.bpttCol));
      if (maleOnly && (ds || bs)) bs = "2";
      if (ds || bs) filled.push([ds, bs]);
    }
    const matched = filled.filter(([ds]) => targetMatch(parseMonthYear(ds)));
    let chosen = [];
    if (matched.length) {
      chosen = matched;
    } else if (ticked6Set.has(memberKey(m))) {
      const undated = filled.filter(([ds]) => !parseMonthYear(ds));
      chosen = undated.length ? undated : (!filled.length ? [["", maleOnly ? "2" : ""]] : []);
    }
    for (const [ds, bs] of chosen) {
      bptt_new.push({
        memberId: m.id,
        cols: [m.diaChi || "", m.maHo || "", m.hoTen || "", m.bhyt || "", fmtDob(m), ds, bs]
      });
    }
  }

  // 7. Thôi sử dụng BPTT
  const ticked7Set = new Set(ticked(7).map((m) => memberKey(m)));
  const bptt_stop = [];
  for (const m of sorted) {
    if (!isFemaleReproductiveAge(m)) continue;
    const filled = [];
    for (const sl of BPTT_STOP_SLOTS) {
      const ds = fval(m, sl.dateKey, sl.dateCol);
      const bs = extractBpttCode(fval(m, sl.bpttKey, sl.bpttCol));
      if (ds || bs) filled.push([ds, bs]);
    }
    const matched = filled.filter(([ds]) => targetMatch(parseMonthYear(ds)));
    let chosen = [];
    if (matched.length) {
      chosen = matched;
    } else if (ticked7Set.has(memberKey(m))) {
      const undated = filled.filter(([ds]) => !parseMonthYear(ds));
      chosen = undated.length ? undated : (!filled.length ? [["", ""]] : []);
    }
    for (const [ds, bs] of chosen) {
      bptt_stop.push({
        memberId: m.id,
        cols: [m.diaChi || "", m.maHo || "", m.hoTen || "", m.bhyt || "", fmtDob(m), ds, bs]
      });
    }
  }

  // 8. Sự kiện thai sản
  const pregnancy = ticked(8).map((m) => ({
    memberId: m.id,
    cols: [
      m.diaChi || "", m.maHo || "", m.hoTen || "", m.bhyt || "", fmtDob(m),
      fval(m, "ngay_co_su_kien", "Ngày có sự kiện"),
      fval(m, "su_kien_thai_san", "Sự kiện thai sản"),
      fval(m, "mang_thai_lan_thu", "Mang thai lần thứ"),
      fval(m, "cong_so_nguoi_co_su_kien", "Cộng số người có sự kiện")
    ]
  }));

  const first = sorted[0] || {};
  const chuHoRec = sorted.find((m) => isChuHo(m)) || sorted[0];

  return {
    month: mNum,
    year: yNum,
    ap: first.ap || "",
    chu_ho: chuHoRec?.hoTen || "",
    births,
    deaths,
    move_in,
    move_out,
    changes,
    bptt_new,
    bptt_stop,
    pregnancy
  };
}
