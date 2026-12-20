/**
 * MÔ-ĐUN ĐỌC & XUẤT EXCEL CHUẨN GỐC + BÁO CÁO TỔNG HỢP + IN PDF (MODULE 3)
 * - Dùng SheetJS (globalThis.XLSX từ ./vendor/xlsx.full.min.js)
 * - Bảo toàn 100% số 0 đầu CCCD/DDCN/SĐT/BHYT/Mã hộ
 * - Xử lý ngày sinh/ngày cấp chuẩn DD/MM/YYYY (tránh đảo tháng/ngày kiểu Mỹ)
 */
import { calculateSummaryData } from "./report-engine.js";
import {
  calculateAge,
  calculateTdvh,
  escapeHtml,
  formatDateDDMMYYYY,
  normalizeAddress
} from "./utils.js";

function getXLSX() {
  const X = globalThis.XLSX;
  if (!X) {
    throw new Error("Không tìm thấy thư viện đọc/xuất Excel (SheetJS). Hãy tải lại trang.");
  }
  return X;
}

const DEFAULT_COLUMNS_META = [
  { key: "stt", title: "STT", get: (r, idx) => r.stt ?? idx + 1, defaultChecked: true },
  { key: "hoTen", title: "HỌ VÀ TÊN", get: (r) => r.hoTen || "", defaultChecked: true },
  { key: "quanHe", title: "Quan hệ", get: (r) => r.quanHe || "", defaultChecked: true },
  { key: "ngaySinh", title: "NS", get: (r) => r.ngaySinh || "", defaultChecked: true },
  {
    key: "tuoi",
    title: "Tuổi",
    get: (r) => {
      const a = calculateAge(r.ngaySinh);
      return a !== null ? `${a}` : "";
    },
    defaultChecked: true
  },
  { key: "gioiTinh", title: "GT", get: (r) => r.gioiTinh || "", defaultChecked: true },
  { key: "cccd", title: "DDCN / CCCD", get: (r) => r.cccd || "", defaultChecked: true },
  { key: "ngayCap", title: "Ngày cấp", get: (r) => r.ngayCap || "", defaultChecked: false },
  { key: "diaChi", title: "NƠI ĐK CƯ TRÚ", get: (r) => r.diaChi || "", defaultChecked: true },
  { key: "ap", title: "ẤP CŨ", get: (r) => r.ap || "", defaultChecked: true },
  { key: "loaiCuTru", title: "Cư trú (Ghi chú)", get: (r) => r.loaiCuTru || "", defaultChecked: true },
  { key: "sdt", title: "SĐT", get: (r) => r.sdt || "", defaultChecked: true },
  { key: "maHo", title: "Mã hộ (HSCT)", get: (r) => r.maHo || "", defaultChecked: true },
  { key: "ctvYt", title: "CTV Y tế", get: (r) => r.ctvYt || "", defaultChecked: false },
  { key: "bhyt", title: "Số thẻ BHYT", get: (r) => r.bhyt || "", defaultChecked: false },
  { key: "danToc", title: "Dân tộc", get: (r) => r.danToc || "", defaultChecked: false },
  { key: "tdvh", title: "Trình độ văn hóa", get: (r) => r.tdvh || "", defaultChecked: false },
  { key: "tinhTrangHonNhan", title: "Tình trạng hôn nhân", get: (r) => r.tinhTrangHonNhan || "", defaultChecked: false },
  { key: "ghiChuKhac", title: "Lý do / Ghi chú", get: (r) => r.ghiChuKhac || "", defaultChecked: false },
  { key: "colL", title: "KSK / Nơi khám", get: (r) => r.colL || "", defaultChecked: false },
  { key: "ghiChuExtra", title: "Ghi chú bổ sung", get: (r) => r.ghiChuExtra || "", defaultChecked: false }
];

function pad2(n) {
  return String(n).padStart(2, "0");
}

function getDateStamp() {
  const now = new Date();
  return `${now.getFullYear()}${pad2(now.getMonth() + 1)}${pad2(now.getDate())}`;
}

function isDateColumnTitle(title) {
  const t = String(title ?? "").normalize("NFC").toLowerCase();
  return (
    t === "ns" ||
    t.includes("ngày sinh") ||
    t.includes("ngay sinh") ||
    t.includes("ngày cấp") ||
    t.includes("ngay cap") ||
    t.includes("ngày chết") ||
    t.includes("ngày đi") ||
    t.includes("ngày sử dụng") ||
    t.includes("ngày thôi") ||
    t.includes("ngày có sự kiện")
  );
}

function isIdColumnTitle(title) {
  const t = String(title ?? "").normalize("NFC").toLowerCase();
  return (
    t.includes("cccd") ||
    t.includes("cmnd") ||
    t.includes("ddcn") ||
    t.includes("sdt") ||
    t.includes("sđt") ||
    t.includes("bhyt") ||
    t.includes("mã hộ") ||
    t.includes("hsct")
  );
}

function formatCellRaw(rawVal, fmtVal, isDateCol, isIdCol, XLSX) {
  if (rawVal === null || rawVal === undefined) return "";
  if (rawVal instanceof Date && !Number.isNaN(rawVal.getTime())) {
    return formatDateDDMMYYYY(rawVal);
  }
  if (typeof rawVal === "string") {
    return rawVal.trim();
  }
  if (typeof rawVal === "number") {
    if (isDateCol && rawVal > 1000 && rawVal < 80000 && XLSX?.SSF?.parse_date_code) {
      const dc = XLSX.SSF.parse_date_code(rawVal);
      if (dc && dc.y && dc.m && dc.d) {
        return `${pad2(dc.d)}/${pad2(dc.m)}/${dc.y}`;
      }
    }
    if (isIdCol) {
      const fmt = String(fmtVal ?? "").trim();
      if (fmt && !fmt.includes("E") && !fmt.includes("e") && !fmt.includes(",")) {
        return fmt;
      }
      return String(Math.trunc(rawVal));
    }
    return String(rawVal).trim();
  }
  return String(fmtVal ?? rawVal).trim();
}

function detectHeaderRowIndex(rawRows) {
  // Ưu tiên dòng 7 (index 6) đúng chuẩn file gốc Công an xã Phú Hòa Đông
  if (rawRows.length > 6 && Array.isArray(rawRows[6])) {
    const joined = rawRows[6].map((v) => String(v ?? "").toLowerCase()).join(" ");
    if (joined.includes("họ") || joined.includes("tên") || joined.includes("ho ten")) {
      return 6;
    }
  }
  for (let i = 0; i < Math.min(10, rawRows.length); i++) {
    const row = rawRows[i];
    if (!Array.isArray(row)) continue;
    const joined = row.map((v) => String(v ?? "").toLowerCase()).join(" ");
    if (joined.includes("họ") && (joined.includes("tên") || joined.includes("cccd") || joined.includes("ddcn"))) {
      return i;
    }
  }
  return 0;
}

/**
 * Đọc file Excel nhân khẩu gốc (.xlsx / .xlsm) giữ nguyên cấu trúc cột, số 0 đầu CCCD và ngày DD/MM/YYYY
 */
export function parsePopulationExcel(arrayBuffer, fileName = "NhanKhau.xlsx") {
  const XLSX = getXLSX();
  const wb = XLSX.read(arrayBuffer, { type: "array", cellDates: true });
  const sheetName = wb.SheetNames.includes("Sheet1") ? "Sheet1" : wb.SheetNames[0];
  if (!sheetName) {
    throw new Error("Tệp Excel không chứa sheet dữ liệu nào.");
  }
  const ws = wb.Sheets[sheetName];
  const rawRows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const fmtRows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: "" });

  if (!rawRows.length) {
    throw new Error("Sheet dữ liệu Excel đang trống.");
  }

  const headerRowIdx = detectHeaderRowIndex(rawRows);
  const headerTuple = rawRows[headerRowIdx] || [];
  let maxC = headerTuple.length;
  while (maxC > 1 && (headerTuple[maxC - 1] === null || String(headerTuple[maxC - 1]).trim() === "")) {
    maxC--;
  }

  const columnDefs = [];
  let maHoColKey = null;
  let tdvhColKey = null;
  let ctvYtColKey = null;
  let bhytColKey = null;
  let danTocColKey = null;
  let honNhanColKey = null;
  let ngayChetColKey = null;
  let ghiChuChetColKey = null;

  for (let c = 1; c <= maxC; c++) {
    const val = headerTuple[c - 1];
    const title = val !== null && val !== undefined && String(val).trim() !== ""
      ? String(val).trim()
      : `Cột ${c}`;
    const key = `col_${c}`;
    columnDefs.push({ key, title, colIdx: c });

    const tLow = title.normalize("NFC").toLowerCase();
    if (!maHoColKey && (tLow.includes("mã hộ") || tLow.includes("ma ho") || tLow.includes("hsct"))) {
      maHoColKey = key;
    } else if (!tdvhColKey && (tLow.includes("trình độ") || tLow.includes("văn hóa"))) {
      tdvhColKey = key;
    } else if (!ctvYtColKey && (tLow.includes("ctv_yt") || tLow.includes("ctv yt") || tLow.includes("cộng tác viên"))) {
      ctvYtColKey = key;
    } else if (!bhytColKey && tLow.includes("bhyt")) {
      bhytColKey = key;
    } else if (!danTocColKey && (tLow.includes("dân tộc") || tLow.includes("dan toc"))) {
      danTocColKey = key;
    } else if (!honNhanColKey && (tLow.includes("hôn nhân") || tLow.includes("hon nhan"))) {
      honNhanColKey = key;
    } else if (!ngayChetColKey && (tLow === "ngày chết" || tLow === "ngay chet")) {
      ngayChetColKey = key;
    } else if (!ghiChuChetColKey && (tLow === "ghi chú chết" || tLow === "ghi chu chet")) {
      ghiChuChetColKey = key;
    }
  }

  const col3Title = String(headerTuple[2] ?? "").trim().toLowerCase();
  const hasQuanHe = col3Title.includes("quan") || col3Title.includes("hệ") || col3Title.includes("he");
  const rawHeaderRows = rawRows.slice(0, headerRowIdx).map((row) =>
    Array.isArray(row) ? row.slice(0, maxC).map((v) => (v === null || v === undefined ? "" : v)) : []
  );

  const dateColFlags = columnDefs.map((cd) => isDateColumnTitle(cd.title));
  const idColFlags = columnDefs.map((cd) => isIdColumnTitle(cd.title));

  const citizens = [];
  const dataStartIdx = headerRowIdx + 1;

  for (let i = dataStartIdx; i < rawRows.length; i++) {
    const rawRow = rawRows[i];
    if (!Array.isArray(rawRow)) continue;
    const fmtRow = fmtRows[i] || [];

    const hasContent = rawRow.slice(0, maxC).some((v) => v !== null && v !== undefined && String(v).trim() !== "");
    if (!hasContent) continue;

    const colValues = {};
    for (let c = 0; c < maxC; c++) {
      const key = `col_${c + 1}`;
      colValues[key] = formatCellRaw(rawRow[c], fmtRow[c], dateColFlags[c], idColFlags[c], XLSX);
    }

    const getIdxVal = (zeroIdx) => colValues[`col_${zeroIdx + 1}`] ?? "";
    const sttRaw = rawRow[0];
    const stt = sttRaw !== null && sttRaw !== undefined && String(sttRaw).trim() !== ""
      ? (typeof sttRaw === "number" ? sttRaw : String(sttRaw).trim())
      : citizens.length + 1;

    const rawHoTen = getIdxVal(1);
    const hoTen = rawHoTen ? rawHoTen.normalize("NFC").toUpperCase() : "";
    colValues["col_2"] = hoTen;

    let quanHe = "";
    let ngaySinh = "";
    let gioiTinh = "";
    let cccd = "";
    let ngayCap = "";
    let diaChi = "";
    let ap = "";
    let loaiCuTru = "";
    let sdt = "";
    let colL = "";
    let ghiChuKhac = "";
    let ghiChuExtra = "";

    if (hasQuanHe) {
      quanHe = getIdxVal(2);
      ngaySinh = getIdxVal(3);
      gioiTinh = getIdxVal(4);
      cccd = getIdxVal(5);
      ngayCap = getIdxVal(6);
      diaChi = getIdxVal(7);
      ap = getIdxVal(8);
      loaiCuTru = getIdxVal(9);
      sdt = getIdxVal(10);
      colL = getIdxVal(11);
      ghiChuKhac = getIdxVal(12);
      ghiChuExtra = getIdxVal(13);
    } else {
      ngaySinh = getIdxVal(2);
      gioiTinh = getIdxVal(3);
      cccd = getIdxVal(4);
      ngayCap = getIdxVal(5);
      diaChi = getIdxVal(6);
      ap = getIdxVal(7);
      loaiCuTru = getIdxVal(8);
      sdt = getIdxVal(9);
      ghiChuKhac = getIdxVal(10);
      colL = getIdxVal(11);
    }

    const ngayChet = ngayChetColKey ? (colValues[ngayChetColKey] || "").trim() : "";
    const ghiChuChet = ghiChuChetColKey ? (colValues[ghiChuChetColKey] || "").trim() : "";
    const allNotes = `${ghiChuKhac} ${ghiChuExtra} ${loaiCuTru} ${colL} ${quanHe}`.toLowerCase();
    const isChetFlag =
      allNotes.includes("chết") ||
      allNotes.includes("tử vong") ||
      Boolean(ngayChet) ||
      Boolean(ghiChuChet);

    const maHo = maHoColKey ? (colValues[maHoColKey] || "").trim() : "";
    const ctvYt = ctvYtColKey ? (colValues[ctvYtColKey] || "").trim() : "";
    const bhyt = bhytColKey ? (colValues[bhytColKey] || "").trim() : "";
    const danToc = danTocColKey ? (colValues[danTocColKey] || "").trim() : "";
    const tinhTrangHonNhan = honNhanColKey ? (colValues[honNhanColKey] || "").trim() : "";

    let tdvh = tdvhColKey ? (colValues[tdvhColKey] || "").trim() : "";
    if (!["TH", "CS", "PT", "TC", "CĐ", "ĐH", "SĐH"].includes(tdvh)) {
      tdvh = calculateTdvh(ngaySinh);
      if (tdvhColKey) colValues[tdvhColKey] = tdvh;
    }

    citizens.push({
      id: citizens.length + 1,
      rowIdx: i + 1,
      stt,
      hoTen,
      quanHe,
      ngaySinh,
      gioiTinh,
      cccd,
      ngayCap,
      diaChi,
      diaChiNorm: normalizeAddress(diaChi),
      ap,
      loaiCuTru,
      ghiChu: loaiCuTru,
      sdt,
      colL,
      ghiChuKhac,
      ghiChuExtra,
      maHo,
      ctvYt,
      bhyt,
      danToc,
      tdvh,
      tinhTrangHonNhan,
      ngayChet,
      ghiChuChet,
      isChet: isChetFlag,
      marks: [],
      colValues
    });
  }

  return {
    citizens,
    columnDefs,
    rawHeaderRows,
    sheetName,
    fileName,
    hasQuanHe,
    maHoColKey,
    tdvhColKey,
    ctvYtColKey,
    bhytColKey,
    danTocColKey,
    honNhanColKey
  };
}

/** Đồng bộ các trường đã sửa trên giao diện ngược lại colValues để xuất file Excel gốc */
export function syncRecordToColValues(rec, excelMeta) {
  if (!excelMeta) return rec.colValues || {};
  const cv = { ...(rec.colValues || {}) };
  cv["col_1"] = rec.stt ?? cv["col_1"] ?? "";
  cv["col_2"] = String(rec.hoTen || "").normalize("NFC").toUpperCase();
  if (excelMeta.hasQuanHe) {
    cv["col_3"] = rec.quanHe || "";
    cv["col_4"] = rec.ngaySinh || "";
    cv["col_5"] = rec.gioiTinh || "";
    cv["col_6"] = rec.cccd || "";
    cv["col_7"] = rec.ngayCap || "";
    cv["col_8"] = rec.diaChi || "";
    cv["col_9"] = rec.ap || "";
    cv["col_10"] = rec.loaiCuTru || "";
    cv["col_11"] = rec.sdt || "";
    cv["col_12"] = rec.colL || "";
    cv["col_13"] = rec.ghiChuKhac || "";
    cv["col_14"] = rec.ghiChuExtra || "";
  } else {
    cv["col_3"] = rec.ngaySinh || "";
    cv["col_4"] = rec.gioiTinh || "";
    cv["col_5"] = rec.cccd || "";
    cv["col_6"] = rec.ngayCap || "";
    cv["col_7"] = rec.diaChi || "";
    cv["col_8"] = rec.ap || "";
    cv["col_9"] = rec.loaiCuTru || "";
    cv["col_10"] = rec.sdt || "";
    cv["col_11"] = rec.ghiChuKhac || "";
    cv["col_12"] = rec.colL || "";
  }
  if (excelMeta.maHoColKey) cv[excelMeta.maHoColKey] = rec.maHo || "";
  if (excelMeta.ctvYtColKey) cv[excelMeta.ctvYtColKey] = rec.ctvYt || "";
  if (excelMeta.bhytColKey) cv[excelMeta.bhytColKey] = rec.bhyt || "";
  if (excelMeta.danTocColKey) cv[excelMeta.danTocColKey] = rec.danToc || "";
  if (excelMeta.tdvhColKey) cv[excelMeta.tdvhColKey] = rec.tdvh || "";
  if (excelMeta.honNhanColKey) cv[excelMeta.honNhanColKey] = rec.tinhTrangHonNhan || "";
  return cv;
}

/** Danh sách cột cho modal Chọn cột khi xuất Excel / PDF */
export function getExportColumnOptions(excelMeta = null) {
  if (!excelMeta?.columnDefs?.length) {
    return DEFAULT_COLUMNS_META.map((c) => ({ ...c }));
  }
  const opts = [];
  for (const cd of excelMeta.columnDefs) {
    opts.push({
      key: cd.key,
      title: cd.title,
      defaultChecked: cd.colIdx <= 15,
      get: (r) => {
        const cv = syncRecordToColValues(r, excelMeta);
        return cv[cd.key] ?? "";
      }
    });
    const tLow = cd.title.toLowerCase();
    if (cd.key === "col_4" || tLow === "ns" || tLow.includes("ngày sinh")) {
      opts.push({
        key: "tuoi_calc",
        title: "Tuổi (Tính toán)",
        defaultChecked: true,
        get: (r) => {
          const a = calculateAge(r.ngaySinh);
          return a !== null ? `${a}` : "";
        }
      });
    }
  }
  return opts;
}

function forceTextCellsInSheet(ws, colCount, startRowZeroIdx = 0) {
  if (!ws || !ws["!ref"]) return;
  const range = getXLSX().utils.decode_range(ws["!ref"]);
  for (let R = startRowZeroIdx; R <= range.e.r; R++) {
    for (let C = 0; C < Math.min(colCount, range.e.c + 1); C++) {
      const addr = getXLSX().utils.encode_cell({ r: R, c: C });
      const cell = ws[addr];
      if (!cell) continue;
      if (typeof cell.v === "string" && /^0\d{5,}$/.test(cell.v.trim())) {
        cell.t = "s";
        cell.z = "@";
      } else if (typeof cell.v === "string" && /^\d{9,}$/.test(cell.v.trim())) {
        cell.t = "s";
        cell.z = "@";
      }
    }
  }
}

function triggerWorkbookDownload(wb, fileName) {
  const XLSX = getXLSX();
  const outArray = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  const blob = new Blob([outArray], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return { fileName, byteLength: outArray.byteLength };
}

/** Tạo workbook danh sách tùy chọn cột (dùng chung cho browser download & Node test) */
export function buildSelectedExcelWorkbook(records, selectedColKeys, columnOptions, title = "DANH SÁCH NHÂN KHẨU ẤP 1 - PHÚ HÒA ĐÔNG") {
  const XLSX = getXLSX();
  const activeCols = columnOptions.filter((c) => selectedColKeys.includes(c.key));
  const aoa = [
    [title],
    [`Ngày xuất: ${formatDateDDMMYYYY(new Date())} · Số lượng: ${records.length} nhân khẩu`],
    [],
    activeCols.map((c) => c.title)
  ];

  records.forEach((rec, idx) => {
    aoa.push(activeCols.map((c) => {
      const v = c.get(rec, idx);
      return v === null || v === undefined ? "" : String(v);
    }));
  });

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  if (activeCols.length > 1) {
    ws["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: activeCols.length - 1 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: activeCols.length - 1 } }
    ];
  }
  ws["!cols"] = activeCols.map((c) => {
    const t = c.title.toLowerCase();
    if (t.includes("địa chỉ") || t.includes("cư trú")) return { wch: 30 };
    if (t.includes("họ") && t.includes("tên")) return { wch: 24 };
    if (t.includes("cccd") || t.includes("ddcn") || t.includes("bhyt")) return { wch: 18 };
    if (t.includes("stt") || t.includes("gt") || t.includes("tuổi")) return { wch: 8 };
    return { wch: 15 };
  });
  forceTextCellsInSheet(ws, activeCols.length, 4);

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "DanhSach");
  return wb;
}

export function exportSelectedExcel(records, selectedColKeys, columnOptions, options = {}) {
  const wb = buildSelectedExcelWorkbook(
    records,
    selectedColKeys,
    columnOptions,
    options.title || "DANH SÁCH NHÂN KHẨU ẤP 1 - XÃ PHÚ HÒA ĐÔNG"
  );
  const fileName = options.fileName || `DanhSach_NhanKhau_Ap1_${getDateStamp()}.xlsx`;
  return triggerWorkbookDownload(wb, fileName);
}

/** Tạo workbook đúng chuẩn cấu trúc file Excel gốc để mở lại trên Desktop .exe */
export function buildOriginalFormatWorkbook(citizens, excelMeta = null) {
  const XLSX = getXLSX();
  const meta = excelMeta?.columnDefs?.length
    ? excelMeta
    : {
        sheetName: "Sheet1",
        hasQuanHe: true,
        columnDefs: [
          { key: "col_1", title: "STT", colIdx: 1 },
          { key: "col_2", title: "HỌ VÀ TÊN", colIdx: 2 },
          { key: "col_3", title: "Quan hệ", colIdx: 3 },
          { key: "col_4", title: "NS", colIdx: 4 },
          { key: "col_5", title: "GT", colIdx: 5 },
          { key: "col_6", title: "DDCN", colIdx: 6 },
          { key: "col_7", title: "Ngày cấp", colIdx: 7 },
          { key: "col_8", title: "NƠIĐKCƯTRÚ", colIdx: 8 },
          { key: "col_9", title: "ẤP CŨ", colIdx: 9 },
          { key: "col_10", title: "GHI CHÚ", colIdx: 10 },
          { key: "col_11", title: "SĐT", colIdx: 11 },
          { key: "col_12", title: "KSK", colIdx: 12 },
          { key: "col_13", title: "Lý do", colIdx: 13 },
          { key: "col_14", title: "Ghi chú", colIdx: 14 },
          { key: "col_15", title: "Mã hộ (HSCT)", colIdx: 15 },
          { key: "col_16", title: "Số thẻ BHYT", colIdx: 16 },
          { key: "col_17", title: "Dân tộc", colIdx: 17 },
          { key: "col_18", title: "Trình độ văn hóa", colIdx: 18 },
          { key: "col_19", title: "Tình trạng hôn nhân", colIdx: 19 },
          { key: "col_20", title: "CTV_YT", colIdx: 20 }
        ],
        maHoColKey: "col_15",
        bhytColKey: "col_16",
        danTocColKey: "col_17",
        tdvhColKey: "col_18",
        honNhanColKey: "col_19",
        ctvYtColKey: "col_20",
        rawHeaderRows: [
          ["CÔNG AN THÀNH PHỐ HỒ CHÍ MINH", "", "", "", "", "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"],
          ["CÔNG AN XÃ PHÚ HÒA ĐÔNG", "", "", "", "", "Độc lập - Tự do - Hạnh phúc"],
          ["", "", "", "", "", `Phú Hòa Đông, ngày ${pad2(new Date().getDate())} tháng ${pad2(new Date().getMonth() + 1)} năm ${new Date().getFullYear()}`],
          [],
          ["DANH SÁCH CÔNG DÂN ĐANG CƯ TRÚ TRÊN ĐỊA BÀN ẤP 1 - XÃ PHÚ HÒA ĐÔNG"],
          [`Tổng: ${citizens.length} nhân khẩu`]
        ]
      };

  const aoa = [];
  for (const r of meta.rawHeaderRows || []) {
    aoa.push([...r]);
  }
  const headerStartRow = aoa.length;
  aoa.push(meta.columnDefs.map((cd) => cd.title));

  citizens.forEach((rec, idx) => {
    const cv = syncRecordToColValues(rec, meta);
    aoa.push(
      meta.columnDefs.map((cd) => {
        if (cd.key === "col_1" && (cv[cd.key] === undefined || cv[cd.key] === "")) {
          return String(idx + 1);
        }
        const v = cv[cd.key];
        return v === null || v === undefined ? "" : String(v);
      })
    );
  });

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws["!cols"] = meta.columnDefs.map((cd) => {
    const t = cd.title.toLowerCase();
    if (t.includes("địa chỉ") || t.includes("cư trú")) return { wch: 30 };
    if (t.includes("họ") && t.includes("tên")) return { wch: 24 };
    if (t.includes("cccd") || t.includes("ddcn") || t.includes("bhyt")) return { wch: 18 };
    if (t.includes("stt") || t.includes("gt")) return { wch: 8 };
    return { wch: 15 };
  });
  forceTextCellsInSheet(ws, meta.columnDefs.length, headerStartRow + 1);

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, meta.sheetName || "Sheet1");
  return wb;
}

export function exportOriginalFormatExcel(citizens, excelMeta = null) {
  const wb = buildOriginalFormatWorkbook(citizens, excelMeta);
  const fileName = `NhanKhau_AP1_ChuanGoc_${getDateStamp()}.xlsx`;
  return triggerWorkbookDownload(wb, fileName);
}

/** Tạo workbook Báo cáo Tổng hợp 16 cột A..P đúng cấu trúc report_generator.py */
export function buildSummaryReportWorkbook(records) {
  const XLSX = getXLSX();
  const { rows, totRow } = calculateSummaryData(records);
  const keys = [
    "ts_ho", "ho_tt", "ho_tam", "ho_kb", "ho_tro", "ho_kdp",
    "ts_nk", "nam", "nu", "nk_tt", "nk_tam", "nk_kb", "nk_tro", "nk_kdp", "nk_chet"
  ];

  const aoa = [
    [],
    ["BẢNG TỔNG HỢP NHÂN KHẨU ẤP 1"],
    [],
    ["Ấp", "Tổng số hộ", "", "", "", "", "", "Tổng số nhân khẩu", "", "", "", "", "", "", "", ""],
    [
      "",
      "TS hộ", "Thường trú thực tế", "Tạm trú", "Khai báo", "Nhà trọ", "Không địa phương",
      "TS nhân khẩu", "Nam", "Nữ", "Thường trú thực tế", "Tạm trú", "Khai báo", "Nhà trọ", "Không địa phương", "Chết"
    ],
    []
  ];

  for (const r of rows) {
    aoa.push([r.ap, ...keys.map((k) => r[k])]);
  }
  aoa.push([totRow.ap, ...keys.map((k) => totRow[k])]);

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws["!merges"] = [
    { s: { r: 1, c: 0 }, e: { r: 1, c: 15 } },
    { s: { r: 3, c: 0 }, e: { r: 5, c: 0 } },
    { s: { r: 3, c: 1 }, e: { r: 3, c: 6 } },
    { s: { r: 3, c: 7 }, e: { r: 3, c: 15 } },
    ...Array.from({ length: 15 }, (_, idx) => ({
      s: { r: 4, c: idx + 1 },
      e: { r: 5, c: idx + 1 }
    }))
  ];
  ws["!cols"] = [
    { wch: 15 }, { wch: 11 }, { wch: 14 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 15 },
    { wch: 13 }, { wch: 9 }, { wch: 9 }, { wch: 14 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 15 }, { wch: 9 }
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "TongHopNhanHoKhau");
  return wb;
}

export function exportSummaryReportExcel(records) {
  const wb = buildSummaryReportWorkbook(records);
  const fileName = `Bang_Tong_Hop_Nhan_Khau_Ap1_${getDateStamp()}.xlsx`;
  return triggerWorkbookDownload(wb, fileName);
}

/** Mở cửa sổ in A4 ngang chuẩn tiếng Việt để in trực tiếp hoặc Lưu PDF */
export function printListOrSummaryPdf({
  mode = "list",
  records = [],
  selectedColKeys = [],
  columnOptions = [],
  title = "DANH SÁCH NHÂN KHẨU ẤP 1 - XÃ PHÚ HÒA ĐÔNG"
}) {
  const todayStr = formatDateDDMMYYYY(new Date());
  let bodyHtml = "";

  if (mode === "summary") {
    const { rows, totRow } = calculateSummaryData(records);
    const keys = [
      "ts_ho", "ho_tt", "ho_tam", "ho_kb", "ho_tro", "ho_kdp",
      "ts_nk", "nam", "nu", "nk_tt", "nk_tam", "nk_kb", "nk_tro", "nk_kdp", "nk_chet"
    ];
    bodyHtml = `
      <table>
        <thead>
          <tr>
            <th rowspan="2">Ấp</th>
            <th colspan="6">Tổng số hộ</th>
            <th colspan="9">Tổng số nhân khẩu</th>
          </tr>
          <tr>
            <th>TS hộ</th><th>Thường trú thực tế</th><th>Tạm trú</th><th>Khai báo</th><th>Nhà trọ</th><th>Không ĐP</th>
            <th>TS NK</th><th>Nam</th><th>Nữ</th><th>Thường trú thực tế</th><th>Tạm trú</th><th>Khai báo</th><th>Nhà trọ</th><th>Không ĐP</th><th>Chết</th>
          </tr>
        </thead>
        <tbody>
          ${rows
            .map(
              (r) => `
            <tr>
              <td class="left bold">${escapeHtml(r.ap)}</td>
              ${keys.map((k) => `<td class="num">${Number(r[k]).toLocaleString("vi-VN")}</td>`).join("")}
            </tr>
          `
            )
            .join("")}
          <tr class="total-row">
            <td class="left bold">${escapeHtml(totRow.ap)}</td>
            ${keys.map((k) => `<td class="num bold">${Number(totRow[k]).toLocaleString("vi-VN")}</td>`).join("")}
          </tr>
        </tbody>
      </table>
    `;
  } else {
    const activeCols = columnOptions.filter((c) => selectedColKeys.includes(c.key));
    bodyHtml = `
      <table>
        <thead>
          <tr>
            ${activeCols.map((c) => `<th>${escapeHtml(c.title)}</th>`).join("")}
          </tr>
        </thead>
        <tbody>
          ${records
            .map(
              (rec, idx) => `
            <tr>
              ${activeCols.map((c) => `<td>${escapeHtml(c.get(rec, idx))}</td>`).join("")}
            </tr>
          `
            )
            .join("")}
        </tbody>
      </table>
    `;
  }

  const win = window.open("", "_blank", "width=1100,height=760");
  if (!win) {
    throw new Error("Trình duyệt đang chặn cửa sổ bật lên (Popup). Hãy cho phép mở popup để in/xuất PDF.");
  }
  win.document.write(`
    <!DOCTYPE html>
    <html lang="vi">
    <head>
      <meta charset="UTF-8" />
      <title>${escapeHtml(title)}</title>
      <style>
        @page { size: A4 landscape; margin: 12mm; }
        body { font-family: "Times New Roman", "Segoe UI", Arial, sans-serif; color: #000; margin: 0; padding: 14px; font-size: 11px; }
        .doc-head { display: flex; justify-content: space-between; text-align: center; margin-bottom: 12px; font-size: 11.5px; }
        .doc-title { text-align: center; font-size: 16px; font-weight: bold; margin: 8px 0 4px; text-transform: uppercase; }
        .doc-sub { text-align: center; font-size: 11px; margin-bottom: 12px; color: #333; }
        table { width: 100%; border-collapse: collapse; table-layout: auto; }
        th, td { border: 1px solid #222; padding: 4px 5px; font-size: 10px; vertical-align: middle; }
        th { background: #E2E8F0; font-weight: bold; text-align: center; }
        .num { text-align: center; font-variant-numeric: tabular-nums; }
        .left { text-align: left; }
        .bold { font-weight: bold; }
        .total-row td { background: #F1F5F9; font-weight: bold; }
        .no-print { margin-bottom: 12px; text-align: right; }
        .print-btn { background: #0B3D91; color: #fff; border: none; padding: 8px 16px; border-radius: 6px; font-weight: bold; cursor: pointer; }
        @media print { .no-print { display: none; } body { padding: 0; } }
      </style>
    </head>
    <body>
      <div class="no-print">
        <button class="print-btn" onclick="window.print()">In / Lưu PDF (A4 Ngang)</button>
      </div>
      <div class="doc-head">
        <div><div><strong>BAN NHÂN DÂN ẤP 1</strong></div><div>Xã Phú Hòa Đông</div></div>
        <div><div><strong>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</strong></div><div><em>Độc lập - Tự do - Hạnh phúc</em></div></div>
      </div>
      <div class="doc-title">${escapeHtml(title)}</div>
      <div class="doc-sub">Ngày xuất: ${todayStr} · Tổng cộng: ${records.length.toLocaleString("vi-VN")} nhân khẩu</div>
      ${bodyHtml}
      <script>window.addEventListener('load', () => setTimeout(() => window.print(), 300));</script>
    </body>
    </html>
  `);
  win.document.close();
}
