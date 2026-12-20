/**
 * BỘ TÍNH TOÁN BÁO CÁO & GOM NHÓM HỘ GIA ĐÌNH
 * Port chính xác 1-1 từ report_generator.py và excel_handler.py
 */
import { getRelationshipPriority, normalizeAddress } from "./utils.js";

function getGhiChu(rec) {
  return String(rec?.loaiCuTru ?? rec?.ghiChu ?? "").trim();
}

export function isKhongDiaPhuong(rec) {
  const note = `${rec?.ghiChuKhac ?? ""} ${rec?.ghiChuExtra ?? ""} ${getGhiChu(rec)}`.toLowerCase();
  return [
    "không địa phương",
    "không có ở địa phương",
    "khong dia phuong",
    "khong co o dia phuong"
  ].some((k) => note.includes(k));
}

export function isNhaTro(rec) {
  const note = `${rec?.ghiChuKhac ?? ""} ${rec?.ghiChuExtra ?? ""} ${getGhiChu(rec)} ${rec?.diaChi ?? ""}`.toLowerCase();
  const trimmed = note.trim();
  return (
    note.includes("nhà trọ") ||
    note.includes("nha tro") ||
    note.includes("ở trọ") ||
    note.includes("phòng trọ") ||
    note.includes(" trọ") ||
    trimmed === "trọ" ||
    trimmed === "tro"
  );
}

export function isChet(rec) {
  if (!rec) return false;
  if (rec.isChet) return true;
  if (String(rec.ngayChet ?? "").trim() !== "" || String(rec.ghiChuChet ?? "").trim() !== "") {
    return true;
  }
  const note = `${rec.ghiChuKhac ?? ""} ${rec.ghiChuExtra ?? ""} ${getGhiChu(rec)} ${rec.colL ?? ""} ${rec.quanHe ?? ""}`.toLowerCase();
  return (
    note.includes("chết") ||
    note.includes("chet") ||
    note.includes("tử vong") ||
    note.includes("tu vong")
  );
}

export function isChuHo(rec) {
  const qh = String(rec?.quanHe ?? "").normalize("NFC").toLowerCase();
  return qh.includes("chủ hộ") || qh === "chu ho" || qh === "chu_ho";
}

export function getHouseholdRecords(recs) {
  return (recs || []).filter((r) => isChuHo(r));
}

/**
 * Tính đủ 15 chỉ tiêu thống kê theo Ấp + dòng Tổng khớp 100% report_generator.py
 */
export function calculateSummaryData(records) {
  const hamletOrder = ["Bến Cỏ", "Bến Cỏ 2", "Phú Bình", "Ấp 1"];
  const hamletGroups = {};
  for (const h of hamletOrder) hamletGroups[h] = [];
  hamletGroups["Khác"] = [];

  for (const r of records || []) {
    const apLower = String(r?.ap ?? "").trim().toLowerCase();
    if (apLower.includes("bến cỏ 2")) {
      hamletGroups["Bến Cỏ 2"].push(r);
    } else if (apLower.includes("bến cỏ")) {
      hamletGroups["Bến Cỏ"].push(r);
    } else if (apLower.includes("phú bình")) {
      hamletGroups["Phú Bình"].push(r);
    } else if (apLower.includes("1")) {
      hamletGroups["Ấp 1"].push(r);
    } else {
      hamletGroups["Khác"].push(r);
    }
  }

  const metricKeys = [
    "ts_ho", "ho_tt", "ho_tam", "ho_kb", "ho_tro", "ho_kdp",
    "ts_nk", "nam", "nu", "nk_tt", "nk_tam", "nk_kb", "nk_tro", "nk_kdp", "nk_chet"
  ];
  const tot = {};
  for (const k of metricKeys) tot[k] = 0;

  const rows = [];
  const order = hamletGroups["Khác"].length ? [...hamletOrder, "Khác"] : hamletOrder;

  for (const hName of order) {
    const recs = hamletGroups[hName];
    if (!recs.length) continue;

    const ts_nk = recs.length;
    const nam = recs.filter((r) => String(r?.gioiTinh ?? "").trim().toLowerCase() === "nam").length;
    const nu = recs.filter((r) => {
      const g = String(r?.gioiTinh ?? "").trim().toLowerCase();
      return g === "nữ" || g === "nu";
    }).length;

    const hoRecs = getHouseholdRecords(recs);
    const ts_ho = hoRecs.length;

    const ho_tt = hoRecs.filter((r) => getGhiChu(r).toLowerCase() === "thường trú").length;
    const ho_tam = hoRecs.filter((r) => getGhiChu(r).toLowerCase() === "tạm trú").length;
    const ho_kb = hoRecs.filter((r) => getGhiChu(r).toLowerCase() === "khai báo").length;
    const ho_tro = hoRecs.filter((r) => isNhaTro(r)).length;
    const ho_kdp = hoRecs.filter((r) => isKhongDiaPhuong(r)).length;

    const nk_tt = recs.filter((r) => getGhiChu(r).toLowerCase() === "thường trú").length;
    const nk_tam = recs.filter((r) => getGhiChu(r).toLowerCase() === "tạm trú").length;
    const nk_kb = recs.filter((r) => getGhiChu(r).toLowerCase() === "khai báo").length;
    const nk_tro = recs.filter((r) => isNhaTro(r)).length;
    const nk_kdp = recs.filter((r) => isKhongDiaPhuong(r)).length;
    const nk_chet = recs.filter((r) => isChet(r)).length;

    const rowData = {
      ap: hName,
      ts_ho, ho_tt, ho_tam, ho_kb, ho_tro, ho_kdp,
      ts_nk, nam, nu, nk_tt, nk_tam, nk_kb, nk_tro, nk_kdp, nk_chet
    };
    rows.push(rowData);
    for (const k of metricKeys) tot[k] += rowData[k];
  }

  return { rows, totRow: { ap: "Tổng", ...tot } };
}

/**
 * Lấy toàn bộ thành viên cùng hộ khớp 100% excel_handler.py:
 * Ưu tiên Mã hộ (HSCT); nếu không có thì gom theo địa chỉ chuẩn hóa.
 */
export function getHouseholdMembers(allRecords, targetRec, hasMaHoCol = false) {
  if (!targetRec) return [];
  const maHoNorm = String(targetRec.maHo ?? "").trim().toUpperCase();
  const sortFn = (a, b) => {
    const pDiff = getRelationshipPriority(a.quanHe) - getRelationshipPriority(b.quanHe);
    if (pDiff !== 0) return pDiff;
    return (a.rowIdx ?? a.id ?? 0) - (b.rowIdx ?? b.id ?? 0);
  };

  if (maHoNorm) {
    const members = allRecords.filter((r) => String(r.maHo ?? "").trim().toUpperCase() === maHoNorm);
    if (members.length) return members.sort(sortFn);
  }

  const addrNorm = normalizeAddress(targetRec.diaChi);
  if (!addrNorm) return [targetRec];

  let members;
  if (hasMaHoCol) {
    members = allRecords.filter(
      (r) => normalizeAddress(r.diaChi) === addrNorm && !String(r.maHo ?? "").trim()
    );
    if (!members.length) {
      members = allRecords.filter((r) => normalizeAddress(r.diaChi) === addrNorm);
    }
  } else {
    members = allRecords.filter((r) => normalizeAddress(r.diaChi) === addrNorm);
  }
  return members.sort(sortFn);
}

/**
 * Gom nhóm danh sách hộ gia đình (ưu tiên mã hộ nếu có, fallback địa chỉ chuẩn hóa)
 */
export function getGroupedHouseholds(records) {
  const map = new Map();
  for (const c of records || []) {
    const maHoNorm = String(c.maHo ?? "").trim().toUpperCase();
    const addrNorm = normalizeAddress(c.diaChi);
    const key = maHoNorm ? `MAHO::${maHoNorm}` : `ADDR::${addrNorm || c.id}`;

    if (!map.has(key)) {
      map.set(key, {
        key,
        diaChi: c.diaChi || "—",
        ap: c.ap || "—",
        maHo: c.maHo || "—",
        ctvYt: c.ctvYt || "—",
        loaiCuTru: c.loaiCuTru || "",
        members: []
      });
    }
    map.get(key).members.push(c);
  }

  const result = [];
  for (const h of map.values()) {
    h.members.sort((a, b) => {
      const pDiff = getRelationshipPriority(a.quanHe) - getRelationshipPriority(b.quanHe);
      if (pDiff !== 0) return pDiff;
      return (a.rowIdx ?? a.id ?? 0) - (b.rowIdx ?? b.id ?? 0);
    });
    h.chuHo = h.members.find((m) => isChuHo(m)) || h.members[0];
    result.push(h);
  }
  return result;
}
