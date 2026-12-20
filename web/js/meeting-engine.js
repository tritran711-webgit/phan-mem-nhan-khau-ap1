/**
 * MÔ-ĐUN QUẢN LÝ LỊCH HỌP CÔNG TÁC (MODULE 6)
 * - Hỗ trợ chọn địa điểm cố định (HT-ĐU, UBND, CAX) hoặc tự nhập.
 * - Đính kèm, nén ảnh tự động, lưu cục bộ (IndexedDB + localStorage metadata),
 *   xem nhanh & tải file (giấy mời, tài liệu họp).
 * - Tính toán trạng thái & đếm ngược thời gian diễn ra theo thời gian thực.
 * - Xuất Excel (.xlsx), In/PDF A4, và tải file lịch (.ics) nhắc giờ trên điện thoại.
 */
import { escapeHtml } from "./utils.js";

export const MEETING_LOCATION_PRESETS = [
  { value: "HT-ĐU", label: "HT-ĐU (Hội trường Đảng ủy)" },
  { value: "UBND", label: "UBND (Ủy ban Nhân dân)" },
  { value: "CAX", label: "CAX (Công an Xã)" }
];

export const CUSTOM_LOCATION_VALUE = "__CUSTOM__";
export const MAX_CLOUD_FILE_BYTES = 2 * 1024 * 1024; // 2 MB/file cho đồng bộ Cloud
export const MAX_CLOUD_TOTAL_BYTES = 8 * 1024 * 1024; // Tổng tối đa 8 MB tệp đính kèm đồng bộ Cloud
export const MAX_LOCAL_FILE_BYTES = 15 * 1024 * 1024; // 15 MB/file lưu cục bộ IndexedDB
export const MEETINGS_STORAGE_KEY = "nk_ap1_meetings_v1";

const IDB_NAME = "nk_ap1_meeting_files_db";
const IDB_STORE = "files";
const IDB_VERSION = 1;
const PRESET_VALUES = new Set(MEETING_LOCATION_PRESETS.map((p) => p.value));
const ONGOING_DURATION_MS = 2 * 60 * 60 * 1000; // 2 giờ
const URGENT_WINDOW_MS = 2 * 60 * 60 * 1000; // 2 giờ
const ALERT_WINDOW_MS = 24 * 60 * 60 * 1000; // 24 giờ

const WEEKDAYS_VI = [
  "Chủ Nhật",
  "Thứ Hai",
  "Thứ Ba",
  "Thứ Tư",
  "Thứ Năm",
  "Thứ Sáu",
  "Thứ Bảy"
];

function pad2(n) {
  return String(n).padStart(2, "0");
}

function getTodayDateStr(now = new Date()) {
  return `${now.getFullYear()}-${pad2(now.getMonth() + 1)}-${pad2(now.getDate())}`;
}

export function createMeetingId() {
  return `mtg_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
}

export function createAttachmentId() {
  return `att_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
}

export function formatFileSize(bytes) {
  const n = Number(bytes) || 0;
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1).replace(/\.0$/, "")} KB`;
  return `${(n / (1024 * 1024)).toFixed(2).replace(/\.?0+$/, "")} MB`;
}

export function normalizeAttachmentMeta(att) {
  if (!att || typeof att !== "object") return null;
  const id = String(att.id || createAttachmentId()).trim();
  const name = String(att.name || "tai-lieu").trim();
  const type = String(att.type || "application/octet-stream").trim();
  const size = Math.max(0, Number(att.size) || 0);
  const meta = {
    id,
    name,
    type,
    size,
    localOnly: Boolean(att.localOnly)
  };
  if (typeof att.dataUrl === "string" && att.dataUrl.startsWith("data:")) {
    meta.dataUrl = att.dataUrl;
  }
  return meta;
}

export function normalizeMeeting(raw) {
  if (!raw || typeof raw !== "object") return null;
  const nowIso = new Date().toISOString();
  const location = String(raw.location || "").trim();
  let locationPreset = String(raw.locationPreset || "").trim();
  if (!locationPreset) {
    locationPreset = PRESET_VALUES.has(location) ? location : CUSTOM_LOCATION_VALUE;
  } else if (locationPreset !== CUSTOM_LOCATION_VALUE && !PRESET_VALUES.has(locationPreset)) {
    locationPreset = CUSTOM_LOCATION_VALUE;
  }

  const finalLocation =
    locationPreset !== CUSTOM_LOCATION_VALUE ? locationPreset : location;

  const attachments = Array.isArray(raw.attachments)
    ? raw.attachments.map(normalizeAttachmentMeta).filter(Boolean)
    : [];

  return {
    id: String(raw.id || createMeetingId()).trim(),
    date: String(raw.date || getTodayDateStr()).trim(),
    time: String(raw.time || "08:00").trim().slice(0, 5),
    locationPreset,
    location: finalLocation,
    content: String(raw.content || "").trim(),
    attachments,
    createdAt: raw.createdAt || nowIso,
    updatedAt: raw.updatedAt || nowIso
  };
}

// ============================================================================
// LOCALSTORAGE (METADATA ONLY)
// ============================================================================
export function loadMeetingsLocal() {
  try {
    if (typeof localStorage === "undefined") return [];
    const raw = localStorage.getItem(MEETINGS_STORAGE_KEY);
    if (!raw) return [];
    const arr = JSON.parse(raw);
    if (!Array.isArray(arr)) return [];
    return arr.map(normalizeMeeting).filter(Boolean);
  } catch {
    return [];
  }
}

export function saveMeetingsLocal(meetings) {
  try {
    if (typeof localStorage === "undefined") return;
    const list = (Array.isArray(meetings) ? meetings : [])
      .map(normalizeMeeting)
      .filter(Boolean)
      .map((m) => ({
        ...m,
        // Không ghi dataUrl dung lượng lớn vào localStorage để tránh vượt hạn mức 5MB
        attachments: m.attachments.map(({ id, name, type, size, localOnly }) => ({
          id,
          name,
          type,
          size,
          localOnly: Boolean(localOnly)
        }))
      }));
    localStorage.setItem(MEETINGS_STORAGE_KEY, JSON.stringify(list));
  } catch {}
}

// ============================================================================
// INDEXEDDB (FILE BLOBS / DATAURLS)
// ============================================================================
function openMeetingFilesDb() {
  return new Promise((resolve) => {
    try {
      if (typeof indexedDB === "undefined" || !indexedDB?.open) {
        resolve(null);
        return;
      }
      const req = indexedDB.open(IDB_NAME, IDB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(IDB_STORE)) {
          db.createObjectStore(IDB_STORE, { keyPath: "id" });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
      req.onblocked = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function saveMeetingFileBlob(att) {
  if (!att?.id || !att?.dataUrl) return false;
  const db = await openMeetingFilesDb();
  if (!db) return false;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, "readwrite");
      tx.objectStore(IDB_STORE).put({
        id: att.id,
        name: att.name || "tai-lieu",
        type: att.type || "application/octet-stream",
        size: Number(att.size) || 0,
        dataUrl: att.dataUrl
      });
      tx.oncomplete = () => {
        db.close();
        resolve(true);
      };
      tx.onerror = () => {
        db.close();
        resolve(false);
      };
    } catch {
      try { db.close(); } catch {}
      resolve(false);
    }
  });
}

export async function getMeetingFileBlob(id) {
  if (!id) return null;
  const db = await openMeetingFilesDb();
  if (!db) return null;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, "readonly");
      const req = tx.objectStore(IDB_STORE).get(id);
      req.onsuccess = () => {
        db.close();
        resolve(req.result || null);
      };
      req.onerror = () => {
        db.close();
        resolve(null);
      };
    } catch {
      try { db.close(); } catch {}
      resolve(null);
    }
  });
}

export async function deleteMeetingFileBlob(id) {
  if (!id) return false;
  const db = await openMeetingFilesDb();
  if (!db) return false;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, "readwrite");
      tx.objectStore(IDB_STORE).delete(id);
      tx.oncomplete = () => {
        db.close();
        resolve(true);
      };
      tx.onerror = () => {
        db.close();
        resolve(false);
      };
    } catch {
      try { db.close(); } catch {}
      resolve(false);
    }
  });
}

/**
 * Đồng bộ hai chiều giữa RAM và IndexedDB:
 * - Nếu attachment chưa có dataUrl -> nạp từ IndexedDB.
 * - Nếu attachment từ Cloud/backup có dataUrl -> ghi đệm vào IndexedDB.
 */
export async function hydrateMeetingsFromLocalDb(meetings) {
  if (!Array.isArray(meetings) || !meetings.length) return meetings;
  for (const m of meetings) {
    if (!Array.isArray(m?.attachments)) continue;
    for (const att of m.attachments) {
      if (!att?.id) continue;
      if (att.dataUrl) {
        await saveMeetingFileBlob(att);
      } else {
        const stored = await getMeetingFileBlob(att.id);
        if (stored?.dataUrl) {
          att.dataUrl = stored.dataUrl;
          if (!att.size && stored.size) att.size = stored.size;
          if (!att.type && stored.type) att.type = stored.type;
        }
      }
    }
  }
  return meetings;
}

/**
 * Chuẩn bị bản sao danh sách lịch họp để đưa vào gói mã hóa AES-256-GCM.
 * Giữ dataUrl cho file <= 2MB (tổng tối đa 8MB), file lớn hơn chỉ giữ metadata (localOnly: true).
 */
export function prepareMeetingsForCloudSync(meetings) {
  let usedBytes = 0;
  return (Array.isArray(meetings) ? meetings : [])
    .map(normalizeMeeting)
    .filter(Boolean)
    .map((m) => ({
      ...m,
      attachments: m.attachments.map((att) => {
        const size = Number(att.size) || 0;
        const canSync =
          Boolean(att.dataUrl) &&
          size <= MAX_CLOUD_FILE_BYTES &&
          usedBytes + size <= MAX_CLOUD_TOTAL_BYTES;
        if (canSync) {
          usedBytes += size;
          return {
            id: att.id,
            name: att.name,
            type: att.type,
            size,
            localOnly: false,
            dataUrl: att.dataUrl
          };
        }
        return {
          id: att.id,
          name: att.name,
          type: att.type,
          size,
          localOnly: Boolean(att.localOnly || att.dataUrl || size > MAX_CLOUD_FILE_BYTES)
        };
      })
    }));
}

// ============================================================================
// ĐỌC, NÉN ẢNH, XEM NHANH & TẢI TỆP ĐÍNH KÈM
// ============================================================================
function readFileAsDataUrl(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ""));
    reader.onerror = () => reject(new Error(`Không thể đọc tệp "${file?.name || ""}".`));
    reader.readAsDataURL(file);
  });
}

function estimateDataUrlBytes(dataUrl) {
  const commaIdx = String(dataUrl || "").indexOf(",");
  if (commaIdx === -1) return 0;
  const b64 = dataUrl.slice(commaIdx + 1);
  const padding = b64.endsWith("==") ? 2 : b64.endsWith("=") ? 1 : 0;
  return Math.max(0, Math.floor((b64.length * 3) / 4) - padding);
}

async function compressImageIfNeeded(file, rawDataUrl) {
  if (!String(file?.type || "").startsWith("image/") || file.size <= 600 * 1024) {
    return { dataUrl: rawDataUrl, type: file.type || "image/jpeg", size: file.size };
  }
  if (typeof document === "undefined" || typeof Image === "undefined") {
    return { dataUrl: rawDataUrl, type: file.type || "image/jpeg", size: file.size };
  }
  try {
    const img = await new Promise((resolve, reject) => {
      const i = new Image();
      i.onload = () => resolve(i);
      i.onerror = reject;
      i.src = rawDataUrl;
    });
    const maxDim = 1600;
    let { width, height } = img;
    if (width > maxDim || height > maxDim) {
      const ratio = Math.min(maxDim / width, maxDim / height);
      width = Math.max(1, Math.round(width * ratio));
      height = Math.max(1, Math.round(height * ratio));
    }
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext("2d");
    if (!ctx) {
      return { dataUrl: rawDataUrl, type: file.type || "image/jpeg", size: file.size };
    }
    ctx.drawImage(img, 0, 0, width, height);
    const compressedUrl = canvas.toDataURL("image/jpeg", 0.82);
    const compressedSize = estimateDataUrlBytes(compressedUrl);
    if (compressedSize > 0 && compressedSize < file.size) {
      return { dataUrl: compressedUrl, type: "image/jpeg", size: compressedSize };
    }
  } catch {}
  return { dataUrl: rawDataUrl, type: file.type || "image/jpeg", size: file.size };
}

export async function readFileForMeetingAttachment(file) {
  if (!file) throw new Error("Không tìm thấy tệp đã chọn.");
  if (file.size > MAX_LOCAL_FILE_BYTES) {
    throw new Error(
      `Tệp "${file.name}" (${formatFileSize(file.size)}) vượt quá giới hạn tối đa ${formatFileSize(MAX_LOCAL_FILE_BYTES)}.`
    );
  }
  const rawDataUrl = await readFileAsDataUrl(file);
  const processed = await compressImageIfNeeded(file, rawDataUrl);
  const att = {
    id: createAttachmentId(),
    name: file.name || "tai-lieu",
    type: processed.type || file.type || "application/octet-stream",
    size: processed.size || file.size || estimateDataUrlBytes(processed.dataUrl),
    localOnly: (processed.size || file.size) > MAX_CLOUD_FILE_BYTES,
    dataUrl: processed.dataUrl
  };
  await saveMeetingFileBlob(att);
  return att;
}

export function dataUrlToBlob(dataUrl) {
  const s = String(dataUrl || "");
  const commaIdx = s.indexOf(",");
  if (commaIdx === -1) {
    throw new Error("Dữ liệu tệp không hợp lệ.");
  }
  const header = s.slice(0, commaIdx);
  const b64 = s.slice(commaIdx + 1);
  const mimeMatch = header.match(/data:([^;]+)/);
  const mime = mimeMatch ? mimeMatch[1] : "application/octet-stream";
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new Blob([bytes], { type: mime });
}

export async function resolveAttachmentDataUrl(att) {
  if (!att) return null;
  if (typeof att.dataUrl === "string" && att.dataUrl.startsWith("data:")) {
    return att.dataUrl;
  }
  const stored = await getMeetingFileBlob(att.id);
  if (stored?.dataUrl) {
    att.dataUrl = stored.dataUrl;
    return stored.dataUrl;
  }
  return null;
}

export async function downloadMeetingAttachment(att) {
  const dataUrl = await resolveAttachmentDataUrl(att);
  if (!dataUrl) {
    throw new Error(
      `Không tìm thấy nội dung tệp "${att?.name || ""}" trên thiết bị này (có thể tệp chỉ lưu cục bộ ở máy đã tải lên).`
    );
  }
  const blob = dataUrlToBlob(dataUrl);
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = att.name || "tai-lieu";
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

export async function openAttachmentInNewTab(att) {
  const dataUrl = await resolveAttachmentDataUrl(att);
  if (!dataUrl) {
    throw new Error(
      `Không tìm thấy nội dung tệp "${att?.name || ""}" trên thiết bị này.`
    );
  }
  const blob = dataUrlToBlob(dataUrl);
  const url = URL.createObjectURL(blob);
  const win = window.open(url, "_blank", "noopener,noreferrer");
  if (!win) {
    // Fallback tải về nếu trình duyệt chặn popup
    const link = document.createElement("a");
    link.href = url;
    link.download = att.name || "tai-lieu";
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  }
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

// ============================================================================
// TÍNH TOÁN THỜI GIAN DIỄN RA & TRẠNG THÁI THỜI GIAN THỰC
// ============================================================================
export function parseMeetingDateTime(dateStr, timeStr = "08:00") {
  const dMatch = String(dateStr || "").trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!dMatch) return null;
  const year = Number(dMatch[1]);
  const month = Number(dMatch[2]);
  const day = Number(dMatch[3]);
  const tMatch = String(timeStr || "00:00").trim().match(/^(\d{1,2}):(\d{1,2})/);
  const hour = tMatch ? Number(tMatch[1]) : 0;
  const minute = tMatch ? Number(tMatch[2]) : 0;
  const d = new Date(year, month - 1, day, hour, minute, 0, 0);
  return Number.isNaN(d.getTime()) ? null : d;
}

export function formatVietnameseDate(dateStr) {
  const d = parseMeetingDateTime(dateStr, "00:00");
  if (!d) return String(dateStr || "—");
  const weekday = WEEKDAYS_VI[d.getDay()];
  return `${weekday}, ${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()}`;
}

export function formatDurationVN(totalMinutes) {
  const mins = Math.max(0, Math.round(Number(totalMinutes) || 0));
  if (mins < 60) return `${mins} phút`;
  const days = Math.floor(mins / (60 * 24));
  const remAfterDays = mins % (60 * 24);
  const hours = Math.floor(remAfterDays / 60);
  const remMins = remAfterDays % 60;
  if (days > 0) {
    return hours > 0 ? `${days} ngày ${hours} giờ` : `${days} ngày`;
  }
  return remMins > 0 ? `${hours} giờ ${remMins} phút` : `${hours} giờ`;
}

function isSameCalendarDay(a, b) {
  return (
    a.getFullYear() === b.getFullYear() &&
    a.getMonth() === b.getMonth() &&
    a.getDate() === b.getDate()
  );
}

export function getMeetingStatus(meeting, now = new Date()) {
  const startDate = parseMeetingDateTime(meeting?.date, meeting?.time || "00:00");
  const dateFormatted = formatVietnameseDate(meeting?.date);
  const timeFormatted = String(meeting?.time || "—").slice(0, 5);
  if (!startDate) {
    return {
      state: "past",
      diffMs: 0,
      badgeClass: "badge-slate",
      label: "Chưa rõ ngày",
      countdownText: "Chưa rõ thời gian",
      isAlertable: false,
      dateFormatted,
      timeFormatted,
      startDate: null
    };
  }

  const diffMs = startDate.getTime() - now.getTime();
  const absMins = Math.floor(Math.abs(diffMs) / 60000);
  const ceilMins = Math.ceil(Math.abs(diffMs) / 60000);

  if (diffMs <= 0 && diffMs > -ONGOING_DURATION_MS) {
    return {
      state: "ongoing",
      diffMs,
      badgeClass: "badge-emerald",
      label: "Đang diễn ra",
      countdownText:
        absMins < 1
          ? "Đang bắt đầu ngay bây giờ"
          : `Đang diễn ra (đã qua ${formatDurationVN(absMins)})`,
      isAlertable: true,
      dateFormatted,
      timeFormatted,
      startDate
    };
  }

  if (diffMs > 0 && diffMs <= URGENT_WINDOW_MS) {
    return {
      state: "urgent",
      diffMs,
      badgeClass: "badge-rose",
      label: "Sắp diễn ra",
      countdownText: `Sắp diễn ra · Còn ${formatDurationVN(Math.max(1, ceilMins))}`,
      isAlertable: true,
      dateFormatted,
      timeFormatted,
      startDate
    };
  }

  if (diffMs > URGENT_WINDOW_MS && isSameCalendarDay(startDate, now)) {
    return {
      state: "today",
      diffMs,
      badgeClass: "badge-gold",
      label: "Hôm nay",
      countdownText: `Hôm nay · Còn ${formatDurationVN(ceilMins)}`,
      isAlertable: diffMs <= ALERT_WINDOW_MS,
      dateFormatted,
      timeFormatted,
      startDate
    };
  }

  if (diffMs > 0) {
    const tomorrow = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
    const isTomorrow = isSameCalendarDay(startDate, tomorrow);
    return {
      state: "upcoming",
      diffMs,
      badgeClass: "badge-blue",
      label: isTomorrow ? "Ngày mai" : "Sắp tới",
      countdownText: isTomorrow
        ? `Ngày mai · Còn ${formatDurationVN(ceilMins)}`
        : `Còn ${formatDurationVN(ceilMins)}`,
      isAlertable: diffMs <= ALERT_WINDOW_MS,
      dateFormatted,
      timeFormatted,
      startDate
    };
  }

  return {
    state: "past",
    diffMs,
    badgeClass: "badge-slate",
    label: "Đã diễn ra",
    countdownText: `Đã diễn ra · ${formatDurationVN(Math.max(1, absMins))} trước`,
    isAlertable: false,
    dateFormatted,
    timeFormatted,
    startDate
  };
}

export function sortMeetings(meetings, now = new Date()) {
  const list = (Array.isArray(meetings) ? meetings : []).slice();
  return list.sort((a, b) => {
    const sa = getMeetingStatus(a, now);
    const sb = getMeetingStatus(b, now);
    const aPast = sa.state === "past";
    const bPast = sb.state === "past";
    if (aPast !== bPast) return aPast ? 1 : -1;
    const ta = sa.startDate ? sa.startDate.getTime() : 0;
    const tb = sb.startDate ? sb.startDate.getTime() : 0;
    return aPast ? tb - ta : ta - tb;
  });
}

export function getUpcomingAlertMeeting(meetings, now = new Date()) {
  const sorted = sortMeetings(meetings, now);
  return sorted.find((m) => getMeetingStatus(m, now).isAlertable) || null;
}

export function countMeetingStats(meetings, now = new Date()) {
  const list = Array.isArray(meetings) ? meetings : [];
  let alertCount = 0;
  let upcomingCount = 0;
  let pastCount = 0;
  let activeCount = 0;
  for (const m of list) {
    const st = getMeetingStatus(m, now);
    if (st.isAlertable) alertCount++;
    if (st.state === "past") {
      pastCount++;
    } else {
      activeCount++;
      if (st.state !== "ongoing") upcomingCount++;
    }
  }
  return { total: list.length, alertCount, upcomingCount, pastCount, activeCount };
}

// ============================================================================
// XUẤT / TẢI FILE LỊCH HỌP (EXCEL, PDF, ICS)
// ============================================================================
export function exportMeetingsExcel(meetings) {
  const XLSX = globalThis.XLSX;
  if (!XLSX) {
    throw new Error("Không tìm thấy thư viện xuất Excel (SheetJS). Hãy tải lại trang.");
  }
  const now = new Date();
  const sorted = sortMeetings(meetings, now);
  const rows = sorted.map((m, idx) => {
    const st = getMeetingStatus(m, now);
    const parts = st.dateFormatted.split(", ");
    const thu = parts.length > 1 ? parts[0] : "";
    const ngay = parts.length > 1 ? parts[1] : st.dateFormatted;
    return {
      STT: idx + 1,
      "Ngày họp": ngay,
      "Thứ": thu,
      "Giờ": st.timeFormatted,
      "Địa điểm": m.location || "",
      "Nội dung họp": m.content || "",
      "Tệp đính kèm": (m.attachments || []).map((a) => a.name).join("; "),
      "Thời gian / Trạng thái": st.countdownText
    };
  });

  const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [
    {
      STT: "",
      "Ngày họp": "",
      "Thứ": "",
      "Giờ": "",
      "Địa điểm": "",
      "Nội dung họp": "Chưa có lịch họp",
      "Tệp đính kèm": "",
      "Thời gian / Trạng thái": ""
    }
  ]);
  ws["!cols"] = [
    { wch: 6 },
    { wch: 13 },
    { wch: 11 },
    { wch: 8 },
    { wch: 18 },
    { wch: 46 },
    { wch: 28 },
    { wch: 26 }
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "LichHop");
  const fileName = `LichHop_Ap1_${now.getFullYear()}${pad2(now.getMonth() + 1)}${pad2(now.getDate())}.xlsx`;
  XLSX.writeFile(wb, fileName);
  return { fileName, count: sorted.length };
}

export function printMeetingsPdf(meetings) {
  const now = new Date();
  const sorted = sortMeetings(meetings, now);
  const rowsHtml = sorted.length
    ? sorted
        .map((m, idx) => {
          const st = getMeetingStatus(m, now);
          const files = (m.attachments || []).map((a) => escapeHtml(a.name)).join("<br/>") || "—";
          return `
            <tr>
              <td style="text-align:center;">${idx + 1}</td>
              <td style="white-space:nowrap;"><strong>${escapeHtml(st.dateFormatted)}</strong><br/>Giờ: ${escapeHtml(st.timeFormatted)}</td>
              <td style="font-weight:700;text-align:center;">${escapeHtml(m.location || "—")}</td>
              <td style="white-space:pre-line;">${escapeHtml(m.content || "—")}</td>
              <td>${files}</td>
              <td>${escapeHtml(st.countdownText)}</td>
            </tr>
          `;
        })
        .join("")
    : `<tr><td colspan="6" style="text-align:center;padding:24px;">Chưa có lịch họp nào.</td></tr>`;

  const html = `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <title>Lịch Họp Công Tác - Ấp 1</title>
  <style>
    @page { size: A4 landscape; margin: 12mm; }
    body { font-family: "Times New Roman", serif; color: #0F172A; font-size: 13px; margin: 0; }
    .hdr { text-align: center; margin-bottom: 14px; }
    .hdr h2 { margin: 0; font-size: 15px; text-transform: uppercase; letter-spacing: 0.4px; }
    .hdr h1 { margin: 6px 0 4px; font-size: 20px; text-transform: uppercase; }
    .hdr p { margin: 0; font-style: italic; font-size: 12.5px; color: #334155; }
    table { width: 100%; border-collapse: collapse; margin-top: 10px; }
    th, td { border: 1px solid #334155; padding: 7px 8px; vertical-align: top; text-align: left; }
    th { background: #E2E8F0; text-align: center; font-weight: 700; }
    .no-print { text-align: right; margin-bottom: 10px; }
    .print-btn { padding: 8px 16px; background: #0B3D91; color: #fff; border: none; border-radius: 6px; font-family: sans-serif; font-weight: 700; cursor: pointer; }
    @media print { .no-print { display: none; } }
  </style>
</head>
<body>
  <div class="no-print">
    <button class="print-btn" onclick="window.print()">In / Lưu PDF</button>
  </div>
  <div class="hdr">
    <h2>ẤP 1 - XÃ PHÚ HÒA ĐÔNG</h2>
    <h1>LỊCH HỌP CÔNG TÁC</h1>
    <p>Ngày in: ${pad2(now.getDate())}/${pad2(now.getMonth() + 1)}/${now.getFullYear()} ${pad2(now.getHours())}:${pad2(now.getMinutes())} · Tổng cộng: ${sorted.length} cuộc họp</p>
  </div>
  <table>
    <thead>
      <tr>
        <th style="width:42px;">STT</th>
        <th style="width:170px;">Ngày / Giờ</th>
        <th style="width:120px;">Địa điểm</th>
        <th>Nội dung họp</th>
        <th style="width:180px;">Tệp đính kèm</th>
        <th style="width:160px;">Thời gian / Trạng thái</th>
      </tr>
    </thead>
    <tbody>${rowsHtml}</tbody>
  </table>
</body>
</html>`;

  const win = window.open("", "_blank");
  if (!win) {
    throw new Error("Trình duyệt đang chặn cửa sổ bật lên (popup). Hãy cho phép popup rồi thử lại.");
  }
  win.document.open();
  win.document.write(html);
  win.document.close();
}

function escapeIcsText(str) {
  return String(str || "")
    .replace(/\\/g, "\\\\")
    .replace(/\r\n|\r|\n/g, "\\n")
    .replace(/,/g, "\\,")
    .replace(/;/g, "\\;");
}

function formatIcsLocalDateTime(date) {
  return `${date.getFullYear()}${pad2(date.getMonth() + 1)}${pad2(date.getDate())}T${pad2(date.getHours())}${pad2(date.getMinutes())}00`;
}

export function buildMeetingIcsContent(meeting) {
  const m = normalizeMeeting(meeting);
  if (!m) throw new Error("Thông tin lịch họp không hợp lệ.");
  const start = parseMeetingDateTime(m.date, m.time);
  if (!start) throw new Error("Ngày/giờ họp không hợp lệ.");
  const end = new Date(start.getTime() + ONGOING_DURATION_MS);
  const stamp = formatIcsLocalDateTime(new Date());
  const firstLine = (m.content || "Lịch họp công tác Ấp 1").split(/\r?\n/)[0].slice(0, 80);
  const fileNames = (m.attachments || []).map((a) => a.name).join(", ");
  const desc = fileNames ? `${m.content}\nTệp đính kèm: ${fileNames}` : m.content;

  return [
    "BEGIN:VCALENDAR",
    "VERSION:2.0",
    "PRODID:-//Ap1 Phu Hoa Dong//Lich Hop//VI",
    "CALSCALE:GREGORIAN",
    "METHOD:PUBLISH",
    "BEGIN:VEVENT",
    `UID:${m.id}@nk-ap1`,
    `DTSTAMP:${stamp}`,
    `DTSTART:${formatIcsLocalDateTime(start)}`,
    `DTEND:${formatIcsLocalDateTime(end)}`,
    `SUMMARY:${escapeIcsText(firstLine)}`,
    `LOCATION:${escapeIcsText(m.location || "")}`,
    `DESCRIPTION:${escapeIcsText(desc || "")}`,
    "BEGIN:VALARM",
    "TRIGGER:-PT30M",
    "ACTION:DISPLAY",
    `DESCRIPTION:${escapeIcsText(`Nhắc họp sau 30 phút: ${firstLine}`)}`,
    "END:VALARM",
    "BEGIN:VALARM",
    "TRIGGER:-PT15M",
    "ACTION:DISPLAY",
    `DESCRIPTION:${escapeIcsText(`Nhắc họp sau 15 phút: ${firstLine}`)}`,
    "END:VALARM",
    "END:VEVENT",
    "END:VCALENDAR"
  ].join("\r\n");
}

export function downloadMeetingIcs(meeting) {
  const ics = buildMeetingIcsContent(meeting);
  const blob = new Blob([ics], { type: "text/calendar;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const safeDate = String(meeting?.date || "lich-hop").replace(/[^0-9-]/g, "");
  const fileName = `LichHop_${safeDate}.ics`;
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return { fileName };
}
