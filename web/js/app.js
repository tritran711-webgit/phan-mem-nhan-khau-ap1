import { OFFICIAL_HAMLETS } from "./mock-data.js";
import {
  decryptData,
  downloadEncryptedBackup
} from "./crypto.js";
import {
  checkCloudVaultMeta,
  clearPersistedSession,
  fetchAuditLogs,
  getCloudConfig,
  isCloudConfigured,
  pullEncryptedVaultFromCloud,
  pushEncryptedVaultToCloud,
  restorePersistedSession,
  saveCloudConfig,
  signInWithSupabase,
  signOutSupabase
} from "./cloud-sync.js";
import {
  BPTT_MALE_OPTIONS,
  BPTT_OPTIONS,
  BPTT_START_SLOTS,
  BPTT_STOP_SLOTS,
  SECTION_FIELDS,
  SECTION_META,
  createEmptyMarksStore,
  getAllowedSections,
  getMemberFieldValue,
  getMemberMarks,
  isMale18Plus,
  loadReportHeader,
  memberKey,
  normalizeMarksStore,
  prepareFormData,
  prepareReportData,
  saveMemberSectionFields,
  saveReportHeader,
  setMemberMark
} from "./phieu-engine.js";
import {
  openHouseholdFormA0Print,
  openPhieuThuTinP0Print
} from "./form-print.js";
import {
  calculateSummaryData,
  getGroupedHouseholds,
  getHouseholdMembers,
  isChet,
  isChuHo,
  isKhongDiaPhuong,
  isNhaTro
} from "./report-engine.js";
import {
  exportOriginalFormatExcel,
  exportSelectedExcel,
  exportSummaryReportExcel,
  getExportColumnOptions,
  parsePopulationExcel,
  printListOrSummaryPdf
} from "./excel-io.js";
import {
  CUSTOM_LOCATION_VALUE,
  MEETING_LOCATION_PRESETS,
  countMeetingStats,
  createMeetingId,
  deleteMeetingFileBlob,
  downloadMeetingAttachment,
  downloadMeetingIcs,
  exportMeetingsExcel,
  formatFileSize,
  getMeetingStatus,
  getUpcomingAlertMeeting,
  hydrateMeetingsFromLocalDb,
  loadMeetingsLocal,
  normalizeMeeting,
  openAttachmentInNewTab,
  prepareMeetingsForCloudSync,
  printMeetingsPdf,
  readFileForMeetingAttachment,
  resolveAttachmentDataUrl,
  saveMeetingsLocal,
  sortMeetings
} from "./meeting-engine.js";
import {
  calculateAge,
  calculateTdvh,
  escapeHtml,
  formatCCCD,
  formatNumber,
  formatSensitive,
  getRelationshipPriority,
  normalizeAddress,
  normalizeVN,
  parseDob,
  parseUserDateInput
} from "./utils.js";

const _today = new Date();

/**
 * Trạng thái ứng dụng (Bản chính thức — không chứa dữ liệu giả lập)
 */
const state = {
  user: null,
  activeTab: "citizens", // citizens | households | phieu | reports | security
  citizens: [],
  excelMeta: null,
  dataSourceLabel: "Chưa nạp dữ liệu",
  reportDate: {
    day: _today.getDate(),
    month: _today.getMonth() + 1,
    year: _today.getFullYear()
  },
  reportHeader: loadReportHeader(),
  marksStore: createEmptyMarksStore(),
  drawerEditSection: null, // { memberId, secNum, subSlot }
  filters: {
    search: "",
    hamlet: "ALL",
    gender: "ALL",
    ctv: "ALL",
    residence: "ALL",
    ageGroup: "ALL",
    ageFrom: "",
    ageTo: "",
    dobFrom: "",
    dobTo: "",
    hideChet: true,
    onlySelected: false
  },
  showAdvFiltersMobile: false,
  selectedIds: new Set(),
  page: 1,
  pageSize: 50,
  drawerTargetId: null,
  citizenModal: null, // { mode: 'add' | 'edit', record }
  deleteConfirm: null, // { id, hoTen }
  exportModal: null, // { open: true, selectedCols: Set }
  cloudSession: null,
  cloudVaultMeta: null,
  cloudUnlockModal: null, // { mode: 'unlock' | 'push', meta, error, busy }
  cloudSyncState: "idle", // idle | syncing | synced | dirty | error
  cloudSyncMessage: "",
  sessionVaultPass: "", // chỉ giữ trong RAM phiên hiện tại, xóa sạch khi đăng xuất
  auditLogs: [],
  meetings: loadMeetingsLocal(),
  meetingFilters: {
    search: "",
    location: "ALL",
    status: "ALL"
  },
  meetingModal: null, // { mode: 'add' | 'edit', editingId, draft }
  meetingDeleteConfirm: null, // { id, summary }
  filePreviewModal: null, // { name, type, size, dataUrl, meetingId, attId }
  dismissedAlertMeetingId: null,
  quickAttachMeetingId: null,
  notifPermission: typeof Notification !== "undefined" ? Notification.permission : "unsupported",
  loginError: "",
  loginBusy: false,
  bootingSession: true,
  pwaPromptEvent: null
};

const SESSION_VAULT_PASS_KEY = "nk_ap1_session_vault_pass";

function setSessionVaultPass(pass) {
  state.sessionVaultPass = pass || "";
  try {
    if (typeof sessionStorage !== "undefined") {
      if (state.sessionVaultPass) sessionStorage.setItem(SESSION_VAULT_PASS_KEY, state.sessionVaultPass);
      else sessionStorage.removeItem(SESSION_VAULT_PASS_KEY);
    }
  } catch {}
}

function getSessionVaultPass() {
  if (state.sessionVaultPass) return state.sessionVaultPass;
  try {
    if (typeof sessionStorage !== "undefined") {
      return sessionStorage.getItem(SESSION_VAULT_PASS_KEY) || "";
    }
  } catch {}
  return "";
}

let __filterTimer = null;
let __autoSyncQueue = Promise.resolve();

function hasDeceasedTextInNotes(c) {
  const note = `${c?.ghiChuKhac ?? ""} ${c?.ghiChuExtra ?? ""} ${c?.loaiCuTru ?? c?.ghiChu ?? ""} ${c?.colL ?? ""} ${c?.quanHe ?? ""}`.toLowerCase();
  return (
    note.includes("chết") ||
    note.includes("chet") ||
    note.includes("tử vong") ||
    note.includes("tu vong")
  );
}

function syncDeceasedFlagsFromMarksStore() {
  const marksMap = state.marksStore?.marks || {};
  const fieldsMap = state.marksStore?.fields || {};
  const markedKeys = new Set();
  const fieldInfo = new Map();

  for (const bucket of Object.values(marksMap)) {
    if (!bucket || typeof bucket !== "object") continue;
    for (const [mk, arr] of Object.entries(bucket)) {
      if (Array.isArray(arr) && arr.includes(2)) markedKeys.add(mk);
    }
  }
  const sortedMonths = Object.keys(fieldsMap).sort();
  for (const mkMonth of sortedMonths) {
    const bucket = fieldsMap[mkMonth];
    if (!bucket || typeof bucket !== "object") continue;
    for (const [mk, fobj] of Object.entries(bucket)) {
      if (!fobj || typeof fobj !== "object") continue;
      const nc = String(fobj.ngay_chet || "").trim();
      const gc = String(fobj.ghi_chu_chet || "").trim();
      if (nc || gc) {
        const prev = fieldInfo.get(mk) || { nc: "", gc: "" };
        fieldInfo.set(mk, { nc: nc || prev.nc, gc: gc || prev.gc });
      }
    }
  }

  for (const c of state.citizens) {
    const key = memberKey(c);
    const fi = fieldInfo.get(key);
    const hasMark2 = markedKeys.has(key);
    const ncVal = String(c.ngayChet || "").trim() || fi?.nc || "";
    const gcVal = String(c.ghiChuChet || "").trim() || fi?.gc || "";
    if (fi?.nc && !c.ngayChet) c.ngayChet = fi.nc;
    if (fi?.gc && !c.ghiChuChet) c.ghiChuChet = fi.gc;
    c.isChet = Boolean(hasDeceasedTextInNotes(c) || hasMark2 || ncVal || gcVal);
  }
}

function getCloudSyncLabelHtml() {
  if (!state.cloudSession) return "";
  if (state.cloudSyncState === "syncing") {
    return `<span style="color:var(--royal-800);font-weight:700;">☁️ Đang đồng bộ lên Cloud...</span>`;
  }
  if (state.cloudSyncState === "synced") {
    return `<span style="color:var(--emerald-700);font-weight:700;">✔ Đã đồng bộ lên Cloud${state.cloudSyncMessage ? ` (${escapeHtml(state.cloudSyncMessage)})` : ""}</span>`;
  }
  if (state.cloudSyncState === "error") {
    return `<span style="color:var(--rose-700);font-weight:700;">⚠ Chưa đẩy được lên Cloud — bấm nút Cloud để thử lại</span>`;
  }
  if (state.cloudSyncState === "dirty") {
    return `<span style="color:var(--gold-600);font-weight:700;">⚠ Có thay đổi chưa đồng bộ — bấm nút Cloud để lưu</span>`;
  }
  return "";
}

function updateCloudSyncIndicatorsDom() {
  const drawerEl = document.getElementById("drawerSyncStatus");
  if (drawerEl) {
    const html = getCloudSyncLabelHtml();
    drawerEl.innerHTML = html;
    drawerEl.classList.toggle("hidden", !html);
  }
  const deskBtn = document.getElementById("quickCloudSyncBtn");
  if (deskBtn) {
    const label =
      state.cloudSyncState === "syncing"
        ? "Đang lưu..."
        : state.cloudSyncState === "error" || state.cloudSyncState === "dirty"
          ? "Lưu Cloud*"
          : "Lưu Cloud";
    const span = deskBtn.querySelector("span");
    if (span) span.textContent = label;
    deskBtn.disabled = state.cloudSyncState === "syncing";
  }
  const mobBtn = document.getElementById("mobileQuickCloudSyncBtn");
  if (mobBtn) {
    const txt =
      state.cloudSyncState === "syncing"
        ? "Đang lưu..."
        : state.cloudSyncState === "error" || state.cloudSyncState === "dirty"
          ? "Cloud*"
          : "Cloud";
    mobBtn.innerHTML = `${ICONS.upload} ${txt}`;
    mobBtn.disabled = state.cloudSyncState === "syncing";
  }
}

function triggerAutoCloudSync(successToastText = "", localOnlyToastText = "") {
  if (!state.cloudSession) {
    if (localOnlyToastText) showToast(localOnlyToastText);
    return Promise.resolve(false);
  }
  const pass = getSessionVaultPass();
  if (!pass) {
    state.cloudSyncState = "dirty";
    state.cloudSyncMessage = "";
    updateCloudSyncIndicatorsDom();
    showToast(
      localOnlyToastText
        ? `${localOnlyToastText} (Bấm nút "Cloud" để nhập mật khẩu khóa và đồng bộ lên máy chủ)`
        : "Đã lưu tạm trên máy. Bấm nút 'Cloud' để nhập mật khẩu khóa và đồng bộ."
    );
    return Promise.resolve(false);
  }

  state.cloudSyncState = "syncing";
  state.cloudSyncMessage = "";
  updateCloudSyncIndicatorsDom();

  __autoSyncQueue = __autoSyncQueue.then(async () => {
    try {
      const res = await pushEncryptedVaultToCloud({
        session: state.cloudSession,
        citizens: getScopedCitizens(),
        marksStore: state.marksStore,
        reportHeader: state.reportHeader,
        meetings: prepareMeetingsForCloudSync(state.meetings),
        passphrase: pass
      });
      const nowTime = new Date().toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
      state.cloudVaultMeta = {
        exists: true,
        scopeKey: res.scopeKey,
        recordCount: res.recordCount,
        updatedAt: res.updatedAt,
        updatedByName: state.user?.name || ""
      };
      state.cloudSyncState = "synced";
      state.cloudSyncMessage = nowTime;
      updateCloudSyncIndicatorsDom();
      if (successToastText) showToast(successToastText);
      return true;
    } catch (err) {
      state.cloudSyncState = "error";
      state.cloudSyncMessage = err?.message || "";
      updateCloudSyncIndicatorsDom();
      showToast("Đã lưu tạm trên máy, chưa đẩy được lên Cloud — bấm nút Cloud để thử lại!");
      return false;
    }
  });

  return __autoSyncQueue;
}

// ============================================================================
// SVG ICONS
// ============================================================================
const ICONS = {
  users: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>`,
  home: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m3 9 9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/></svg>`,
  clipboard: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect width="8" height="4" x="8" y="2" rx="1" ry="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><path d="m9 14 2 2 4-4"/></svg>`,
  chart: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 3v18h18"/><path d="m19 9-5 5-4-4-3 3"/></svg>`,
  shield: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10"/><path d="m9 12 2 2 4-4"/></svg>`,
  search: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/></svg>`,
  plus: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M5 12h14"/><path d="M12 5v14"/></svg>`,
  lock: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect width="18" height="11" x="3" y="11" rx="2" ry="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg>`,
  phone: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect width="14" height="20" x="5" y="2" rx="2" ry="2"/><path d="M12 18h.01"/></svg>`,
  upload: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" x2="12" y1="3" y2="15"/></svg>`,
  download: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" x2="12" y1="15" y2="3"/></svg>`,
  printer: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect width="12" height="8" x="6" y="14"/></svg>`,
  trash: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/></svg>`,
  filter: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3"/></svg>`,
  close: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 6 6 18"/><path d="m6 6 12 12"/></svg>`,
  calendar: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect width="18" height="18" x="3" y="4" rx="2" ry="2"/><line x1="16" x2="16" y1="2" y2="6"/><line x1="8" x2="8" y1="2" y2="6"/><line x1="3" x2="21" y1="10" y2="10"/></svg>`,
  clock: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>`,
  mapPin: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M20 10c0 6-8 12-8 12s-8-6-8-12a8 8 0 0 1 16 0Z"/><circle cx="12" cy="10" r="3"/></svg>`,
  paperclip: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="m21.44 11.05-9.19 9.19a6 6 0 0 1-8.49-8.49l8.57-8.57A4 4 0 1 1 18 8.84l-8.59 8.57a2 2 0 0 1-2.83-2.83l8.49-8.48"/></svg>`,
  bell: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 8a6 6 0 0 1 12 0c0 7 3 9 3 9H3s3-2 3-9"/><path d="M10.3 21a1.94 1.94 0 0 0 3.4 0"/></svg>`,
  eye: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg>`,
  edit: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/><path d="m15 5 4 4"/></svg>`
};

// ============================================================================
// DATA QUERIES & FILTERING (KHỚP 100% LOGIC BẢN DESKTOP)
// ============================================================================
function getScopedCitizens() {
  if (!state.user) return [];
  if (state.user.scopeHamlet) {
    const scopeLower = state.user.scopeHamlet.toLowerCase();
    return state.citizens.filter((c) => {
      const apLow = String(c.ap || "").trim().toLowerCase();
      if (scopeLower === "bến cỏ") {
        return apLow === "bến cỏ" || apLow === "ấp bến cỏ" || apLow === "ấp bến cỏ cũ";
      }
      return apLow.includes(scopeLower);
    });
  }
  return state.citizens;
}

function getUniqueHamlets(list) {
  const set = new Set(OFFICIAL_HAMLETS);
  for (const r of list) {
    const h = String(r.ap || "").trim();
    if (h && !set.has(h)) set.add(h);
  }
  return [...set];
}

function getUniqueCtvs(list) {
  const map = new Map();
  for (const r of list) {
    const v = String(r.ctvYt || "").trim();
    if (v && !map.has(v.toLowerCase())) {
      map.set(v.toLowerCase(), v);
    }
  }
  return [...map.values()].sort((a, b) => a.localeCompare(b, "vi"));
}

function getUniqueAddresses(list) {
  const map = new Map();
  for (const r of list) {
    const addr = String(r.diaChi || "").trim();
    if (addr && !map.has(addr.toUpperCase())) {
      map.set(addr.toUpperCase(), addr);
    }
  }
  return [...map.values()].sort((a, b) => a.localeCompare(b, "vi")).slice(0, 500);
}

function matchesHamletFilter(recAp, filterAp) {
  if (!filterAp || filterAp === "ALL") return true;
  const rAp = String(recAp || "").trim().toLowerCase();
  const fAp = filterAp.trim().toLowerCase();
  if (fAp === "bến cỏ") {
    return rAp === "bến cỏ" || rAp === "ấp bến cỏ" || rAp === "ấp bến cỏ cũ";
  }
  if (fAp === "bến cỏ 2") {
    return rAp.includes("bến cỏ 2");
  }
  if (fAp === "phú bình") {
    return rAp.includes("phú bình");
  }
  return rAp === fAp;
}

function getFilteredCitizens() {
  const scoped = getScopedCitizens();
  const f = state.filters;

  if (f.onlySelected) {
    return scoped.filter((c) => state.selectedIds.has(c.id));
  }

  const qRaw = String(f.search || "").trim().toLowerCase();
  const qNorm = normalizeVN(f.search);
  const searchingChet =
    qRaw === "chết" || qRaw === "chet" || qRaw === "tử vong" || qRaw === "tu vong" || f.residence === "Chết";

  const dateFrom = parseUserDateInput(f.dobFrom);
  const dateTo = parseUserDateInput(f.dobTo);
  const ageFromVal = String(f.ageFrom).trim() !== "" && /^\d+$/.test(String(f.ageFrom).trim())
    ? Number(f.ageFrom)
    : null;
  const ageToVal = String(f.ageTo).trim() !== "" && /^\d+$/.test(String(f.ageTo).trim())
    ? Number(f.ageTo)
    : null;

  return scoped.filter((c) => {
    const recChet = isChet(c);
    if (f.hideChet && !searchingChet && recChet) return false;

    if (!matchesHamletFilter(c.ap, f.hamlet)) return false;

    if (f.gender !== "ALL") {
      if (String(c.gioiTinh || "").trim().toLowerCase() !== f.gender.toLowerCase()) return false;
    }

    if (f.residence !== "ALL") {
      const resVal = String(c.loaiCuTru || c.ghiChu || "").trim().toLowerCase();
      if (f.residence === "Thường trú" && resVal !== "thường trú") return false;
      if (f.residence === "Tạm trú" && resVal !== "tạm trú") return false;
      if (f.residence === "Tạm vắng" && resVal !== "tạm vắng") return false;
      if (f.residence === "Khai báo" && resVal !== "khai báo") return false;
      if (f.residence === "Nhà trọ" && !isNhaTro(c)) return false;
      if (f.residence === "Không ĐP" && !isKhongDiaPhuong(c)) return false;
      if (f.residence === "Chết" && !recChet) return false;
    }

    if (f.ctv !== "ALL") {
      const ctvVal = String(c.ctvYt || "").trim();
      if (f.ctv === "__NONE__") {
        if (ctvVal) return false;
      } else if (ctvVal.toLowerCase() !== f.ctv.toLowerCase()) {
        return false;
      }
    }

    if (f.ageGroup === "REPRO_F") {
      const age = calculateAge(c.ngaySinh);
      if (!(String(c.gioiTinh || "").trim().toLowerCase() === "nữ" && age !== null && age >= 15 && age <= 49)) {
        return false;
      }
    }

    if (dateFrom || dateTo) {
      const dobDt = parseDob(c.ngaySinh);
      if (dateFrom && (!dobDt || dobDt < dateFrom)) return false;
      if (dateTo && (!dobDt || dobDt > dateTo)) return false;
    }

    if (ageFromVal !== null || ageToVal !== null) {
      const age = calculateAge(c.ngaySinh);
      if (ageFromVal !== null && (age === null || age < ageFromVal)) return false;
      if (ageToVal !== null && (age === null || age > ageToVal)) return false;
    }

    if (qNorm) {
      const hay = normalizeVN(
        `${c.hoTen} ${c.quanHe} ${c.cccd} ${c.sdt} ${c.diaChi} ${c.ap} ${c.maHo} ${c.ctvYt} ${c.loaiCuTru} ${c.ghiChuKhac} ${c.ghiChuExtra} ${c.bhyt}`
      );
      if (!hay.includes(qNorm)) return false;
    }
    return true;
  });
}

function getStats(list) {
  const headCount = list.filter((c) => isChuHo(c)).length;
  const households = headCount > 0 ? headCount : new Set(list.map((c) => normalizeAddress(c.diaChi))).size;
  const male = list.filter((c) => String(c.gioiTinh || "").trim().toLowerCase() === "nam").length;
  const female = list.filter((c) => {
    const g = String(c.gioiTinh || "").trim().toLowerCase();
    return g === "nữ" || g === "nu";
  }).length;
  return { total: list.length, households, male, female, headCount };
}

function hasActiveFilters() {
  const f = state.filters;
  return Boolean(
    f.search ||
    (f.hamlet !== "ALL" && (!state.user?.scopeHamlet || f.hamlet !== state.user.scopeHamlet)) ||
    f.gender !== "ALL" ||
    f.ctv !== "ALL" ||
    f.residence !== "ALL" ||
    f.ageGroup !== "ALL" ||
    f.ageFrom !== "" ||
    f.ageTo !== "" ||
    f.dobFrom !== "" ||
    f.dobTo !== "" ||
    f.onlySelected
  );
}

function showToast(msg) {
  const el = document.getElementById("toast");
  if (!el) return;
  el.textContent = msg;
  el.classList.remove("hidden");
  clearTimeout(window.__toastTimer);
  window.__toastTimer = setTimeout(() => {
    el.classList.add("hidden");
  }, 3200);
}

function scheduleFilterRender(focusId = null, selStart = null) {
  clearTimeout(__filterTimer);
  __filterTimer = setTimeout(() => {
    state.page = 1;
    renderApp(focusId, selStart);
  }, 150);
}

function getRecordsForExport(filtered) {
  if (state.selectedIds.size > 0) {
    return getScopedCitizens().filter((c) => state.selectedIds.has(c.id));
  }
  return filtered;
}

// ============================================================================
// RENDER: LOGIN GATE
// ============================================================================
function renderLoginGate() {
  return `
    <div class="login-gate">
      <div class="login-card">
        <div class="login-brand">
          <img src="./icons/icon-192.png" alt="Logo Ấp 1 Phú Hòa Đông" class="login-logo" />
          <div class="login-subtitle">Xã Phú Hòa Đông · Hệ Thống Nội Bộ</div>
          <h1 class="login-title">QUẢN LÝ NHÂN KHẨU ẤP 1</h1>
        </div>

        ${
          state.loginError
            ? `<div style="margin-bottom:14px;padding:10px 12px;border-radius:10px;background:var(--rose-100);color:var(--rose-700);font-size:12.5px;font-weight:600;">${escapeHtml(state.loginError)}</div>`
            : ""
        }

        <form id="cloudLoginForm">
          <div class="form-group">
            <label class="form-label" for="loginEmail">Email tài khoản</label>
            <input id="loginEmail" name="email" type="email" class="form-input" required placeholder="Nhập email được cấp..." autocomplete="username" />
          </div>
          <div class="form-group">
            <label class="form-label" for="loginPassword">Mật khẩu</label>
            <input id="loginPassword" name="password" type="password" class="form-input" required placeholder="Nhập mật khẩu..." autocomplete="current-password" />
          </div>
          <label class="check-pill" style="width:100%;justify-content:flex-start;margin-bottom:14px;background:var(--royal-50);border-color:var(--royal-100);color:var(--royal-900);">
            <input id="remember10Days" name="remember10Days" type="checkbox" checked />
            <span>Lưu đăng nhập trong 10 ngày trên thiết bị này</span>
          </label>
          <button type="submit" class="btn btn-primary btn-full" ${state.loginBusy ? "disabled" : ""}>
            ${ICONS.lock}
            <span>${state.loginBusy ? "Đang xác thực..." : "Đăng nhập hệ thống"}</span>
          </button>
        </form>

        <div style="text-align:center;margin-top:16px;font-size:12px;color:var(--slate-500);">
          Chỉ dành cho cán bộ được cấp tài khoản · Bảo vệ dữ liệu công dân
        </div>
      </div>
    </div>
  `;
}

// ============================================================================
// RENDER: CITIZENS VIEW (MODULE 2)
// ============================================================================
function renderCitizensView() {
  const scoped = getScopedCitizens();
  const filtered = getFilteredCitizens();
  const stats = getStats(filtered);
  const ctvList = getUniqueCtvs(scoped);
  const hamlets = state.user.scopeHamlet ? [state.user.scopeHamlet] : getUniqueHamlets(scoped);
  const isFiltered = hasActiveFilters();

  const totalPages = Math.max(1, Math.ceil(filtered.length / state.pageSize));
  if (state.page > totalPages) state.page = totalPages;
  const startIdx = (state.page - 1) * state.pageSize;
  const endIdx = Math.min(startIdx + state.pageSize, filtered.length);
  const pageItems = filtered.slice(startIdx, endIdx);
  const allFilteredSelected = filtered.length > 0 && filtered.every((c) => state.selectedIds.has(c.id));

  let hiddenDeceasedMatches = 0;
  if (filtered.length === 0 && state.filters.hideChet && String(state.filters.search || "").trim()) {
    const qN = normalizeVN(state.filters.search);
    hiddenDeceasedMatches = scoped.filter((c) => {
      if (!isChet(c)) return false;
      const hay = normalizeVN(
        `${c.hoTen} ${c.quanHe} ${c.cccd} ${c.sdt} ${c.diaChi} ${c.ap} ${c.maHo} ${c.ctvYt} ${c.loaiCuTru} ${c.ghiChuKhac} ${c.ghiChuExtra} ${c.bhyt} ${c.ngayChet || ""} ${c.ghiChuChet || ""}`
      );
      return hay.includes(qN);
    }).length;
  }
  const emptyFilteredHtml = hiddenDeceasedMatches > 0
    ? `<div style="display:flex;flex-direction:column;align-items:center;gap:10px;">
         <div style="color:var(--rose-700);font-weight:700;">Tìm thấy <strong>${hiddenDeceasedMatches}</strong> người đã mất khớp từ khóa nhưng đang bị ẩn bởi bộ lọc "Ẩn người đã mất".</div>
         <button type="button" class="btn btn-danger-soft btn-sm" data-show-hidden-deceased>Hiện ${hiddenDeceasedMatches} người đã mất khớp tìm kiếm</button>
       </div>`
    : "Không tìm thấy nhân khẩu phù hợp điều kiện lọc.";

  return `
    <!-- KPI Cards -->
    <div class="kpi-grid">
      <div class="kpi-card" style="--kpi-color:var(--royal-800);--kpi-bg:var(--royal-50);">
        <div class="kpi-header">
          <span class="kpi-label">Tổng nhân khẩu</span>
          <span class="kpi-icon">${ICONS.users}</span>
        </div>
        <div class="kpi-value tabular-nums">${formatNumber(stats.total)}</div>
        <div class="kpi-sub">${isFiltered ? "Theo điều kiện lọc" : (state.user.scopeHamlet ? `Khu vực ${state.user.scopeHamlet}` : (state.citizens.length ? "Toàn Ấp 1" : "Chưa nạp dữ liệu"))}</div>
      </div>

      <div class="kpi-card" style="--kpi-color:var(--gold-600);--kpi-bg:var(--gold-50);">
        <div class="kpi-header">
          <span class="kpi-label">Tổng số hộ</span>
          <span class="kpi-icon">${ICONS.home}</span>
        </div>
        <div class="kpi-value tabular-nums">${formatNumber(stats.households)}</div>
        <div class="kpi-sub">${stats.headCount > 0 ? "Đếm theo Chủ hộ" : "Gom theo địa chỉ"}</div>
      </div>

      <div class="kpi-card" style="--kpi-color:var(--sky-600);--kpi-bg:var(--sky-100);">
        <div class="kpi-header">
          <span class="kpi-label">Giới tính Nam</span>
          <span class="kpi-icon" style="font-weight:800;font-size:14px;">♂</span>
        </div>
        <div class="kpi-value tabular-nums">${formatNumber(stats.male)}</div>
        <div class="kpi-sub">${Math.round((stats.male / Math.max(1, stats.total)) * 100)}% tổng số</div>
      </div>

      <div class="kpi-card" style="--kpi-color:var(--rose-600);--kpi-bg:var(--rose-100);">
        <div class="kpi-header">
          <span class="kpi-label">Giới tính Nữ</span>
          <span class="kpi-icon" style="font-weight:800;font-size:14px;">♀</span>
        </div>
        <div class="kpi-value tabular-nums">${formatNumber(stats.female)}</div>
        <div class="kpi-sub">${Math.round((stats.female / Math.max(1, stats.total)) * 100)}% tổng số</div>
      </div>
    </div>

    <!-- Advanced Filter Panel -->
    <div class="panel-card filter-panel">
      <div class="filter-row">
        <div class="search-box">
          ${ICONS.search}
          <input id="searchInput" class="search-input" type="text"
            value="${escapeHtml(state.filters.search)}"
            placeholder="Tìm họ tên (có/không dấu), CCCD, SĐT, địa chỉ, mã hộ, lý do..." />
        </div>

        <select id="filterHamlet" class="filter-select" ${state.user.scopeHamlet ? "disabled" : ""}>
          ${state.user.scopeHamlet ? "" : `<option value="ALL">Tất cả Ấp</option>`}
          ${hamlets.map((h) => `<option value="${escapeHtml(h)}" ${state.filters.hamlet === h ? "selected" : ""}>Ấp ${escapeHtml(h)}</option>`).join("")}
        </select>

        <select id="filterResidence" class="filter-select">
          ${[
            ["ALL", "Cư trú: Tất cả"],
            ["Thường trú", "Thường trú"],
            ["Tạm trú", "Tạm trú"],
            ["Tạm vắng", "Tạm vắng"],
            ["Khai báo", "Khai báo"],
            ["Nhà trọ", "Nhà trọ"],
            ["Không ĐP", "Không ĐP"],
            ["Chết", "Chết (Đã mất)"]
          ].map(([val, label]) => `<option value="${val}" ${state.filters.residence === val ? "selected" : ""}>${label}</option>`).join("")}
        </select>

        <select id="filterGender" class="filter-select">
          <option value="ALL" ${state.filters.gender === "ALL" ? "selected" : ""}>Giới tính: Tất cả</option>
          <option value="Nam" ${state.filters.gender === "Nam" ? "selected" : ""}>Nam</option>
          <option value="Nữ" ${state.filters.gender === "Nữ" ? "selected" : ""}>Nữ</option>
        </select>

        <select id="filterCtv" class="filter-select">
          <option value="ALL" ${state.filters.ctv === "ALL" ? "selected" : ""}>CTV Y tế: Tất cả</option>
          ${ctvList.map((ctv) => `<option value="${escapeHtml(ctv)}" ${state.filters.ctv === ctv ? "selected" : ""}>${escapeHtml(ctv)}</option>`).join("")}
          <option value="__NONE__" ${state.filters.ctv === "__NONE__" ? "selected" : ""}>Chưa có CTV</option>
        </select>

        <button type="button" id="toggleAdvFilterBtn" class="btn btn-soft btn-sm adv-filter-toggle-btn">
          ${ICONS.filter}
          <span>${state.showAdvFiltersMobile ? "Ẩn lọc nâng cao" : "Lọc nâng cao"}</span>
        </button>
      </div>

      <!-- Row 2: Age group / custom age / DOB range / Hide deceased -->
      <div class="adv-filter-row ${state.showAdvFiltersMobile ? "" : "mobile-collapsed"}">
        <select id="filterAgeGroup" class="filter-select">
          <option value="ALL" ${state.filters.ageGroup === "ALL" ? "selected" : ""}>Nhóm tuổi: Tất cả</option>
          <option value="UNDER6" ${state.filters.ageGroup === "UNDER6" ? "selected" : ""}>Trẻ em (&lt; 6t)</option>
          <option value="SCHOOL" ${state.filters.ageGroup === "SCHOOL" ? "selected" : ""}>Đi học (6 - 18t)</option>
          <option value="LABOR" ${state.filters.ageGroup === "LABOR" ? "selected" : ""}>Lao động (18 - 60t)</option>
          <option value="REPRO_F" ${state.filters.ageGroup === "REPRO_F" ? "selected" : ""}>Phụ nữ (15 - 49t)</option>
          <option value="SENIOR" ${state.filters.ageGroup === "SENIOR" ? "selected" : ""}>Cao tuổi (&gt; 60t)</option>
          <option value="CUSTOM" ${state.filters.ageGroup === "CUSTOM" ? "selected" : ""}>Tự nhập số tuổi</option>
        </select>

        <div class="mini-input-group">
          <span>Tuổi từ</span>
          <input id="filterAgeFrom" class="mini-input age-num" type="text" inputmode="numeric" placeholder="0" value="${escapeHtml(state.filters.ageFrom)}" />
          <span>đến</span>
          <input id="filterAgeTo" class="mini-input age-num" type="text" inputmode="numeric" placeholder="99" value="${escapeHtml(state.filters.ageTo)}" />
        </div>

        <div class="mini-input-group">
          <span>NS từ</span>
          <input id="filterDobFrom" class="mini-input date-txt" type="text" placeholder="DD/MM/YYYY" value="${escapeHtml(state.filters.dobFrom)}" />
          <span>đến</span>
          <input id="filterDobTo" class="mini-input date-txt" type="text" placeholder="DD/MM/YYYY" value="${escapeHtml(state.filters.dobTo)}" />
        </div>

        <label class="check-pill">
          <input id="hideChetCheckbox" type="checkbox" ${state.filters.hideChet ? "checked" : ""} />
          <span>Ẩn người đã mất (Chết)</span>
        </label>

        ${isFiltered ? `<button type="button" id="resetFilterBtn" class="btn btn-secondary btn-sm">Xóa lọc</button>` : ""}
      </div>
    </div>

    ${
      scoped.length === 0
        ? `
          <div class="panel-card" style="padding:28px 20px;text-align:center;margin-bottom:16px;">
            <div style="font-size:16px;font-weight:800;color:var(--royal-900);margin-bottom:6px;">Chưa có dữ liệu nhân khẩu trong phiên làm việc</div>
            <p style="margin:0 0 16px;font-size:13px;color:var(--slate-600);max-width:480px;margin-left:auto;margin-right:auto;">
              Nếu anh đã lưu dữ liệu trên Cloud, bấm <strong>Tải từ Cloud</strong> để giải mã ngay. Hoặc bấm <strong>Nạp File Excel gốc (.xlsx)</strong> từ máy tính rồi nhấn nút vàng <strong>Lưu Cloud</strong> để đồng bộ sang điện thoại.
            </p>
            <div style="display:flex;justify-content:center;flex-wrap:wrap;gap:10px;">
              <button type="button" class="btn btn-primary" data-trigger-excel-import>
                ${ICONS.upload}
                <span>Nạp File Excel gốc (.xlsx)</span>
              </button>
              <button type="button" class="btn btn-soft" id="emptyStatePullCloudBtn">
                ${ICONS.download}
                <span>Tải dữ liệu từ Cloud</span>
              </button>
            </div>
          </div>
        `
        : ""
    }

    <!-- Main List Card (Bulk Toolbar + Table / Mobile Cards + Pagination) -->
    <div class="panel-card" style="overflow:hidden;">
      <div class="bulk-toolbar">
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <strong style="color:var(--royal-900);">
            Kết quả: <span class="tabular-nums">${formatNumber(filtered.length)}</span> / ${formatNumber(scoped.length)} người
          </strong>
          <button type="button" id="toggleOnlySelectedBtn" class="btn ${state.filters.onlySelected ? "btn-primary" : "btn-soft"} btn-sm">
            DS đã chọn (${state.selectedIds.size})
          </button>
          ${state.selectedIds.size > 0 ? `<button type="button" id="clearSelectionBtn" class="btn btn-secondary btn-sm">Bỏ chọn</button>` : ""}
        </div>

        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <button type="button" class="btn btn-secondary btn-sm" data-trigger-excel-import>
            ${ICONS.upload}
            <span>Nạp File Excel</span>
          </button>
          <button type="button" id="openExportModalBtn" class="btn btn-gold btn-sm">
            ${ICONS.download}
            <span>Xuất Excel / PDF (Chọn cột)</span>
          </button>
        </div>
      </div>

      <!-- Desktop Table -->
      <div class="table-wrapper">
        <table class="data-table">
          <thead>
            <tr>
              <th class="checkbox-cell">
                <input type="checkbox" id="selectAllFilteredCheckbox" ${allFilteredSelected ? "checked" : ""} title="Chọn / bỏ chọn tất cả kết quả đang lọc" />
              </th>
              <th>Họ và tên</th>
              <th>Quan hệ</th>
              <th>Ngày sinh</th>
              <th>Giới</th>
              <th>Số CCCD</th>
              <th>Địa chỉ & Ấp</th>
              <th>Cư trú / CTV</th>
              <th style="text-align:right;">Hộ gia đình</th>
            </tr>
          </thead>
          <tbody>
            ${
              pageItems.length
                ? pageItems
                    .map((c) => {
                      const age = calculateAge(c.ngaySinh);
                      const isHead = isChuHo(c);
                      const recChet = isChet(c);
                      const checked = state.selectedIds.has(c.id);
                      const liveMarks = getMemberMarks(state.marksStore, c, state.reportDate.month, state.reportDate.year);
                      return `
                        <tr class="${recChet ? "row-deceased" : ""}" data-open-citizen="${c.id}">
                          <td class="checkbox-cell" data-stop-prop>
                            <input type="checkbox" class="row-select-cb" data-select-id="${c.id}" ${checked ? "checked" : ""} />
                          </td>
                          <td>
                            <div class="citizen-name">${escapeHtml(c.hoTen)}</div>
                            <div style="display:flex;gap:4px;flex-wrap:wrap;margin-top:3px;">
                              ${recChet ? `<span class="badge badge-rose">Đã mất</span>` : ""}
                              ${liveMarks.map((m) => `<span class="badge badge-emerald">Ô ${escapeHtml(m)}</span>`).join("")}
                            </div>
                            ${
                              recChet && (c.ngayChet || c.ghiChuChet)
                                ? `<div style="font-size:11.5px;color:var(--rose-700);font-weight:700;margin-top:2px;">
                                     ${c.ngayChet ? `Ngày chết: ${escapeHtml(c.ngayChet)}` : ""}${c.ngayChet && c.ghiChuChet ? " · " : ""}${c.ghiChuChet ? escapeHtml(c.ghiChuChet) : ""}
                                   </div>`
                                : ""
                            }
                          </td>
                          <td>
                            <span class="badge ${isHead ? "badge-gold" : "badge-slate"}">${escapeHtml(c.quanHe || "—")}</span>
                          </td>
                          <td class="tabular-nums">
                            <div>${escapeHtml(c.ngaySinh)}</div>
                            <div class="citizen-sub">${age !== null ? `${age} tuổi` : ""}</div>
                          </td>
                          <td>
                            <span class="badge ${String(c.gioiTinh || "").toLowerCase() === "nam" ? "badge-sky" : "badge-rose"}">${escapeHtml(c.gioiTinh || "—")}</span>
                          </td>
                          <td class="mono tabular-nums">${escapeHtml(formatCCCD(c.cccd))}</td>
                          <td>
                            <div style="font-weight:600;">${escapeHtml(c.diaChi || "—")}</div>
                            <div class="citizen-sub">Ấp ${escapeHtml(c.ap || "—")}${c.maHo ? ` · Mã hộ ${escapeHtml(c.maHo)}` : ""}</div>
                          </td>
                          <td>
                            <span class="badge ${String(c.loaiCuTru || "").toLowerCase() === "thường trú" ? "badge-blue" : "badge-gold"}">${escapeHtml(c.loaiCuTru || "—")}</span>
                            <div class="citizen-sub">${escapeHtml(c.ctvYt || "—")}</div>
                          </td>
                          <td style="text-align:right;">
                            <button type="button" class="btn btn-soft btn-sm" data-open-citizen="${c.id}">Xem hộ</button>
                          </td>
                        </tr>
                      `;
                    })
                    .join("")
                : `<tr><td colspan="9" style="text-align:center;padding:36px;color:var(--slate-500);">${emptyFilteredHtml}</td></tr>`
            }
          </tbody>
        </table>
      </div>

      <!-- Mobile Card List -->
      <div class="mobile-citizen-list" style="padding:10px;">
        ${
          pageItems.length
            ? pageItems
                .map((c) => {
                  const age = calculateAge(c.ngaySinh);
                  const isHead = isChuHo(c);
                  const recChet = isChet(c);
                  const checked = state.selectedIds.has(c.id);
                  const liveMarks = getMemberMarks(state.marksStore, c, state.reportDate.month, state.reportDate.year);
                  return `
                    <div class="mobile-citizen-card ${recChet ? "card-deceased" : ""}" data-open-citizen="${c.id}">
                      <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px;">
                        <div style="display:flex;align-items:flex-start;gap:9px;min-width:0;">
                          <input type="checkbox" class="row-select-cb" data-select-id="${c.id}" ${checked ? "checked" : ""} style="width:18px;height:18px;margin-top:2px;accent-color:var(--royal-800);flex-shrink:0;" />
                          <div style="min-width:0;">
                            <div class="citizen-name" style="font-size:14.5px;">${escapeHtml(c.hoTen)}</div>
                            <div class="citizen-sub tabular-nums">
                              ${escapeHtml(c.ngaySinh)}${age !== null ? ` (${age}t)` : ""} · ${escapeHtml(c.gioiTinh || "—")} · CCCD: <span class="mono">${escapeHtml(formatCCCD(c.cccd))}</span>
                            </div>
                            ${
                              recChet && (c.ngayChet || c.ghiChuChet)
                                ? `<div style="font-size:11.5px;color:var(--rose-700);font-weight:700;margin-top:3px;">
                                     ${c.ngayChet ? `Ngày chết: ${escapeHtml(c.ngayChet)}` : ""}${c.ngayChet && c.ghiChuChet ? " · " : ""}${c.ghiChuChet ? escapeHtml(c.ghiChuChet) : ""}
                                   </div>`
                                : ""
                            }
                            ${
                              liveMarks.length
                                ? `<div style="display:flex;gap:4px;flex-wrap:wrap;margin-top:4px;">${liveMarks.map((m) => `<span class="badge badge-emerald">Ô ${escapeHtml(m)}</span>`).join("")}</div>`
                                : ""
                            }
                          </div>
                        </div>
                        <span class="badge ${recChet ? "badge-rose" : (isHead ? "badge-gold" : "badge-blue")}">${escapeHtml(recChet ? "Đã mất" : (c.quanHe || "—"))}</span>
                      </div>
                      <div style="margin-top:8px;padding-top:8px;border-top:1px solid var(--slate-100);display:flex;justify-content:space-between;align-items:center;gap:8px;">
                        <div style="font-size:12.5px;color:var(--slate-700);min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">
                          ${escapeHtml(c.diaChi || "—")} · <strong>${escapeHtml(c.ap || "—")}</strong>
                        </div>
                        <span class="badge ${String(c.loaiCuTru || "").toLowerCase() === "thường trú" ? "badge-emerald" : "badge-gold"}">${escapeHtml(c.loaiCuTru || "—")}</span>
                      </div>
                    </div>
                  `;
                })
                .join("")
            : `<div style="padding:28px;text-align:center;color:var(--slate-500);">${emptyFilteredHtml}</div>`
        }
      </div>

      <!-- Pagination Bar -->
      <div class="pagination-bar">
        <div>
          Đang xem <strong>${filtered.length ? formatNumber(startIdx + 1) : 0}–${formatNumber(endIdx)}</strong> / <strong>${formatNumber(filtered.length)}</strong> kết quả
        </div>
        <div class="pagination-controls">
          <select id="pageSizeSelect" class="filter-select" style="padding:5px 8px;font-size:12px;">
            ${[50, 100, 200].map((sz) => `<option value="${sz}" ${state.pageSize === sz ? "selected" : ""}>${sz} dòng/trang</option>`).join("")}
          </select>
          <button type="button" id="prevPageBtn" class="btn btn-secondary btn-sm" ${state.page <= 1 ? "disabled" : ""}>← Trước</button>
          <span style="font-weight:700;padding:0 6px;" class="tabular-nums">Trang ${state.page} / ${totalPages}</span>
          <button type="button" id="nextPageBtn" class="btn btn-secondary btn-sm" ${state.page >= totalPages ? "disabled" : ""}>Sau →</button>
        </div>
      </div>
    </div>
  `;
}

// ============================================================================
// RENDER: HOUSEHOLDS VIEW
// ============================================================================
function renderHouseholdsView() {
  const households = getGroupedHouseholds(getFilteredCitizens());
  const displayHouseholds = households.slice(0, 100);
  return `
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:14px;flex-wrap:wrap;gap:8px;">
      <div>
        <h2 style="margin:0;font-size:17px;font-weight:800;">Danh sách Hộ gia đình (${formatNumber(households.length)} hộ)</h2>
        <p style="margin:2px 0 0;font-size:12.5px;color:var(--slate-500);">
          Ưu tiên gom theo Mã hộ (HSCT); fallback theo địa chỉ chuẩn hóa. ${households.length > 100 ? "Đang hiển thị 100 hộ đầu (hãy lọc bên tab Nhân khẩu để thu hẹp)." : ""}
        </p>
      </div>
    </div>
    <div class="grid-2">
      ${displayHouseholds
        .map(
          (h) => `
          <div class="panel-card" style="padding:16px;cursor:pointer;" data-open-citizen="${h.chuHo.id}">
            <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px;">
              <div>
                <span class="badge badge-blue" style="margin-bottom:6px;">Mã hộ: ${escapeHtml(h.maHo)}</span>
                <div style="font-size:15px;font-weight:800;color:var(--royal-900);">${escapeHtml(h.chuHo.hoTen)}</div>
                <div style="font-size:12.5px;color:var(--slate-600);margin-top:2px;">${escapeHtml(h.diaChi)}</div>
              </div>
              <span class="badge badge-gold">${h.members.length} nhân khẩu</span>
            </div>
            <div style="margin-top:12px;padding-top:10px;border-top:1px solid var(--slate-100);display:flex;justify-content:space-between;align-items:center;font-size:12px;color:var(--slate-500);">
              <span>Ấp ${escapeHtml(h.ap)} · ${escapeHtml(h.ctvYt)}</span>
              <span style="color:var(--royal-800);font-weight:700;">Mở sổ hộ →</span>
            </div>
          </div>
        `
        )
        .join("")}
    </div>
  `;
}

// ============================================================================
// RENDER: PHIẾU THU TIN VIEW (MODULE 4 — Ô 1–8 + CẤU HÌNH TIÊU ĐỀ + IN PDF)
// ============================================================================
function renderPhieuThuTinView() {
  const scoped = getScopedCitizens();
  const { day, month, year } = state.reportDate;
  const hdr = state.reportHeader;
  const rpt = prepareReportData(scoped, month, year, state.marksStore, state.excelMeta);

  const sections = [
    { num: 1, title: "1. Danh sách trẻ sinh ra", color: "emerald", items: rpt.births, sub: (cols) => `${cols[0] || "—"} · Mẹ: ${cols[6] || "—"}` },
    { num: 2, title: "2. Danh sách người chết", color: "rose", items: rpt.deaths, sub: (cols) => `${cols[0] || "—"} · Ngày chết: ${cols[7] || "chưa nhập"}` },
    { num: 3, title: "3. Danh sách chuyển đến từ xã khác", color: "sky", items: rpt.move_in, sub: (cols) => `${cols[0] || "—"} · Nơi đi: ${cols[11] || "chưa nhập"}` },
    { num: 4, title: "4. Danh sách chuyển đi khỏi xã", color: "gold", items: rpt.move_out, sub: (cols) => `${cols[0] || "—"} · Nơi đến: ${cols[8] || "chưa nhập"}` },
    { num: 5, title: "5. Thay đổi thông tin cơ bản", color: "blue", items: rpt.changes, sub: (cols) => `${cols[6] || "—"} → ${cols[7] || "—"}` },
    { num: 6, title: "6. Mới sử dụng BPTT", color: "emerald", items: rpt.bptt_new, sub: (cols) => `Ngày SD: ${cols[5] || "—"} · Mã BPTT: ${cols[6] || "—"}` },
    { num: 7, title: "7. Thôi sử dụng BPTT", color: "slate", items: rpt.bptt_stop, sub: (cols) => `Ngày thôi: ${cols[5] || "—"} · Mã BPTT: ${cols[6] || "—"}` },
    { num: 8, title: "8. Sự kiện thai sản", color: "rose", items: rpt.pregnancy, sub: (cols) => `${cols[6] || "—"} · Ngày: ${cols[5] || "—"}` }
  ];

  const totalEvents = sections.reduce((sum, s) => sum + s.items.length, 0);

  return `
    <!-- Toolbar: Chọn ngày/tháng/năm + In PDF P0/CTV -->
    <div class="panel-card" style="padding:18px;margin-bottom:16px;">
      <div style="display:flex;justify-content:space-between;align-items:flex-start;flex-wrap:wrap;gap:12px;margin-bottom:14px;">
        <div>
          <span class="badge badge-emerald" style="margin-bottom:6px;">Thông tư 01/2022/TT-BYT · ${totalEvents} biến động</span>
          <h2 style="margin:0;font-size:17px;font-weight:800;color:var(--royal-900);">
            PHIẾU THU TIN VỀ DÂN SỐ THÁNG ${String(month).padStart(2, "0")}/${year}
          </h2>
          <p style="margin:3px 0 0;font-size:12.5px;color:var(--slate-500);">
            Bấm vào bất kỳ nhân khẩu nào bên dưới (hoặc mở Sổ Hộ Gia Đình) để đánh dấu Ô 1–8 và nhập chi tiết BPTT 6.1–6.5 / 7.1–7.3.
          </p>
        </div>
        <div style="display:flex;flex-wrap:wrap;align-items:center;gap:8px;">
          <div class="mini-input-group">
            <span>Ngày</span>
            <input id="rptDayInput" class="mini-input age-num" type="number" min="1" max="31" value="${day}" />
            <span>Tháng</span>
            <select id="rptMonthSelect" class="mini-input" style="cursor:pointer;">
              ${Array.from({ length: 12 }, (_, i) => `<option value="${i + 1}" ${month === i + 1 ? "selected" : ""}>${String(i + 1).padStart(2, "0")}</option>`).join("")}
            </select>
            <span>Năm</span>
            <input id="rptYearInput" class="mini-input" style="width:58px;text-align:center;" type="number" min="2000" max="2100" value="${year}" />
          </div>
          <button type="button" id="printAllP0Btn" class="btn btn-primary">
            ${ICONS.printer}
            <span>Xem & In PDF P0/CTV (Tờ 1 & 2)</span>
          </button>
        </div>
      </div>

      <!-- Report Header Config Form -->
      <form id="reportHeaderForm" style="padding-top:12px;border-top:1px dashed var(--slate-200);">
        <div style="font-size:12px;font-weight:700;text-transform:uppercase;color:var(--slate-500);margin-bottom:8px;">
          Cấu hình tiêu đề Phiếu P0/CTV & A0/CTV (lưu tự động trên trình duyệt)
        </div>
        <div class="header-config-grid">
          <div class="form-group" style="margin-bottom:0;">
            <label class="form-label">Người báo cáo</label>
            <input name="nguoi_bao_cao" class="form-input" style="padding:7px 10px;font-size:12.5px;" value="${escapeHtml(hdr.nguoi_bao_cao)}" placeholder="Trần Văn Trí" />
          </div>
          <div class="form-group" style="margin-bottom:0;">
            <label class="form-label">Nơi nhận</label>
            <input name="noi_nhan" class="form-input" style="padding:7px 10px;font-size:12.5px;" value="${escapeHtml(hdr.noi_nhan)}" placeholder="Xã Phú Hòa Đông" />
          </div>
          <div class="form-group" style="margin-bottom:0;">
            <label class="form-label">Địa bàn</label>
            <input name="dia_ban" class="form-input" style="padding:7px 10px;font-size:12.5px;" value="${escapeHtml(hdr.dia_ban)}" placeholder="VD: Bến Cỏ" />
          </div>
          <div class="form-group" style="margin-bottom:0;">
            <label class="form-label">Khu phố / Ấp</label>
            <input name="khu_pho" class="form-input" style="padding:7px 10px;font-size:12.5px;" value="${escapeHtml(hdr.khu_pho)}" placeholder="Ấp 1" />
          </div>
          <div class="form-group" style="margin-bottom:0;">
            <label class="form-label">Xã / Phường</label>
            <input name="xa" class="form-input" style="padding:7px 10px;font-size:12.5px;" value="${escapeHtml(hdr.xa)}" placeholder="Phú Hòa Đông" />
          </div>
        </div>
        <div style="display:flex;justify-content:flex-end;margin-top:10px;">
          <button type="submit" class="btn btn-soft btn-sm">Lưu tiêu đề báo cáo</button>
        </div>
      </form>
    </div>

    <!-- 8 Section Cards -->
    <div class="grid-2">
      ${sections
        .map(
          (sec) => `
          <div class="panel-card" style="padding:15px;">
            <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
              <strong style="font-size:13.5px;color:var(--slate-900);">${escapeHtml(sec.title)}</strong>
              <span class="badge badge-${sec.color}">${sec.items.length} trường hợp</span>
            </div>
            ${
              sec.items.length
                ? sec.items
                    .slice(0, 12)
                    .map(
                      (item) => `
                  <div data-open-citizen="${item.memberId}" style="padding:8px 10px;border-radius:10px;background:var(--slate-50);border:1px solid var(--slate-200);margin-top:6px;cursor:pointer;display:flex;justify-content:space-between;align-items:center;gap:8px;">
                    <div style="min-width:0;">
                      <div style="font-weight:700;font-size:12.5px;">${escapeHtml(item.cols[2])}</div>
                      <div style="font-size:11.5px;color:var(--slate-500);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(sec.sub(item.cols))}</div>
                    </div>
                    <span style="font-size:12px;color:var(--royal-800);font-weight:700;flex-shrink:0;white-space:nowrap;">Mở hộ</span>
                  </div>
                `
                    )
                    .join("")
                : `<div style="font-size:12px;color:var(--slate-400);padding:6px 0;">Chưa ghi nhận biến động trong tháng này.</div>`
            }
          </div>
        `
        )
        .join("")}
    </div>
  `;
}

// ============================================================================
// RENDER: REPORTS & EXCEL SYNC VIEW (MODULE 3)
// ============================================================================
function renderReportsView() {
  const scoped = getScopedCitizens();
  const { rows, totRow } = calculateSummaryData(scoped);
  const metricKeys = [
    "ts_ho", "ho_tt", "ho_tam", "ho_kb", "ho_tro", "ho_kdp",
    "ts_nk", "nam", "nu", "nk_tt", "nk_tam", "nk_kb", "nk_tro", "nk_kdp", "nk_chet"
  ];

  return `
    <!-- Action Toolbar -->
    <div class="panel-card" style="padding:18px;margin-bottom:16px;">
      <div style="display:flex;justify-content:space-between;align-items:flex-start;flex-wrap:wrap;gap:12px;margin-bottom:14px;">
        <div>
          <h2 style="margin:0;font-size:17px;font-weight:800;color:var(--royal-900);">BẢNG TỔNG HỢP NHÂN KHẨU ẤP 1 (15 CHỈ TIÊU)</h2>
          <p style="margin:3px 0 0;font-size:12.5px;color:var(--slate-500);">
            Nguồn đang nạp: <strong>${escapeHtml(state.dataSourceLabel)}</strong> (${formatNumber(scoped.length)} nhân khẩu). Tính toán khớp 100% với bản Desktop.
          </p>
        </div>
      </div>

      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button type="button" class="btn btn-primary" data-trigger-excel-import>
          ${ICONS.upload}
          <span>Nạp File Excel gốc (.xlsx / .xlsm)</span>
        </button>
        <button type="button" id="exportSummaryExcelBtn" class="btn btn-gold">
          ${ICONS.download}
          <span>Tải Báo cáo Tổng hợp (.xlsx)</span>
        </button>
        <button type="button" id="printSummaryPdfBtn" class="btn btn-secondary">
          ${ICONS.printer}
          <span>In / Lưu PDF Báo cáo</span>
        </button>
        <button type="button" id="exportOriginalExcelBtn" class="btn btn-soft">
          ${ICONS.download}
          <span>Xuất Excel chuẩn gốc (.xlsx)</span>
        </button>
        <button type="button" class="btn btn-secondary" data-tab="security">
          ${ICONS.lock}
          <span>Xuất bản sao lưu mã hóa (.nkenc)</span>
        </button>
      </div>
    </div>

    <!-- 16-Column Summary Table -->
    <div class="panel-card" style="padding:16px;margin-bottom:16px;">
      <div class="summary-table-wrap">
        <table class="summary-table">
          <thead>
            <tr>
              <th rowspan="2">Ấp</th>
              <th colspan="6">Tổng số hộ</th>
              <th colspan="9">Tổng số nhân khẩu</th>
            </tr>
            <tr>
              <th>TS hộ</th>
              <th>Thường trú thực tế</th>
              <th>Tạm trú</th>
              <th>Khai báo</th>
              <th>Nhà trọ</th>
              <th>Không ĐP</th>
              <th>TS nhân khẩu</th>
              <th>Nam</th>
              <th>Nữ</th>
              <th>Thường trú thực tế</th>
              <th>Tạm trú</th>
              <th>Khai báo</th>
              <th>Nhà trọ</th>
              <th>Không ĐP</th>
              <th>Chết</th>
            </tr>
          </thead>
          <tbody>
            ${rows
              .map(
                (r) => `
              <tr>
                <td class="hamlet-cell">${escapeHtml(r.ap)}</td>
                ${metricKeys.map((k) => `<td>${formatNumber(r[k])}</td>`).join("")}
              </tr>
            `
              )
              .join("")}
            <tr class="summary-total">
              <td class="hamlet-cell">${escapeHtml(totRow.ap)}</td>
              ${metricKeys.map((k) => `<td>${formatNumber(totRow[k])}</td>`).join("")}
            </tr>
          </tbody>
        </table>
      </div>
      <div style="margin-top:10px;font-size:12px;color:var(--slate-500);">
        Mẹo: Khi mở trên điện thoại, vuốt ngang bảng trên để xem đầy đủ 15 chỉ tiêu. File Excel tải về giữ nguyên định dạng gộp ô A2:P2 chuẩn báo cáo hành chính.
      </div>
    </div>

    <!-- Visual Distribution Cards -->
    <div class="grid-2">
      <div class="panel-card" style="padding:18px;">
        <h3 style="margin:0 0 12px;font-size:15px;font-weight:800;color:var(--royal-900);">Phân bố nhân khẩu theo Ấp</h3>
        ${rows
          .map((r) => {
            const pct = Math.round((r.ts_nk / Math.max(1, totRow.ts_nk)) * 100);
            return `
              <div style="margin-bottom:12px;">
                <div style="display:flex;justify-content:space-between;font-size:13px;font-weight:600;">
                  <span>${escapeHtml(r.ap)}</span>
                  <span class="tabular-nums">${formatNumber(r.ts_nk)} người (${pct}%)</span>
                </div>
                <div class="progress-track">
                  <div class="progress-fill" style="width:${pct}%;"></div>
                </div>
              </div>
            `;
          })
          .join("")}
      </div>

      <div class="panel-card" style="padding:18px;">
        <h3 style="margin:0 0 12px;font-size:15px;font-weight:800;color:var(--royal-900);">Cơ cấu nhân khẩu chính</h3>
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
          <div style="padding:12px;border-radius:12px;background:var(--royal-50);border:1px solid var(--royal-100);">
            <div style="font-size:12px;color:var(--slate-600);font-weight:600;">Thường trú thực tế</div>
            <div style="font-size:22px;font-weight:800;color:var(--royal-900);" class="tabular-nums">${formatNumber(totRow.nk_tt)}</div>
          </div>
          <div style="padding:12px;border-radius:12px;background:var(--gold-50);border:1px solid var(--gold-100);">
            <div style="font-size:12px;color:var(--slate-600);font-weight:600;">Tạm trú</div>
            <div style="font-size:22px;font-weight:800;color:var(--gold-600);" class="tabular-nums">${formatNumber(totRow.nk_tam)}</div>
          </div>
          <div style="padding:12px;border-radius:12px;background:var(--sky-100);border:1px solid #BAE6FD;">
            <div style="font-size:12px;color:var(--slate-700);font-weight:600;">Nhà trọ</div>
            <div style="font-size:22px;font-weight:800;color:var(--sky-600);" class="tabular-nums">${formatNumber(totRow.nk_tro)}</div>
          </div>
          <div style="padding:12px;border-radius:12px;background:var(--rose-100);border:1px solid #FECDD3;">
            <div style="font-size:12px;color:var(--rose-700);font-weight:600;">Không ĐP / Chết</div>
            <div style="font-size:22px;font-weight:800;color:var(--rose-700);" class="tabular-nums">${formatNumber(totRow.nk_kdp)} / ${formatNumber(totRow.nk_chet)}</div>
          </div>
        </div>
      </div>
    </div>
  `;
}

// ============================================================================
// RENDER: MEETINGS VIEW (MODULE 6 — LỊCH HỌP, ĐÍNH KÈM & BÁO THỜI GIAN)
// ============================================================================
function getTodayInputDate() {
  const d = new Date();
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}

function getLocationBadgeClass(location) {
  const loc = String(location || "").trim().toUpperCase();
  if (loc === "HT-ĐU") return "badge-rose";
  if (loc === "UBND") return "badge-blue";
  if (loc === "CAX") return "badge-gold";
  return "badge-emerald";
}

function isPreviewableAttachment(att) {
  const t = String(att?.type || "").toLowerCase();
  const name = String(att?.name || "").toLowerCase();
  return (
    t.startsWith("image/") ||
    t === "application/pdf" ||
    /\.(jpg|jpeg|png|webp|gif|pdf)$/.test(name)
  );
}

function getFilteredMeetings() {
  const f = state.meetingFilters;
  const qNorm = normalizeVN(f.search || "");
  const now = new Date();
  const sorted = sortMeetings(state.meetings, now);

  return sorted.filter((m) => {
    if (f.location !== "ALL") {
      if (f.location === CUSTOM_LOCATION_VALUE) {
        if (m.locationPreset !== CUSTOM_LOCATION_VALUE) return false;
      } else if (m.location !== f.location) {
        return false;
      }
    }
    const st = getMeetingStatus(m, now);
    if (f.status === "ACTIVE" && st.state === "past") return false;
    if (f.status === "TODAY" && st.state !== "today" && st.state !== "urgent" && st.state !== "ongoing") {
      return false;
    }
    if (f.status === "PAST" && st.state !== "past") return false;

    if (qNorm) {
      const filesText = (m.attachments || []).map((a) => a.name).join(" ");
      const hay = normalizeVN(`${m.content} ${m.location} ${m.date} ${m.time} ${filesText}`);
      if (!hay.includes(qNorm)) return false;
    }
    return true;
  });
}

function openMeetingModal(mode = "add", meeting = null) {
  if (mode === "edit" && meeting) {
    const isCustom = meeting.locationPreset === CUSTOM_LOCATION_VALUE;
    state.meetingModal = {
      mode: "edit",
      editingId: meeting.id,
      draft: {
        date: meeting.date || getTodayInputDate(),
        time: meeting.time || "08:00",
        locationPreset: isCustom ? CUSTOM_LOCATION_VALUE : (meeting.locationPreset || "HT-ĐU"),
        customLocation: isCustom ? (meeting.location || "") : "",
        content: meeting.content || "",
        attachments: (meeting.attachments || []).map((a) => ({ ...a }))
      }
    };
  } else {
    state.meetingModal = {
      mode: "add",
      editingId: null,
      draft: {
        date: getTodayInputDate(),
        time: "08:00",
        locationPreset: MEETING_LOCATION_PRESETS[0].value,
        customLocation: "",
        content: "",
        attachments: []
      }
    };
  }
  renderApp();
}

function syncMeetingDraftFromForm() {
  if (!state.meetingModal) return;
  const form = document.getElementById("meetingForm");
  if (!form) return;
  const d = state.meetingModal.draft;
  const dateEl = form.querySelector('[name="date"]');
  const timeEl = form.querySelector('[name="time"]');
  const presetEl = form.querySelector('[name="locationPreset"]');
  const customEl = form.querySelector('[name="customLocation"]');
  const contentEl = form.querySelector('[name="content"]');
  if (dateEl) d.date = dateEl.value;
  if (timeEl) d.time = timeEl.value;
  if (presetEl) d.locationPreset = presetEl.value;
  if (customEl) d.customLocation = customEl.value;
  if (contentEl) d.content = contentEl.value;
}

function renderUpcomingMeetingBanner() {
  const alertMtg = getUpcomingAlertMeeting(state.meetings);
  if (!alertMtg || alertMtg.id === state.dismissedAlertMeetingId) return "";
  const st = getMeetingStatus(alertMtg);
  const firstAtt = (alertMtg.attachments || [])[0];
  const snippet = (alertMtg.content || "Cuộc họp sắp diễn ra").split(/\r?\n/)[0];
  const bannerTone = st.state === "ongoing" ? "tone-ongoing" : st.state === "urgent" ? "tone-urgent" : "tone-today";

  return `
    <div class="meeting-alert-banner ${bannerTone}">
      <div class="meeting-alert-main">
        <span class="meeting-alert-icon">${ICONS.bell}</span>
        <div style="min-width:0;flex:1;">
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
            <span class="badge ${st.badgeClass} ${st.state === "urgent" || st.state === "ongoing" ? "meeting-pulse" : ""}" data-meeting-countdown="${escapeHtml(alertMtg.id)}">${escapeHtml(st.countdownText)}</span>
            <span class="badge ${getLocationBadgeClass(alertMtg.location)}">${escapeHtml(alertMtg.location || "—")}</span>
            <span style="font-size:12px;font-weight:700;color:var(--slate-700);">${escapeHtml(st.timeFormatted)} · ${escapeHtml(st.dateFormatted)}</span>
          </div>
          <div class="meeting-alert-text">${escapeHtml(snippet)}</div>
        </div>
      </div>
      <div class="meeting-alert-actions">
        ${
          firstAtt
            ? `<button type="button" class="btn btn-soft btn-sm" data-download-att-meeting="${escapeHtml(alertMtg.id)}" data-download-att-id="${escapeHtml(firstAtt.id)}">
                ${ICONS.download}
                <span>Tải file</span>
               </button>`
            : ""
        }
        ${
          state.activeTab !== "meetings"
            ? `<button type="button" class="btn btn-primary btn-sm" data-tab="meetings">Xem lịch họp</button>`
            : ""
        }
        <button type="button" class="btn btn-secondary btn-sm" id="dismissMeetingAlertBtn" title="Ẩn tạm thông báo này" aria-label="Ẩn thông báo">×</button>
      </div>
    </div>
  `;
}

function renderMeetingsView() {
  const now = new Date();
  const stats = countMeetingStats(state.meetings, now);
  const filtered = getFilteredMeetings();
  const f = state.meetingFilters;
  const hasFilter = Boolean(f.search.trim() || f.location !== "ALL" || f.status !== "ALL");
  const notifLabel =
    state.notifPermission === "granted"
      ? "Đã bật nhắc lịch"
      : state.notifPermission === "denied"
        ? "Thông báo bị chặn"
        : "Bật nhắc lịch";

  return `
    <!-- KPI Cards -->
    <div class="kpi-grid">
      <div class="kpi-card" style="--kpi-color:var(--royal-800);--kpi-bg:var(--royal-50);">
        <div class="kpi-header">
          <span class="kpi-label">Tổng lịch họp</span>
          <span class="kpi-icon">${ICONS.calendar}</span>
        </div>
        <div class="kpi-value tabular-nums">${formatNumber(stats.total)}</div>
        <div class="kpi-sub">Đã lưu trong hệ thống</div>
      </div>

      <div class="kpi-card" style="--kpi-color:var(--rose-600);--kpi-bg:var(--rose-100);">
        <div class="kpi-header">
          <span class="kpi-label">Đang / Sắp tới (24h)</span>
          <span class="kpi-icon">${ICONS.bell}</span>
        </div>
        <div class="kpi-value tabular-nums">${formatNumber(stats.alertCount)}</div>
        <div class="kpi-sub">Cần chú ý tham dự</div>
      </div>

      <div class="kpi-card" style="--kpi-color:var(--emerald-600);--kpi-bg:var(--emerald-100);">
        <div class="kpi-header">
          <span class="kpi-label">Lịch sắp tới</span>
          <span class="kpi-icon">${ICONS.clock}</span>
        </div>
        <div class="kpi-value tabular-nums">${formatNumber(stats.upcomingCount)}</div>
        <div class="kpi-sub">Chưa đến giờ họp</div>
      </div>

      <div class="kpi-card" style="--kpi-color:var(--slate-600);--kpi-bg:var(--slate-100);">
        <div class="kpi-header">
          <span class="kpi-label">Đã diễn ra</span>
          <span class="kpi-icon">${ICONS.clipboard}</span>
        </div>
        <div class="kpi-value tabular-nums">${formatNumber(stats.pastCount)}</div>
        <div class="kpi-sub">Lưu trữ để tra cứu</div>
      </div>
    </div>

    <!-- Filter & Action Toolbar -->
    <div class="panel-card filter-panel">
      <div class="filter-row">
        <div class="search-box">
          ${ICONS.search}
          <input id="meetingSearchInput" class="search-input" type="text"
            value="${escapeHtml(f.search)}"
            placeholder="Tìm nội dung họp, địa điểm, tên file đính kèm..." />
        </div>

        <select id="meetingFilterLocation" class="filter-select">
          <option value="ALL" ${f.location === "ALL" ? "selected" : ""}>Địa điểm: Tất cả</option>
          ${MEETING_LOCATION_PRESETS.map(
            (p) => `<option value="${escapeHtml(p.value)}" ${f.location === p.value ? "selected" : ""}>${escapeHtml(p.value)}</option>`
          ).join("")}
          <option value="${CUSTOM_LOCATION_VALUE}" ${f.location === CUSTOM_LOCATION_VALUE ? "selected" : ""}>Khác (tự nhập)</option>
        </select>

        <select id="meetingFilterStatus" class="filter-select">
          <option value="ALL" ${f.status === "ALL" ? "selected" : ""}>Trạng thái: Tất cả</option>
          <option value="ACTIVE" ${f.status === "ACTIVE" ? "selected" : ""}>Đang & Sắp diễn ra</option>
          <option value="TODAY" ${f.status === "TODAY" ? "selected" : ""}>Hôm nay</option>
          <option value="PAST" ${f.status === "PAST" ? "selected" : ""}>Đã diễn ra</option>
        </select>

        ${hasFilter ? `<button type="button" id="resetMeetingFilterBtn" class="btn btn-secondary btn-sm">Xóa lọc</button>` : ""}
      </div>

      <div class="adv-filter-row" style="justify-content:space-between;">
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <button type="button" id="enableMeetingNotifBtn" class="btn ${state.notifPermission === "granted" ? "btn-soft" : "btn-secondary"} btn-sm" ${state.notifPermission === "unsupported" ? "disabled" : ""}>
            ${ICONS.bell}
            <span>${notifLabel}</span>
          </button>
          <span style="font-size:12px;color:var(--slate-500);">Tự động báo đếm ngược & nhắc trước 30 phút, 15 phút, đúng giờ họp.</span>
        </div>

        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <button type="button" id="exportMeetingsExcelBtn" class="btn btn-secondary btn-sm">
            ${ICONS.download}
            <span>Xuất Excel (.xlsx)</span>
          </button>
          <button type="button" id="printMeetingsPdfBtn" class="btn btn-soft btn-sm">
            ${ICONS.printer}
            <span>In / PDF</span>
          </button>
          <button type="button" id="openAddMeetingBtn" class="btn btn-primary btn-sm">
            ${ICONS.plus}
            <span>Thêm lịch họp</span>
          </button>
        </div>
      </div>
    </div>

    <!-- Meetings List -->
    ${
      filtered.length
        ? `<div class="meeting-list">
            ${filtered
              .map((m) => {
                const st = getMeetingStatus(m, now);
                const statusClass = `status-${st.state}`;
                const parts = st.dateFormatted.split(", ");
                const thu = parts.length > 1 ? parts[0] : "";
                const ngay = parts.length > 1 ? parts[1] : st.dateFormatted;
                const atts = m.attachments || [];
                return `
                  <article class="panel-card meeting-card ${statusClass}">
                    <div class="meeting-time-box">
                      <div class="meeting-time-hour tabular-nums">${escapeHtml(st.timeFormatted)}</div>
                      <div class="meeting-time-date tabular-nums">${escapeHtml(ngay)}</div>
                      <div class="meeting-time-weekday">${escapeHtml(thu)}</div>
                    </div>

                    <div class="meeting-body">
                      <div class="meeting-meta-row">
                        <span class="badge ${st.badgeClass} ${st.state === "urgent" || st.state === "ongoing" ? "meeting-pulse" : ""}" data-meeting-countdown="${escapeHtml(m.id)}">${escapeHtml(st.countdownText)}</span>
                        <span class="badge ${getLocationBadgeClass(m.location)}">
                          ${ICONS.mapPin}
                          <span>${escapeHtml(m.location || "Chưa rõ địa điểm")}</span>
                        </span>
                      </div>

                      <div class="meeting-content">${escapeHtml(m.content || "—")}</div>

                      <!-- Khu vực tệp đính kèm & tải file -->
                      <div class="meeting-att-section">
                        <div class="meeting-att-list">
                          ${
                            atts.length
                              ? atts
                                  .map(
                                    (att) => `
                                <div class="meeting-att-chip">
                                  <span class="meeting-att-name" title="${escapeHtml(att.name)}">
                                    ${ICONS.paperclip}
                                    <span>${escapeHtml(att.name)}</span>
                                    <span class="meeting-att-size">(${escapeHtml(formatFileSize(att.size))}${att.localOnly ? " · cục bộ" : ""})</span>
                                  </span>
                                  <div class="meeting-att-btns">
                                    ${
                                      isPreviewableAttachment(att)
                                        ? `<button type="button" class="btn btn-secondary btn-sm meeting-mini-btn" data-preview-att-meeting="${escapeHtml(m.id)}" data-preview-att-id="${escapeHtml(att.id)}" title="Xem nhanh">
                                            ${ICONS.eye}
                                            <span>Xem</span>
                                           </button>`
                                        : ""
                                    }
                                    <button type="button" class="btn btn-soft btn-sm meeting-mini-btn" data-download-att-meeting="${escapeHtml(m.id)}" data-download-att-id="${escapeHtml(att.id)}" title="Tải file xuống">
                                      ${ICONS.download}
                                      <span>Tải file</span>
                                    </button>
                                  </div>
                                </div>
                              `
                                  )
                                  .join("")
                              : `<span style="font-size:12px;color:var(--slate-500);">Chưa có tệp / giấy mời đính kèm</span>`
                          }
                        </div>

                        <div class="meeting-card-actions">
                          <button type="button" class="btn btn-gold btn-sm" data-quick-attach-meeting="${escapeHtml(m.id)}" title="Bấm chọn & tải file đính kèm">
                            ${ICONS.upload}
                            <span>Tải file lên</span>
                          </button>
                          <button type="button" class="btn btn-secondary btn-sm" data-download-ics="${escapeHtml(m.id)}" title="Tải file lịch .ics thêm vào điện thoại/máy tính">
                            ${ICONS.calendar}
                            <span>Lưu lịch (.ics)</span>
                          </button>
                          <button type="button" class="btn btn-secondary btn-sm" data-edit-meeting="${escapeHtml(m.id)}">
                            ${ICONS.edit}
                            <span>Sửa</span>
                          </button>
                          <button type="button" class="btn btn-danger-soft btn-sm" data-ask-delete-meeting="${escapeHtml(m.id)}">
                            ${ICONS.trash}
                            <span>Xóa</span>
                          </button>
                        </div>
                      </div>
                    </div>
                  </article>
                `;
              })
              .join("")}
          </div>`
        : `<div class="panel-card" style="padding:36px 20px;text-align:center;">
            <div style="font-size:16px;font-weight:800;color:var(--royal-900);margin-bottom:6px;">
              ${state.meetings.length ? "Không tìm thấy lịch họp phù hợp điều kiện lọc" : "Chưa có lịch họp nào được tạo"}
            </div>
            <p style="margin:0 0 16px;font-size:13px;color:var(--slate-600);max-width:460px;margin-left:auto;margin-right:auto;">
              Bấm <strong>Thêm lịch họp</strong> để ghi ngày, giờ, chọn địa điểm (<strong>HT-ĐU</strong>, <strong>UBND</strong>, <strong>CAX</strong> hoặc tự nhập), nội dung họp và tải file giấy mời đính kèm.
            </p>
            <button type="button" class="btn btn-primary" id="emptyAddMeetingBtn">
              ${ICONS.plus}
              <span>Thêm lịch họp đầu tiên</span>
            </button>
          </div>`
    }
  `;
}

function renderMeetingModal() {
  if (!state.meetingModal) return "";
  const { mode, draft } = state.meetingModal;
  const isCustom = draft.locationPreset === CUSTOM_LOCATION_VALUE;
  const atts = draft.attachments || [];

  return `
    <div class="modal-backdrop" id="meetingModalBackdrop">
      <div class="modal-box" style="max-width:590px;">
        <div style="padding:16px 20px;background:var(--royal-800);color:var(--white);display:flex;justify-content:space-between;align-items:center;">
          <strong style="font-size:15.5px;">${mode === "edit" ? "Sửa Lịch Họp" : "Thêm Lịch Họp Mới"}</strong>
          <button type="button" id="closeMeetingModalBtn" class="logout-btn">${ICONS.close}</button>
        </div>

        <form id="meetingForm" style="padding:18px 20px;max-height:80vh;overflow-y:auto;">
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:12px;">
            <div class="form-group">
              <label class="form-label" for="meetingDateInput">Ngày họp *</label>
              <input id="meetingDateInput" name="date" type="date" class="form-input" required value="${escapeHtml(draft.date || getTodayInputDate())}" />
            </div>
            <div class="form-group">
              <label class="form-label" for="meetingTimeInput">Giờ họp *</label>
              <input id="meetingTimeInput" name="time" type="time" class="form-input" required value="${escapeHtml(draft.time || "08:00")}" />
              <div class="quick-time-chips">
                ${["07:30", "08:00", "13:30", "14:00"]
                  .map(
                    (t) => `<button type="button" class="slot-tab" data-quick-time="${t}">${t}</button>`
                  )
                  .join("")}
              </div>
            </div>
          </div>

          <div class="form-group">
            <label class="form-label" for="meetingLocationSelect">Địa điểm *</label>
            <select id="meetingLocationSelect" name="locationPreset" class="form-input">
              ${MEETING_LOCATION_PRESETS.map(
                (p) => `<option value="${escapeHtml(p.value)}" ${draft.locationPreset === p.value ? "selected" : ""}>${escapeHtml(p.label)}</option>`
              ).join("")}
              <option value="${CUSTOM_LOCATION_VALUE}" ${isCustom ? "selected" : ""}>Khác — Tự nhập địa điểm...</option>
            </select>
          </div>

          <div class="form-group ${isCustom ? "" : "hidden"}" id="meetingCustomLocationWrap">
            <label class="form-label" for="meetingCustomLocationInput">Tự nhập địa điểm họp *</label>
            <input id="meetingCustomLocationInput" name="customLocation" type="text" class="form-input"
              ${isCustom ? "required" : ""}
              value="${escapeHtml(draft.customLocation || "")}"
              placeholder="VD: Văn phòng Ấp 1, Nhà văn hóa ấp..." />
          </div>

          <div class="form-group">
            <label class="form-label" for="meetingContentInput">Nội dung họp *</label>
            <textarea id="meetingContentInput" name="content" rows="4" class="form-input" required
              placeholder="Nhập nội dung cuộc họp, thành phần tham dự, lưu ý chuẩn bị..."
              style="resize:vertical;min-height:92px;">${escapeHtml(draft.content || "")}</textarea>
          </div>

          <div class="form-group">
            <label class="form-label">Tải file giấy mời / tài liệu họp (tùy chọn)</label>
            <input id="meetingModalFileInput" type="file" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.ppt,.pptx,.jpg,.jpeg,.png,.webp,.txt,.zip" class="hidden" />
            <div class="meeting-upload-zone" id="meetingUploadZoneBtn">
              <div style="display:flex;align-items:center;justify-content:center;gap:8px;font-weight:700;color:var(--royal-800);">
                ${ICONS.upload}
                <span>Bấm chọn / Tải file lên</span>
              </div>
              <div style="font-size:11.5px;color:var(--slate-500);margin-top:4px;">
                Hỗ trợ PDF, Word, Excel, Ảnh chụp giấy mời (≤ 15MB/file; file ≤ 2MB sẽ tự đồng bộ lên Cloud)
              </div>
            </div>

            ${
              atts.length
                ? `<div class="meeting-att-list" style="margin-top:10px;">
                    ${atts
                      .map(
                        (att) => `
                      <div class="meeting-att-chip">
                        <span class="meeting-att-name" title="${escapeHtml(att.name)}">
                          ${ICONS.paperclip}
                          <span>${escapeHtml(att.name)}</span>
                          <span class="meeting-att-size">(${escapeHtml(formatFileSize(att.size))}${att.localOnly ? " · cục bộ" : ""})</span>
                        </span>
                        <div class="meeting-att-btns">
                          <button type="button" class="btn btn-soft btn-sm meeting-mini-btn" data-draft-download-att="${escapeHtml(att.id)}">${ICONS.download}<span>Tải</span></button>
                          <button type="button" class="btn btn-danger-soft btn-sm meeting-mini-btn" data-draft-remove-att="${escapeHtml(att.id)}">Gỡ</button>
                        </div>
                      </div>
                    `
                      )
                      .join("")}
                  </div>`
                : ""
            }
          </div>

          <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:14px;">
            <button type="button" id="cancelMeetingModalBtn" class="btn btn-secondary">Hủy</button>
            <button type="submit" class="btn btn-primary">Lưu lịch họp</button>
          </div>
        </form>
      </div>
    </div>
  `;
}

function renderMeetingDeleteModal() {
  if (!state.meetingDeleteConfirm) return "";
  return `
    <div class="modal-backdrop" id="meetingDeleteBackdrop">
      <div class="modal-box" style="max-width:420px;">
        <div style="padding:16px 20px;background:var(--rose-700);color:#fff;font-weight:800;font-size:15px;">
          Xác nhận xóa lịch họp
        </div>
        <div style="padding:18px 20px;font-size:13.5px;color:var(--slate-700);">
          Anh có chắc chắn muốn xóa lịch họp <strong>${escapeHtml(state.meetingDeleteConfirm.summary)}</strong> không?
          <div style="font-size:12px;color:var(--slate-500);margin-top:8px;">
            Các tệp đính kèm cục bộ của lịch họp này cũng sẽ được gỡ bỏ.
          </div>
        </div>
        <div style="padding:12px 20px 18px;display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" id="cancelMeetingDeleteBtn" class="btn btn-secondary">Hủy</button>
          <button type="button" id="confirmMeetingDeleteBtn" class="btn btn-danger-soft">Xóa lịch họp</button>
        </div>
      </div>
    </div>
  `;
}

function renderFilePreviewModal() {
  const pv = state.filePreviewModal;
  if (!pv) return "";
  return `
    <div class="modal-backdrop" id="filePreviewBackdrop">
      <div class="modal-box" style="max-width:780px;">
        <div style="padding:14px 18px;background:var(--royal-900);color:var(--white);display:flex;justify-content:space-between;align-items:center;gap:10px;">
          <div style="min-width:0;">
            <div style="font-size:14.5px;font-weight:800;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(pv.name)}</div>
            <div style="font-size:11.5px;opacity:0.8;">${escapeHtml(formatFileSize(pv.size))}</div>
          </div>
          <div style="display:flex;align-items:center;gap:8px;flex-shrink:0;">
            <button type="button" class="btn btn-gold btn-sm" id="previewDownloadBtn">
              ${ICONS.download}
              <span>Tải file</span>
            </button>
            <button type="button" id="closeFilePreviewBtn" class="logout-btn">${ICONS.close}</button>
          </div>
        </div>
        <div style="padding:16px;background:var(--slate-100);text-align:center;max-height:76vh;overflow:auto;">
          <img src="${pv.dataUrl}" alt="${escapeHtml(pv.name)}" style="max-width:100%;height:auto;border-radius:10px;box-shadow:var(--shadow-sm);" />
        </div>
      </div>
    </div>
  `;
}

// ============================================================================
// RENDER: SECURITY & PWA VIEW (WITH SEPARATE EXPORT / IMPORT STATUS)
// ============================================================================
function renderSecurityPwaView() {
  return `
    <div class="grid-2">
      <div class="panel-card" style="padding:20px;">
        <div style="display:flex;align-items:center;gap:12px;margin-bottom:12px;">
          <img src="./icons/icon-192.png" alt="App Icon" style="width:54px;height:54px;border-radius:14px;border:2px solid var(--gold-400);" />
          <div>
            <div style="font-size:15.5px;font-weight:800;color:var(--royal-900);">Cài Biểu Tượng App Lên Điện Thoại (PWA)</div>
            <div style="font-size:12.5px;color:var(--slate-500);">Mở toàn màn hình như ứng dụng cài từ App Store / CH Play</div>
          </div>
        </div>
        <div style="font-size:13px;color:var(--slate-700);">
          <p style="margin:0 0 8px;"><strong>Trên điện thoại Android (Chrome):</strong> Bấm nút cài đặt bên dưới hoặc bấm dấu <code>⋮</code> góc trên phải → chọn <strong>"Cài đặt ứng dụng" / "Thêm vào màn hình chính"</strong>.</p>
          <p style="margin:0 0 14px;"><strong>Trên iPhone / iPad (Safari):</strong> Bấm nút <strong>Chia sẻ (mũi tên lên)</strong> ở cạnh dưới → chọn <strong>"Thêm vào MH chính"</strong> → bấm <strong>Thêm</strong>.</p>
        </div>
        <button type="button" id="installPwaBtn" class="btn btn-gold">
          ${ICONS.phone}
          <span>Cài đặt biểu tượng App ngay</span>
        </button>
      </div>

      <div class="panel-card" style="padding:20px;">
        <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:12px;">
          <h3 style="margin:0;font-size:15.5px;font-weight:800;color:var(--royal-900);">Trạng Thái Bảo Mật Dữ Liệu Công Dân</h3>
          <span class="badge badge-emerald">Đang kích hoạt</span>
        </div>
        <ul style="margin:0;padding-left:18px;font-size:13px;color:var(--slate-700);display:flex;flex-direction:column;gap:8px;">
          <li><strong>Chặn dữ liệu trên GitHub:</strong> File <code>.gitignore</code> đã chặn tuyệt đối <code>1.Data/</code>, <code>*.xlsx</code>, <code>*.pdf</code>, <code>config.json</code>.</li>
          <li><strong>Hiển thị đầy đủ khi đã đăng nhập + Mã hóa AES-256-GCM:</strong> Không che CCCD/BHYT/SĐT trên giao diện làm việc, mã hóa chuẩn AES-256-GCM khi xuất/nhập bản sao lưu (<code>.nkenc</code>).</li>
          <li><strong>Xử lý Excel 100% tại máy anh:</strong> Khi anh nạp file Excel gốc, dữ liệu chỉ nằm trong bộ nhớ trình duyệt, không tải lên máy chủ nào.</li>
          <li><strong>Service Worker an toàn:</strong> Chỉ lưu đệm khung giao diện & logo, <strong>không cache dữ liệu công dân</strong>.</li>
          ${
            state.cloudSession?.rememberUntil > Date.now()
              ? `<li><strong>Phiên đăng nhập 10 ngày:</strong> Đang lưu đến <strong>${escapeHtml(new Date(state.cloudSession.rememberUntil).toLocaleString("vi-VN"))}</strong> (còn ${Math.max(1, Math.ceil((state.cloudSession.rememberUntil - Date.now()) / 86400000))} ngày).</li>`
              : ""
          }
        </ul>
        <div style="margin-top:16px;display:flex;gap:8px;flex-wrap:wrap;">
          <button type="button" id="lockAppBtn" class="btn btn-danger-soft">
            ${ICONS.lock}
            <span>Khóa màn hình / Đổi tài khoản</span>
          </button>
        </div>
      </div>
    </div>

    <div class="panel-card" style="padding:20px;margin-top:16px;">
      <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;margin-bottom:10px;">
        <div>
          <h3 style="margin:0;font-size:15.5px;font-weight:800;color:var(--royal-900);">Sao Lưu & Khôi Phục Dữ Liệu Mã Hóa (AES-256-GCM)</h3>
          <p style="margin:3px 0 0;font-size:12.5px;color:var(--slate-500);">
            Mã hóa bằng mật khẩu riêng (PBKDF2-SHA256 · 250.000 vòng) thành tệp <code>.nkenc</code>. Giải mã lại đúng mật khẩu để xem hoặc xuất Excel gốc.
          </p>
        </div>
        <span class="badge badge-blue">NK_AP1_ENCRYPTED_V1</span>
      </div>

      <div class="grid-2" style="margin-top:14px;">
        <div style="padding:14px;border-radius:12px;background:var(--slate-50);border:1px solid var(--slate-200);">
          <div class="form-group" style="margin-bottom:10px;">
            <label class="form-label" for="encPassphrase">Mật khẩu mã hóa / giải mã (tối thiểu 6 ký tự)</label>
            <input id="encPassphrase" type="password" class="form-input" placeholder="Nhập mật khẩu bảo vệ tệp sao lưu..." autocomplete="new-password" />
          </div>
          <button type="button" id="exportEncBtn" class="btn btn-primary btn-full">
            ${ICONS.lock}
            <span>Xuất file sao lưu mã hóa (.nkenc)</span>
          </button>
          <div id="exportEncStatus" class="enc-status-msg" style="color:var(--slate-500);">
            Hiện sẽ mã hóa ${formatNumber(getScopedCitizens().length)} hồ sơ trong phạm vi tài khoản.
          </div>
        </div>

        <div style="padding:14px;border-radius:12px;background:var(--slate-50);border:1px solid var(--slate-200);display:flex;flex-direction:column;justify-content:space-between;">
          <div class="form-group" style="margin-bottom:10px;">
            <label class="form-label" for="importEncFile">Chọn tệp sao lưu đã mã hóa (.nkenc)</label>
            <input id="importEncFile" type="file" accept=".nkenc,application/json" class="form-input" style="padding:8px;" />
          </div>
          <button type="button" id="importEncBtn" class="btn btn-soft btn-full">
            ${ICONS.shield}
            <span>Giải mã & Nạp dữ liệu từ file .nkenc</span>
          </button>
          <div id="importEncStatus" class="enc-status-msg"></div>
        </div>
      </div>

      <div style="margin-top:12px;padding:10px 12px;border-radius:10px;background:var(--royal-50);border:1px solid var(--royal-100);font-size:12.5px;color:var(--royal-900);">
        <strong>Xuất Excel gốc từ dữ liệu đã giải mã:</strong> Sau khi nạp file <code>.nkenc</code>, anh sang tab <strong>Báo cáo & Excel</strong> bấm <strong>Xuất Excel chuẩn gốc (.xlsx)</strong> để tải lại file Excel mở ngay trên máy tính.
      </div>
    </div>

    <!-- Module 5: Cloud Sync (Supabase + AES-256-GCM E2EE + Audit Log) -->
    ${renderCloudSyncCard()}
  `;
}

function renderCloudSyncCard() {
  const cfg = getCloudConfig();
  const isCloudUser = Boolean(state.cloudSession?.accessToken);
  const scopeKey = state.user?.scopeHamlet || "ALL_AP1";
  return `
    <div class="panel-card" style="padding:20px;margin-top:16px;">
      <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;margin-bottom:10px;">
        <div>
          <h3 style="margin:0;font-size:15.5px;font-weight:800;color:var(--royal-900);">Đồng Bộ Đám Mây Supabase (Mã Hóa AES-256-GCM Đầu Cuối)</h3>
          <p style="margin:3px 0 0;font-size:12.5px;color:var(--slate-500);">
            Dữ liệu được mã hóa ngay trên trình duyệt trước khi lưu lên bảng <code>encrypted_vaults</code>. Chỉ tài khoản được cấp quyền (RLS) và đúng mật khẩu khóa mới đọc được.
          </p>
        </div>
        <span class="badge ${isCloudUser ? "badge-emerald" : "badge-gold"}">${isCloudUser ? "Đã đăng nhập Cloud" : "Chưa đăng nhập Cloud"}</span>
      </div>

      <div style="padding:14px;border-radius:12px;background:var(--slate-50);border:1px solid var(--slate-200);">
        <div class="form-group" style="margin-bottom:10px;">
          <label class="form-label" for="cloudVaultPass">Mật khẩu khóa dữ liệu Cloud (khu vực: <strong>${escapeHtml(scopeKey)}</strong>)</label>
          <input id="cloudVaultPass" type="password" class="form-input" placeholder="Nhập mật khẩu khóa mã hóa (tối thiểu 6 ký tự)..." autocomplete="new-password" />
        </div>
        <div style="display:flex;flex-wrap:wrap;gap:8px;">
          <button type="button" id="cloudPushBtn" class="btn btn-primary" ${isCloudUser ? "" : "disabled"}>
            ${ICONS.upload}
            <span>Đẩy dữ liệu mã hóa lên Cloud</span>
          </button>
          <button type="button" id="cloudPullBtn" class="btn btn-soft" ${isCloudUser ? "" : "disabled"}>
            ${ICONS.download}
            <span>Tải & Giải mã dữ liệu từ Cloud</span>
          </button>
          ${
            state.user?.role === "admin" && isCloudUser
              ? `<button type="button" id="loadAuditLogsBtn" class="btn btn-secondary">Tải nhật ký (Audit Log)</button>`
              : ""
          }
        </div>
        <div id="cloudSyncStatus" class="enc-status-msg" style="color:var(--slate-500);">
          ${isCloudUser ? `Sẵn sàng đồng bộ cho tài khoản ${escapeHtml(state.user.email)}.` : "Hãy đăng nhập bằng tài khoản được cấp để đồng bộ dữ liệu Cloud."}
        </div>
      </div>

      <details style="margin-top:12px;">
        <summary style="cursor:pointer;font-size:12px;font-weight:700;color:var(--slate-500);user-select:none;">
          Cấu hình máy chủ nâng cao (Quản trị viên)
        </summary>
        <form id="cloudConfigForm" style="margin-top:10px;padding:14px;border-radius:12px;background:var(--slate-50);border:1px solid var(--slate-200);">
          <div class="grid-2">
            <div class="form-group" style="margin-bottom:0;">
              <label class="form-label">Server URL</label>
              <input name="supabaseUrl" class="form-input" placeholder="https://xxxx.supabase.co" value="${escapeHtml(cfg.supabaseUrl)}" />
            </div>
            <div class="form-group" style="margin-bottom:0;">
              <label class="form-label">Publishable / Anon Key</label>
              <input name="supabaseAnonKey" class="form-input mono" placeholder="sb_publishable_..." value="${escapeHtml(cfg.supabaseAnonKey)}" />
            </div>
          </div>
          <div style="display:flex;justify-content:flex-end;margin-top:10px;">
            <button type="submit" class="btn btn-soft btn-sm">Lưu cấu hình máy chủ</button>
          </div>
        </form>
      </details>

      ${
        state.auditLogs.length
          ? `
            <div style="margin-top:12px;padding:12px;border-radius:12px;border:1px solid var(--slate-200);background:var(--white);max-height:220px;overflow-y:auto;">
              <div style="font-size:12px;font-weight:700;color:var(--royal-900);margin-bottom:6px;">Nhật ký hoạt động gần đây (${state.auditLogs.length})</div>
              ${state.auditLogs
                .map(
                  (lg) => `
                <div style="font-size:12px;padding:5px 0;border-bottom:1px solid var(--slate-100);display:flex;justify-content:space-between;gap:8px;">
                  <span><strong>${escapeHtml(lg.user_name || "—")}</strong> · <span class="badge badge-blue">${escapeHtml(lg.action)}</span></span>
                  <span style="color:var(--slate-500);white-space:nowrap;">${escapeHtml(new Date(lg.created_at).toLocaleString("vi-VN"))}</span>
                </div>
              `
                )
                .join("")}
            </div>
          `
          : ""
      }
    </div>
  `;
}

// ============================================================================
// RENDER: HOUSEHOLD DRAWER, CITIZEN MODAL, DELETE CONFIRM & EXPORT MODAL
// ============================================================================
function renderSectionEditorBox(member) {
  const ed = state.drawerEditSection;
  if (!ed || ed.memberId !== member.id) return "";

  const { month, year } = state.reportDate;
  const secNum = ed.secNum;
  const maleOnly = isMale18Plus(member);
  let fieldGroupKey = secNum;
  let slotTabsHtml = "";

  if (secNum === 6) {
    const slots = maleOnly ? BPTT_START_SLOTS.slice(0, 1) : BPTT_START_SLOTS;
    fieldGroupKey = ed.subSlot && slots.some((s) => s.sub === ed.subSlot) ? ed.subSlot : "6.1";
    slotTabsHtml = `
      <div class="slot-tabs">
        ${slots
          .map(
            (s) => `<button type="button" class="slot-tab ${fieldGroupKey === s.sub ? "active" : ""}" data-select-slot="${s.sub}">GĐ ${s.sub}</button>`
          )
          .join("")}
      </div>
    `;
  } else if (secNum === 7) {
    fieldGroupKey = ed.subSlot && BPTT_STOP_SLOTS.some((s) => s.sub === ed.subSlot) ? ed.subSlot : "7.1";
    slotTabsHtml = `
      <div class="slot-tabs">
        ${BPTT_STOP_SLOTS.map(
          (s) => `<button type="button" class="slot-tab ${fieldGroupKey === s.sub ? "active" : ""}" data-select-slot="${s.sub}">GĐ ${s.sub}</button>`
        ).join("")}
      </div>
    `;
  }

  const fields = SECTION_FIELDS[fieldGroupKey] || [];
  const meta = SECTION_META.find((s) => s.num === secNum);
  const bpttList = maleOnly && secNum === 6 ? BPTT_MALE_OPTIONS : BPTT_OPTIONS;
  const isTicked = getMemberMarks(state.marksStore, member, month, year).includes(secNum);

  return `
    <form id="secFieldsForm" class="sec-editor-box" data-member-id="${member.id}" data-sec-num="${secNum}">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;gap:8px;">
        <strong style="font-size:12.5px;color:var(--royal-900);">Chi tiết ${escapeHtml(meta?.label || `Ô ${secNum}`)} — T${String(month).padStart(2, "0")}/${year}</strong>
        <button type="button" id="closeSecEditorBtn" class="btn btn-secondary btn-sm" style="padding:2px 7px;font-size:11px;">Đóng</button>
      </div>
      ${slotTabsHtml}
      ${fields
        .map((f) => {
          const val = getMemberFieldValue(state.marksStore, member, f.key, f.colTitle, month, year, state.excelMeta);
          if (f.isBptt) {
            return `
              <div class="form-group" style="margin-bottom:8px;">
                <label class="form-label" style="font-size:12px;">${escapeHtml(f.label)}</label>
                <select name="${escapeHtml(f.key)}" class="form-input" style="padding:7px 9px;font-size:12.5px;">
                  <option value="">-- Chọn BPTT --</option>
                  ${bpttList
                    .map((opt) => `<option value="${escapeHtml(opt)}" ${val === opt ? "selected" : ""}>${escapeHtml(opt)}</option>`)
                    .join("")}
                </select>
              </div>
            `;
          }
          return `
            <div class="form-group" style="margin-bottom:8px;">
              <label class="form-label" style="font-size:12px;">${escapeHtml(f.label)}</label>
              <input name="${escapeHtml(f.key)}" class="form-input" style="padding:7px 9px;font-size:12.5px;" value="${escapeHtml(val)}" placeholder="${f.isDate ? "DD/MM/YYYY" : "Nhập thông tin..."}" />
            </div>
          `;
        })
        .join("")}
      <div style="display:flex;gap:6px;flex-wrap:wrap;justify-content:flex-end;margin-top:8px;">
        ${
          isTicked
            ? `<button type="button" id="untickSecBtn" class="btn btn-danger-soft btn-sm">Bỏ tích Ô ${secNum}</button>`
            : ""
        }
        <button type="submit" class="btn btn-primary btn-sm">Lưu thông tin ô</button>
      </div>
    </form>
  `;
}

function renderHouseholdDrawer() {
  if (!state.drawerTargetId) return "";
  const scoped = getScopedCitizens();
  const target = scoped.find((c) => c.id === state.drawerTargetId);
  if (!target) return "";

  const members = getHouseholdMembers(scoped, target, Boolean(state.excelMeta?.maHoColKey));
  if (!members.length) return "";
  const first = members[0];
  const { month, year } = state.reportDate;

  return `
    <div class="drawer-backdrop" id="drawerBackdrop">
      <div class="drawer-panel">
        <div class="drawer-header">
          <div>
            <div style="font-size:11.5px;text-transform:uppercase;letter-spacing:0.06em;color:var(--gold-400);font-weight:700;">
              Sổ Hộ Gia Đình${first.maHo ? ` · Mã ${escapeHtml(first.maHo)}` : ""}
            </div>
            <div style="font-size:16px;font-weight:800;margin-top:3px;">${escapeHtml(first.diaChi || "Chưa có địa chỉ")}</div>
            <div style="font-size:12.5px;opacity:0.85;margin-top:2px;">
              Ấp ${escapeHtml(first.ap || "—")} · ${members.length} thành viên · ${escapeHtml(first.ctvYt || "Chưa phân CTV")}
            </div>
          </div>
          <button type="button" id="closeDrawerBtn" class="logout-btn" aria-label="Đóng">${ICONS.close}</button>
        </div>

        <div class="drawer-body">
          <div class="drawer-month-bar">
            <span>Kỳ đánh dấu Phiếu thu tin:</span>
            <div style="display:flex;align-items:center;gap:6px;">
              <select id="drawerMonthSelect" class="filter-select" style="padding:3px 7px;font-size:12px;">
                ${Array.from({ length: 12 }, (_, i) => `<option value="${i + 1}" ${month === i + 1 ? "selected" : ""}>Tháng ${String(i + 1).padStart(2, "0")}</option>`).join("")}
              </select>
              <input id="drawerYearInput" type="number" class="filter-select" style="padding:3px 6px;font-size:12px;width:68px;text-align:center;" min="2000" max="2100" value="${year}" />
            </div>
          </div>
          <div id="drawerSyncStatus" class="${getCloudSyncLabelHtml() ? "" : "hidden"}" style="font-size:12px;padding:6px 10px;border-radius:9px;background:var(--white);border:1px solid var(--slate-200);text-align:center;">
            ${getCloudSyncLabelHtml()}
          </div>

          <div style="display:flex;justify-content:space-between;align-items:center;">
            <span style="font-size:12px;font-weight:700;text-transform:uppercase;color:var(--slate-500);">Thành viên cùng hộ (đúng thứ tự)</span>
            <span class="badge badge-emerald">Hiển thị đầy đủ</span>
          </div>

          ${members
            .map((m) => {
              const age = calculateAge(m.ngaySinh);
              const isHl = m.id === state.drawerTargetId;
              const isHead = isChuHo(m);
              const recChet = isChet(m);
              const allowed = getAllowedSections(m, month, year);
              const activeMarks = getMemberMarks(state.marksStore, m, month, year);
              return `
                <div class="member-card ${isHl ? "highlighted" : ""} ${recChet ? "card-deceased" : ""}">
                  <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px;">
                    <div>
                      <div style="font-weight:800;font-size:14px;color:var(--slate-900);">${escapeHtml(m.hoTen)}</div>
                      <div style="font-size:12.5px;color:var(--slate-600);margin-top:2px;" class="tabular-nums">
                        NS: ${escapeHtml(m.ngaySinh || "—")}${age !== null ? ` (${age} tuổi)` : ""} · ${escapeHtml(m.gioiTinh || "—")}
                      </div>
                    </div>
                    <span class="badge ${recChet ? "badge-rose" : (isHead ? "badge-gold" : "badge-blue")}">${escapeHtml(recChet ? "Đã mất" : (m.quanHe || "—"))}</span>
                  </div>

                  <div style="margin-top:8px;display:grid;grid-template-columns:1fr 1fr;gap:6px;font-size:12px;color:var(--slate-600);">
                    <div>CCCD: <strong class="mono">${escapeHtml(formatCCCD(m.cccd))}</strong></div>
                    <div>BHYT: <strong class="mono">${escapeHtml(formatSensitive(m.bhyt))}</strong></div>
                    <div>SĐT: <strong class="mono">${escapeHtml(formatSensitive(m.sdt))}</strong></div>
                    <div>TĐVH: <strong>${escapeHtml(m.tdvh || "—")}</strong></div>
                    <div>Cư trú: <strong>${escapeHtml(m.loaiCuTru || "—")}</strong></div>
                    <div>Dân tộc: <strong>${escapeHtml(m.danToc || "—")}</strong></div>
                  </div>
                  ${
                    recChet && (m.ngayChet || m.ghiChuChet)
                      ? `<div style="margin-top:6px;padding:6px 9px;border-radius:8px;background:#FFE4E6;color:#991B1B;font-size:12px;font-weight:700;">
                           ${m.ngayChet ? `Ngày chết: ${escapeHtml(m.ngayChet)}` : ""}${m.ngayChet && m.ghiChuChet ? " · " : ""}${m.ghiChuChet ? escapeHtml(m.ghiChuChet) : ""}
                         </div>`
                      : ""
                  }
                  ${m.ghiChuKhac ? `<div style="margin-top:6px;font-size:12px;color:var(--slate-600);">Ghi chú: <strong>${escapeHtml(m.ghiChuKhac)}</strong></div>` : ""}

                  <!-- Dãy nút đánh dấu Ô 1..8 đúng điều kiện tuổi/giới -->
                  <div style="margin-top:9px;padding-top:8px;border-top:1px dashed var(--slate-200);">
                    <div style="font-size:11px;font-weight:700;color:var(--slate-500);margin-bottom:4px;">Đánh dấu biến động T${String(month).padStart(2, "0")}/${year}:</div>
                    <div class="mark-btn-row">
                      ${allowed
                        .map((secNum) => {
                          const isOn = activeMarks.includes(secNum);
                          const isEd = state.drawerEditSection?.memberId === m.id && state.drawerEditSection?.secNum === secNum;
                          return `<button type="button" class="mark-pill ${isOn ? "active" : ""} ${isEd ? "editing" : ""}" data-toggle-mark-member="${m.id}" data-toggle-mark-sec="${secNum}">${isOn ? "✓ " : ""}Ô ${secNum}</button>`;
                        })
                        .join("")}
                    </div>
                  </div>

                  ${renderSectionEditorBox(m)}

                  <div style="margin-top:10px;padding-top:8px;border-top:1px solid var(--slate-100);display:flex;justify-content:flex-end;gap:6px;">
                    <button type="button" class="btn btn-secondary btn-sm" data-edit-citizen="${m.id}">Sửa</button>
                    <button type="button" class="btn btn-danger-soft btn-sm" data-ask-delete="${m.id}">
                      ${ICONS.trash}
                      <span>Xóa</span>
                    </button>
                  </div>
                </div>
              `;
            })
            .join("")}
        </div>

        <div class="drawer-footer" style="flex-wrap:wrap;">
          <button type="button" class="btn btn-primary" style="flex:1;min-width:140px;" id="addMemberSameHouseBtn">
            ${ICONS.plus}
            <span>Thêm thành viên</span>
          </button>
          <button type="button" class="btn btn-gold btn-sm" id="printHouseholdA0Btn">
            ${ICONS.printer}
            <span>Phiếu A0/CTV</span>
          </button>
          <button type="button" class="btn btn-soft btn-sm" id="printHouseholdP0Btn">
            ${ICONS.printer}
            <span>P0/CTV hộ</span>
          </button>
        </div>
      </div>
    </div>
  `;
}

function renderCitizenModal() {
  if (!state.citizenModal) return "";
  const { mode, record } = state.citizenModal;
  const r = record || {};
  const hamlets = state.user.scopeHamlet ? [state.user.scopeHamlet] : getUniqueHamlets(getScopedCitizens());
  const addrSuggestions = getUniqueAddresses(state.citizens);

  return `
    <div class="modal-backdrop" id="citizenModalBackdrop">
      <div class="modal-box" style="max-width:580px;">
        <div style="padding:16px 20px;background:var(--royal-800);color:var(--white);display:flex;justify-content:space-between;align-items:center;">
          <strong style="font-size:15.5px;">${mode === "edit" ? "Sửa thông tin nhân khẩu" : "Thêm nhân khẩu mới"}</strong>
          <button type="button" id="closeModalBtn" class="logout-btn">${ICONS.close}</button>
        </div>
        <form id="citizenForm" style="padding:18px 20px;max-height:78vh;overflow-y:auto;">
          <div class="form-group">
            <label class="form-label">Họ và tên *</label>
            <input name="hoTen" class="form-input" required value="${escapeHtml(r.hoTen || "")}" placeholder="VD: NGUYỄN VĂN AN" />
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
            <div class="form-group">
              <label class="form-label">Quan hệ với chủ hộ</label>
              <select name="quanHe" class="form-input">
                ${["Chủ hộ", "Vợ", "Chồng", "Con", "Dâu", "Rể", "Cháu nội", "Cháu ngoại", "Cha - Mẹ", "Anh", "Chị", "Em", "QHK"]
                  .map((q) => `<option value="${q}" ${(r.quanHe || "Con") === q ? "selected" : ""}>${q}</option>`)
                  .join("")}
              </select>
            </div>
            <div class="form-group">
              <label class="form-label">Giới tính</label>
              <select name="gioiTinh" class="form-input">
                <option value="Nam" ${(r.gioiTinh || "Nam") === "Nam" ? "selected" : ""}>Nam</option>
                <option value="Nữ" ${r.gioiTinh === "Nữ" ? "selected" : ""}>Nữ</option>
              </select>
            </div>
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
            <div class="form-group">
              <label class="form-label">Ngày sinh (DD/MM/YYYY) *</label>
              <input name="ngaySinh" class="form-input" required value="${escapeHtml(r.ngaySinh || "")}" placeholder="15/08/1990" />
            </div>
            <div class="form-group">
              <label class="form-label">Số CCCD / DDCN</label>
              <input name="cccd" class="form-input mono" value="${escapeHtml(r.cccd || "")}" placeholder="079..." />
            </div>
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
            <div class="form-group">
              <label class="form-label">Số điện thoại</label>
              <input name="sdt" class="form-input mono" value="${escapeHtml(r.sdt || "")}" placeholder="090..." />
            </div>
            <div class="form-group">
              <label class="form-label">Số thẻ BHYT</label>
              <input name="bhyt" class="form-input mono" value="${escapeHtml(r.bhyt || "")}" placeholder="GD479..." />
            </div>
          </div>
          <div class="form-group">
            <label class="form-label">Địa chỉ cư trú (có gợi ý tự động) *</label>
            <input name="diaChi" class="form-input" list="addressSuggestions" required value="${escapeHtml(r.diaChi || "")}" placeholder="Gõ số nhà, đường, hẻm..." />
            <datalist id="addressSuggestions">
              ${addrSuggestions.map((a) => `<option value="${escapeHtml(a)}"></option>`).join("")}
            </datalist>
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
            <div class="form-group">
              <label class="form-label">Ấp</label>
              <select name="ap" class="form-input">
                ${hamlets.map((h) => `<option value="${escapeHtml(h)}" ${(r.ap || hamlets[0]) === h ? "selected" : ""}>${escapeHtml(h)}</option>`).join("")}
              </select>
            </div>
            <div class="form-group">
              <label class="form-label">Loại cư trú</label>
              <select name="loaiCuTru" class="form-input">
                ${["Thường trú", "Tạm trú", "Tạm vắng", "Khai báo"]
                  .map((lc) => `<option value="${lc}" ${(r.loaiCuTru || "Thường trú") === lc ? "selected" : ""}>${lc}</option>`)
                  .join("")}
              </select>
            </div>
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
            <div class="form-group">
              <label class="form-label">Mã hộ (HSCT)</label>
              <input name="maHo" class="form-input mono" value="${escapeHtml(r.maHo || "")}" placeholder="VD: AP1-0001" />
            </div>
            <div class="form-group">
              <label class="form-label">CTV Y tế phụ trách</label>
              <input name="ctvYt" class="form-input" value="${escapeHtml(r.ctvYt || "")}" placeholder="Tổ 1 - Cô Lan" />
            </div>
          </div>
          <div class="form-group">
            <label class="form-label">Lý do / Ghi chú</label>
            <input name="ghiChuKhac" class="form-input" value="${escapeHtml(r.ghiChuKhac || "")}" placeholder="VD: Nhà trọ, Không địa phương, Chết..." />
          </div>
          <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:8px;">
            <button type="button" id="cancelModalBtn" class="btn btn-secondary">Hủy</button>
            <button type="submit" class="btn btn-primary">Lưu dữ liệu</button>
          </div>
        </form>
      </div>
    </div>
  `;
}

function renderDeleteConfirmModal() {
  if (!state.deleteConfirm) return "";
  return `
    <div class="modal-backdrop" id="deleteModalBackdrop">
      <div class="modal-box" style="max-width:420px;">
        <div style="padding:16px 20px;background:var(--rose-700);color:#fff;font-weight:800;font-size:15px;">
          Xác nhận xóa nhân khẩu
        </div>
        <div style="padding:18px 20px;font-size:13.5px;color:var(--slate-700);">
          Anh có chắc chắn muốn xóa hồ sơ <strong>${escapeHtml(state.deleteConfirm.hoTen)}</strong> khỏi danh sách hiện tại không?
          <div style="font-size:12px;color:var(--slate-500);margin-top:8px;">
            Thao tác này chỉ xóa trong bộ nhớ đang làm việc (file Excel gốc trên máy tính của anh không bị thay đổi cho đến khi anh bấm Xuất file mới).
          </div>
        </div>
        <div style="padding:12px 20px 18px;display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" id="cancelDeleteBtn" class="btn btn-secondary">Hủy</button>
          <button type="button" id="confirmDeleteBtn" class="btn btn-danger-soft">Xóa hồ sơ</button>
        </div>
      </div>
    </div>
  `;
}

function renderCloudUnlockModal() {
  const modal = state.cloudUnlockModal;
  if (!modal || !state.cloudSession) return "";
  const isUnlock = modal.mode === "unlock";
  const scopeKey = state.user?.scopeHamlet || "ALL_AP1";
  const meta = modal.meta || state.cloudVaultMeta;
  const updatedStr = meta?.updatedAt ? new Date(meta.updatedAt).toLocaleString("vi-VN") : "";

  return `
    <div class="modal-backdrop" id="cloudUnlockBackdrop">
      <div class="modal-box" style="max-width:440px;">
        <div style="padding:16px 20px;background:linear-gradient(135deg, var(--royal-900), var(--royal-800));color:var(--white);display:flex;justify-content:space-between;align-items:center;">
          <strong style="font-size:15px;">${isUnlock ? "Mở Khóa Dữ Liệu Cloud" : "Lưu Mã Hóa Lên Cloud"}</strong>
          <button type="button" id="closeCloudUnlockBtn" class="logout-btn">${ICONS.close}</button>
        </div>
        <form id="cloudUnlockForm" style="padding:18px 20px;">
          ${
            isUnlock
              ? `<div class="login-notice" style="margin-bottom:12px;">
                  <span style="color:var(--royal-800);flex-shrink:0;">${ICONS.shield}</span>
                  <div>
                    Phát hiện <strong>${formatNumber(meta?.recordCount || 0)} hồ sơ</strong> đã mã hóa trên Cloud
                    (khu vực <strong>${escapeHtml(meta?.scopeKey || scopeKey)}</strong>)${updatedStr ? ` · cập nhật lúc ${escapeHtml(updatedStr)}` : ""}.
                  </div>
                 </div>`
              : `<div class="login-notice" style="margin-bottom:12px;">
                  <span style="color:var(--royal-800);flex-shrink:0;">${ICONS.lock}</span>
                  <div>
                    Mã hóa <strong>AES-256-GCM</strong> toàn bộ <strong>${formatNumber(getScopedCitizens().length)} hồ sơ</strong>
                    và lưu lên Cloud (khu vực <strong>${escapeHtml(scopeKey)}</strong>).
                  </div>
                 </div>`
          }
          ${
            modal.error
              ? `<div style="margin-bottom:10px;padding:8px 10px;border-radius:9px;background:var(--rose-100);color:var(--rose-700);font-size:12.5px;font-weight:600;">${escapeHtml(modal.error)}</div>`
              : ""
          }
          <div class="form-group">
            <label class="form-label" for="modalVaultPassInput">Mật khẩu khóa dữ liệu Cloud (tối thiểu 6 ký tự)</label>
            <input id="modalVaultPassInput" name="vaultPass" type="password" class="form-input" required placeholder="Nhập mật khẩu khóa dữ liệu..." autocomplete="${isUnlock ? "current-password" : "new-password"}" />
          </div>
          <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:12px;">
            <button type="button" id="skipCloudUnlockBtn" class="btn btn-secondary">${isUnlock ? "Để sau" : "Hủy"}</button>
            <button type="submit" class="btn btn-primary" ${modal.busy ? "disabled" : ""}>
              ${isUnlock ? ICONS.download : ICONS.upload}
              <span>${modal.busy ? "Đang xử lý..." : (isUnlock ? "Giải mã & Tải dữ liệu ngay" : "Mã hóa & Lưu lên Cloud")}</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  `;
}

function renderExportModal() {
  if (!state.exportModal?.open) return "";
  const colOptions = getExportColumnOptions(state.excelMeta);
  const filtered = getFilteredCitizens();
  const exportList = getRecordsForExport(filtered);
  const sel = state.exportModal.selectedCols;

  return `
    <div class="modal-backdrop" id="exportModalBackdrop">
      <div class="modal-box" style="max-width:640px;">
        <div style="padding:16px 20px;background:var(--royal-800);color:var(--white);display:flex;justify-content:space-between;align-items:center;">
          <strong style="font-size:15.5px;">Chọn Cột & Xuất Excel / PDF (${formatNumber(exportList.length)} nhân khẩu)</strong>
          <button type="button" id="closeExportModalBtn" class="logout-btn">${ICONS.close}</button>
        </div>
        <div style="padding:18px 20px;">
          <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;margin-bottom:10px;">
            <span style="font-size:12.5px;color:var(--slate-600);">
              Nguồn xuất: <strong>${state.selectedIds.size > 0 ? `${formatNumber(state.selectedIds.size)} dòng đã tích chọn` : `${formatNumber(filtered.length)} dòng đang lọc`}</strong> · Đã chọn <strong>${sel.size}</strong> cột
            </span>
            <div style="display:flex;gap:6px;">
              <button type="button" id="expSelAllCols" class="btn btn-soft btn-sm">Chọn tất cả</button>
              <button type="button" id="expSelBasicCols" class="btn btn-secondary btn-sm">Cột cơ bản</button>
              <button type="button" id="expClearCols" class="btn btn-secondary btn-sm">Bỏ chọn</button>
            </div>
          </div>

          <div class="col-picker-grid">
            ${colOptions
              .map(
                (col) => `
              <label class="col-picker-item">
                <input type="checkbox" class="export-col-cb" value="${escapeHtml(col.key)}" ${sel.has(col.key) ? "checked" : ""} />
                <span>${escapeHtml(col.title)}</span>
              </label>
            `
              )
              .join("")}
          </div>

          <div style="display:flex;flex-wrap:wrap;justify-content:flex-end;gap:8px;margin-top:16px;">
            <button type="button" id="cancelExportModalBtn" class="btn btn-secondary">Đóng</button>
            <button type="button" id="doExportPdfBtn" class="btn btn-soft">
              ${ICONS.printer}
              <span>In / Xuất PDF (A4 Ngang)</span>
            </button>
            <button type="button" id="doExportExcelBtn" class="btn btn-primary">
              ${ICONS.download}
              <span>Xuất File Excel (.xlsx)</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  `;
}

// ============================================================================
// RENDER: MAIN SHELL
// ============================================================================
const TAB_META = {
  citizens: { title: "Danh sách Nhân khẩu", sub: "Tra cứu, lọc nâng cao, tích chọn và quản lý cư dân Ấp 1" },
  households: { title: "Quản lý Hộ gia đình", sub: "Gom nhóm tự động theo Mã hộ (HSCT) & địa chỉ chuẩn hóa" },
  phieu: { title: "Phiếu Thu Tin Hàng Tháng", sub: "Theo dõi biến động Ô 1–8 và xuất mẫu A0/CTV" },
  meetings: { title: "Lịch Họp Công Tác", sub: "Quản lý ngày giờ, địa điểm (HT-ĐU, UBND, CAX / tự nhập), tài liệu đính kèm & nhắc giờ" },
  reports: { title: "Báo cáo & Đồng bộ Excel", sub: "Bảng tổng hợp 15 chỉ tiêu, nạp & xuất file Excel gốc (.xlsx)" },
  security: { title: "Bảo mật & Cài App Điện thoại", sub: "Mã hóa AES-256-GCM (.nkenc) và ghim biểu tượng ra màn hình chính" }
};

function renderApp(focusId = null, selStart = null) {
  const appEl = document.getElementById("app");
  if (state.bootingSession) {
    appEl.innerHTML = `
      <div class="login-gate">
        <div class="login-card" style="text-align:center;padding:36px 24px;">
          <img src="./icons/icon-192.png" alt="Logo Ấp 1" class="login-logo" style="width:68px;height:68px;" />
          <div style="font-size:15px;font-weight:700;color:var(--royal-900);margin-top:8px;">Đang khôi phục phiên đăng nhập...</div>
          <div style="font-size:12.5px;color:var(--slate-500);margin-top:4px;">Vui lòng chờ trong giây lát</div>
        </div>
      </div>
    `;
    return;
  }
  if (!state.user) {
    appEl.innerHTML = renderLoginGate();
    bindLoginEvents();
    return;
  }

  const meta = TAB_META[state.activeTab];
  let contentHtml = "";
  if (state.activeTab === "citizens") contentHtml = renderCitizensView();
  else if (state.activeTab === "households") contentHtml = renderHouseholdsView();
  else if (state.activeTab === "phieu") contentHtml = renderPhieuThuTinView();
  else if (state.activeTab === "meetings") contentHtml = renderMeetingsView();
  else if (state.activeTab === "reports") contentHtml = renderReportsView();
  else contentHtml = renderSecurityPwaView();

  const mtgStats = countMeetingStats(state.meetings);
  const navItems = [
    { id: "citizens", label: "Nhân khẩu", fullLabel: "Danh sách Nhân khẩu", icon: ICONS.users },
    { id: "households", label: "Hộ dân", fullLabel: "Quản lý Hộ gia đình", icon: ICONS.home },
    { id: "phieu", label: "Thu tin", fullLabel: "Phiếu thu tin (Ô 1–8)", icon: ICONS.clipboard },
    {
      id: "meetings",
      label: "Lịch họp",
      fullLabel: "Lịch họp công tác",
      icon: ICONS.calendar,
      badge: mtgStats.alertCount > 0 ? mtgStats.alertCount : 0
    },
    { id: "reports", label: "Báo cáo", fullLabel: "Báo cáo & Excel", icon: ICONS.chart },
    { id: "security", label: "Bảo mật", fullLabel: "Bảo mật & Cài App PWA", icon: ICONS.shield }
  ];

  appEl.innerHTML = `
    <input id="globalExcelInput" type="file" accept=".xlsx,.xlsm,.xls" class="hidden" />
    <input id="quickMeetingFileInput" type="file" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.ppt,.pptx,.jpg,.jpeg,.png,.webp,.txt,.zip" class="hidden" />
    <div class="app-shell">
      <aside class="sidebar">
        <div class="sidebar-brand">
          <img src="./icons/icon-192.png" alt="Logo Ấp 1" />
          <div>
            <div class="sidebar-brand-title">NHÂN KHẨU ẤP 1</div>
            <div class="sidebar-brand-sub">Xã Phú Hòa Đông</div>
          </div>
        </div>

        <nav class="sidebar-nav">
          <div class="nav-section-label">Nghiệp vụ chính</div>
          ${navItems
            .slice(0, 5)
            .map(
              (item) => `
            <button type="button" class="nav-item ${state.activeTab === item.id ? "active" : ""}" data-tab="${item.id}">
              ${item.icon}
              <span>${item.fullLabel}</span>
              ${item.badge ? `<span class="nav-item-badge">${item.badge}</span>` : ""}
            </button>
          `
            )
            .join("")}

          <div class="nav-section-label">Hệ thống & Điện thoại</div>
          <button type="button" class="nav-item ${state.activeTab === "security" ? "active" : ""}" data-tab="security">
            ${ICONS.shield}
            <span>Bảo mật & Cài App PWA</span>
          </button>
        </nav>

        <div class="sidebar-footer">
          <div class="user-box">
            <div style="display:flex;align-items:center;gap:9px;min-width:0;">
              <div class="user-avatar">${escapeHtml(state.user.initials)}</div>
              <div style="min-width:0;">
                <div class="user-name">${escapeHtml(state.user.name)}</div>
                <div class="user-role">${escapeHtml(state.user.roleLabel)}</div>
              </div>
            </div>
            <button type="button" class="logout-btn" id="desktopLogoutBtn" title="Khóa / Đăng xuất">${ICONS.lock}</button>
          </div>
        </div>
      </aside>

      <div class="main-area">
        <header class="topbar">
          <div class="topbar-title-group">
            <h1>${meta.title}</h1>
            <p>${meta.sub}</p>
          </div>
          <div class="topbar-actions">
            <span class="badge ${state.excelMeta ? "badge-blue" : "badge-emerald"}">${escapeHtml(state.dataSourceLabel)}</span>
            ${
              state.cloudSession
                ? `<button type="button" class="btn btn-soft" id="quickCloudPullBtn" title="Tải bản dữ liệu mới nhất từ Cloud">
                    ${ICONS.download}
                    <span>Tải Cloud</span>
                   </button>
                   <button type="button" class="btn btn-gold" id="quickCloudSyncBtn">
                    ${ICONS.upload}
                    <span>Lưu Cloud</span>
                   </button>`
                : ""
            }
            <button type="button" class="btn btn-secondary" data-trigger-excel-import>
              ${ICONS.upload}
              <span>Mở Excel</span>
            </button>
            <button type="button" class="btn btn-primary" id="desktopAddBtn">
              ${ICONS.plus}
              <span>${state.activeTab === "meetings" ? "Thêm lịch họp" : "Thêm nhân khẩu"}</span>
            </button>
          </div>
        </header>

        <header class="mobile-header">
          <div class="mobile-header-top">
            <div class="mobile-brand">
              <img src="./icons/icon-192.png" alt="Logo Ấp 1" />
              <div>
                <div style="font-size:14.5px;font-weight:800;line-height:1.2;">NHÂN KHẨU ẤP 1</div>
                <div style="font-size:11.5px;opacity:0.85;">${escapeHtml(state.user.roleLabel)}</div>
              </div>
            </div>
            <div style="display:flex;align-items:center;gap:6px;">
              ${
                state.cloudSession
                  ? `<button type="button" class="logout-btn" id="mobileQuickCloudPullBtn" title="Tải dữ liệu mới nhất từ Cloud">${ICONS.download} Tải</button>
                     <button type="button" class="logout-btn" id="mobileQuickCloudSyncBtn" title="Lưu dữ liệu mã hóa lên Cloud">${ICONS.upload} Cloud</button>`
                  : ""
              }
              <button type="button" class="logout-btn" id="mobileLogoutBtn">${ICONS.lock} Khóa</button>
            </div>
          </div>
          ${
            state.activeTab === "citizens"
              ? `<input id="mobileSearchInput" type="text" value="${escapeHtml(state.filters.search)}"
                  placeholder="Tìm nhanh họ tên, CCCD, địa chỉ..."
                  style="width:100%;padding:9px 13px;border-radius:12px;border:none;outline:none;background:rgba(255,255,255,0.96);color:#0F172A;font-size:13.5px;" />`
              : `<div style="font-size:13px;font-weight:700;opacity:0.95;">${meta.title}</div>`
          }
        </header>

        <main class="page-content">
          ${renderUpcomingMeetingBanner()}
          ${contentHtml}
        </main>
      </div>

      <button type="button" class="fab-add" id="mobileAddBtn" aria-label="${state.activeTab === "meetings" ? "Thêm lịch họp" : "Thêm nhân khẩu"}">
        ${ICONS.plus}
      </button>

      <nav class="bottom-nav">
        ${navItems
          .map(
            (item) => `
          <button type="button" class="bottom-nav-btn ${state.activeTab === item.id ? "active" : ""}" data-tab="${item.id}">
            ${item.icon}
            <span>${item.label}</span>
            ${item.badge ? `<span class="bottom-nav-badge">${item.badge}</span>` : ""}
          </button>
        `
          )
          .join("")}
      </nav>
    </div>

    ${renderHouseholdDrawer()}
    ${renderCitizenModal()}
    ${renderDeleteConfirmModal()}
    ${renderExportModal()}
    ${renderMeetingModal()}
    ${renderMeetingDeleteModal()}
    ${renderFilePreviewModal()}
    ${renderCloudUnlockModal()}
    <div id="toast" class="hidden" style="position:fixed;bottom:84px;left:50%;transform:translateX(-50%);background:var(--royal-950);color:#fff;padding:10px 18px;border-radius:999px;font-size:13px;font-weight:600;box-shadow:var(--shadow-md);z-index:90;max-width:92vw;text-align:center;"></div>
  `;

  bindAppEvents();

  if (focusId) {
    const el = document.getElementById(focusId);
    if (el) {
      el.focus();
      if (selStart !== null && typeof el.setSelectionRange === "function") {
        try {
          el.setSelectionRange(selStart, selStart);
        } catch {}
      }
    }
  }
}

// ============================================================================
// EVENT BINDINGS
// ============================================================================
function bindLoginEvents() {
  document.getElementById("cloudLoginForm")?.addEventListener("submit", async (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    state.loginError = "";
    state.loginBusy = true;
    const emailVal = fd.get("email");
    const passVal = fd.get("password");
    const remember10Days = Boolean(document.getElementById("remember10Days")?.checked);
    renderApp();
    try {
      const session = await signInWithSupabase(emailVal, passVal, remember10Days);
      state.loginBusy = false;
      state.cloudSession = session;
      state.user = session.user;
      state.filters.hamlet = state.user.scopeHamlet || "ALL";
      state.activeTab = "citizens";
      state.page = 1;
      setSessionVaultPass("");

      const meta = await checkCloudVaultMeta(session);
      state.cloudVaultMeta = meta;
      if (meta?.exists) {
        state.cloudUnlockModal = { mode: "unlock", meta, error: "", busy: false };
        renderApp("modalVaultPassInput");
      } else {
        state.cloudUnlockModal = null;
        renderApp();
        showToast("Đăng nhập thành công! Bấm 'Mở Excel' nạp file dữ liệu rồi bấm 'Lưu Cloud' để đồng bộ.");
      }
    } catch (err) {
      state.loginBusy = false;
      state.loginError = err?.message || "Sai email hoặc mật khẩu đăng nhập.";
      renderApp();
    }
  });
}

function bindAppEvents() {
  // Tab navigation
  document.querySelectorAll("[data-tab]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.tab;
      state.drawerTargetId = null;
      renderApp();
      window.scrollTo({ top: 0, behavior: "smooth" });
    });
  });

  // Global Excel import trigger
  const excelInput = document.getElementById("globalExcelInput");
  document.querySelectorAll("[data-trigger-excel-import]").forEach((btn) => {
    btn.addEventListener("click", () => excelInput?.click());
  });
  excelInput?.addEventListener("change", async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const parsed = parsePopulationExcel(buf, file.name);
      state.citizens = parsed.citizens;
      syncDeceasedFlagsFromMarksStore();
      state.excelMeta = {
        fileName: parsed.fileName,
        sheetName: parsed.sheetName,
        columnDefs: parsed.columnDefs,
        rawHeaderRows: parsed.rawHeaderRows,
        hasQuanHe: parsed.hasQuanHe,
        maHoColKey: parsed.maHoColKey,
        tdvhColKey: parsed.tdvhColKey,
        ctvYtColKey: parsed.ctvYtColKey,
        bhytColKey: parsed.bhytColKey,
        danTocColKey: parsed.danTocColKey,
        honNhanColKey: parsed.honNhanColKey
      };
      state.dataSourceLabel = `${file.name} (${formatNumber(parsed.citizens.length)} dòng)`;
      state.selectedIds.clear();
      state.filters.onlySelected = false;
      state.drawerTargetId = null;
      state.page = 1;
      renderApp();
      showToast(`Đã nạp ${formatNumber(parsed.citizens.length)} nhân khẩu từ ${file.name}!`);
    } catch (err) {
      showToast(err?.message || "Không thể đọc tệp Excel đã chọn.");
    } finally {
      e.target.value = "";
    }
  });

  // Logout
  ["desktopLogoutBtn", "mobileLogoutBtn", "lockAppBtn"].forEach((id) => {
    document.getElementById(id)?.addEventListener("click", () => {
      clearPersistedSession();
      setSessionVaultPass("");
      if (state.cloudSession?.accessToken) {
        signOutSupabase(state.cloudSession.accessToken).catch(() => {});
      }
      state.cloudSession = null;
      state.cloudVaultMeta = null;
      state.cloudUnlockModal = null;
      state.auditLogs = [];
      state.user = null;
      state.drawerTargetId = null;
      state.drawerEditSection = null;
      renderApp();
    });
  });

  // Debounced search inputs
  ["searchInput", "mobileSearchInput"].forEach((id) => {
    document.getElementById(id)?.addEventListener("input", (e) => {
      state.filters.search = e.target.value;
      scheduleFilterRender(id, e.target.selectionStart);
    });
  });

  // Dropdown filters
  document.getElementById("filterHamlet")?.addEventListener("change", (e) => {
    state.filters.hamlet = e.target.value;
    state.page = 1;
    renderApp();
  });
  document.getElementById("filterResidence")?.addEventListener("change", (e) => {
    state.filters.residence = e.target.value;
    state.page = 1;
    renderApp();
  });
  document.getElementById("filterGender")?.addEventListener("change", (e) => {
    state.filters.gender = e.target.value;
    state.page = 1;
    renderApp();
  });
  document.getElementById("filterCtv")?.addEventListener("change", (e) => {
    state.filters.ctv = e.target.value;
    state.page = 1;
    renderApp();
  });

  // Age group presets
  document.getElementById("filterAgeGroup")?.addEventListener("change", (e) => {
    const val = e.target.value;
    state.filters.ageGroup = val;
    if (val === "UNDER6") { state.filters.ageFrom = "0"; state.filters.ageTo = "5"; }
    else if (val === "SCHOOL") { state.filters.ageFrom = "6"; state.filters.ageTo = "18"; }
    else if (val === "LABOR") { state.filters.ageFrom = "18"; state.filters.ageTo = "60"; }
    else if (val === "REPRO_F") { state.filters.ageFrom = "15"; state.filters.ageTo = "49"; }
    else if (val === "SENIOR") { state.filters.ageFrom = "61"; state.filters.ageTo = ""; }
    else if (val === "ALL") { state.filters.ageFrom = ""; state.filters.ageTo = ""; }
    state.page = 1;
    renderApp(val === "CUSTOM" ? "filterAgeFrom" : null);
  });

  // Custom age & DOB range inputs (debounced)
  ["filterAgeFrom", "filterAgeTo"].forEach((id) => {
    document.getElementById(id)?.addEventListener("input", (e) => {
      if (id === "filterAgeFrom") state.filters.ageFrom = e.target.value;
      else state.filters.ageTo = e.target.value;
      state.filters.ageGroup = "CUSTOM";
      scheduleFilterRender(id, e.target.selectionStart);
    });
  });
  ["filterDobFrom", "filterDobTo"].forEach((id) => {
    document.getElementById(id)?.addEventListener("input", (e) => {
      if (id === "filterDobFrom") state.filters.dobFrom = e.target.value;
      else state.filters.dobTo = e.target.value;
      scheduleFilterRender(id, e.target.selectionStart);
    });
  });

  document.getElementById("hideChetCheckbox")?.addEventListener("change", (e) => {
    state.filters.hideChet = e.target.checked;
    state.page = 1;
    renderApp();
  });

  document.getElementById("toggleAdvFilterBtn")?.addEventListener("click", () => {
    state.showAdvFiltersMobile = !state.showAdvFiltersMobile;
    renderApp();
  });

  document.getElementById("resetFilterBtn")?.addEventListener("click", () => {
    state.filters = {
      search: "",
      hamlet: state.user.scopeHamlet || "ALL",
      gender: "ALL",
      ctv: "ALL",
      residence: "ALL",
      ageGroup: "ALL",
      ageFrom: "",
      ageTo: "",
      dobFrom: "",
      dobTo: "",
      hideChet: true,
      onlySelected: false
    };
    state.page = 1;
    renderApp();
  });

  document.querySelectorAll("[data-show-hidden-deceased]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.filters.hideChet = false;
      state.page = 1;
      renderApp();
    });
  });

  // Row selection
  document.querySelectorAll("[data-stop-prop]").forEach((el) => {
    el.addEventListener("click", (e) => e.stopPropagation());
  });
  document.querySelectorAll(".row-select-cb").forEach((cb) => {
    cb.addEventListener("click", (e) => e.stopPropagation());
    cb.addEventListener("change", (e) => {
      const id = Number(cb.dataset.selectId);
      if (e.target.checked) state.selectedIds.add(id);
      else state.selectedIds.delete(id);
      renderApp();
    });
  });
  document.getElementById("selectAllFilteredCheckbox")?.addEventListener("change", (e) => {
    const filtered = getFilteredCitizens();
    if (e.target.checked) {
      filtered.forEach((c) => state.selectedIds.add(c.id));
    } else {
      filtered.forEach((c) => state.selectedIds.delete(c.id));
    }
    renderApp();
  });
  document.getElementById("toggleOnlySelectedBtn")?.addEventListener("click", () => {
    if (!state.filters.onlySelected && state.selectedIds.size === 0) {
      showToast("Chưa có nhân khẩu nào được tích chọn.");
      return;
    }
    state.filters.onlySelected = !state.filters.onlySelected;
    state.page = 1;
    renderApp();
  });
  document.getElementById("clearSelectionBtn")?.addEventListener("click", () => {
    state.selectedIds.clear();
    state.filters.onlySelected = false;
    renderApp();
  });

  // Pagination
  document.getElementById("pageSizeSelect")?.addEventListener("change", (e) => {
    state.pageSize = Number(e.target.value) || 50;
    state.page = 1;
    renderApp();
  });
  document.getElementById("prevPageBtn")?.addEventListener("click", () => {
    if (state.page > 1) {
      state.page--;
      renderApp();
      window.scrollTo({ top: 0, behavior: "smooth" });
    }
  });
  document.getElementById("nextPageBtn")?.addEventListener("click", () => {
    const filtered = getFilteredCitizens();
    const maxPage = Math.max(1, Math.ceil(filtered.length / state.pageSize));
    if (state.page < maxPage) {
      state.page++;
      renderApp();
      window.scrollTo({ top: 0, behavior: "smooth" });
    }
  });

  // Open Household Drawer
  document.querySelectorAll("[data-open-citizen]").forEach((el) => {
    el.addEventListener("click", (e) => {
      e.stopPropagation();
      state.drawerTargetId = Number(el.dataset.openCitizen);
      state.drawerEditSection = null;
      renderApp();
    });
  });
  document.getElementById("closeDrawerBtn")?.addEventListener("click", () => {
    state.drawerTargetId = null;
    state.drawerEditSection = null;
    renderApp();
  });
  document.getElementById("drawerBackdrop")?.addEventListener("click", (e) => {
    if (e.target.id === "drawerBackdrop") {
      state.drawerTargetId = null;
      state.drawerEditSection = null;
      renderApp();
    }
  });

  // Module 4: Drawer Month/Year selector
  document.getElementById("drawerMonthSelect")?.addEventListener("change", (e) => {
    state.reportDate.month = Number(e.target.value) || 1;
    state.drawerEditSection = null;
    renderApp();
  });
  document.getElementById("drawerYearInput")?.addEventListener("change", (e) => {
    const y = Number(e.target.value);
    if (y >= 2000 && y <= 2100) {
      state.reportDate.year = y;
      state.drawerEditSection = null;
      renderApp();
    }
  });

  // Module 4: Click Ô 1..8 pill -> open editor box (auto-ticks on save)
  document.querySelectorAll("[data-toggle-mark-member]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const mId = Number(btn.dataset.toggleMarkMember);
      const secNum = Number(btn.dataset.toggleMarkSec);
      const subSlot = secNum === 6 ? "6.1" : (secNum === 7 ? "7.1" : null);
      state.drawerEditSection = { memberId: mId, secNum, subSlot };
      renderApp();
    });
  });

  document.querySelectorAll("[data-select-slot]").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (state.drawerEditSection) {
        state.drawerEditSection.subSlot = btn.dataset.selectSlot;
        renderApp();
      }
    });
  });

  document.getElementById("closeSecEditorBtn")?.addEventListener("click", () => {
    state.drawerEditSection = null;
    renderApp();
  });

  document.getElementById("untickSecBtn")?.addEventListener("click", () => {
    const ed = state.drawerEditSection;
    if (!ed) return;
    const member = state.citizens.find((c) => c.id === ed.memberId);
    const secLabel = `Ô ${ed.secNum}`;
    const mm = String(state.reportDate.month).padStart(2, "0");
    const yy = state.reportDate.year;
    if (member) {
      setMemberMark(state.marksStore, member, ed.secNum, false, state.reportDate.month, state.reportDate.year);
      if (ed.secNum === 2) {
        const mk = `${String(yy).padStart(4, "0")}-${mm}`;
        const mkey = memberKey(member);
        if (state.marksStore?.fields?.[mk]?.[mkey]) {
          delete state.marksStore.fields[mk][mkey].ngay_chet;
          delete state.marksStore.fields[mk][mkey].ghi_chu_chet;
          if (!Object.keys(state.marksStore.fields[mk][mkey]).length) {
            delete state.marksStore.fields[mk][mkey];
          }
        }
        // Kiểm tra còn tháng nào khác đánh dấu Ô 2 / ngay_chet / ghi_chu_chet không
        const stillHasO2 = Object.values(state.marksStore?.marks || {}).some(
          (b) => Array.isArray(b?.[mkey]) && b[mkey].includes(2)
        ) || Object.values(state.marksStore?.fields || {}).some(
          (b) => Boolean(String(b?.[mkey]?.ngay_chet || "").trim() || String(b?.[mkey]?.ghi_chu_chet || "").trim())
        );
        if (!stillHasO2) {
          member.ngayChet = "";
          member.ghiChuChet = "";
          if (state.excelMeta?.columnDefs && member.colValues) {
            for (const cd of state.excelMeta.columnDefs) {
              const tLow = String(cd.title || "").normalize("NFC").trim().toLowerCase();
              if (tLow === "ngày chết" || tLow === "ghi chú chết") {
                member.colValues[cd.key] = "";
              }
            }
          }
        }
        syncDeceasedFlagsFromMarksStore();
      }
      showToast(`Đã bỏ tích ${secLabel} cho ${member.hoTen}`);
    }
    state.drawerEditSection = null;
    renderApp();
    if (member) {
      triggerAutoCloudSync(
        `✔ Đã bỏ tích ${secLabel} (T${mm}/${yy}) & đồng bộ lên Cloud!`,
        `Đã bỏ tích ${secLabel} cho ${member.hoTen}`
      );
    }
  });

  document.getElementById("secFieldsForm")?.addEventListener("submit", (e) => {
    e.preventDefault();
    const form = e.target;
    const mId = Number(form.dataset.memberId);
    const secNum = Number(form.dataset.secNum);
    const member = state.citizens.find((c) => c.id === mId);
    if (!member) return;
    const fd = new FormData(form);
    const fieldsObj = {};
    for (const [k, v] of fd.entries()) {
      fieldsObj[k] = String(v || "").trim();
    }
    saveMemberSectionFields(state.marksStore, member, fieldsObj, state.reportDate.month, state.reportDate.year, state.excelMeta);
    setMemberMark(state.marksStore, member, secNum, true, state.reportDate.month, state.reportDate.year);
    if (secNum === 2) {
      member.ngayChet = fieldsObj.ngay_chet || "";
      member.ghiChuChet = fieldsObj.ghi_chu_chet || "";
      member.isChet = true;
      syncDeceasedFlagsFromMarksStore();
    }
    const mm = String(state.reportDate.month).padStart(2, "0");
    const yy = state.reportDate.year;
    state.drawerEditSection = null;
    renderApp();
    triggerAutoCloudSync(
      `✔ Đã lưu Ô ${secNum} (T${mm}/${yy}) & đồng bộ lên Cloud!`,
      `Đã lưu Ô ${secNum} (T${mm}/${yy}) cho ${member.hoTen}`
    );
  });

  // Module 4: Print A0/CTV & P0/CTV for current household
  document.getElementById("printHouseholdA0Btn")?.addEventListener("click", () => {
    const scoped = getScopedCitizens();
    const target = scoped.find((c) => c.id === state.drawerTargetId);
    if (!target) return;
    const members = getHouseholdMembers(scoped, target, Boolean(state.excelMeta?.maHoColKey));
    const formData = prepareFormData(members, state.marksStore, state.excelMeta);
    try {
      openHouseholdFormA0Print(formData, state.reportHeader);
    } catch (err) {
      showToast(err?.message || "Không thể mở cửa sổ in Phiếu A0/CTV.");
    }
  });

  document.getElementById("printHouseholdP0Btn")?.addEventListener("click", () => {
    const scoped = getScopedCitizens();
    const target = scoped.find((c) => c.id === state.drawerTargetId);
    if (!target) return;
    const members = getHouseholdMembers(scoped, target, Boolean(state.excelMeta?.maHoColKey));
    const rpt = prepareReportData(members, state.reportDate.month, state.reportDate.year, state.marksStore, state.excelMeta);
    try {
      openPhieuThuTinP0Print(rpt, state.reportHeader, state.reportDate.day);
    } catch (err) {
      showToast(err?.message || "Không thể mở cửa sổ in Phiếu P0/CTV.");
    }
  });

  // Module 4: Phieu Thu Tin tab controls
  document.getElementById("rptDayInput")?.addEventListener("change", (e) => {
    const d = Number(e.target.value);
    if (d >= 1 && d <= 31) state.reportDate.day = d;
  });
  document.getElementById("rptMonthSelect")?.addEventListener("change", (e) => {
    state.reportDate.month = Number(e.target.value) || 1;
    renderApp();
  });
  document.getElementById("rptYearInput")?.addEventListener("change", (e) => {
    const y = Number(e.target.value);
    if (y >= 2000 && y <= 2100) {
      state.reportDate.year = y;
      renderApp();
    }
  });
  document.getElementById("printAllP0Btn")?.addEventListener("click", () => {
    const rpt = prepareReportData(getScopedCitizens(), state.reportDate.month, state.reportDate.year, state.marksStore, state.excelMeta);
    try {
      openPhieuThuTinP0Print(rpt, state.reportHeader, state.reportDate.day);
    } catch (err) {
      showToast(err?.message || "Không thể mở cửa sổ in Phiếu P0/CTV.");
    }
  });
  document.getElementById("reportHeaderForm")?.addEventListener("submit", (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    state.reportHeader = {
      nguoi_bao_cao: String(fd.get("nguoi_bao_cao") || "").trim(),
      noi_nhan: String(fd.get("noi_nhan") || "").trim(),
      dia_ban: String(fd.get("dia_ban") || "").trim(),
      khu_pho: String(fd.get("khu_pho") || "").trim(),
      xa: String(fd.get("xa") || "").trim()
    };
    saveReportHeader(state.reportHeader);
    triggerAutoCloudSync(
      "✔ Đã lưu cấu hình tiêu đề báo cáo & đồng bộ lên Cloud!",
      "Đã lưu cấu hình tiêu đề báo cáo!"
    );
  });

  // CRUD Add / Edit
  ["desktopAddBtn", "mobileAddBtn"].forEach((id) => {
    document.getElementById(id)?.addEventListener("click", () => {
      if (state.activeTab === "meetings") {
        openMeetingModal("add");
        return;
      }
      state.citizenModal = { mode: "add", record: { ap: state.user.scopeHamlet || OFFICIAL_HAMLETS[0] } };
      renderApp();
    });
  });

  // ========================================================================
  // MODULE 6: MEETINGS EVENTS (LỊCH HỌP, ĐÍNH KÈM FILE, NHẮC GIỜ)
  // ========================================================================
  document.getElementById("dismissMeetingAlertBtn")?.addEventListener("click", () => {
    const alertMtg = getUpcomingAlertMeeting(state.meetings);
    if (alertMtg) state.dismissedAlertMeetingId = alertMtg.id;
    renderApp();
  });

  let __meetingSearchTimer = null;
  document.getElementById("meetingSearchInput")?.addEventListener("input", (e) => {
    state.meetingFilters.search = e.target.value;
    const selPos = e.target.selectionStart;
    clearTimeout(__meetingSearchTimer);
    __meetingSearchTimer = setTimeout(() => {
      renderApp("meetingSearchInput", selPos);
    }, 150);
  });
  document.getElementById("meetingFilterLocation")?.addEventListener("change", (e) => {
    state.meetingFilters.location = e.target.value;
    renderApp();
  });
  document.getElementById("meetingFilterStatus")?.addEventListener("change", (e) => {
    state.meetingFilters.status = e.target.value;
    renderApp();
  });
  document.getElementById("resetMeetingFilterBtn")?.addEventListener("click", () => {
    state.meetingFilters = { search: "", location: "ALL", status: "ALL" };
    renderApp();
  });

  ["openAddMeetingBtn", "emptyAddMeetingBtn"].forEach((id) => {
    document.getElementById(id)?.addEventListener("click", () => openMeetingModal("add"));
  });

  document.getElementById("enableMeetingNotifBtn")?.addEventListener("click", async () => {
    if (typeof Notification === "undefined") {
      showToast("Trình duyệt không hỗ trợ thông báo đẩy.");
      return;
    }
    try {
      const perm = await Notification.requestPermission();
      state.notifPermission = perm;
      renderApp();
      if (perm === "granted") {
        showToast("Đã bật thông báo nhắc lịch họp!");
        checkMeetingReminders();
      } else {
        showToast("Anh chưa cấp quyền thông báo trình duyệt.");
      }
    } catch {
      showToast("Không thể yêu cầu quyền thông báo trên thiết bị này.");
    }
  });

  document.getElementById("exportMeetingsExcelBtn")?.addEventListener("click", () => {
    try {
      const { fileName, count } = exportMeetingsExcel(state.meetings);
      showToast(`Đã tải ${fileName} (${count} lịch họp)!`);
    } catch (err) {
      showToast(err?.message || "Lỗi khi xuất file Excel lịch họp.");
    }
  });
  document.getElementById("printMeetingsPdfBtn")?.addEventListener("click", () => {
    try {
      printMeetingsPdf(state.meetings);
    } catch (err) {
      showToast(err?.message || "Không thể mở cửa sổ in PDF lịch họp.");
    }
  });

  // Card actions: Edit / Delete / Download ICS
  document.querySelectorAll("[data-edit-meeting]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const mtg = state.meetings.find((m) => m.id === btn.dataset.editMeeting);
      if (mtg) openMeetingModal("edit", mtg);
    });
  });
  document.querySelectorAll("[data-ask-delete-meeting]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const mtg = state.meetings.find((m) => m.id === btn.dataset.askDeleteMeeting);
      if (mtg) {
        const snippet = (mtg.content || "").split(/\r?\n/)[0].slice(0, 60);
        state.meetingDeleteConfirm = {
          id: mtg.id,
          summary: `${mtg.time} ngày ${mtg.date} (${mtg.location})${snippet ? ` — ${snippet}` : ""}`
        };
        renderApp();
      }
    });
  });
  document.getElementById("cancelMeetingDeleteBtn")?.addEventListener("click", () => {
    state.meetingDeleteConfirm = null;
    renderApp();
  });
  document.getElementById("confirmMeetingDeleteBtn")?.addEventListener("click", async () => {
    if (!state.meetingDeleteConfirm) return;
    const delId = state.meetingDeleteConfirm.id;
    const target = state.meetings.find((m) => m.id === delId);
    if (target?.attachments?.length) {
      for (const att of target.attachments) {
        deleteMeetingFileBlob(att.id).catch(() => {});
      }
    }
    state.meetings = state.meetings.filter((m) => m.id !== delId);
    saveMeetingsLocal(state.meetings);
    state.meetingDeleteConfirm = null;
    renderApp();
    triggerAutoCloudSync("✔ Đã xóa lịch họp & đồng bộ lên Cloud!", "Đã xóa lịch họp!");
  });

  document.querySelectorAll("[data-download-ics]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const mtg = state.meetings.find((m) => m.id === btn.dataset.downloadIcs);
      if (!mtg) return;
      try {
        const { fileName } = downloadMeetingIcs(mtg);
        showToast(`Đã tải ${fileName} (mở file để thêm vào Lịch nhắc giờ)!`);
      } catch (err) {
        showToast(err?.message || "Không thể tạo file lịch .ics.");
      }
    });
  });

  // Attachment quick upload directly on card
  const quickMeetingInput = document.getElementById("quickMeetingFileInput");
  document.querySelectorAll("[data-quick-attach-meeting]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.quickAttachMeetingId = btn.dataset.quickAttachMeeting;
      quickMeetingInput?.click();
    });
  });
  quickMeetingInput?.addEventListener("change", async (e) => {
    const files = [...(e.target.files || [])];
    const targetId = state.quickAttachMeetingId;
    e.target.value = "";
    state.quickAttachMeetingId = null;
    if (!files.length || !targetId) return;
    const mtg = state.meetings.find((m) => m.id === targetId);
    if (!mtg) return;
    let added = 0;
    for (const file of files) {
      try {
        const att = await readFileForMeetingAttachment(file);
        mtg.attachments = [...(mtg.attachments || []), att];
        added++;
      } catch (err) {
        showToast(err?.message || `Không thể tải tệp "${file.name}".`);
      }
    }
    if (added > 0) {
      mtg.updatedAt = new Date().toISOString();
      saveMeetingsLocal(state.meetings);
      renderApp();
      triggerAutoCloudSync(
        `✔ Đã đính kèm ${added} tệp & đồng bộ lên Cloud!`,
        `Đã đính kèm ${added} tệp vào lịch họp!`
      );
    }
  });

  // Attachment download & preview on cards / banner
  document.querySelectorAll("[data-download-att-id]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const mId = btn.dataset.downloadAttMeeting;
      const aId = btn.dataset.downloadAttId;
      const mtg = state.meetings.find((m) => m.id === mId);
      const att = mtg?.attachments?.find((a) => a.id === aId);
      if (!att) return;
      try {
        await downloadMeetingAttachment(att);
        showToast(`Đang tải file: ${att.name}`);
      } catch (err) {
        showToast(err?.message || "Không thể tải tệp đính kèm.");
      }
    });
  });
  document.querySelectorAll("[data-preview-att-id]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const mId = btn.dataset.previewAttMeeting;
      const aId = btn.dataset.previewAttId;
      const mtg = state.meetings.find((m) => m.id === mId);
      const att = mtg?.attachments?.find((a) => a.id === aId);
      if (!att) return;
      try {
        const isImg = String(att.type || "").toLowerCase().startsWith("image/") || /\.(jpg|jpeg|png|webp|gif)$/i.test(att.name || "");
        if (isImg) {
          const dataUrl = await resolveAttachmentDataUrl(att);
          if (!dataUrl) throw new Error("Không tìm thấy nội dung ảnh trên thiết bị này.");
          state.filePreviewModal = { name: att.name, type: att.type, size: att.size, dataUrl, meetingId: mId, attId: aId };
          renderApp();
        } else {
          await openAttachmentInNewTab(att);
        }
      } catch (err) {
        showToast(err?.message || "Không thể xem tệp đính kèm.");
      }
    });
  });
  document.getElementById("closeFilePreviewBtn")?.addEventListener("click", () => {
    state.filePreviewModal = null;
    renderApp();
  });
  document.getElementById("filePreviewBackdrop")?.addEventListener("click", (e) => {
    if (e.target.id === "filePreviewBackdrop") {
      state.filePreviewModal = null;
      renderApp();
    }
  });
  document.getElementById("previewDownloadBtn")?.addEventListener("click", async () => {
    const pv = state.filePreviewModal;
    if (!pv) return;
    try {
      await downloadMeetingAttachment(pv);
    } catch (err) {
      showToast(err?.message || "Không thể tải tệp.");
    }
  });

  // Meeting Modal events
  ["closeMeetingModalBtn", "cancelMeetingModalBtn"].forEach((id) => {
    document.getElementById(id)?.addEventListener("click", () => {
      state.meetingModal = null;
      renderApp();
    });
  });
  document.querySelectorAll("[data-quick-time]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const tInput = document.getElementById("meetingTimeInput");
      if (tInput) tInput.value = btn.dataset.quickTime;
      if (state.meetingModal) state.meetingModal.draft.time = btn.dataset.quickTime;
    });
  });
  document.getElementById("meetingLocationSelect")?.addEventListener("change", (e) => {
    const isCustom = e.target.value === CUSTOM_LOCATION_VALUE;
    const wrap = document.getElementById("meetingCustomLocationWrap");
    const customInput = document.getElementById("meetingCustomLocationInput");
    if (wrap) wrap.classList.toggle("hidden", !isCustom);
    if (customInput) {
      customInput.required = isCustom;
      if (isCustom) customInput.focus();
    }
    if (state.meetingModal) state.meetingModal.draft.locationPreset = e.target.value;
  });

  const modalFileInput = document.getElementById("meetingModalFileInput");
  document.getElementById("meetingUploadZoneBtn")?.addEventListener("click", () => {
    modalFileInput?.click();
  });
  modalFileInput?.addEventListener("change", async (e) => {
    const files = [...(e.target.files || [])];
    e.target.value = "";
    if (!files.length || !state.meetingModal) return;
    syncMeetingDraftFromForm();
    let added = 0;
    for (const file of files) {
      try {
        const att = await readFileForMeetingAttachment(file);
        state.meetingModal.draft.attachments.push(att);
        added++;
      } catch (err) {
        showToast(err?.message || `Không thể tải tệp "${file.name}".`);
      }
    }
    renderApp();
    if (added > 0) showToast(`Đã đính kèm ${added} tệp!`);
  });
  document.querySelectorAll("[data-draft-download-att]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const att = state.meetingModal?.draft?.attachments?.find((a) => a.id === btn.dataset.draftDownloadAtt);
      if (!att) return;
      try {
        await downloadMeetingAttachment(att);
      } catch (err) {
        showToast(err?.message || "Không thể tải tệp.");
      }
    });
  });
  document.querySelectorAll("[data-draft-remove-att]").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (!state.meetingModal) return;
      syncMeetingDraftFromForm();
      const rmId = btn.dataset.draftRemoveAtt;
      state.meetingModal.draft.attachments = state.meetingModal.draft.attachments.filter((a) => a.id !== rmId);
      renderApp();
    });
  });

  document.getElementById("meetingForm")?.addEventListener("submit", (e) => {
    e.preventDefault();
    if (!state.meetingModal) return;
    const fd = new FormData(e.target);
    const date = String(fd.get("date") || "").trim();
    const time = String(fd.get("time") || "08:00").trim();
    const locationPreset = String(fd.get("locationPreset") || MEETING_LOCATION_PRESETS[0].value);
    const customLocation = String(fd.get("customLocation") || "").trim();
    const location = locationPreset === CUSTOM_LOCATION_VALUE ? customLocation : locationPreset;
    const content = String(fd.get("content") || "").trim();

    if (!location) {
      showToast("Vui lòng nhập địa điểm họp!");
      document.getElementById("meetingCustomLocationInput")?.focus();
      return;
    }

    const nowIso = new Date().toISOString();
    const attachments = (state.meetingModal.draft.attachments || []).map((a) => ({ ...a }));

    if (state.meetingModal.mode === "edit" && state.meetingModal.editingId) {
      const idx = state.meetings.findIndex((m) => m.id === state.meetingModal.editingId);
      if (idx !== -1) {
        const oldAtts = state.meetings[idx].attachments || [];
        const keptIds = new Set(attachments.map((a) => a.id));
        for (const oldA of oldAtts) {
          if (!keptIds.has(oldA.id)) deleteMeetingFileBlob(oldA.id).catch(() => {});
        }
        state.meetings[idx] = normalizeMeeting({
          ...state.meetings[idx],
          date,
          time,
          locationPreset,
          location,
          content,
          attachments,
          updatedAt: nowIso
        });
      }
      showToast("Đã cập nhật lịch họp!");
    } else {
      const newMtg = normalizeMeeting({
        id: createMeetingId(),
        date,
        time,
        locationPreset,
        location,
        content,
        attachments,
        createdAt: nowIso,
        updatedAt: nowIso
      });
      state.meetings.push(newMtg);
      showToast("Đã thêm lịch họp mới!");
    }

    saveMeetingsLocal(state.meetings);
    const isEditMtg = state.meetingModal.mode === "edit";
    state.meetingModal = null;
    renderApp();
    triggerAutoCloudSync(
      isEditMtg ? "✔ Đã cập nhật lịch họp & đồng bộ lên Cloud!" : "✔ Đã thêm lịch họp mới & đồng bộ lên Cloud!",
      isEditMtg ? "Đã cập nhật lịch họp!" : "Đã thêm lịch họp mới!"
    );
  });
  document.getElementById("addMemberSameHouseBtn")?.addEventListener("click", () => {
    const sample = state.citizens.find((c) => c.id === state.drawerTargetId);
    state.citizenModal = {
      mode: "add",
      record: sample
        ? { diaChi: sample.diaChi, ap: sample.ap, maHo: sample.maHo, ctvYt: sample.ctvYt, loaiCuTru: sample.loaiCuTru, quanHe: "Con" }
        : {}
    };
    renderApp();
  });
  document.querySelectorAll("[data-edit-citizen]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const id = Number(btn.dataset.editCitizen);
      const rec = state.citizens.find((c) => c.id === id);
      if (rec) {
        state.citizenModal = { mode: "edit", record: { ...rec } };
        renderApp();
      }
    });
  });
  ["closeModalBtn", "cancelModalBtn"].forEach((id) => {
    document.getElementById(id)?.addEventListener("click", () => {
      state.citizenModal = null;
      renderApp();
    });
  });
  document.getElementById("citizenForm")?.addEventListener("submit", (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    const ngaySinh = String(fd.get("ngaySinh") || "").trim();
    const loaiCuTru = String(fd.get("loaiCuTru") || "Thường trú");
    const ghiChuKhac = String(fd.get("ghiChuKhac") || "").trim();
    const payload = {
      hoTen: String(fd.get("hoTen") || "").trim().normalize("NFC").toUpperCase(),
      quanHe: String(fd.get("quanHe") || ""),
      gioiTinh: String(fd.get("gioiTinh") || "Nam"),
      ngaySinh,
      cccd: String(fd.get("cccd") || "").trim(),
      sdt: String(fd.get("sdt") || "").trim(),
      bhyt: String(fd.get("bhyt") || "").trim(),
      diaChi: String(fd.get("diaChi") || "").trim(),
      ap: String(fd.get("ap") || OFFICIAL_HAMLETS[0]),
      loaiCuTru,
      ghiChu: loaiCuTru,
      maHo: String(fd.get("maHo") || "").trim(),
      ctvYt: String(fd.get("ctvYt") || "").trim(),
      ghiChuKhac
    };
    payload.diaChiNorm = normalizeAddress(payload.diaChi);
    payload.tdvh = calculateTdvh(ngaySinh);
    payload.isChet = isChet(payload);

    let citizenToast = "";
    if (state.citizenModal.mode === "edit") {
      const idx = state.citizens.findIndex((c) => c.id === state.citizenModal.record.id);
      if (idx !== -1) {
        state.citizens[idx] = { ...state.citizens[idx], ...payload };
      }
      citizenToast = "Đã cập nhật thông tin nhân khẩu!";
    } else {
      const nextId = Math.max(0, ...state.citizens.map((c) => c.id)) + 1;
      const newRec = {
        id: nextId,
        rowIdx: nextId,
        stt: state.citizens.length + 1,
        danToc: "Kinh",
        tinhTrangHonNhan: "",
        ngayCap: "",
        colL: "",
        ghiChuExtra: "",
        marks: [],
        colValues: {},
        ...payload
      };
      state.citizens.unshift(newRec);
      citizenToast = "Đã thêm nhân khẩu mới!";
    }
    syncDeceasedFlagsFromMarksStore();
    state.citizenModal = null;
    renderApp();
    triggerAutoCloudSync(`✔ ${citizenToast.replace(/!$/, "")} & đồng bộ lên Cloud!`, citizenToast);
  });

  // Delete citizen with confirmation
  document.querySelectorAll("[data-ask-delete]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const id = Number(btn.dataset.askDelete);
      const rec = state.citizens.find((c) => c.id === id);
      if (rec) {
        state.deleteConfirm = { id: rec.id, hoTen: rec.hoTen };
        renderApp();
      }
    });
  });
  document.getElementById("cancelDeleteBtn")?.addEventListener("click", () => {
    state.deleteConfirm = null;
    renderApp();
  });
  document.getElementById("confirmDeleteBtn")?.addEventListener("click", () => {
    if (!state.deleteConfirm) return;
    const delId = state.deleteConfirm.id;
    state.citizens = state.citizens.filter((c) => c.id !== delId);
    state.selectedIds.delete(delId);
    if (state.drawerTargetId === delId) state.drawerTargetId = null;
    state.deleteConfirm = null;
    renderApp();
    triggerAutoCloudSync(
      "✔ Đã xóa hồ sơ nhân khẩu & đồng bộ lên Cloud!",
      "Đã xóa hồ sơ nhân khẩu khỏi danh sách đang làm việc."
    );
  });

  // Export Column Picker Modal
  document.getElementById("openExportModalBtn")?.addEventListener("click", () => {
    const colOpts = getExportColumnOptions(state.excelMeta);
    const defaultSet = new Set(colOpts.filter((c) => c.defaultChecked).map((c) => c.key));
    state.exportModal = { open: true, selectedCols: defaultSet };
    renderApp();
  });
  ["closeExportModalBtn", "cancelExportModalBtn"].forEach((id) => {
    document.getElementById(id)?.addEventListener("click", () => {
      state.exportModal = null;
      renderApp();
    });
  });
  document.querySelectorAll(".export-col-cb").forEach((cb) => {
    cb.addEventListener("change", () => {
      if (!state.exportModal) return;
      if (cb.checked) state.exportModal.selectedCols.add(cb.value);
      else state.exportModal.selectedCols.delete(cb.value);
      renderApp();
    });
  });
  document.getElementById("expSelAllCols")?.addEventListener("click", () => {
    const colOpts = getExportColumnOptions(state.excelMeta);
    state.exportModal.selectedCols = new Set(colOpts.map((c) => c.key));
    renderApp();
  });
  document.getElementById("expSelBasicCols")?.addEventListener("click", () => {
    const colOpts = getExportColumnOptions(state.excelMeta);
    state.exportModal.selectedCols = new Set(colOpts.filter((c) => c.defaultChecked).map((c) => c.key));
    renderApp();
  });
  document.getElementById("expClearCols")?.addEventListener("click", () => {
    state.exportModal.selectedCols = new Set();
    renderApp();
  });
  document.getElementById("doExportExcelBtn")?.addEventListener("click", () => {
    const selCols = [...(state.exportModal?.selectedCols || [])];
    if (!selCols.length) {
      showToast("Vui lòng tích chọn ít nhất 1 cột để xuất!");
      return;
    }
    try {
      const colOpts = getExportColumnOptions(state.excelMeta);
      const list = getRecordsForExport(getFilteredCitizens());
      const { fileName } = exportSelectedExcel(list, selCols, colOpts);
      state.exportModal = null;
      renderApp();
      showToast(`Đã xuất ${fileName} (${formatNumber(list.length)} dòng)!`);
    } catch (err) {
      showToast(err?.message || "Lỗi khi xuất Excel.");
    }
  });
  document.getElementById("doExportPdfBtn")?.addEventListener("click", () => {
    const selCols = [...(state.exportModal?.selectedCols || [])];
    if (!selCols.length) {
      showToast("Vui lòng tích chọn ít nhất 1 cột để in PDF!");
      return;
    }
    try {
      const colOpts = getExportColumnOptions(state.excelMeta);
      const list = getRecordsForExport(getFilteredCitizens());
      printListOrSummaryPdf({ mode: "list", records: list, selectedColKeys: selCols, columnOptions: colOpts });
    } catch (err) {
      showToast(err?.message || "Không thể mở cửa sổ in PDF.");
    }
  });

  // Reports Tab actions
  document.getElementById("exportSummaryExcelBtn")?.addEventListener("click", () => {
    try {
      const { fileName } = exportSummaryReportExcel(getScopedCitizens());
      showToast(`Đã tải Báo cáo Tổng hợp: ${fileName}`);
    } catch (err) {
      showToast(err?.message || "Lỗi xuất báo cáo tổng hợp.");
    }
  });
  document.getElementById("printSummaryPdfBtn")?.addEventListener("click", () => {
    try {
      printListOrSummaryPdf({
        mode: "summary",
        records: getScopedCitizens(),
        title: "BẢNG TỔNG HỢP NHÂN KHẨU ẤP 1 - XÃ PHÚ HÒA ĐÔNG"
      });
    } catch (err) {
      showToast(err?.message || "Không thể mở cửa sổ in PDF.");
    }
  });
  document.getElementById("exportOriginalExcelBtn")?.addEventListener("click", () => {
    try {
      const { fileName } = exportOriginalFormatExcel(getScopedCitizens(), state.excelMeta);
      showToast(`Đã xuất Excel chuẩn gốc: ${fileName}`);
    } catch (err) {
      showToast(err?.message || "Lỗi xuất Excel chuẩn gốc.");
    }
  });

  // Encrypted backup export & import (.nkenc) with separate per-column status messages
  const setStatus = (elId, msg, isError = false) => {
    const el = document.getElementById(elId);
    if (!el) return;
    el.textContent = msg;
    el.style.color = isError ? "var(--rose-700)" : "var(--emerald-700)";
  };

  document.getElementById("exportEncBtn")?.addEventListener("click", async () => {
    const pass = document.getElementById("encPassphrase")?.value || "";
    try {
      const records = getScopedCitizens();
      const { fileName, recordCount } = await downloadEncryptedBackup(
        records,
        pass,
        "NhanKhau_Ap1_MaHoa",
        state.user?.name || "",
        {
          marksStore: state.marksStore,
          reportHeader: state.reportHeader,
          meetings: prepareMeetingsForCloudSync(state.meetings)
        }
      );
      setStatus("exportEncStatus", `Đã mã hóa và tải về: ${fileName} (${formatNumber(recordCount)} hồ sơ).`);
      showToast(`Đã xuất file mã hóa (${formatNumber(recordCount)} hồ sơ)`);
    } catch (err) {
      setStatus("exportEncStatus", err?.message || "Không thể mã hóa dữ liệu.", true);
      showToast(err?.message || "Lỗi mã hóa dữ liệu");
    }
  });

  document.getElementById("importEncBtn")?.addEventListener("click", async () => {
    const pass = document.getElementById("encPassphrase")?.value || "";
    const file = document.getElementById("importEncFile")?.files?.[0];
    if (!file) {
      setStatus("importEncStatus", "Vui lòng chọn tệp sao lưu mã hóa (.nkenc) trước.", true);
      return;
    }
    try {
      const text = await file.text();
      let envelope;
      try {
        envelope = JSON.parse(text);
      } catch {
        throw new Error("Tệp đã chọn không phải định dạng JSON .nkenc hợp lệ.");
      }
      const decrypted = await decryptData(envelope, pass);
      const list = Array.isArray(decrypted?.citizens)
        ? decrypted.citizens
        : Array.isArray(decrypted)
          ? decrypted
          : null;
      if (!list) {
        throw new Error("Nội dung giải mã không chứa danh sách nhân khẩu hợp lệ.");
      }
      state.citizens = list.map((c, idx) => ({
        ...c,
        id: c.id ?? idx + 1,
        marks: Array.isArray(c.marks) ? [...c.marks] : []
      }));
      if (decrypted?.marksStore && typeof decrypted.marksStore === "object") {
        state.marksStore = normalizeMarksStore(decrypted.marksStore);
      }
      syncDeceasedFlagsFromMarksStore();
      if (decrypted?.reportHeader && typeof decrypted.reportHeader === "object") {
        state.reportHeader = { ...state.reportHeader, ...decrypted.reportHeader };
        saveReportHeader(state.reportHeader);
      }
      if (Array.isArray(decrypted?.meetings)) {
        state.meetings = decrypted.meetings.map(normalizeMeeting).filter(Boolean);
        saveMeetingsLocal(state.meetings);
        hydrateMeetingsFromLocalDb(state.meetings).catch(() => {});
      }
      state.dataSourceLabel = `Giải mã: ${file.name} (${formatNumber(list.length)} dòng)`;
      state.selectedIds.clear();
      state.drawerTargetId = null;
      state.page = 1;
      renderApp();
      showToast(`Đã giải mã & khôi phục ${formatNumber(list.length)} nhân khẩu thành công!`);
    } catch (err) {
      setStatus("importEncStatus", err?.message || "Sai mật khẩu giải mã hoặc tệp dữ liệu đã bị hỏng.", true);
      showToast(err?.message || "Giải mã thất bại");
    }
  });

  // Module 5: Quick Cloud Sync 1-click button & Auto Unlock Modal
  const handleQuickCloudSync = async () => {
    if (!state.cloudSession) return;
    if (!state.sessionVaultPass) {
      state.cloudUnlockModal = { mode: "push", meta: state.cloudVaultMeta, error: "", busy: false };
      renderApp("modalVaultPassInput");
      return;
    }
    try {
      // Chống ghi đè ngược nếu máy tính vừa đẩy bản mới hơn lên Cloud
      if (state.cloudSyncState !== "dirty" && state.cloudSyncState !== "error") {
        const remoteMeta = await checkCloudVaultMeta(state.cloudSession);
        const localUpd = state.cloudVaultMeta?.updatedAt || "";
        if (remoteMeta?.exists && remoteMeta.updatedAt && localUpd && remoteMeta.updatedAt !== localUpd) {
          const pullNow = confirm(
            `Phát hiện dữ liệu MỚI HƠN trên Cloud (${new Date(remoteMeta.updatedAt).toLocaleString("vi-VN")}${remoteMeta.updatedByName ? ` — ${remoteMeta.updatedByName}` : ""}).\n\nBấm OK để TẢI MỚI về điện thoại trước (tránh ghi đè mất dữ liệu máy tính). Bấm Hủy để vẫn đẩy bản trên điện thoại lên.`
          );
          if (pullNow) {
            await checkAndAutoPullNewerCloudVault(false);
            return;
          }
        }
      }
      showToast("Đang mã hóa AES-256-GCM và lưu lên Cloud...");
      const res = await pushEncryptedVaultToCloud({
        session: state.cloudSession,
        citizens: getScopedCitizens(),
        marksStore: state.marksStore,
        reportHeader: state.reportHeader,
        meetings: prepareMeetingsForCloudSync(state.meetings),
        passphrase: state.sessionVaultPass
      });
      state.cloudVaultMeta = {
        exists: true,
        scopeKey: res.scopeKey,
        recordCount: res.recordCount,
        updatedAt: res.updatedAt,
        updatedByName: state.user?.name || ""
      };
      state.cloudSyncState = "synced";
      state.cloudSyncMessage = new Date().toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
      updateCloudSyncIndicatorsDom();
      showToast(`Đã lưu mã hóa ${formatNumber(res.recordCount)} hồ sơ lên Cloud!`);
    } catch (err) {
      state.cloudUnlockModal = {
        mode: "push",
        meta: state.cloudVaultMeta,
        error: err?.message || "Lỗi lưu lên Cloud.",
        busy: false
      };
      renderApp("modalVaultPassInput");
    }
  };

  const handleQuickCloudPull = async () => {
    if (!state.cloudSession) return;
    await checkAndAutoPullNewerCloudVault(false);
  };

  document.getElementById("emptyStatePullCloudBtn")?.addEventListener("click", async () => {
    if (!state.cloudSession) return;
    const meta = await checkCloudVaultMeta(state.cloudSession);
    state.cloudVaultMeta = meta;
    if (meta?.exists) {
      state.cloudUnlockModal = { mode: "unlock", meta, error: "", busy: false };
      renderApp("modalVaultPassInput");
    } else {
      showToast("Chưa có dữ liệu trên Cloud. Hãy bấm 'Mở Excel' nạp file dữ liệu rồi bấm 'Lưu Cloud'.");
    }
  });

  document.getElementById("quickCloudPullBtn")?.addEventListener("click", handleQuickCloudPull);
  document.getElementById("mobileQuickCloudPullBtn")?.addEventListener("click", handleQuickCloudPull);
  document.getElementById("quickCloudSyncBtn")?.addEventListener("click", handleQuickCloudSync);
  document.getElementById("mobileQuickCloudSyncBtn")?.addEventListener("click", handleQuickCloudSync);

  ["closeCloudUnlockBtn", "skipCloudUnlockBtn"].forEach((id) => {
    document.getElementById(id)?.addEventListener("click", () => {
      state.cloudUnlockModal = null;
      renderApp();
    });
  });

  document.getElementById("cloudUnlockForm")?.addEventListener("submit", async (e) => {
    e.preventDefault();
    const modal = state.cloudUnlockModal;
    if (!modal || !state.cloudSession) return;
    const pass = String(new FormData(e.target).get("vaultPass") || "");
    modal.busy = true;
    modal.error = "";
    renderApp();

    try {
      if (modal.mode === "unlock") {
        const { payload, scopeKey, updatedAt, updatedByName } = await pullEncryptedVaultFromCloud({
          session: state.cloudSession,
          passphrase: pass
        });
        const list = Array.isArray(payload?.citizens) ? payload.citizens : [];
        state.citizens = list.map((c, idx) => ({
          ...c,
          id: c.id ?? idx + 1,
          marks: Array.isArray(c.marks) ? [...c.marks] : []
        }));
        if (payload?.marksStore) state.marksStore = normalizeMarksStore(payload.marksStore);
        syncDeceasedFlagsFromMarksStore();
        if (payload?.reportHeader) {
          state.reportHeader = { ...state.reportHeader, ...payload.reportHeader };
          saveReportHeader(state.reportHeader);
        }
        if (Array.isArray(payload?.meetings)) {
          state.meetings = payload.meetings.map(normalizeMeeting).filter(Boolean);
          saveMeetingsLocal(state.meetings);
          hydrateMeetingsFromLocalDb(state.meetings).catch(() => {});
        }
        setSessionVaultPass(pass);
        state.cloudSyncState = "synced";
        state.cloudSyncMessage = new Date().toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
        state.dataSourceLabel = `Cloud (${scopeKey}): ${formatNumber(list.length)} dòng`;
        state.cloudVaultMeta = {
          exists: true,
          scopeKey,
          recordCount: list.length,
          updatedAt,
          updatedByName
        };
        state.selectedIds.clear();
        state.drawerTargetId = null;
        state.page = 1;
        state.cloudUnlockModal = null;
        renderApp();
        showToast(`Đã giải mã & tải ${formatNumber(list.length)} nhân khẩu từ Cloud!`);
      } else {
        const res = await pushEncryptedVaultToCloud({
          session: state.cloudSession,
          citizens: getScopedCitizens(),
          marksStore: state.marksStore,
          reportHeader: state.reportHeader,
          meetings: prepareMeetingsForCloudSync(state.meetings),
          passphrase: pass
        });
        setSessionVaultPass(pass);
        state.cloudVaultMeta = {
          exists: true,
          scopeKey: res.scopeKey,
          recordCount: res.recordCount,
          updatedAt: res.updatedAt,
          updatedByName: state.user?.name || ""
        };
        state.cloudSyncState = "synced";
        state.cloudSyncMessage = new Date().toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
        state.cloudUnlockModal = null;
        renderApp();
        showToast(`Đã mã hóa & lưu ${formatNumber(res.recordCount)} hồ sơ lên Cloud!`);
      }
    } catch (err) {
      modal.busy = false;
      modal.error = err?.message || "Thao tác Cloud thất bại.";
      renderApp("modalVaultPassInput");
    }
  });

  // Module 5: Cloud Sync handlers (Supabase + AES-256-GCM)
  document.getElementById("cloudConfigForm")?.addEventListener("submit", (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    saveCloudConfig({
      supabaseUrl: fd.get("supabaseUrl"),
      supabaseAnonKey: fd.get("supabaseAnonKey")
    });
    showToast("Đã lưu cấu hình Supabase trên trình duyệt!");
    renderApp();
  });

  document.getElementById("cloudPushBtn")?.addEventListener("click", async () => {
    const pass = document.getElementById("cloudVaultPass")?.value || "";
    try {
      setStatus("cloudSyncStatus", "Đang mã hóa AES-256-GCM và đẩy lên Cloud...");
      const res = await pushEncryptedVaultToCloud({
        session: state.cloudSession,
        citizens: getScopedCitizens(),
        marksStore: state.marksStore,
        reportHeader: state.reportHeader,
        meetings: prepareMeetingsForCloudSync(state.meetings),
        passphrase: pass
      });
      setSessionVaultPass(pass);
      state.cloudSyncState = "synced";
      state.cloudSyncMessage = new Date().toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
      updateCloudSyncIndicatorsDom();
      setStatus("cloudSyncStatus", `Đã đồng bộ ${formatNumber(res.recordCount)} hồ sơ (mã hóa) lên khu vực "${res.scopeKey}".`);
      showToast("Đã đẩy dữ liệu mã hóa lên Cloud!");
    } catch (err) {
      setStatus("cloudSyncStatus", err?.message || "Lỗi đẩy dữ liệu lên Cloud.", true);
      showToast(err?.message || "Lỗi đồng bộ Cloud");
    }
  });

  document.getElementById("cloudPullBtn")?.addEventListener("click", async () => {
    const pass = document.getElementById("cloudVaultPass")?.value || "";
    try {
      setStatus("cloudSyncStatus", "Đang tải và giải mã dữ liệu từ Cloud...");
      const { payload, scopeKey, updatedByName } = await pullEncryptedVaultFromCloud({
        session: state.cloudSession,
        passphrase: pass
      });
      const list = Array.isArray(payload?.citizens) ? payload.citizens : [];
      state.citizens = list.map((c, idx) => ({
        ...c,
        id: c.id ?? idx + 1,
        marks: Array.isArray(c.marks) ? [...c.marks] : []
      }));
      if (payload?.marksStore) state.marksStore = normalizeMarksStore(payload.marksStore);
      syncDeceasedFlagsFromMarksStore();
      if (payload?.reportHeader) {
        state.reportHeader = { ...state.reportHeader, ...payload.reportHeader };
        saveReportHeader(state.reportHeader);
      }
      if (Array.isArray(payload?.meetings)) {
        state.meetings = payload.meetings.map(normalizeMeeting).filter(Boolean);
        saveMeetingsLocal(state.meetings);
        hydrateMeetingsFromLocalDb(state.meetings).catch(() => {});
      }
      state.cloudSyncState = "synced";
      state.cloudSyncMessage = new Date().toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
      state.dataSourceLabel = `Cloud (${scopeKey}): ${formatNumber(list.length)} dòng`;
      setSessionVaultPass(pass);
      state.selectedIds.clear();
      state.drawerTargetId = null;
      state.page = 1;
      renderApp();
      showToast(`Đã tải & giải mã ${formatNumber(list.length)} hồ sơ từ Cloud${updatedByName ? ` (${updatedByName})` : ""}!`);
    } catch (err) {
      setStatus("cloudSyncStatus", err?.message || "Lỗi tải/giải mã dữ liệu từ Cloud.", true);
      showToast(err?.message || "Tải dữ liệu Cloud thất bại");
    }
  });

  document.getElementById("loadAuditLogsBtn")?.addEventListener("click", async () => {
    try {
      const logs = await fetchAuditLogs(state.cloudSession, 25);
      state.auditLogs = logs;
      renderApp();
      showToast(`Đã tải ${logs.length} dòng nhật ký hệ thống.`);
    } catch (err) {
      setStatus("cloudSyncStatus", err?.message || "Không tải được nhật ký hệ thống.", true);
    }
  });

  // PWA install
  document.getElementById("installPwaBtn")?.addEventListener("click", async () => {
    if (state.pwaPromptEvent) {
      state.pwaPromptEvent.prompt();
      const res = await state.pwaPromptEvent.userChoice;
      state.pwaPromptEvent = null;
      if (res.outcome === "accepted") {
        showToast("Đã bắt đầu cài đặt biểu tượng App Nhân Khẩu Ấp 1!");
      }
    } else {
      showToast("Trên iPhone: bấm Chia sẻ → Thêm vào MH chính. Trên Android: mở bằng Chrome qua HTTPS.");
    }
  });
}

// ============================================================================
// PWA REGISTRATION & BOOTSTRAP
// ============================================================================
window.addEventListener("beforeinstallprompt", (e) => {
  e.preventDefault();
  state.pwaPromptEvent = e;
});

window.addEventListener("beforeunload", (e) => {
  if (state.cloudSyncState === "syncing") {
    e.preventDefault();
    e.returnValue = "Đang đồng bộ dữ liệu lên Cloud, vui lòng chờ hoàn tất.";
  }
});

if ("serviceWorker" in navigator) {
  let refreshing = false;
  navigator.serviceWorker.addEventListener("controllerchange", () => {
    if (refreshing) return;
    refreshing = true;
    window.location.reload();
  });
  window.addEventListener("load", () => {
    navigator.serviceWorker.register("./sw.js").then((reg) => reg.update()).catch(() => {});
  });
}

// ============================================================================
// REAL-TIME MEETING COUNTDOWN TICKER & REMINDER NOTIFICATIONS
// ============================================================================
const __notifiedMeetingKeys = new Set();

function checkMeetingReminders() {
  if (!state.meetings?.length) return;
  const now = new Date();
  for (const m of state.meetings) {
    const st = getMeetingStatus(m, now);
    if (st.state === "past" || !st.startDate) continue;
    const minsLeft = Math.ceil(st.diffMs / 60000);
    let bucket = null;
    if (st.state === "ongoing") bucket = "start";
    else if (minsLeft > 0 && minsLeft <= 15) bucket = "15m";
    else if (minsLeft > 15 && minsLeft <= 30) bucket = "30m";
    if (!bucket) continue;
    const key = `${m.id}_${bucket}`;
    if (__notifiedMeetingKeys.has(key)) continue;
    __notifiedMeetingKeys.add(key);

    const firstLine = (m.content || "Lịch họp công tác").split(/\r?\n/)[0].slice(0, 70);
    const body = `${st.countdownText} · Tại ${m.location || "chưa rõ"} — ${firstLine}`;
    if (state.user) showToast(`Nhắc lịch họp: ${body}`);

    if (typeof Notification !== "undefined" && Notification.permission === "granted") {
      try {
        new Notification("Nhắc lịch họp Ấp 1", {
          body,
          icon: "./icons/icon-192.png",
          tag: key
        });
      } catch {}
    }
  }
}

function updateMeetingCountdownsDom() {
  const now = new Date();
  document.querySelectorAll("[data-meeting-countdown]").forEach((el) => {
    const id = el.dataset.meetingCountdown;
    const mtg = state.meetings.find((m) => m.id === id);
    if (!mtg) return;
    const st = getMeetingStatus(mtg, now);
    el.textContent = st.countdownText;
    const pulse = st.state === "urgent" || st.state === "ongoing" ? " meeting-pulse" : "";
    el.className = `badge ${st.badgeClass}${pulse}`;
  });
}

let __lastCloudCheckAt = 0;
let __autoPullRunning = false;

async function checkAndAutoPullNewerCloudVault(silent = true) {
  if (!state.cloudSession || !state.user || __autoPullRunning) return false;
  if (state.cloudSyncState === "syncing") return false;
  const nowMs = Date.now();
  if (silent && nowMs - __lastCloudCheckAt < 20000) return false;
  __lastCloudCheckAt = nowMs;
  __autoPullRunning = true;
  try {
    const meta = await checkCloudVaultMeta(state.cloudSession);
    if (!meta?.exists) {
      if (!silent) showToast("Chưa có bản dữ liệu nào trên Cloud.");
      return false;
    }
    const localUpd = state.cloudVaultMeta?.updatedAt || "";
    const hasNewer = !localUpd || (meta.updatedAt && meta.updatedAt !== localUpd);
    if (silent && !hasNewer) return false;

    const pass = getSessionVaultPass();
    if (!pass) {
      state.cloudVaultMeta = meta;
      if (!silent) {
        state.cloudUnlockModal = { mode: "unlock", meta, error: "", busy: false };
        renderApp("modalVaultPassInput");
      }
      return false;
    }

    if (!silent) showToast("Đang tải bản dữ liệu mới nhất từ Cloud...");
    const { payload, scopeKey, updatedAt, updatedByName } = await pullEncryptedVaultFromCloud({
      session: state.cloudSession,
      passphrase: pass
    });
    const list = Array.isArray(payload?.citizens) ? payload.citizens : [];
    state.citizens = list.map((c, idx) => ({
      ...c,
      id: c.id ?? idx + 1,
      marks: Array.isArray(c.marks) ? [...c.marks] : []
    }));
    if (payload?.marksStore) state.marksStore = normalizeMarksStore(payload.marksStore);
    syncDeceasedFlagsFromMarksStore();
    if (payload?.reportHeader) {
      state.reportHeader = { ...state.reportHeader, ...payload.reportHeader };
      saveReportHeader(state.reportHeader);
    }
    if (Array.isArray(payload?.meetings)) {
      state.meetings = payload.meetings.map(normalizeMeeting).filter(Boolean);
      saveMeetingsLocal(state.meetings);
      hydrateMeetingsFromLocalDb(state.meetings).catch(() => {});
    }
    state.cloudVaultMeta = {
      exists: true,
      scopeKey,
      recordCount: list.length,
      updatedAt,
      updatedByName
    };
    state.cloudSyncState = "synced";
    state.cloudSyncMessage = new Date().toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
    state.dataSourceLabel = `Cloud (${scopeKey}): ${formatNumber(list.length)} dòng`;
    if (state.activeTab === "citizens" || !silent) {
      renderApp();
    }
    showToast(
      silent
        ? "☁️ Đã tự động cập nhật dữ liệu mới nhất từ Cloud!"
        : `✔ Đã tải ${formatNumber(list.length)} hồ sơ mới nhất từ Cloud!`
    );
    return true;
  } catch (err) {
    if (!silent) {
      showToast(err?.message || "Không thể tải dữ liệu mới từ Cloud.");
    }
    return false;
  } finally {
    __autoPullRunning = false;
  }
}

document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "visible") {
    checkAndAutoPullNewerCloudVault(true);
  }
});
window.addEventListener("focus", () => {
  checkAndAutoPullNewerCloudVault(true);
});

let __meetingTickerId = null;
function startMeetingTicker() {
  if (__meetingTickerId) clearInterval(__meetingTickerId);
  checkMeetingReminders();
  __meetingTickerId = setInterval(() => {
    updateMeetingCountdownsDom();
    checkMeetingReminders();
    checkAndAutoPullNewerCloudVault(true);
  }, 30000);
}

async function bootstrapApp() {
  renderApp();
  hydrateMeetingsFromLocalDb(state.meetings).catch(() => {});
  startMeetingTicker();
  try {
    const restored = await restorePersistedSession();
    if (restored && restored.user) {
      state.cloudSession = restored;
      state.user = restored.user;
      state.filters.hamlet = state.user.scopeHamlet || "ALL";
      state.activeTab = "citizens";
      state.bootingSession = false;

      const meta = await checkCloudVaultMeta(restored);
      state.cloudVaultMeta = meta;
      const savedPass = getSessionVaultPass();

      if (meta?.exists && savedPass) {
        try {
          const { payload, scopeKey, updatedAt, updatedByName } = await pullEncryptedVaultFromCloud({
            session: restored,
            passphrase: savedPass
          });
          const list = Array.isArray(payload?.citizens) ? payload.citizens : [];
          state.citizens = list.map((c, idx) => ({
            ...c,
            id: c.id ?? idx + 1,
            marks: Array.isArray(c.marks) ? [...c.marks] : []
          }));
          if (payload?.marksStore) state.marksStore = normalizeMarksStore(payload.marksStore);
          syncDeceasedFlagsFromMarksStore();
          if (payload?.reportHeader) {
            state.reportHeader = { ...state.reportHeader, ...payload.reportHeader };
            saveReportHeader(state.reportHeader);
          }
          if (Array.isArray(payload?.meetings)) {
            state.meetings = payload.meetings.map(normalizeMeeting).filter(Boolean);
            saveMeetingsLocal(state.meetings);
            hydrateMeetingsFromLocalDb(state.meetings).catch(() => {});
          }
          state.sessionVaultPass = savedPass;
          state.cloudSyncState = "synced";
          state.cloudSyncMessage = new Date().toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
          state.dataSourceLabel = `Cloud (${scopeKey}): ${formatNumber(list.length)} dòng`;
          state.cloudVaultMeta = {
            exists: true,
            scopeKey,
            recordCount: list.length,
            updatedAt,
            updatedByName
          };
          renderApp();
          showToast(`Đã khôi phục phiên đăng nhập & tải ${formatNumber(list.length)} hồ sơ!`);
          return;
        } catch {
          setSessionVaultPass("");
        }
      }

      if (meta?.exists) {
        state.cloudUnlockModal = { mode: "unlock", meta, error: "", busy: false };
        renderApp("modalVaultPassInput");
      } else {
        renderApp();
      }
      return;
    }
  } catch {
    clearPersistedSession();
  }
  state.bootingSession = false;
  renderApp();
}

bootstrapApp();
