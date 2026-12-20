/**
 * MÔ-ĐUN ĐĂNG NHẬP & ĐỒNG BỘ ĐÁM MÂY SUPABASE (MODULE 5)
 * - Dùng thuần fetch() gọi Auth & PostgREST API của Supabase (0 thư viện ngoài).
 * - Mã hóa dữ liệu đầu cuối AES-256-GCM trước khi đẩy lên Cloud (envelope_json),
 *   giải mã trực tiếp trên trình duyệt khi tải về.
 */
import { DEFAULT_CLOUD_CONFIG } from "./cloud-config.js";
import { decryptData, encryptData } from "./crypto.js";

const CLOUD_CONFIG_STORAGE_KEY = "nk_ap1_cloud_config_v1";

function normalizeUrl(url) {
  return String(url ?? "").trim().replace(/\/+$/, "");
}

export function getCloudConfig() {
  let saved = {};
  try {
    if (typeof localStorage !== "undefined") {
      const raw = localStorage.getItem(CLOUD_CONFIG_STORAGE_KEY);
      if (raw) saved = JSON.parse(raw) || {};
    }
  } catch {}
  return {
    supabaseUrl: normalizeUrl(saved.supabaseUrl || DEFAULT_CLOUD_CONFIG.supabaseUrl),
    supabaseAnonKey: String(saved.supabaseAnonKey || DEFAULT_CLOUD_CONFIG.supabaseAnonKey || "").trim()
  };
}

export function saveCloudConfig({ supabaseUrl, supabaseAnonKey }) {
  const clean = {
    supabaseUrl: normalizeUrl(supabaseUrl),
    supabaseAnonKey: String(supabaseAnonKey ?? "").trim()
  };
  try {
    if (typeof localStorage !== "undefined") {
      localStorage.setItem(CLOUD_CONFIG_STORAGE_KEY, JSON.stringify(clean));
    }
  } catch {}
  return clean;
}

export function isCloudConfigured() {
  const cfg = getCloudConfig();
  return Boolean(cfg.supabaseUrl && cfg.supabaseAnonKey);
}

function makeInitials(fullName) {
  const parts = String(fullName || "CB").trim().split(/\s+/).filter(Boolean);
  if (parts.length >= 2) {
    return (parts[parts.length - 2][0] + parts[parts.length - 1][0]).toUpperCase();
  }
  return parts[0].slice(0, 2).toUpperCase();
}

function buildRoleLabel(role, scopeHamlet) {
  if (role === "admin") return "Quản trị viên Ấp 1 (Cloud)";
  if (role === "viewer") return scopeHamlet ? `Xem báo cáo — ${scopeHamlet}` : "Xem báo cáo (Cloud)";
  return scopeHamlet ? `CTV Y tế — ${scopeHamlet}` : "CTV Y tế (Cloud)";
}

/**
 * Đăng nhập Supabase Auth bằng Email & Mật khẩu, sau đó đọc bảng profiles (RBAC).
 */
export async function signInWithSupabase(email, password) {
  const cfg = getCloudConfig();
  if (!cfg.supabaseUrl || !cfg.supabaseAnonKey) {
    throw new Error("Chưa cấu hình Supabase URL và Anon Key.");
  }

  const authRes = await fetch(`${cfg.supabaseUrl}/auth/v1/token?grant_type=password`, {
    method: "POST",
    headers: {
      apikey: cfg.supabaseAnonKey,
      "Content-Type": "application/json"
    },
    body: JSON.stringify({ email: String(email || "").trim(), password: String(password || "") })
  });

  const authData = await authRes.json().catch(() => ({}));
  if (!authRes.ok || !authData?.access_token) {
    const errMsg = authData?.error_description || authData?.msg || "Sai email hoặc mật khẩu đăng nhập.";
    throw new Error(errMsg);
  }

  const accessToken = authData.access_token;
  const authUser = authData.user || {};

  // Lấy phân quyền từ bảng profiles
  const profRes = await fetch(
    `${cfg.supabaseUrl}/rest/v1/profiles?id=eq.${encodeURIComponent(authUser.id)}&select=*`,
    {
      headers: {
        apikey: cfg.supabaseAnonKey,
        Authorization: `Bearer ${accessToken}`
      }
    }
  );
  const profiles = profRes.ok ? await profRes.json().catch(() => []) : [];
  const profile = Array.isArray(profiles) && profiles.length ? profiles[0] : null;

  if (!profile) {
    throw new Error("Tài khoản chưa được Quản trị viên cấp hồ sơ phân quyền trong bảng profiles.");
  }
  if (profile.is_active === false) {
    throw new Error("Tài khoản đã bị Quản trị viên tạm khóa.");
  }

  const user = {
    id: authUser.id,
    email: authUser.email || profile.email || email,
    name: profile.full_name || authUser.email || "Cán bộ Ấp 1",
    initials: makeInitials(profile.full_name || authUser.email),
    role: profile.role || "ctv",
    roleLabel: buildRoleLabel(profile.role, profile.scope_hamlet),
    scopeHamlet: profile.scope_hamlet || null,
    isCloud: true
  };

  const session = {
    accessToken,
    refreshToken: authData.refresh_token || "",
    user
  };

  logAuditEvent(session, "LOGIN", { role: user.role, scopeHamlet: user.scopeHamlet }).catch(() => {});
  return session;
}

export async function signOutSupabase(accessToken) {
  const cfg = getCloudConfig();
  if (!cfg.supabaseUrl || !cfg.supabaseAnonKey || !accessToken) return;
  try {
    await fetch(`${cfg.supabaseUrl}/auth/v1/logout`, {
      method: "POST",
      headers: {
        apikey: cfg.supabaseAnonKey,
        Authorization: `Bearer ${accessToken}`
      }
    });
  } catch {}
}

export async function logAuditEvent(session, action, details = {}) {
  const cfg = getCloudConfig();
  if (!cfg.supabaseUrl || !cfg.supabaseAnonKey || !session?.accessToken) return;
  try {
    await fetch(`${cfg.supabaseUrl}/rest/v1/audit_logs`, {
      method: "POST",
      headers: {
        apikey: cfg.supabaseAnonKey,
        Authorization: `Bearer ${session.accessToken}`,
        "Content-Type": "application/json",
        Prefer: "return=minimal"
      },
      body: JSON.stringify({
        user_id: session.user.id,
        user_name: session.user.name,
        action,
        details
      })
    });
  } catch {}
}

/**
 * Mã hóa AES-256-GCM toàn bộ dữ liệu trên trình duyệt và lưu lên Supabase (encrypted_vaults)
 */
export async function pushEncryptedVaultToCloud({
  session,
  citizens,
  marksStore,
  reportHeader,
  passphrase,
  scopeKey = "ALL_AP1"
}) {
  const cfg = getCloudConfig();
  if (!cfg.supabaseUrl || !cfg.supabaseAnonKey) {
    throw new Error("Chưa cấu hình Supabase URL và Anon Key.");
  }
  if (!session?.accessToken) {
    throw new Error("Vui lòng đăng nhập bằng tài khoản Cloud (Supabase) trước khi đồng bộ.");
  }

  const targetScope = session.user.scopeHamlet || scopeKey || "ALL_AP1";
  const payload = {
    version: 1,
    exportedBy: session.user.name,
    exportedAt: new Date().toISOString(),
    citizens,
    marksStore,
    reportHeader
  };
  const envelope = await encryptData(payload, passphrase);

  const res = await fetch(
    `${cfg.supabaseUrl}/rest/v1/encrypted_vaults?on_conflict=scope_key`,
    {
      method: "POST",
      headers: {
        apikey: cfg.supabaseAnonKey,
        Authorization: `Bearer ${session.accessToken}`,
        "Content-Type": "application/json",
        Prefer: "resolution=merge-duplicates,return=representation"
      },
      body: JSON.stringify({
        scope_key: targetScope,
        format: envelope.format,
        envelope_json: envelope,
        record_count: envelope.recordCount,
        updated_by: session.user.id,
        updated_by_name: session.user.name,
        updated_at: new Date().toISOString(),
        is_deleted: false
      })
    }
  );

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.message || "Không có quyền đẩy dữ liệu lên Cloud hoặc lỗi kết nối.");
  }

  logAuditEvent(session, "SYNC_PUSH", { scopeKey: targetScope, recordCount: envelope.recordCount }).catch(() => {});
  return { scopeKey: targetScope, recordCount: envelope.recordCount, updatedAt: envelope.exportedAt };
}

/**
 * Kiểm tra xem khu vực hiện tại đã có bản dữ liệu mã hóa trên Cloud hay chưa
 * (chỉ đọc metadata: số hồ sơ, thời gian cập nhật, người cập nhật).
 */
export async function checkCloudVaultMeta(session, scopeKey = "ALL_AP1") {
  const cfg = getCloudConfig();
  if (!cfg.supabaseUrl || !cfg.supabaseAnonKey || !session?.accessToken) {
    return { exists: false, scopeKey };
  }
  const targetScope = session.user.scopeHamlet || scopeKey || "ALL_AP1";
  try {
    const res = await fetch(
      `${cfg.supabaseUrl}/rest/v1/encrypted_vaults?scope_key=eq.${encodeURIComponent(targetScope)}&is_deleted=eq.false&select=scope_key,record_count,updated_at,updated_by_name`,
      {
        headers: {
          apikey: cfg.supabaseAnonKey,
          Authorization: `Bearer ${session.accessToken}`
        }
      }
    );
    if (!res.ok) return { exists: false, scopeKey: targetScope };
    const rows = await res.json().catch(() => []);
    if (!Array.isArray(rows) || !rows.length) {
      return { exists: false, scopeKey: targetScope };
    }
    const row = rows[0];
    return {
      exists: true,
      scopeKey: row.scope_key || targetScope,
      recordCount: Number(row.record_count) || 0,
      updatedAt: row.updated_at || "",
      updatedByName: row.updated_by_name || ""
    };
  } catch {
    return { exists: false, scopeKey: targetScope };
  }
}

/**
 * Tải gói mã hóa từ Supabase và giải mã bằng mật khẩu khóa ngay trên trình duyệt
 */
export async function pullEncryptedVaultFromCloud({
  session,
  passphrase,
  scopeKey = "ALL_AP1"
}) {
  const cfg = getCloudConfig();
  if (!cfg.supabaseUrl || !cfg.supabaseAnonKey) {
    throw new Error("Chưa cấu hình Supabase URL và Anon Key.");
  }
  if (!session?.accessToken) {
    throw new Error("Vui lòng đăng nhập bằng tài khoản Cloud (Supabase) trước khi tải dữ liệu.");
  }

  const targetScope = session.user.scopeHamlet || scopeKey || "ALL_AP1";
  const res = await fetch(
    `${cfg.supabaseUrl}/rest/v1/encrypted_vaults?scope_key=eq.${encodeURIComponent(targetScope)}&is_deleted=eq.false&select=*`,
    {
      headers: {
        apikey: cfg.supabaseAnonKey,
        Authorization: `Bearer ${session.accessToken}`
      }
    }
  );

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.message || "Không thể tải dữ liệu từ Cloud.");
  }

  const rows = await res.json().catch(() => []);
  if (!Array.isArray(rows) || !rows.length) {
    throw new Error(`Chưa có bản dữ liệu mã hóa nào cho khu vực "${targetScope}" trên Cloud.`);
  }

  const row = rows[0];
  const payload = await decryptData(row.envelope_json, passphrase);
  logAuditEvent(session, "SYNC_PULL", { scopeKey: targetScope, recordCount: row.record_count }).catch(() => {});

  return {
    payload,
    scopeKey: targetScope,
    updatedAt: row.updated_at,
    updatedByName: row.updated_by_name || ""
  };
}

export async function fetchAuditLogs(session, limit = 25) {
  const cfg = getCloudConfig();
  if (!cfg.supabaseUrl || !cfg.supabaseAnonKey || !session?.accessToken) {
    throw new Error("Vui lòng đăng nhập bằng tài khoản Quản trị viên Cloud.");
  }

  const res = await fetch(
    `${cfg.supabaseUrl}/rest/v1/audit_logs?select=*&order=created_at.desc&limit=${Number(limit) || 25}`,
    {
      headers: {
        apikey: cfg.supabaseAnonKey,
        Authorization: `Bearer ${session.accessToken}`
      }
    }
  );

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.message || "Chỉ Quản trị viên mới xem được nhật ký hệ thống.");
  }
  return (await res.json().catch(() => [])) || [];
}
