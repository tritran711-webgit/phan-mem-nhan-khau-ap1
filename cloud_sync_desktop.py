"""
MÔ-ĐUN ĐỒNG BỘ ĐÁM MÂY SUPABASE 2 CHIỀU CHO BẢN DESKTOP (Windows)
- Tương thích 100% chuẩn mã hóa đầu cuối AES-256-GCM (NK_AP1_ENCRYPTED_V1) với bản Web/Mobile PWA.
- Tự động sao lưu Excel trước khi ghi dữ liệu từ Cloud về máy tính.
- Đồng bộ cả Danh sách nhân khẩu (Excel) và Phiếu thu tin Ô 1–8 (_phieu_thu_tin.json + cột phụ Excel).
- Giữ nguyên Lịch họp (meetings) và Tiêu đề báo cáo (reportHeader) khi đẩy dữ liệu từ máy tính lên Cloud.
"""
import base64
import datetime
import json
import os
import re
import time
import unicodedata

import openpyxl
import requests
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

import household_form_export as hfe
from config import load_config, save_config
from excel_handler import FileLockedError, calculate_tdvh, format_date_display, parse_date_input

DEFAULT_SUPABASE_URL = "https://mybvxrrlwhrogthdsktn.supabase.co"
DEFAULT_SUPABASE_ANON_KEY = "sb_publishable_EvCjlCEJBuOwIlUK9ag2_Q_AZv1rdJv"
ENVELOPE_FORMAT = "NK_AP1_ENCRYPTED_V1"
PBKDF2_ITERATIONS = 250000
SALT_BYTES = 16
IV_BYTES = 12
TEN_DAYS_SECONDS = 10 * 24 * 60 * 60


def _normalize_url(url):
    return str(url or "").strip().rstrip("/")


def normalize_vn(text):
    """Bỏ dấu tiếng Việt & chuyển thường, khớp 100% normalizeVN() bên web/js/utils.js."""
    s = unicodedata.normalize("NFD", str(text or ""))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "D")
    return s.lower().strip()


def _web_member_key_from_desktop(rec):
    cccd = str(rec.get("cccd", "") or "").strip()
    if cccd:
        return cccd
    name_norm = normalize_vn(rec.get("ho_ten", ""))
    dob = str(rec.get("ngay_sinh_str", "") or format_date_display(rec.get("ngay_sinh"))).strip()
    return f"{name_norm}|{dob}"


def _web_member_key_from_cloud(c):
    cccd = str(c.get("cccd", "") or "").strip()
    if cccd:
        return cccd
    name_norm = normalize_vn(c.get("hoTen", ""))
    dob = str(c.get("ngaySinh", "") or "").strip()
    return f"{name_norm}|{dob}"


def _validate_passphrase(passphrase):
    s = str(passphrase or "")
    if len(s.strip()) < 6:
        raise ValueError("Mật khẩu khóa dữ liệu Cloud phải có ít nhất 6 ký tự.")
    return s


def _derive_aes_key(passphrase, salt_bytes, iterations=PBKDF2_ITERATIONS):
    kdf = PBKDF2HMAC(
        algorithm=hashes.SHA256(),
        length=32,
        salt=salt_bytes,
        iterations=int(iterations),
    )
    return kdf.derive(passphrase.encode("utf-8"))


# ============================================================================
# MÃ HÓA / GIẢI MÃ CHUẨN NK_AP1_ENCRYPTED_V1 (TƯƠNG THÍCH 100% web/js/crypto.js)
# ============================================================================
def encrypt_vault_payload(payload_dict, passphrase):
    valid_pass = _validate_passphrase(passphrase)
    salt = os.urandom(SALT_BYTES)
    iv = os.urandom(IV_BYTES)
    key = _derive_aes_key(valid_pass, salt, PBKDF2_ITERATIONS)

    plaintext = json.dumps(payload_dict, ensure_ascii=False).encode("utf-8")
    ciphertext = AESGCM(key).encrypt(iv, plaintext, None)

    citizens = payload_dict.get("citizens") if isinstance(payload_dict, dict) else None
    record_count = len(citizens) if isinstance(citizens, list) else 0
    exported_at = datetime.datetime.now(datetime.timezone.utc).isoformat().replace("+00:00", "Z")

    return {
        "format": ENVELOPE_FORMAT,
        "alg": "AES-256-GCM",
        "kdf": "PBKDF2-SHA256",
        "iterations": PBKDF2_ITERATIONS,
        "exportedAt": exported_at,
        "recordCount": record_count,
        "salt": base64.b64encode(salt).decode("ascii"),
        "iv": base64.b64encode(iv).decode("ascii"),
        "ciphertext": base64.b64encode(ciphertext).decode("ascii"),
    }


def decrypt_vault_payload(envelope_dict, passphrase):
    valid_pass = _validate_passphrase(passphrase)
    if not isinstance(envelope_dict, dict) or envelope_dict.get("format") != ENVELOPE_FORMAT:
        raise ValueError("Định dạng gói dữ liệu mã hóa không hợp lệ (cần NK_AP1_ENCRYPTED_V1).")
    if not envelope_dict.get("salt") or not envelope_dict.get("iv") or not envelope_dict.get("ciphertext"):
        raise ValueError("Gói dữ liệu mã hóa bị thiếu trường hoặc đã bị hỏng.")

    try:
        salt = base64.b64decode(envelope_dict["salt"])
        iv = base64.b64decode(envelope_dict["iv"])
        ciphertext = base64.b64decode(envelope_dict["ciphertext"])
        iterations = int(envelope_dict.get("iterations") or PBKDF2_ITERATIONS)
    except Exception as exc:
        raise ValueError("Dữ liệu mã hóa Base64 không hợp lệ.") from exc

    try:
        key = _derive_aes_key(valid_pass, salt, iterations)
        plaintext = AESGCM(key).decrypt(iv, ciphertext, None)
    except Exception as exc:
        raise ValueError("Sai mật khẩu khóa dữ liệu Cloud hoặc dữ liệu đã bị hỏng.") from exc

    try:
        return json.loads(plaintext.decode("utf-8"))
    except Exception as exc:
        raise ValueError("Không thể đọc nội dung JSON sau khi giải mã.") from exc


# ============================================================================
# SUPABASE AUTH & POSTGREST API
# ============================================================================
def _log_audit(session, action, details=None, supabase_url=DEFAULT_SUPABASE_URL, anon_key=DEFAULT_SUPABASE_ANON_KEY):
    url = _normalize_url(supabase_url)
    if not session or not session.get("access_token"):
        return
    try:
        requests.post(
            f"{url}/rest/v1/audit_logs",
            headers={
                "apikey": anon_key,
                "Authorization": f"Bearer {session['access_token']}",
                "Content-Type": "application/json",
                "Prefer": "return=minimal",
            },
            json={
                "user_id": session["user"]["id"],
                "user_name": session["user"]["name"],
                "action": action,
                "details": details or {},
            },
            timeout=10,
        )
    except Exception:
        pass


def sign_in_supabase(email, password, supabase_url=DEFAULT_SUPABASE_URL, anon_key=DEFAULT_SUPABASE_ANON_KEY):
    url = _normalize_url(supabase_url)
    email = str(email or "").strip()
    password = str(password or "")
    if not email or not password:
        raise ValueError("Vui lòng nhập đầy đủ Email và Mật khẩu tài khoản Cloud.")

    resp = requests.post(
        f"{url}/auth/v1/token?grant_type=password",
        headers={"apikey": anon_key, "Content-Type": "application/json"},
        json={"email": email, "password": password},
        timeout=20,
    )
    data = resp.json() if resp.content else {}
    if not resp.ok or not data.get("access_token"):
        msg = data.get("error_description") or data.get("msg") or "Sai email hoặc mật khẩu đăng nhập Cloud."
        raise ValueError(msg)

    access_token = data["access_token"]
    auth_user = data.get("user") or {}
    uid = auth_user.get("id")
    if not uid:
        raise ValueError("Không nhận được mã tài khoản từ máy chủ Supabase.")

    prof_resp = requests.get(
        f"{url}/rest/v1/profiles",
        params={"id": f"eq.{uid}", "select": "*"},
        headers={"apikey": anon_key, "Authorization": f"Bearer {access_token}"},
        timeout=15,
    )
    profiles = prof_resp.json() if prof_resp.ok and prof_resp.content else []
    profile = profiles[0] if isinstance(profiles, list) and profiles else None
    if not profile:
        raise ValueError("Tài khoản chưa được cấp hồ sơ phân quyền trong bảng profiles.")
    if profile.get("is_active") is False:
        raise ValueError("Tài khoản đã bị Quản trị viên tạm khóa.")

    return {
        "access_token": access_token,
        "refresh_token": data.get("refresh_token", ""),
        "supabase_url": url,
        "anon_key": anon_key,
        "user": {
            "id": uid,
            "email": auth_user.get("email") or profile.get("email") or email,
            "name": profile.get("full_name") or email,
            "role": profile.get("role") or "ctv",
            "scope_hamlet": profile.get("scope_hamlet") or None,
        },
    }


def refresh_supabase_session(refresh_token, supabase_url=DEFAULT_SUPABASE_URL, anon_key=DEFAULT_SUPABASE_ANON_KEY):
    """Làm mới access_token từ refresh_token đã lưu (không lưu mật khẩu)."""
    url = _normalize_url(supabase_url)
    rt = str(refresh_token or "").strip()
    if not rt:
        raise ValueError("Phiên đăng nhập Cloud đã hết hạn, vui lòng đăng nhập lại.")

    resp = requests.post(
        f"{url}/auth/v1/token?grant_type=refresh_token",
        headers={"apikey": anon_key, "Content-Type": "application/json"},
        json={"refresh_token": rt},
        timeout=20,
    )
    data = resp.json() if resp.content else {}
    if not resp.ok or not data.get("access_token"):
        raise ValueError("Phiên đăng nhập Cloud đã hết hạn, vui lòng đăng nhập lại.")

    access_token = data["access_token"]
    auth_user = data.get("user") or {}
    uid = auth_user.get("id")
    if not uid:
        raise ValueError("Không nhận được mã tài khoản khi làm mới phiên Cloud.")

    prof_resp = requests.get(
        f"{url}/rest/v1/profiles",
        params={"id": f"eq.{uid}", "select": "*"},
        headers={"apikey": anon_key, "Authorization": f"Bearer {access_token}"},
        timeout=15,
    )
    profiles = prof_resp.json() if prof_resp.ok and prof_resp.content else []
    profile = profiles[0] if isinstance(profiles, list) and profiles else None
    if not profile or profile.get("is_active") is False:
        raise ValueError("Tài khoản không còn quyền truy cập Cloud.")

    return {
        "access_token": access_token,
        "refresh_token": data.get("refresh_token") or rt,
        "supabase_url": url,
        "anon_key": anon_key,
        "user": {
            "id": uid,
            "email": auth_user.get("email") or profile.get("email") or "",
            "name": profile.get("full_name") or auth_user.get("email") or "",
            "role": profile.get("role") or "ctv",
            "scope_hamlet": profile.get("scope_hamlet") or None,
        },
    }


def save_desktop_cloud_session(session, remember_days=10):
    """Lưu refresh_token & email vào config.json (tuyệt đối KHÔNG lưu mật khẩu hay khóa AES)."""
    cfg = load_config()
    if session and session.get("refresh_token"):
        cfg["last_cloud_email"] = session.get("user", {}).get("email", "")
        cfg["cloud_refresh_token"] = session["refresh_token"]
        cfg["cloud_remember_until"] = int(time.time()) + int(remember_days * 24 * 60 * 60)
    else:
        cfg.pop("cloud_refresh_token", None)
        cfg.pop("cloud_remember_until", None)
    save_config(cfg)


def restore_desktop_cloud_session(supabase_url=DEFAULT_SUPABASE_URL, anon_key=DEFAULT_SUPABASE_ANON_KEY):
    """Khôi phục phiên đăng nhập Cloud 10 ngày khi mở lại phần mềm máy tính."""
    cfg = load_config()
    rt = str(cfg.get("cloud_refresh_token") or "").strip()
    until = int(cfg.get("cloud_remember_until") or 0)
    if not rt or until <= int(time.time()):
        return None
    try:
        session = refresh_supabase_session(rt, supabase_url=supabase_url, anon_key=anon_key)
        # Cập nhật refresh_token mới (Supabase xoay vòng refresh_token), giữ nguyên hạn nhớ ban đầu
        cfg["cloud_refresh_token"] = session["refresh_token"]
        cfg["last_cloud_email"] = session["user"]["email"]
        save_config(cfg)
        return session
    except ValueError:
        save_desktop_cloud_session(None)
        return None
    except Exception:
        # Lỗi mạng tạm thời -> không xóa token
        return None


def fetch_cloud_vault_meta(session, scope_key="ALL_AP1"):
    url = _normalize_url(session.get("supabase_url") or DEFAULT_SUPABASE_URL)
    anon_key = session.get("anon_key") or DEFAULT_SUPABASE_ANON_KEY
    target_scope = session["user"].get("scope_hamlet") or scope_key or "ALL_AP1"

    resp = requests.get(
        f"{url}/rest/v1/encrypted_vaults",
        params={
            "scope_key": f"eq.{target_scope}",
            "is_deleted": "eq.false",
            "select": "scope_key,record_count,updated_at,updated_by_name",
        },
        headers={"apikey": anon_key, "Authorization": f"Bearer {session['access_token']}"},
        timeout=15,
    )
    if not resp.ok:
        return {"exists": False, "scope_key": target_scope}
    rows = resp.json() if resp.content else []
    if not isinstance(rows, list) or not rows:
        return {"exists": False, "scope_key": target_scope}
    row = rows[0]
    return {
        "exists": True,
        "scope_key": row.get("scope_key") or target_scope,
        "record_count": int(row.get("record_count") or 0),
        "updated_at": row.get("updated_at") or "",
        "updated_by_name": row.get("updated_by_name") or "",
    }


def pull_encrypted_vault(session, passphrase, scope_key="ALL_AP1"):
    url = _normalize_url(session.get("supabase_url") or DEFAULT_SUPABASE_URL)
    anon_key = session.get("anon_key") or DEFAULT_SUPABASE_ANON_KEY
    target_scope = session["user"].get("scope_hamlet") or scope_key or "ALL_AP1"

    resp = requests.get(
        f"{url}/rest/v1/encrypted_vaults",
        params={
            "scope_key": f"eq.{target_scope}",
            "is_deleted": "eq.false",
            "select": "*",
        },
        headers={"apikey": anon_key, "Authorization": f"Bearer {session['access_token']}"},
        timeout=30,
    )
    if not resp.ok:
        err = resp.json() if resp.content else {}
        raise ValueError(err.get("message") or "Không thể tải dữ liệu từ Cloud.")

    rows = resp.json() if resp.content else []
    if not isinstance(rows, list) or not rows:
        raise ValueError(f"Chưa có dữ liệu mã hóa trên Cloud cho khu vực '{target_scope}'.")

    row = rows[0]
    payload = decrypt_vault_payload(row.get("envelope_json"), passphrase)
    _log_audit(
        session,
        "SYNC_PULL_DESKTOP",
        {"scopeKey": target_scope, "recordCount": row.get("record_count", 0)},
        supabase_url=url,
        anon_key=anon_key,
    )
    return {
        "payload": payload,
        "scope_key": target_scope,
        "updated_at": row.get("updated_at") or "",
        "updated_by_name": row.get("updated_by_name") or "",
        "record_count": int(row.get("record_count") or 0),
    }


def push_encrypted_vault(session, passphrase, payload, scope_key="ALL_AP1"):
    url = _normalize_url(session.get("supabase_url") or DEFAULT_SUPABASE_URL)
    anon_key = session.get("anon_key") or DEFAULT_SUPABASE_ANON_KEY
    target_scope = session["user"].get("scope_hamlet") or scope_key or "ALL_AP1"

    envelope = encrypt_vault_payload(payload, passphrase)
    now_iso = datetime.datetime.now(datetime.timezone.utc).isoformat().replace("+00:00", "Z")

    resp = requests.post(
        f"{url}/rest/v1/encrypted_vaults",
        params={"on_conflict": "scope_key"},
        headers={
            "apikey": anon_key,
            "Authorization": f"Bearer {session['access_token']}",
            "Content-Type": "application/json",
            "Prefer": "resolution=merge-duplicates,return=representation",
        },
        json={
            "scope_key": target_scope,
            "format": envelope["format"],
            "envelope_json": envelope,
            "record_count": envelope["recordCount"],
            "updated_by": session["user"]["id"],
            "updated_by_name": session["user"]["name"],
            "updated_at": now_iso,
            "is_deleted": False,
        },
        timeout=45,
    )
    if not resp.ok:
        err = resp.json() if resp.content else {}
        raise ValueError(err.get("message") or "Không có quyền đẩy dữ liệu lên Cloud hoặc lỗi kết nối.")

    _log_audit(
        session,
        "SYNC_PUSH_DESKTOP",
        {"scopeKey": target_scope, "recordCount": envelope["recordCount"]},
        supabase_url=url,
        anon_key=anon_key,
    )
    return {
        "scope_key": target_scope,
        "record_count": envelope["recordCount"],
        "updated_at": now_iso,
    }


# ============================================================================
# ÁNH XẠ DỮ LIỆU 2 CHIỀU: CLOUD (WEB PWA) <-> DESKTOP (EXCEL + _phieu_thu_tin.json)
# ============================================================================
def _build_field_key_to_col_title():
    mapping = {}
    for field_list in hfe.SECTION_FIELDS.values():
        for fk, _label, col_title in field_list:
            mapping[fk] = col_title
    return mapping


def _normalize_cccd_key(cccd):
    return re.sub(r"\s+", "", str(cccd or "")).strip()


def _normalize_dob_key(dob_str):
    s = str(dob_str or "").strip()
    if not s:
        return ""
    m = re.match(r"^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$", s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 1900 if y >= 30 else 2000
        return f"{d:02d}/{mo:02d}/{y:04d}"
    m = re.match(r"^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return f"{d:02d}/{mo:02d}/{y:04d}"
    return s


def _build_desktop_lookup(records):
    by_cccd = {}
    by_name_dob = {}
    by_desktop_key = {}
    for rec in records:
        cccd = _normalize_cccd_key(rec.get("cccd", ""))
        if cccd:
            by_cccd[cccd] = rec
        name_norm = normalize_vn(rec.get("ho_ten", ""))
        dob_str = _normalize_dob_key(rec.get("ngay_sinh_str", "") or format_date_display(rec.get("ngay_sinh")))
        if name_norm:
            by_name_dob[f"{name_norm}|{dob_str}"] = rec
        by_desktop_key[hfe.member_key(rec)] = rec
    return by_cccd, by_name_dob, by_desktop_key


def _match_record_by_web_key(web_key, by_cccd, by_name_dob, by_desktop_key):
    wk = str(web_key or "").strip()
    if not wk:
        return None
    wk_cccd = _normalize_cccd_key(wk)
    if wk_cccd in by_cccd:
        return by_cccd[wk_cccd]
    if wk in by_name_dob:
        return by_name_dob[wk]
    if wk in by_desktop_key:
        return by_desktop_key[wk]
    if "|" in wk:
        parts = wk.split("|", 1)
        alt = f"{normalize_vn(parts[0])}|{_normalize_dob_key(parts[1])}"
        if alt in by_name_dob:
            return by_name_dob[alt]
    return None


def _match_record_by_citizen(c, by_cccd, by_name_dob):
    cccd = _normalize_cccd_key(c.get("cccd", ""))
    if cccd and cccd in by_cccd:
        return by_cccd[cccd]
    name_norm = normalize_vn(c.get("hoTen", ""))
    dob = _normalize_dob_key(c.get("ngaySinh", ""))
    if name_norm:
        rec = by_name_dob.get(f"{name_norm}|{dob}")
        if rec:
            return rec
    return None


def _clear_marks_cache():
    try:
        hfe._MARKS_JSON_CACHE["path"] = None
        hfe._MARKS_JSON_CACHE["mtime"] = None
        hfe._MARKS_JSON_CACHE["data"] = None
    except Exception:
        pass


def apply_cloud_payload_to_desktop(manager, payload, progress_cb=None):
    """
    Áp dụng gói dữ liệu giải mã từ Cloud vào file Excel gốc & file _phieu_thu_tin.json của bản Desktop:
    1. Tạo bản sao lưu trước khi ghi.
    2. Cập nhật marksStore (Ô 1–8 và chi tiết từng ô) vào _phieu_thu_tin.json (giữ các tháng cũ không có trên Cloud).
    3. Cập nhật thông tin nhân khẩu đã sửa + các cột phụ + thêm nhân khẩu mới trong 1 lần mở/lưu workbook duy nhất.
    """
    if not manager or not manager.excel_path:
        raise ValueError("Chưa mở file Excel trên phần mềm máy tính. Hãy chọn file Excel trước khi đồng bộ.")

    def _report(msg):
        if callable(progress_cb):
            try:
                progress_cb(msg)
            except Exception:
                pass

    _report("3/3 Đang sao lưu file Excel gốc...")
    manager.flush_pending_writes()
    manager.check_file_writable()
    backup_path = manager.create_backup()
    manager._backup_created_session = True

    citizens = payload.get("citizens") if isinstance(payload, dict) else []
    if not isinstance(citizens, list):
        citizens = []
    marks_store = payload.get("marksStore") if isinstance(payload, dict) else {}
    if not isinstance(marks_store, dict):
        marks_store = {}

    field_key_to_title = _build_field_key_to_col_title()
    by_cccd, by_name_dob, by_desktop_key = _build_desktop_lookup(manager.records)

    # 1. Đồng bộ marksStore -> _phieu_thu_tin.json & gom cập nhật cột phụ Excel theo row_idx
    marks_path = hfe.marks_file_path(manager.excel_path)
    all_marks = {}
    if os.path.exists(marks_path):
        try:
            with open(marks_path, "r", encoding="utf-8") as f:
                loaded = json.load(f)
                if isinstance(loaded, dict):
                    all_marks = loaded
        except Exception:
            all_marks = {}

    synced_marks_count = 0
    synced_fields_count = 0
    extra_col_updates_by_row = {}  # row_idx -> {col_title: val_str}
    needed_extra_titles = set()

    raw_marks = marks_store.get("marks")
    if isinstance(raw_marks, dict):
        for mk, bucket in raw_marks.items():
            if not isinstance(bucket, dict):
                continue
            target_month = {}
            for web_k, sec_list in bucket.items():
                if not isinstance(sec_list, list):
                    continue
                nums = sorted({int(x) for x in sec_list if str(x).isdigit() and 1 <= int(x) <= 8})
                matched_rec = _match_record_by_web_key(web_k, by_cccd, by_name_dob, by_desktop_key)
                dk = hfe.member_key(matched_rec) if matched_rec else str(web_k)
                if nums:
                    target_month[dk] = nums
                    synced_marks_count += 1
            if target_month:
                all_marks[mk] = target_month
            else:
                all_marks.pop(mk, None)

    # Thu thập tập khóa có Ô 2 hoặc chi tiết chết trên Cloud
    cloud_deceased_keys = set()
    if isinstance(raw_marks, dict):
        for mk, bucket in raw_marks.items():
            if isinstance(bucket, dict):
                for web_k, sec_list in bucket.items():
                    if isinstance(sec_list, list) and 2 in [int(x) for x in sec_list if str(x).isdigit()]:
                        mr = _match_record_by_web_key(web_k, by_cccd, by_name_dob, by_desktop_key)
                        cloud_deceased_keys.add(hfe.member_key(mr) if mr else str(web_k))

    raw_fields = marks_store.get("fields")
    if isinstance(raw_fields, dict):
        for mk in sorted(raw_fields.keys()):
            bucket = raw_fields.get(mk)
            if not isinstance(bucket, dict):
                continue
            fk_month = f"{mk}_fields" if not str(mk).endswith("_fields") else str(mk)
            target_fmonth = dict(all_marks.get(fk_month, {})) if isinstance(all_marks.get(fk_month), dict) else {}
            for web_k, fobj in bucket.items():
                if not isinstance(fobj, dict):
                    continue
                matched_rec = _match_record_by_web_key(web_k, by_cccd, by_name_dob, by_desktop_key)
                dk = hfe.member_key(matched_rec) if matched_rec else str(web_k)
                curr_f = dict(target_fmonth.get(dk, {})) if isinstance(target_fmonth.get(dk), dict) else {}
                for fk, fv in fobj.items():
                    val = str(fv or "").strip()
                    if val:
                        curr_f[fk] = val
                        if fk in ("ngay_chet", "ghi_chu_chet"):
                            cloud_deceased_keys.add(dk)
                    else:
                        curr_f.pop(fk, None)
                    col_title = field_key_to_title.get(fk)
                    if matched_rec and col_title and val:
                        needed_extra_titles.add(col_title)
                        extra_col_updates_by_row.setdefault(matched_rec["row_idx"], {})[col_title] = val
                if curr_f:
                    target_fmonth[dk] = curr_f
                    synced_fields_count += 1
                else:
                    target_fmonth.pop(dk, None)
            if target_fmonth:
                all_marks[fk_month] = target_fmonth
            else:
                all_marks.pop(fk_month, None)

    with open(marks_path, "w", encoding="utf-8") as f:
        json.dump(all_marks, f, ensure_ascii=False, indent=1)
    _clear_marks_cache()

    # 2. Đảm bảo các cột phụ (vd: Ngày chết, Ghi chú chết, BPTT...) tồn tại trong Excel
    missing_titles = [t for t in sorted(needed_extra_titles) if not manager.find_extra_col_key(t)]
    if missing_titles:
        manager.ensure_columns(missing_titles)
        by_cccd, by_name_dob, by_desktop_key = _build_desktop_lookup(manager.records)

    # 3. Chuẩn bị danh sách ô cần cập nhật & nhân khẩu mới cần thêm
    updated_citizens = 0
    new_citizens = []
    has_qh = bool(getattr(manager, "has_quan_he", True))
    key_to_col_idx = {cd["key"]: cd["col_idx"] for cd in manager.column_defs}

    cell_updates = {}  # (row_idx, col_idx) -> (val, num_fmt)

    def _stage_cell(row_idx, col_idx, new_val, current_val, num_fmt=None):
        if not col_idx:
            return False
        new_s = str(new_val or "").strip() if not isinstance(new_val, datetime.datetime) else format_date_display(new_val)
        cur_s = str(current_val or "").strip()
        if new_s == cur_s:
            return False
        cell_updates[(row_idx, col_idx)] = (new_val if isinstance(new_val, datetime.datetime) else new_s, num_fmt)
        return True

    for c in citizens:
        if not isinstance(c, dict):
            continue
        matched = _match_record_by_citizen(c, by_cccd, by_name_dob)
        if not matched:
            new_citizens.append(c)
            continue

        r_idx = matched["row_idx"]
        row_changed = False

        ho_ten = str(c.get("hoTen", "") or "").strip().upper()
        quan_he = str(c.get("quanHe", "") or "").strip()
        ngay_sinh_str = str(c.get("ngaySinh", "") or "").strip()
        gioi_tinh = str(c.get("gioiTinh", "") or "").strip()
        cccd = str(c.get("cccd", "") or "").strip()
        ngay_cap_str = str(c.get("ngayCap", "") or "").strip()
        dia_chi = str(c.get("diaChi", "") or "").strip()
        ap = str(c.get("ap", "") or "").strip()
        loai_cu_tru = str(c.get("loaiCuTru") or c.get("ghiChu") or "").strip()
        sdt = str(c.get("sdt", "") or "").strip()
        col_l = str(c.get("colL", "") or "").strip()
        ghi_chu_khac = str(c.get("ghiChuKhac", "") or "").strip()
        ghi_chu_extra = str(c.get("ghiChuExtra", "") or "").strip()

        if has_qh:
            if ho_ten:
                row_changed |= _stage_cell(r_idx, 2, ho_ten, matched.get("ho_ten"))
            row_changed |= _stage_cell(r_idx, 3, quan_he, matched.get("quan_he"))
            if ngay_sinh_str and ngay_sinh_str != str(matched.get("ngay_sinh_str", "")).strip():
                ns_dt = parse_date_input(ngay_sinh_str)
                row_changed |= _stage_cell(r_idx, 4, ns_dt, matched.get("ngay_sinh_str"), "DD/MM/YYYY" if isinstance(ns_dt, datetime.datetime) else "@")
            row_changed |= _stage_cell(r_idx, 5, gioi_tinh, matched.get("gioi_tinh"))
            row_changed |= _stage_cell(r_idx, 6, cccd, matched.get("cccd"), "@")
            if ngay_cap_str and ngay_cap_str != str(matched.get("ngay_cap_str", "")).strip():
                nc_dt = parse_date_input(ngay_cap_str)
                row_changed |= _stage_cell(r_idx, 7, nc_dt, matched.get("ngay_cap_str"), "DD/MM/YYYY" if isinstance(nc_dt, datetime.datetime) else "@")
            row_changed |= _stage_cell(r_idx, 8, dia_chi, matched.get("dia_chi"))
            row_changed |= _stage_cell(r_idx, 9, ap, matched.get("ap"))
            row_changed |= _stage_cell(r_idx, 10, loai_cu_tru, matched.get("ghi_chu"))
            row_changed |= _stage_cell(r_idx, 11, sdt, matched.get("sdt"), "@")
            row_changed |= _stage_cell(r_idx, 12, col_l, matched.get("col_l"))
            row_changed |= _stage_cell(r_idx, 13, ghi_chu_khac, matched.get("ghi_chu_khac"))
            row_changed |= _stage_cell(r_idx, 14, ghi_chu_extra, matched.get("ghi_chu_extra"))
        else:
            if ho_ten:
                row_changed |= _stage_cell(r_idx, 2, ho_ten, matched.get("ho_ten"))
            if ngay_sinh_str and ngay_sinh_str != str(matched.get("ngay_sinh_str", "")).strip():
                ns_dt = parse_date_input(ngay_sinh_str)
                row_changed |= _stage_cell(r_idx, 3, ns_dt, matched.get("ngay_sinh_str"), "DD/MM/YYYY" if isinstance(ns_dt, datetime.datetime) else "@")
            row_changed |= _stage_cell(r_idx, 4, gioi_tinh, matched.get("gioi_tinh"))
            row_changed |= _stage_cell(r_idx, 5, cccd, matched.get("cccd"), "@")
            if ngay_cap_str and ngay_cap_str != str(matched.get("ngay_cap_str", "")).strip():
                nc_dt = parse_date_input(ngay_cap_str)
                row_changed |= _stage_cell(r_idx, 6, nc_dt, matched.get("ngay_cap_str"), "DD/MM/YYYY" if isinstance(nc_dt, datetime.datetime) else "@")
            row_changed |= _stage_cell(r_idx, 7, dia_chi, matched.get("dia_chi"))
            row_changed |= _stage_cell(r_idx, 8, ap, matched.get("ap"))
            row_changed |= _stage_cell(r_idx, 9, loai_cu_tru, matched.get("ghi_chu"))
            row_changed |= _stage_cell(r_idx, 10, sdt, matched.get("sdt"), "@")
            row_changed |= _stage_cell(r_idx, 11, ghi_chu_khac, matched.get("ghi_chu_khac"))
            row_changed |= _stage_cell(r_idx, 12, col_l, matched.get("col_l"))

        # Các cột phụ đặc trưng (Mã hộ, CTV_YT, BHYT, Dân tộc, TĐVH)
        col_values_cur = matched.get("col_values", {}) or {}
        extra_pairs = [
            (getattr(manager, "ma_ho_col_key", None), c.get("maHo"), "@"),
            (getattr(manager, "ctv_yt_col_key", None), c.get("ctvYt"), "@"),
            (manager.find_col_key("bhyt"), c.get("bhyt"), "@"),
            (manager.find_col_key("dân tộc", "dan toc"), c.get("danToc"), "@"),
            (manager.find_col_key("trình độ", "văn hóa"), c.get("tdvh"), "@"),
        ]
        for ck, new_v, nfmt in extra_pairs:
            if ck and new_v is not None and str(new_v).strip() != "":
                c_idx = key_to_col_idx.get(ck)
                row_changed |= _stage_cell(r_idx, c_idx, str(new_v).strip(), col_values_cur.get(ck, ""), nfmt)

        # Đồng bộ ngược trạng thái xóa chết (nếu Cloud ghi rõ isChet=False & không còn Ô 2 / ngayChet / ghiChuChet)
        dk_match = hfe.member_key(matched)
        k_nc_m = manager.find_extra_col_key("Ngày chết")
        k_gc_m = manager.find_extra_col_key("Ghi chú chết")
        if (
            c.get("isChet") is False
            and dk_match not in cloud_deceased_keys
            and str(c.get("ngayChet", "") or "").strip() == ""
            and str(c.get("ghiChuChet", "") or "").strip() == ""
        ):
            if k_nc_m and str(col_values_cur.get(k_nc_m, "") or "").strip():
                row_changed |= _stage_cell(r_idx, key_to_col_idx.get(k_nc_m), "", col_values_cur.get(k_nc_m, ""), "@")
            if k_gc_m and str(col_values_cur.get(k_gc_m, "") or "").strip():
                row_changed |= _stage_cell(r_idx, key_to_col_idx.get(k_gc_m), "", col_values_cur.get(k_gc_m, ""), "@")
            # Xóa Ô 2 khỏi all_marks nếu trước đó còn sót ở JSON
            for jk in list(all_marks.keys()):
                if not isinstance(all_marks[jk], dict) or dk_match not in all_marks[jk]:
                    continue
                if jk.endswith("_fields") and isinstance(all_marks[jk][dk_match], dict):
                    all_marks[jk][dk_match].pop("ngay_chet", None)
                    all_marks[jk][dk_match].pop("ghi_chu_chet", None)
                    if not all_marks[jk][dk_match]:
                        all_marks[jk].pop(dk_match, None)
                elif not jk.endswith("_fields") and isinstance(all_marks[jk][dk_match], list) and 2 in all_marks[jk][dk_match]:
                    nl = [x for x in all_marks[jk][dk_match] if x != 2]
                    if nl:
                        all_marks[jk][dk_match] = nl
                    else:
                        all_marks[jk].pop(dk_match, None)
        else:
            if c.get("ngayChet") and k_nc_m:
                row_changed |= _stage_cell(r_idx, key_to_col_idx.get(k_nc_m), str(c.get("ngayChet")).strip(), col_values_cur.get(k_nc_m, ""), "@")
            if c.get("ghiChuChet") and k_gc_m:
                row_changed |= _stage_cell(r_idx, key_to_col_idx.get(k_gc_m), str(c.get("ghiChuChet")).strip(), col_values_cur.get(k_gc_m, ""), "@")

        # Các cột phụ khác từ c.colValues (giữ nguyên cột không rỗng bên Cloud)
        std_limit = 14 if has_qh else 12
        cloud_cv = c.get("colValues")
        if isinstance(cloud_cv, dict):
            for ck, fv in cloud_cv.items():
                c_idx = key_to_col_idx.get(ck)
                if not c_idx or c_idx <= std_limit:
                    continue
                val_s = str(fv or "").strip()
                if val_s:
                    row_changed |= _stage_cell(r_idx, c_idx, val_s, col_values_cur.get(ck, ""), "@")

        if row_changed:
            updated_citizens += 1

    # Áp dụng các cột phụ từ marksStore.fields (ưu tiên cao nhất để đảm bảo Ngày chết, Ghi chú chết, BPTT...)
    rec_by_row = {r["row_idx"]: r for r in manager.records}
    for r_idx, title_map in extra_col_updates_by_row.items():
        rec = rec_by_row.get(r_idx)
        cur_cv = rec.get("col_values", {}) if rec else {}
        for title, val_s in title_map.items():
            ck = manager.find_extra_col_key(title)
            c_idx = key_to_col_idx.get(ck) if ck else None
            if c_idx:
                _stage_cell(r_idx, c_idx, val_s, cur_cv.get(ck, ""), "@")

    # Ghi lại JSON sau khi đồng bộ (bao gồm cả trường hợp xóa Ô 2 khi Cloud đánh dấu isChet=False)
    with open(marks_path, "w", encoding="utf-8") as f:
        json.dump(all_marks, f, ensure_ascii=False, indent=1)
    _clear_marks_cache()

    # 4. Ghi workbook 1 lần duy nhất cho cả cập nhật ô lẫn thêm nhân khẩu mới (tránh mở/lưu file Excel N lần)
    added_citizens = 0
    valid_new = [c for c in new_citizens if str(c.get("hoTen", "") or "").strip()]
    if cell_updates or valid_new:
        _report(f"3/3 Đang ghi {len(cell_updates)} ô & {len(valid_new)} nhân khẩu mới vào Excel...")
        wb = openpyxl.load_workbook(manager.excel_path)
        ws = wb[manager.sheet_name] if manager.sheet_name in wb.sheetnames else wb.active
        for (r_i, c_i), (val, num_fmt) in cell_updates.items():
            cell = ws.cell(row=r_i, column=c_i, value=val)
            if num_fmt:
                cell.number_format = num_fmt

        if valid_new:
            std_limit = 14 if has_qh else 12
            tdvh_k = manager.find_col_key("trình độ", "văn hóa")
            ma_ho_k = getattr(manager, "ma_ho_col_key", None)
            ctv_k = getattr(manager, "ctv_yt_col_key", None)
            bhyt_k = manager.find_col_key("bhyt")
            nc_k = manager.find_extra_col_key("Ngày chết")
            gc_k = manager.find_extra_col_key("Ghi chú chết")
            next_row = max(ws.max_row + 1, manager.data_start_row)

            for c in valid_new:
                ho_ten = str(c.get("hoTen", "") or "").strip().upper()
                ns_val = parse_date_input(str(c.get("ngaySinh", "") or ""))
                nc_val = parse_date_input(str(c.get("ngayCap", "") or ""))
                loai_cu_tru = str(c.get("loaiCuTru") or c.get("ghiChu") or "Thường trú")
                cccd_s = str(c.get("cccd", "") or "").strip()
                sdt_s = str(c.get("sdt", "") or "").strip()

                if has_qh:
                    ws.cell(row=next_row, column=1, value=0)
                    ws.cell(row=next_row, column=2, value=ho_ten)
                    ws.cell(row=next_row, column=3, value=str(c.get("quanHe", "") or "").strip())
                    c_ns = ws.cell(row=next_row, column=4, value=ns_val)
                    if isinstance(ns_val, datetime.datetime):
                        c_ns.number_format = "DD/MM/YYYY"
                    ws.cell(row=next_row, column=5, value=str(c.get("gioiTinh", "") or "").strip())
                    c_id = ws.cell(row=next_row, column=6, value=cccd_s)
                    c_id.number_format = "@"
                    c_nc = ws.cell(row=next_row, column=7, value=nc_val)
                    if isinstance(nc_val, datetime.datetime):
                        c_nc.number_format = "DD/MM/YYYY"
                    ws.cell(row=next_row, column=8, value=str(c.get("diaChi", "") or "").strip())
                    ws.cell(row=next_row, column=9, value=str(c.get("ap", "") or "").strip())
                    ws.cell(row=next_row, column=10, value=loai_cu_tru)
                    c_sd = ws.cell(row=next_row, column=11, value=sdt_s)
                    c_sd.number_format = "@"
                    ws.cell(row=next_row, column=12, value=str(c.get("colL", "") or "").strip())
                    ws.cell(row=next_row, column=13, value=str(c.get("ghiChuKhac", "") or "").strip())
                    ws.cell(row=next_row, column=14, value=str(c.get("ghiChuExtra", "") or "").strip())
                else:
                    ws.cell(row=next_row, column=1, value=0)
                    ws.cell(row=next_row, column=2, value=ho_ten)
                    c_ns = ws.cell(row=next_row, column=3, value=ns_val)
                    if isinstance(ns_val, datetime.datetime):
                        c_ns.number_format = "DD/MM/YYYY"
                    ws.cell(row=next_row, column=4, value=str(c.get("gioiTinh", "") or "").strip())
                    c_id = ws.cell(row=next_row, column=5, value=cccd_s)
                    c_id.number_format = "@"
                    c_nc = ws.cell(row=next_row, column=6, value=nc_val)
                    if isinstance(nc_val, datetime.datetime):
                        c_nc.number_format = "DD/MM/YYYY"
                    ws.cell(row=next_row, column=7, value=str(c.get("diaChi", "") or "").strip())
                    ws.cell(row=next_row, column=8, value=str(c.get("ap", "") or "").strip())
                    ws.cell(row=next_row, column=9, value=loai_cu_tru)
                    c_sd = ws.cell(row=next_row, column=10, value=sdt_s)
                    c_sd.number_format = "@"
                    ws.cell(row=next_row, column=11, value=str(c.get("ghiChuKhac", "") or "").strip())
                    ws.cell(row=next_row, column=12, value=str(c.get("colL", "") or "").strip())

                cv = dict(c.get("colValues") or {}) if isinstance(c.get("colValues"), dict) else {}
                if ma_ho_k and c.get("maHo"):
                    cv[ma_ho_k] = str(c.get("maHo")).strip()
                if ctv_k and c.get("ctvYt"):
                    cv[ctv_k] = str(c.get("ctvYt")).strip()
                if bhyt_k and c.get("bhyt"):
                    cv[bhyt_k] = str(c.get("bhyt")).strip()
                if nc_k and c.get("ngayChet"):
                    cv[nc_k] = str(c.get("ngayChet")).strip()
                if gc_k and c.get("ghiChuChet"):
                    cv[gc_k] = str(c.get("ghiChuChet")).strip()

                for cdef in manager.column_defs:
                    c_i = cdef["col_idx"]
                    k = cdef["key"]
                    if c_i <= std_limit:
                        continue
                    v = str(cv.get(k, "") or "").strip()
                    if k == tdvh_k and not v:
                        v = calculate_tdvh(ns_val, str(c.get("ngaySinh", "") or ""))
                    if v:
                        ec = ws.cell(row=next_row, column=c_i, value=v)
                        ec.number_format = "@"
                next_row += 1
                added_citizens += 1

            # Đánh lại STT 1 lần duy nhất
            stt_counter = 1
            for r in range(manager.data_start_row, ws.max_row + 1):
                v2 = ws.cell(row=r, column=2).value
                if v2 is not None and str(v2).strip() != "":
                    ws.cell(row=r, column=1, value=stt_counter)
                    stt_counter += 1

        try:
            wb.save(manager.excel_path)
            wb.close()
        except PermissionError as exc:
            wb.close()
            raise FileLockedError("File Excel đang mở. Vui lòng đóng Excel trước khi đồng bộ!") from exc

    # 5. Nạp lại dữ liệu Excel mới nhất
    _report("3/3 Đang nạp lại bảng dữ liệu...")
    manager.load_data()
    _clear_marks_cache()

    return {
        "updated_citizens": updated_citizens,
        "added_citizens": added_citizens,
        "synced_marks": synced_marks_count,
        "synced_fields": synced_fields_count,
        "cell_updates": len(cell_updates),
        "backup_path": backup_path,
        "cloud_total": len(citizens),
        "desktop_total": len(manager.records),
    }


def export_desktop_to_cloud_payload(manager, existing_cloud_payload=None):
    """
    Chuyển dữ liệu từ Desktop (Excel + _phieu_thu_tin.json) sang payload chuẩn Web PWA.
    Bảo toàn Lịch họp (meetings) và reportHeader từ existing_cloud_payload nếu có.
    """
    if not manager:
        raise ValueError("Chưa nạp file Excel trên máy tính.")

    key_bhyt = manager.find_col_key("bhyt")
    key_dantoc = manager.find_col_key("dân tộc", "dan toc")
    key_tdvh = manager.find_col_key("trình độ", "văn hóa")
    key_honnhan = manager.find_col_key("hôn nhân", "hon nhan")
    key_ctv = getattr(manager, "ctv_yt_col_key", None) or manager.find_col_key("ctv_yt", "ctv yt", "cộng tác viên")
    key_ma_ho = getattr(manager, "ma_ho_col_key", None)
    key_ngay_chet = manager.find_extra_col_key("Ngày chết")
    key_ghi_chu_chet = manager.find_extra_col_key("Ghi chú chết")

    citizens = []
    desktop_key_to_web_key = {}
    excel_deceased_seed = []  # (web_key, ngay_chet, ghi_chu_chet)

    for idx, rec in enumerate(manager.records, start=1):
        cv = rec.get("col_values", {}) or {}
        clean_cv = {str(k): str(v or "") for k, v in cv.items()}
        ngay_sinh_str = str(rec.get("ngay_sinh_str", "") or format_date_display(rec.get("ngay_sinh"))).strip()
        ngay_cap_str = str(rec.get("ngay_cap_str", "") or format_date_display(rec.get("ngay_cap"))).strip()
        tdvh = str(clean_cv.get(key_tdvh, "") if key_tdvh else "").strip() or calculate_tdvh(rec.get("ngay_sinh"), ngay_sinh_str)
        loai_cu_tru = str(rec.get("ghi_chu", "") or "").strip()
        ngay_chet = str(clean_cv.get(key_ngay_chet, "") if key_ngay_chet else "").strip()
        ghi_chu_chet = str(clean_cv.get(key_ghi_chu_chet, "") if key_ghi_chu_chet else "").strip()
        is_chet_flag = bool(rec.get("is_chet") or ngay_chet or ghi_chu_chet)
        wkey = _web_member_key_from_desktop(rec)

        citizens.append({
            "id": idx,
            "rowIdx": rec.get("row_idx", idx),
            "stt": rec.get("stt", idx),
            "hoTen": str(rec.get("ho_ten", "") or "").strip().upper(),
            "quanHe": str(rec.get("quan_he", "") or "").strip(),
            "ngaySinh": ngay_sinh_str,
            "gioiTinh": str(rec.get("gioi_tinh", "") or "").strip(),
            "cccd": str(rec.get("cccd", "") or "").strip(),
            "ngayCap": ngay_cap_str,
            "diaChi": str(rec.get("dia_chi", "") or "").strip(),
            "diaChiNorm": str(rec.get("dia_chi_norm", "") or "").strip(),
            "ap": str(rec.get("ap", "") or "").strip(),
            "loaiCuTru": loai_cu_tru,
            "ghiChu": loai_cu_tru,
            "sdt": str(rec.get("sdt", "") or "").strip(),
            "colL": str(rec.get("col_l", "") or "").strip(),
            "ghiChuKhac": str(rec.get("ghi_chu_khac", "") or "").strip(),
            "ghiChuExtra": str(rec.get("ghi_chu_extra", "") or "").strip(),
            "maHo": str(rec.get("ma_ho", "") or (clean_cv.get(key_ma_ho, "") if key_ma_ho else "")).strip(),
            "ctvYt": str(rec.get("ctv_yt", "") or (clean_cv.get(key_ctv, "") if key_ctv else "")).strip(),
            "bhyt": str(clean_cv.get(key_bhyt, "") if key_bhyt else "").strip(),
            "danToc": str(clean_cv.get(key_dantoc, "") if key_dantoc else "").strip(),
            "tdvh": tdvh,
            "tinhTrangHonNhan": str(clean_cv.get(key_honnhan, "") if key_honnhan else "").strip(),
            "ngayChet": ngay_chet,
            "ghiChuChet": ghi_chu_chet,
            "isChet": is_chet_flag,
            "marks": [],
            "colValues": clean_cv,
        })
        desktop_key_to_web_key[hfe.member_key(rec)] = wkey
        if ngay_chet or ghi_chu_chet:
            excel_deceased_seed.append((wkey, ngay_chet, ghi_chu_chet))

    # Chuyển _phieu_thu_tin.json -> marksStore
    marks_store = {"marks": {}, "fields": {}}
    marks_path = hfe.marks_file_path(manager.excel_path)
    raw_json = {}
    if os.path.exists(marks_path):
        try:
            with open(marks_path, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    raw_json = data
        except Exception:
            raw_json = {}

    month_re = re.compile(r"^\d{4}-\d{2}$")
    for k, v in raw_json.items():
        if not isinstance(v, dict):
            continue
        if month_re.match(k):
            bucket = {}
            for dk, sec_list in v.items():
                if not isinstance(sec_list, list):
                    continue
                wk = desktop_key_to_web_key.get(dk, dk)
                nums = sorted({int(x) for x in sec_list if str(x).isdigit() and 1 <= int(x) <= 8})
                if nums:
                    bucket[wk] = nums
            if bucket:
                marks_store["marks"][k] = bucket
        elif k.endswith("_fields") and month_re.match(k[:-7]):
            mk = k[:-7]
            fbucket = {}
            for dk, fobj in v.items():
                if not isinstance(fobj, dict):
                    continue
                wk = desktop_key_to_web_key.get(dk, dk)
                clean_f = {str(fk): str(fv or "").strip() for fk, fv in fobj.items() if str(fv or "").strip()}
                if clean_f:
                    fbucket[wk] = clean_f
            if fbucket:
                marks_store["fields"][mk] = fbucket

    # Bổ sung Ô 2 tự động vào marksStore nếu có Ngày chết / Ghi chú chết trong Excel nhưng chưa có trong JSON
    for wkey, nc_val, gc_val in excel_deceased_seed:
        already_marked = any(
            2 in (bucket.get(wkey) or [])
            for bucket in marks_store["marks"].values()
            if isinstance(bucket, dict)
        )
        if not already_marked:
            parsed_ym = hfe._parse_month_year(nc_val)
            if parsed_ym:
                yy, mm = parsed_ym
            else:
                today_d = datetime.date.today()
                yy, mm = today_d.year, today_d.month
            mk = f"{yy:04d}-{mm:02d}"
            mb = marks_store["marks"].setdefault(mk, {})
            cur_list = list(mb.get(wkey, []))
            if 2 not in cur_list:
                cur_list.append(2)
                mb[wkey] = sorted(cur_list)
            fb = marks_store["fields"].setdefault(mk, {})
            cur_f = dict(fb.get(wkey, {}))
            if nc_val and not cur_f.get("ngay_chet"):
                cur_f["ngay_chet"] = nc_val
            if gc_val and not cur_f.get("ghi_chu_chet"):
                cur_f["ghi_chu_chet"] = gc_val
            if cur_f:
                fb[wkey] = cur_f

    payload = {
        "version": 1,
        "exportedBy": "Phần mềm Desktop (Windows)",
        "exportedAt": datetime.datetime.now(datetime.timezone.utc).isoformat().replace("+00:00", "Z"),
        "citizens": citizens,
        "marksStore": marks_store,
    }
    if isinstance(existing_cloud_payload, dict):
        if isinstance(existing_cloud_payload.get("reportHeader"), dict):
            payload["reportHeader"] = existing_cloud_payload["reportHeader"]
        if isinstance(existing_cloud_payload.get("meetings"), list):
            payload["meetings"] = existing_cloud_payload["meetings"]

    return payload
