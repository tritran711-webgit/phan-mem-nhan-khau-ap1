import os
import shutil
import datetime
import re
import openpyxl

def parse_dob(dob_val, dob_str=""):
    """Parse date of birth from datetime, date object, or string into a datetime.date object."""
    if isinstance(dob_val, datetime.datetime):
        return dob_val.date()
    if isinstance(dob_val, datetime.date):
        return dob_val
    s = str(dob_str or dob_val or "").strip()
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    m = re.search(r'\b(19\d\d|20\d\d)\b', s)
    if m:
        try:
            return datetime.date(int(m.group(1)), 1, 1)
        except Exception:
            pass
    return None

def calculate_age(dob_date):
    """Calculate integer age from birthdate."""
    if not dob_date:
        return None
    today = datetime.date.today()
    age = today.year - dob_date.year - ((today.month, today.day) < (dob_date.month, dob_date.day))
    return max(0, age)

def calculate_tdvh(dob_val, dob_str="", ref_year=None):
    """
    Calculate education level ('Trình độ văn hóa') from birthdate based on school grade by birth-year age:
    - Grade 1 to 5 (ages 6..10): 'TH'
    - Grade 6 to 9 (ages 11..14): 'CS'
    - Grade 10 to 12 (ages 15..17) and older (>= 18): 'PT'
    - Younger than Grade 1 (< 6): ''
    """
    dob = parse_dob(dob_val, dob_str)
    if not dob:
        return ""
    year = int(ref_year or datetime.date.today().year)
    age_by_year = year - dob.year
    if age_by_year < 6:
        return ""
    if age_by_year <= 10:
        return "TH"
    if age_by_year <= 14:
        return "CS"
    return "PT"

class FileLockedError(Exception):
    """Exception raised when Excel file is open or locked by another process."""
    pass

OFFICIAL_HAMLETS = [
    "Bến Cỏ",
    "Bến Cỏ 2",
    "Phú Bình"
]

import unicodedata

RELATIONSHIP_ORDER = [
    "Chủ hộ",
    "Vợ",
    "Chồng",
    "Con",
    "Dâu",
    "Rể",
    "Cháu nội",
    "Cháu ngoại",
    "Cha - Mẹ",
    "Anh",
    "Chị",
    "Em",
    "QHK"
]

def get_relationship_priority(quan_he_str):
    """
    Returns priority rank for sorting household members according to relationship hierarchy:
    Chủ hộ (0) → Vợ (1) → Chồng (2) → Con (3) → Dâu (4) → Rể (5) → Cháu nội (6) → Cháu ngoại (7) → Cha - Mẹ (8) → Anh (9) → Chị (10) → Em (11) → QHK (12)
    """
    if not quan_he_str:
        return 12
    qh_norm = unicodedata.normalize('NFC', str(quan_he_str)).strip().lower()
    if 'chủ hộ' in qh_norm:
        return 0
    if 'vợ' in qh_norm or qh_norm == 'vo':
        return 1
    if 'chồng' in qh_norm or 'chông' in qh_norm:
        return 2
    if 'dâu' in qh_norm:
        return 4
    if 'rể' in qh_norm or 'rễ' in qh_norm:
        return 5
    if 'con' in qh_norm:
        return 3
    if 'cháu nội' in qh_norm:
        return 6
    if 'cháu ngoại' in qh_norm:
        return 7
    if 'cha' in qh_norm or 'mẹ' in qh_norm or 'me' in qh_norm:
        return 8
    if 'anh' in qh_norm:
        return 9
    if 'chị' in qh_norm:
        return 10
    if 'em' in qh_norm:
        return 11
    return 12

def normalize_address(address):
    """Standardize address string for household matching."""
    if not address:
        return ""
    return " ".join(str(address).strip().split()).upper()

def format_date_display(dt_val):
    """Convert datetime or string date into DD/MM/YYYY format for UI display."""
    if isinstance(dt_val, (datetime.datetime, datetime.date)):
        return dt_val.strftime("%d/%m/%Y")
    if isinstance(dt_val, str):
        dt_val = dt_val.strip()
        if len(dt_val) >= 10 and dt_val[4] == '-' and dt_val[7] == '-':
            try:
                parts = dt_val[:10].split('-')
                return f"{parts[2]}/{parts[1]}/{parts[0]}"
            except Exception:
                pass
        return dt_val
    return "" if dt_val is None else str(dt_val)

def parse_date_input(date_str):
    """Parse string input DD/MM/YYYY or YYYY-MM-DD into a datetime object for openpyxl."""
    if not date_str or not str(date_str).strip():
        return None
    date_str = str(date_str).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.datetime.strptime(date_str, fmt)
        except ValueError:
            continue
    return date_str

class ExcelPopulationManager:
    def __init__(self, excel_path=None):
        import threading
        import atexit
        self.excel_path = excel_path
        self.sheet_name = "Sheet1"
        self.header_row = 7
        self.data_start_row = 8
        self.records = []
        self.headers = []

        self.column_defs = []
        self._extra_col_cache = {}
        self._col_key_cache = {}
        self._write_lock = threading.Lock()
        self._write_cond = threading.Condition(self._write_lock)
        self._pending_cell_writes = {}
        self._bg_writer_running = False
        self._backup_created_session = False
        atexit.register(self.flush_pending_writes)
        if excel_path and os.path.exists(excel_path):
            self.load_data()

    def flush_pending_writes(self):
        """Wait until all queued background cell writes have finished saving to disk."""
        with self._write_cond:
            while self._bg_writer_running or self._pending_cell_writes:
                self._write_cond.wait(timeout=0.1)

    def _enqueue_cell_writes(self, changed_cells):
        """Queue {(row_idx, col_idx): (val, num_fmt_or_None)} to be saved asynchronously."""
        if not changed_cells:
            return
        import threading
        with self._write_cond:
            self._pending_cell_writes.update(changed_cells)
            if not self._bg_writer_running:
                self._bg_writer_running = True
                threading.Thread(target=self._flush_pending_writes_worker, daemon=False).start()

    def load_data(self):
        """Load population records from the Excel file using fast streaming read_only mode."""
        if not self.excel_path or not os.path.exists(self.excel_path):
            raise FileNotFoundError(f"File Excel không tồn tại: {self.excel_path}")

        self.flush_pending_writes()

        wb = openpyxl.load_workbook(self.excel_path, read_only=True, data_only=True)
        try:
            if self.sheet_name not in wb.sheetnames:
                ws = wb.active
                self.sheet_name = ws.title
            else:
                ws = wb[self.sheet_name]

            all_rows_iter = ws.iter_rows(min_row=self.header_row, values_only=True)
            header_tuple = next(all_rows_iter, None)
            if not header_tuple:
                self.headers = []
                self.column_defs = []
                self.records = []
                return self.records

            max_c = len(header_tuple)
            while max_c > 1 and (header_tuple[max_c - 1] is None or str(header_tuple[max_c - 1]).strip() == ""):
                max_c -= 1

            header_vals = list(header_tuple[:max_c])
            self.headers = header_vals

            self.column_defs = []
            self._extra_col_cache = {}
            self._col_key_cache = {}
            self.ma_ho_col_idx = None
            self.ma_ho_col_key = None
            self.tdvh_col_idx = None
            self.tdvh_col_key = None
            self.ctv_yt_col_idx = None
            self.ctv_yt_col_key = None
            for c in range(1, max_c + 1):
                val = header_vals[c - 1]
                title = str(val).strip() if val is not None else f"Cột {c}"
                key = f"col_{c}"
                self.column_defs.append({
                    "key": key,
                    "title": title,
                    "col_idx": c
                })
                t_low = unicodedata.normalize('NFC', title).lower()
                if "mã hộ" in t_low or "ma ho" in t_low or "hsct" in t_low:
                    self.ma_ho_col_idx = c
                    self.ma_ho_col_key = key
                elif "trình độ" in t_low or "văn hóa" in t_low:
                    self.tdvh_col_idx = c
                    self.tdvh_col_key = key
                elif "ctv_yt" in t_low or "ctv yt" in t_low or "cộng tác viên" in t_low:
                    self.ctv_yt_col_idx = c
                    self.ctv_yt_col_key = key

            col_3_title = str(header_vals[2]).strip().lower() if len(header_vals) > 2 and header_vals[2] is not None else ""
            self.has_quan_he = "quan" in col_3_title or "hệ" in col_3_title or "he" in col_3_title

            self.records = []
            auto_fix_writes = {}
            deceased_keys = self._get_deceased_mark_keys()
            ngay_chet_key = self.find_extra_col_key("Ngày chết")
            ghi_chu_chet_key = self.find_extra_col_key("Ghi chú chết")

            for r, raw_row in enumerate(all_rows_iter, start=self.data_start_row):
                if not raw_row:
                    continue
                row_vals = list(raw_row[:max_c])
                if len(row_vals) < max_c:
                    row_vals.extend([None] * (max_c - len(row_vals)))

                if not any(v is not None and str(v).strip() != "" for v in row_vals):
                    continue

                stt = row_vals[0] if len(row_vals) > 0 else None
                raw_ho_ten = str(row_vals[1]).strip() if len(row_vals) > 1 and row_vals[1] is not None else ""
                ho_ten = unicodedata.normalize("NFC", raw_ho_ten).upper() if raw_ho_ten else ""
                if raw_ho_ten and raw_ho_ten != ho_ten:
                    auto_fix_writes[(r, 2)] = (ho_ten, None)

                if self.has_quan_he:
                    quan_he = str(row_vals[2]).strip() if len(row_vals) > 2 and row_vals[2] is not None else ""
                    ns = row_vals[3] if len(row_vals) > 3 else None
                    gioi_tinh = str(row_vals[4]).strip() if len(row_vals) > 4 and row_vals[4] is not None else ""
                    cccd = str(row_vals[5]).strip() if len(row_vals) > 5 and row_vals[5] is not None else ""
                    ngay_cap = row_vals[6] if len(row_vals) > 6 else None
                    dia_chi = str(row_vals[7]).strip() if len(row_vals) > 7 and row_vals[7] is not None else ""
                    ap = str(row_vals[8]).strip() if len(row_vals) > 8 and row_vals[8] is not None else ""
                    ghi_chu = str(row_vals[9]).strip() if len(row_vals) > 9 and row_vals[9] is not None else ""
                    sdt = str(row_vals[10]).strip() if len(row_vals) > 10 and row_vals[10] is not None else ""
                    col_l = str(row_vals[11]).strip() if len(row_vals) > 11 and row_vals[11] is not None else ""
                    ghi_chu_khac = str(row_vals[12]).strip() if len(row_vals) > 12 and row_vals[12] is not None else ""
                    ghi_chu_extra = str(row_vals[13]).strip() if len(row_vals) > 13 and row_vals[13] is not None else ""
                else:
                    quan_he = ""
                    ns = row_vals[2] if len(row_vals) > 2 else None
                    gioi_tinh = str(row_vals[3]).strip() if len(row_vals) > 3 and row_vals[3] is not None else ""
                    cccd = str(row_vals[4]).strip() if len(row_vals) > 4 and row_vals[4] is not None else ""
                    ngay_cap = row_vals[5] if len(row_vals) > 5 else None
                    dia_chi = str(row_vals[6]).strip() if len(row_vals) > 6 and row_vals[6] is not None else ""
                    ap = str(row_vals[7]).strip() if len(row_vals) > 7 and row_vals[7] is not None else ""
                    ghi_chu = str(row_vals[8]).strip() if len(row_vals) > 8 and row_vals[8] is not None else ""
                    sdt = str(row_vals[9]).strip() if len(row_vals) > 9 and row_vals[9] is not None else ""
                    ghi_chu_khac = str(row_vals[10]).strip() if len(row_vals) > 10 and row_vals[10] is not None else ""
                    col_l = str(row_vals[11]).strip() if len(row_vals) > 11 and row_vals[11] is not None else ""
                    ghi_chu_extra = ""

                col_values = {}
                for c_idx, v in enumerate(row_vals, 1):
                    key = f"col_{c_idx}"
                    if c_idx == 2:
                        col_values[key] = ho_ten
                    elif isinstance(v, (datetime.datetime, datetime.date)):
                        col_values[key] = format_date_display(v)
                    elif v is None:
                        col_values[key] = ""
                    else:
                        col_values[key] = str(v).strip()

                ma_ho = ""
                if self.ma_ho_col_key and self.ma_ho_col_key in col_values:
                    ma_ho = col_values[self.ma_ho_col_key].strip()

                ctv_yt = ""
                if self.ctv_yt_col_key and self.ctv_yt_col_key in col_values:
                    ctv_yt = col_values[self.ctv_yt_col_key].strip()

                mkey_tmp = cccd if cccd else f"{ho_ten}|{format_date_display(ns)}|{ma_ho}"
                is_chet = self._compute_is_chet(
                    ghi_chu_khac, ghi_chu_extra, ghi_chu, col_l, quan_he,
                    col_values, mkey=mkey_tmp, deceased_keys=deceased_keys,
                    ngay_chet_key=ngay_chet_key, ghi_chu_chet_key=ghi_chu_chet_key
                )

                if self.tdvh_col_key and self.tdvh_col_idx:
                    cur_tdvh = col_values.get(self.tdvh_col_key, "").strip()
                    if cur_tdvh not in ("TH", "CS", "PT", "TC", "CĐ", "ĐH", "SĐH"):
                        calc_v = calculate_tdvh(ns, format_date_display(ns))
                        col_values[self.tdvh_col_key] = calc_v
                        if cur_tdvh != calc_v:
                            auto_fix_writes[(r, self.tdvh_col_idx)] = (calc_v if calc_v else None, "@")

                record = {
                    "row_idx": r,
                    "stt": stt,
                    "ho_ten": ho_ten,
                    "quan_he": quan_he,
                    "ngay_sinh": ns,
                    "ngay_sinh_str": format_date_display(ns),
                    "gioi_tinh": gioi_tinh,
                    "cccd": cccd,
                    "ngay_cap": ngay_cap,
                    "ngay_cap_str": format_date_display(ngay_cap),
                    "dia_chi": dia_chi,
                    "dia_chi_norm": normalize_address(dia_chi),
                    "ap": ap,
                    "ghi_chu": ghi_chu,
                    "sdt": sdt,
                    "col_l": col_l,
                    "ghi_chu_khac": ghi_chu_khac,
                    "ghi_chu_extra": ghi_chu_extra,
                    "ma_ho": ma_ho,
                    "ma_ho_norm": ma_ho.upper() if ma_ho else "",
                    "ctv_yt": ctv_yt,
                    "is_chet": is_chet,
                    "col_values": col_values
                }
                self.records.append(record)
        finally:
            wb.close()

        if auto_fix_writes:
            try:
                self.check_file_writable()
                self._enqueue_cell_writes(auto_fix_writes)
            except Exception:
                pass
        return self.records

    def _get_deceased_mark_keys(self):
        """Return set of member_keys that have Ô 2 ticked or ngay_chet/ghi_chu_chet saved in _phieu_thu_tin.json."""
        keys = set()
        if not self.excel_path:
            return keys
        try:
            import household_form_export as hfe
            all_data = hfe._load_all_marks(self.excel_path)
            if not isinstance(all_data, dict):
                return keys
            for k, bucket in all_data.items():
                if not isinstance(bucket, dict):
                    continue
                if k.endswith("_fields"):
                    for mk, fobj in bucket.items():
                        if isinstance(fobj, dict) and (
                            str(fobj.get("ngay_chet", "") or "").strip()
                            or str(fobj.get("ghi_chu_chet", "") or "").strip()
                        ):
                            keys.add(mk)
                else:
                    for mk, sec_list in bucket.items():
                        if isinstance(sec_list, (list, set, tuple)) and 2 in [int(x) for x in sec_list if str(x).isdigit()]:
                            keys.add(mk)
        except Exception:
            pass
        return keys

    def _compute_is_chet(
        self, ghi_chu_khac, ghi_chu_extra, ghi_chu, col_l, quan_he,
        col_values=None, mkey=None, deceased_keys=None,
        ngay_chet_key=None, ghi_chu_chet_key=None
    ):
        """Detect deceased citizen from notes, extra columns ('Ngày chết'/'Ghi chú chết'), or Ô 2 marks."""
        all_notes = f"{ghi_chu_khac} {ghi_chu_extra} {ghi_chu} {col_l} {quan_he}".lower()
        if "chết" in all_notes or "tử vong" in all_notes:
            return True
        if isinstance(col_values, dict):
            nc_k = ngay_chet_key if ngay_chet_key is not None else self.find_extra_col_key("Ngày chết")
            gc_k = ghi_chu_chet_key if ghi_chu_chet_key is not None else self.find_extra_col_key("Ghi chú chết")
            if nc_k and str(col_values.get(nc_k, "") or "").strip():
                return True
            if gc_k and str(col_values.get(gc_k, "") or "").strip():
                return True
        if mkey:
            dkeys = deceased_keys if deceased_keys is not None else self._get_deceased_mark_keys()
            if mkey in dkeys:
                return True
        return False

    def refresh_member_deceased_flag(self, rec):
        """Recompute and update rec['is_chet'] immediately in memory."""
        if not rec:
            return False
        cccd = str(rec.get("cccd", "") or "").strip()
        mkey = cccd if cccd else f"{str(rec.get('ho_ten', '')).strip().upper()}|{rec.get('ngay_sinh_str', '')}|{rec.get('ma_ho', '')}"
        val = self._compute_is_chet(
            rec.get("ghi_chu_khac", ""),
            rec.get("ghi_chu_extra", ""),
            rec.get("ghi_chu", ""),
            rec.get("col_l", ""),
            rec.get("quan_he", ""),
            rec.get("col_values", {}),
            mkey=mkey,
        )
        rec["is_chet"] = val
        return val

    def find_col_key(self, *keywords):
        """Return the col key whose header title contains any of the given keywords (case-insensitive)."""
        cache_k = tuple(keywords)
        if cache_k in self._col_key_cache:
            return self._col_key_cache[cache_k]
        norm_kw = [unicodedata.normalize('NFC', k).lower() for k in keywords]
        for col in self.column_defs:
            t_low = unicodedata.normalize('NFC', col["title"]).lower()
            if any(k in t_low for k in norm_kw):
                self._col_key_cache[cache_k] = col["key"]
                return col["key"]
        self._col_key_cache[cache_k] = None
        return None

    def find_extra_col_key(self, title):
        """Return the col key whose header title matches `title` exactly (prioritizing extra columns > std_limit)."""
        if not title:
            return None
        if title in self._extra_col_cache:
            return self._extra_col_cache[title]
        target = unicodedata.normalize('NFC', str(title)).strip().lower()
        std_limit = 14 if getattr(self, "has_quan_he", True) else 12
        for col in self.column_defs:
            if col["col_idx"] > std_limit:
                t_low = unicodedata.normalize('NFC', col["title"]).strip().lower()
                if t_low == target:
                    self._extra_col_cache[title] = col["key"]
                    return col["key"]
        for col in self.column_defs:
            t_low = unicodedata.normalize('NFC', col["title"]).strip().lower()
            if t_low == target:
                self._extra_col_cache[title] = col["key"]
                return col["key"]
        self._extra_col_cache[title] = None
        return None

    def ensure_columns(self, titles):
        """
        Append missing header columns (by title) at the end of the original Excel sheet.
        Checks extra columns (col_idx > std_limit) so form-specific columns like 'Ghi chú'
        do not collide with standard columns 10/14.
        Copies header style from the last existing header cell. Returns list of added titles.
        """
        std_limit = 14 if getattr(self, "has_quan_he", True) else 12
        existing = {
            unicodedata.normalize('NFC', c["title"]).strip().lower()
            for c in self.column_defs
            if c["col_idx"] > std_limit
        }
        missing = []
        seen = set(existing)
        for t in titles:
            t_norm = unicodedata.normalize('NFC', t).strip().lower()
            if t_norm and t_norm not in seen:
                seen.add(t_norm)
                missing.append(t)
        if not missing:
            return []

        self.flush_pending_writes()
        self.check_file_writable()
        if not self._backup_created_session:
            self.create_backup()
            self._backup_created_session = True

        from copy import copy
        from openpyxl.utils import get_column_letter

        wb = openpyxl.load_workbook(self.excel_path)
        ws = wb[self.sheet_name] if self.sheet_name in wb.sheetnames else wb.active

        last_c = len(self.column_defs) if self.column_defs else ws.max_column
        ref = ws.cell(row=self.header_row, column=last_c)
        ref_data = ws.cell(row=self.data_start_row, column=last_c)
        hdr_font = copy(ref.font) if ref.has_style else None
        hdr_fill = copy(ref.fill) if ref.has_style else None
        hdr_border = copy(ref.border) if ref.has_style else None
        hdr_align = copy(ref.alignment) if ref.has_style else None
        data_border = copy(ref_data.border) if ref_data.has_style else None
        data_font = copy(ref_data.font) if ref_data.has_style else None

        for i, title in enumerate(missing, 1):
            c = last_c + i
            cell = ws.cell(row=self.header_row, column=c, value=title)
            if ref.has_style:
                cell.font = hdr_font
                cell.fill = hdr_fill
                cell.border = hdr_border
                cell.alignment = hdr_align
            if ref_data.has_style:
                for r in range(self.data_start_row, ws.max_row + 1):
                    dc = ws.cell(row=r, column=c)
                    dc.border = data_border
                    dc.font = data_font
                    dc.number_format = '@'
            ws.column_dimensions[get_column_letter(c)].width = 18

        # Extend title merges that spanned up to the old last column
        new_last = last_c + len(missing)
        for rng in list(ws.merged_cells.ranges):
            if rng.max_col == last_c and rng.max_row < self.header_row:
                min_r, min_c, max_r = rng.min_row, rng.min_col, rng.max_row
                ws.unmerge_cells(str(rng))
                ws.merge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=new_last)

        try:
            wb.save(self.excel_path)
            wb.close()
        except PermissionError:
            wb.close()
            raise FileLockedError("File Excel đang mở. Vui lòng đóng Excel trước khi lưu!")

        self.load_data()
        return missing

    def update_member_extra_columns(self, row_idx, title_to_val, background=True):
        """
        Update specific extra columns (by column header title) for a single citizen row `row_idx`.
        Updates the in-memory record immediately (< 1ms) and writes to the original Excel file
        in a background thread (when background=True) so UI switching is instantaneous.
        """
        if not title_to_val or not self.excel_path:
            return False

        missing_cols = [t for t in title_to_val.keys() if not self.find_extra_col_key(t)]
        if missing_cols:
            self.ensure_columns(missing_cols)

        col_map = {}
        for title, val in title_to_val.items():
            key = self.find_extra_col_key(title)
            if key:
                cdef = next((c for c in self.column_defs if c["key"] == key), None)
                if cdef:
                    col_map[cdef["col_idx"]] = (key, str(val or "").strip())

        if not col_map:
            return False

        rec = next((r for r in self.records if r["row_idx"] == row_idx), None)
        changed_cells = {}
        if rec is not None:
            col_values = rec.setdefault("col_values", {})
            for c_idx, (key, val_str) in col_map.items():
                if col_values.get(key, "") != val_str:
                    changed_cells[(row_idx, c_idx)] = (val_str, "@")
                col_values[key] = val_str
            if changed_cells:
                rec.pop("_search_blob", None)
            self.refresh_member_deceased_flag(rec)
        else:
            for c_idx, (_, val_str) in col_map.items():
                changed_cells[(row_idx, c_idx)] = (val_str, "@")

        if not changed_cells:
            return True

        self.check_file_writable()

        if background:
            self._enqueue_cell_writes(changed_cells)
            return True

        self.flush_pending_writes()
        if not self._backup_created_session:
            self.create_backup()
            self._backup_created_session = True

        wb = openpyxl.load_workbook(self.excel_path)
        ws = wb[self.sheet_name] if self.sheet_name in wb.sheetnames else wb.active
        for (r_i, c_i), (val_str, num_fmt) in changed_cells.items():
            cell = ws.cell(row=r_i, column=c_i, value=val_str)
            if num_fmt:
                cell.number_format = num_fmt

        try:
            wb.save(self.excel_path)
            wb.close()
        except PermissionError:
            wb.close()
            raise FileLockedError("File Excel đang mở. Vui lòng đóng Excel trước khi lưu!")
        return True

    def _flush_pending_writes_worker(self):
        """Background worker that batches and writes pending cell updates to Excel."""
        while True:
            with self._write_cond:
                if not self._pending_cell_writes:
                    self._bg_writer_running = False
                    self._write_cond.notify_all()
                    return
                batch = dict(self._pending_cell_writes)
                self._pending_cell_writes.clear()

            try:
                if not self._backup_created_session:
                    self.create_backup()
                    self._backup_created_session = True
                wb = openpyxl.load_workbook(self.excel_path)
                ws = wb[self.sheet_name] if self.sheet_name in wb.sheetnames else wb.active
                with self._write_cond:
                    if self._pending_cell_writes:
                        batch.update(self._pending_cell_writes)
                        self._pending_cell_writes.clear()
                for (r_i, c_i), item in batch.items():
                    if isinstance(item, tuple):
                        val, num_fmt = item
                    else:
                        val, num_fmt = item, "@"
                    cell = ws.cell(row=r_i, column=c_i, value=val)
                    if num_fmt:
                        cell.number_format = num_fmt
                wb.save(self.excel_path)
                wb.close()
            except Exception as e:
                print(f"Background Excel save warning: {e}")

    def get_export_column_defs(self):
        """Return list of column tuples (key, label, default_bool) for column export selection."""
        defs = []
        for col in self.column_defs:
            key = col["key"]
            title = col["title"]
            c_idx = col["col_idx"]
            defs.append((key, f"{title} (Cột {c_idx})", True))
            if key == "col_4" or "ns" in title.lower() or "ngày sinh" in title.lower():
                defs.append(("tuoi_str", "Tuổi (Tính toán)", True))
        return defs

    def get_summary_stats(self, records_list=None):
        """Calculate total population, households, males, females."""
        target = records_list if records_list is not None else self.records
        total_pop = len(target)
        total_households = sum(1 for r in target if 'chủ hộ' in unicodedata.normalize('NFC', str(r.get('quan_he', ''))).lower())
        
        males = sum(1 for r in target if r["gioi_tinh"].lower() == "nam")
        females = sum(1 for r in target if r["gioi_tinh"].lower() in ("nữ", "nu"))
        
        return {
            "total_pop": total_pop,
            "total_households": total_households,
            "males": males,
            "females": females
        }

    def get_unique_hamlets(self):
        """Get list of old Hamlets for dropdown selection."""
        hamlets = set()
        for r in self.records:
            if r["ap"]:
                hamlets.add(r["ap"])
        
        combined = list(OFFICIAL_HAMLETS)
        for h in sorted(list(hamlets)):
            if h not in combined:
                combined.append(h)
        return combined

    def get_unique_ctv_yt(self):
        """Get sorted list of unique non-empty CTV_YT names from loaded records."""
        ctvs = {}
        for r in self.records:
            val = str(r.get("ctv_yt", "") or "").strip()
            if not val and getattr(self, "ctv_yt_col_key", None):
                val = str(r.get("col_values", {}).get(self.ctv_yt_col_key, "") or "").strip()
            if val:
                k = val.lower()
                if k not in ctvs:
                    ctvs[k] = val
        return sorted(ctvs.values(), key=lambda s: s.lower())

    def get_unique_addresses(self):
        """Get list of unique addresses for autocomplete dropdown."""
        addrs = []
        seen = set()
        for r in self.records:
            addr = r.get("dia_chi", "").strip()
            if addr and addr.upper() not in seen:
                seen.add(addr.upper())
                addrs.append(addr)
        return sorted(addrs)

    def get_household_members(self, dia_chi="", ma_ho=""):
        """
        Retrieve all citizens belonging to the same household, sorted by relationship hierarchy.
        Prioritizes matching by 'Mã hộ (HSCT)' (ma_ho) if available; falls back to normalized address.
        """
        if isinstance(dia_chi, dict):
            rec = dia_chi
            ma_ho = ma_ho or rec.get("ma_ho", "")
            dia_chi = rec.get("dia_chi", "")

        ma_ho_norm = str(ma_ho or "").strip().upper()
        if ma_ho_norm:
            members = [r for r in self.records if r.get("ma_ho_norm") == ma_ho_norm]
            if members:
                return sorted(members, key=lambda m: (get_relationship_priority(m.get("quan_he", "")), m["row_idx"]))

        norm = normalize_address(dia_chi)
        if not norm:
            return []
        if getattr(self, "ma_ho_col_idx", None):
            members = [r for r in self.records if r["dia_chi_norm"] == norm and not r.get("ma_ho_norm")]
            if not members:
                members = [r for r in self.records if r["dia_chi_norm"] == norm]
        else:
            members = [r for r in self.records if r["dia_chi_norm"] == norm]
        return sorted(members, key=lambda m: (get_relationship_priority(m.get("quan_he", "")), m["row_idx"]))

    def create_backup(self):
        """Create a timestamped backup copy inside monthly subfolder (1.Data\Backup_YYYY_MM\)."""
        if not self.excel_path or not os.path.exists(self.excel_path):
            return None
        
        dir_name, file_name = os.path.split(self.excel_path)
        base_name, ext = os.path.splitext(file_name)
        
        now = datetime.datetime.now()
        timestamp = now.strftime("%Y%m%d_%H%M%S")
        month_folder_name = f"Backup_{now.strftime('%Y_%m')}"
        
        backup_dir = os.path.join(dir_name, month_folder_name)
        os.makedirs(backup_dir, exist_ok=True)

        backup_name = f"{base_name}_backup_{timestamp}{ext}"
        backup_path = os.path.join(backup_dir, backup_name)

        try:
            shutil.copy2(self.excel_path, backup_path)
            return backup_path
        except Exception as e:
            print(f"Lỗi tạo bản sao lưu: {e}")
            return None

    def check_file_writable(self):
        """Verify if the Excel file is open or locked."""
        if not os.path.exists(self.excel_path):
            return True
        try:
            with open(self.excel_path, "a+b") as f:
                pass
            return True
        except PermissionError:
            raise FileLockedError(
                "File Excel đang được mở bởi phần mềm khác (ví dụ Microsoft Excel).\n"
                "Vui lòng ĐÓNG FILE EXCEL trước khi lưu dữ liệu!"
            )
        except Exception as e:
            raise FileLockedError(f"Không thể ghi file Excel: {e}")

    def add_record(self, data_dict):
        """
        Add a new citizen record to Excel.
        - If address already exists in Excel, insert right below the last member of that household.
        - If address is new, append at the end of the sheet.
        - Re-sequence STT (1 to N) for all data rows.
        """
        self.flush_pending_writes()
        self.check_file_writable()
        if not self._backup_created_session:
            self.create_backup()
            self._backup_created_session = True

        wb = openpyxl.load_workbook(self.excel_path)
        ws = wb[self.sheet_name] if self.sheet_name in wb.sheetnames else wb.active

        new_addr_norm = normalize_address(data_dict.get("dia_chi", ""))
        addr_col = 8 if getattr(self, "has_quan_he", False) else 7

        dynamic_cols_in = data_dict.get("dynamic_cols", {}) or data_dict.get("col_values", {})
        new_ma_ho = str(data_dict.get("ma_ho", "") or (dynamic_cols_in.get(self.ma_ho_col_key, "") if getattr(self, "ma_ho_col_key", None) else "")).strip().upper()

        last_matching_row = None
        if new_ma_ho and getattr(self, "ma_ho_col_idx", None):
            for r in range(self.data_start_row, ws.max_row + 1):
                val = ws.cell(row=r, column=self.ma_ho_col_idx).value
                if val and str(val).strip().upper() == new_ma_ho:
                    last_matching_row = r

        if last_matching_row is None and new_addr_norm:
            for r in range(self.data_start_row, ws.max_row + 1):
                val = ws.cell(row=r, column=addr_col).value
                if val and normalize_address(val) == new_addr_norm:
                    last_matching_row = r

        if last_matching_row is not None:
            insert_row = last_matching_row + 1
            ws.insert_rows(insert_row)
        else:
            insert_row = ws.max_row + 1
            if insert_row < self.data_start_row:
                insert_row = self.data_start_row

        ns_val = parse_date_input(data_dict.get("ngay_sinh", ""))
        ngay_cap_val = parse_date_input(data_dict.get("ngay_cap", ""))

        if getattr(self, "has_quan_he", False):
            ws.cell(row=insert_row, column=1, value=0)
            ws.cell(row=insert_row, column=2, value=data_dict.get("ho_ten", "").strip().upper())
            ws.cell(row=insert_row, column=3, value=data_dict.get("quan_he", "").strip())
            ws.cell(row=insert_row, column=4, value=ns_val)
            ws.cell(row=insert_row, column=5, value=data_dict.get("gioi_tinh", "").strip())
            
            cell_cccd = ws.cell(row=insert_row, column=6, value=str(data_dict.get("cccd", "")).strip())
            cell_cccd.number_format = '@'

            ws.cell(row=insert_row, column=7, value=ngay_cap_val)
            ws.cell(row=insert_row, column=8, value=data_dict.get("dia_chi", "").strip())
            ws.cell(row=insert_row, column=9, value=data_dict.get("ap", "").strip())
            ws.cell(row=insert_row, column=10, value=data_dict.get("ghi_chu", "").strip())
            
            cell_sdt = ws.cell(row=insert_row, column=11, value=str(data_dict.get("sdt", "")).strip())
            cell_sdt.number_format = '@'

            ws.cell(row=insert_row, column=12, value=data_dict.get("col_l", "").strip())
            ws.cell(row=insert_row, column=13, value=data_dict.get("ghi_chu_khac", "").strip())
            ws.cell(row=insert_row, column=14, value=data_dict.get("ghi_chu_extra", "").strip())
        else:
            ws.cell(row=insert_row, column=1, value=0)
            ws.cell(row=insert_row, column=2, value=data_dict.get("ho_ten", "").strip().upper())
            ws.cell(row=insert_row, column=3, value=ns_val)
            ws.cell(row=insert_row, column=4, value=data_dict.get("gioi_tinh", "").strip())
            
            cell_cccd = ws.cell(row=insert_row, column=5, value=str(data_dict.get("cccd", "")).strip())
            cell_cccd.number_format = '@'

            ws.cell(row=insert_row, column=6, value=ngay_cap_val)
            ws.cell(row=insert_row, column=7, value=data_dict.get("dia_chi", "").strip())
            ws.cell(row=insert_row, column=8, value=data_dict.get("ap", "").strip())
            ws.cell(row=insert_row, column=9, value=data_dict.get("ghi_chu", "").strip())
            
            cell_sdt = ws.cell(row=insert_row, column=10, value=str(data_dict.get("sdt", "")).strip())
            cell_sdt.number_format = '@'

            ws.cell(row=insert_row, column=11, value=data_dict.get("ghi_chu_khac", "").strip())
            ws.cell(row=insert_row, column=12, value=data_dict.get("col_l", "").strip())

        dynamic_cols = data_dict.get("dynamic_cols", {})
        if not dynamic_cols and "col_values" in data_dict:
            dynamic_cols = data_dict["col_values"]

        std_limit = 14 if getattr(self, "has_quan_he", False) else 12
        tdvh_key = self.find_col_key("trình độ", "văn hóa")
        for col_def in getattr(self, "column_defs", []):
            c = col_def["col_idx"]
            key = col_def["key"]
            if c > std_limit:
                val = dynamic_cols.get(key, data_dict.get(key, ""))
                if key == tdvh_key and not str(val or "").strip():
                    val = calculate_tdvh(ns_val, data_dict.get("ngay_sinh", ""))
                ws.cell(row=insert_row, column=c, value=val)

        stt_counter = 1
        max_c_limit = len(self.column_defs) if getattr(self, "column_defs", None) else 14
        cells_dict = getattr(ws, "_cells", None)
        for r in range(self.data_start_row, ws.max_row + 1):
            v2 = ws.cell(row=r, column=2).value
            if v2 is not None and str(v2).strip() != "":
                has_data = True
            elif cells_dict is not None:
                has_data = any(
                    cells_dict[(r, c)].value is not None and str(cells_dict[(r, c)].value).strip() != ""
                    for c in range(1, max_c_limit + 1)
                    if (r, c) in cells_dict
                )
            else:
                has_data = any(
                    ws.cell(row=r, column=c).value is not None and str(ws.cell(row=r, column=c).value).strip() != ""
                    for c in range(1, max_c_limit + 1)
                )
            if has_data:
                ws.cell(row=r, column=1, value=stt_counter)
                stt_counter += 1

        try:
            wb.save(self.excel_path)
            wb.close()
        except PermissionError:
            wb.close()
            raise FileLockedError("File Excel đang mở. Vui lòng đóng Excel trước khi lưu!")

        self.load_data()
        return True

    def update_record(self, row_idx, data_dict, background=True):
        """
        Update an existing record at row_idx.
        Updates the in-memory record immediately (< 1ms) and persists changed cells
        to the Excel file asynchronously (when background=True) so UI saving is instant.
        """
        self.check_file_writable()

        ho_ten_up = data_dict.get("ho_ten", "").strip().upper()
        has_qh = bool(getattr(self, "has_quan_he", False))
        quan_he = data_dict.get("quan_he", "").strip() if has_qh else ""
        ns_val = parse_date_input(data_dict.get("ngay_sinh", ""))
        gioi_tinh = data_dict.get("gioi_tinh", "").strip()
        cccd = str(data_dict.get("cccd", "")).strip()
        ngay_cap_val = parse_date_input(data_dict.get("ngay_cap", ""))
        dia_chi = data_dict.get("dia_chi", "").strip()
        ap = data_dict.get("ap", "").strip()
        ghi_chu = data_dict.get("ghi_chu", "").strip()
        sdt = str(data_dict.get("sdt", "")).strip()
        col_l = data_dict.get("col_l", "").strip()
        ghi_chu_khac = data_dict.get("ghi_chu_khac", "").strip()
        ghi_chu_extra = data_dict.get("ghi_chu_extra", "").strip() if has_qh else ""

        ns_fmt = "DD/MM/YYYY" if isinstance(ns_val, (datetime.datetime, datetime.date)) else None
        nc_fmt = "DD/MM/YYYY" if isinstance(ngay_cap_val, (datetime.datetime, datetime.date)) else None

        row_cell_updates = {}
        if has_qh:
            row_cell_updates[2] = (ho_ten_up, None)
            row_cell_updates[3] = (quan_he, None)
            row_cell_updates[4] = (ns_val, ns_fmt)
            row_cell_updates[5] = (gioi_tinh, None)
            row_cell_updates[6] = (cccd, "@")
            row_cell_updates[7] = (ngay_cap_val, nc_fmt)
            row_cell_updates[8] = (dia_chi, None)
            row_cell_updates[9] = (ap, None)
            row_cell_updates[10] = (ghi_chu, None)
            row_cell_updates[11] = (sdt, "@")
            row_cell_updates[12] = (col_l, None)
            row_cell_updates[13] = (ghi_chu_khac, None)
            row_cell_updates[14] = (ghi_chu_extra, None)
        else:
            row_cell_updates[2] = (ho_ten_up, None)
            row_cell_updates[3] = (ns_val, ns_fmt)
            row_cell_updates[4] = (gioi_tinh, None)
            row_cell_updates[5] = (cccd, "@")
            row_cell_updates[6] = (ngay_cap_val, nc_fmt)
            row_cell_updates[7] = (dia_chi, None)
            row_cell_updates[8] = (ap, None)
            row_cell_updates[9] = (ghi_chu, None)
            row_cell_updates[10] = (sdt, "@")
            row_cell_updates[11] = (ghi_chu_khac, None)
            row_cell_updates[12] = (col_l, None)

        dynamic_cols = data_dict.get("dynamic_cols", {})
        if not dynamic_cols and "col_values" in data_dict:
            dynamic_cols = data_dict["col_values"]

        std_limit = 14 if has_qh else 12
        tdvh_key = getattr(self, "tdvh_col_key", None) or self.find_col_key("trình độ", "văn hóa")
        for col_def in getattr(self, "column_defs", []):
            c = col_def["col_idx"]
            key = col_def["key"]
            if c > std_limit:
                val = dynamic_cols.get(key, data_dict.get(key, ""))
                if key == tdvh_key and not str(val or "").strip():
                    val = calculate_tdvh(ns_val, data_dict.get("ngay_sinh", ""))
                row_cell_updates[c] = (val, "@" if isinstance(val, str) and val != "" else None)

        rec = next((r for r in self.records if r["row_idx"] == row_idx), None)
        changed_cells = {}
        if rec is not None:
            col_values = rec.setdefault("col_values", {})
            for c, (excel_val, num_fmt) in row_cell_updates.items():
                key = f"col_{c}"
                if isinstance(excel_val, (datetime.datetime, datetime.date)):
                    new_str = format_date_display(excel_val)
                elif excel_val is None:
                    new_str = ""
                else:
                    new_str = str(excel_val).strip()

                old_str = col_values.get(key, "")
                if old_str != new_str:
                    changed_cells[(row_idx, c)] = (excel_val, num_fmt)
                col_values[key] = new_str

            ma_ho = ""
            if getattr(self, "ma_ho_col_key", None) and self.ma_ho_col_key in col_values:
                ma_ho = col_values[self.ma_ho_col_key].strip()
            ctv_yt = ""
            if getattr(self, "ctv_yt_col_key", None) and self.ctv_yt_col_key in col_values:
                ctv_yt = col_values[self.ctv_yt_col_key].strip()
            mkey_upd = cccd if cccd else f"{ho_ten_up}|{format_date_display(ns_val)}|{ma_ho}"
            is_chet = self._compute_is_chet(
                ghi_chu_khac, ghi_chu_extra, ghi_chu, col_l, quan_he,
                col_values, mkey=mkey_upd
            )

            rec["ho_ten"] = ho_ten_up
            rec["quan_he"] = quan_he
            rec["ngay_sinh"] = ns_val
            rec["ngay_sinh_str"] = format_date_display(ns_val)
            rec["gioi_tinh"] = gioi_tinh
            rec["cccd"] = cccd
            rec["ngay_cap"] = ngay_cap_val
            rec["ngay_cap_str"] = format_date_display(ngay_cap_val)
            rec["dia_chi"] = dia_chi
            rec["dia_chi_norm"] = normalize_address(dia_chi)
            rec["ap"] = ap
            rec["ghi_chu"] = ghi_chu
            rec["sdt"] = sdt
            rec["col_l"] = col_l
            rec["ghi_chu_khac"] = ghi_chu_khac
            rec["ghi_chu_extra"] = ghi_chu_extra
            rec["ma_ho"] = ma_ho
            rec["ma_ho_norm"] = ma_ho.upper() if ma_ho else ""
            rec["ctv_yt"] = ctv_yt
            rec["is_chet"] = is_chet
            rec.pop("_dob_dt", None)
            rec.pop("tuoi", None)
            rec.pop("tuoi_str", None)
            rec.pop("_search_blob", None)
        else:
            for c, (excel_val, num_fmt) in row_cell_updates.items():
                changed_cells[(row_idx, c)] = (excel_val, num_fmt)

        if not changed_cells:
            return True

        if background:
            self._enqueue_cell_writes(changed_cells)
            return True

        self.flush_pending_writes()
        if not self._backup_created_session:
            self.create_backup()
            self._backup_created_session = True

        wb = openpyxl.load_workbook(self.excel_path)
        ws = wb[self.sheet_name] if self.sheet_name in wb.sheetnames else wb.active
        for (r_i, c_i), (excel_val, num_fmt) in changed_cells.items():
            cell = ws.cell(row=r_i, column=c_i, value=excel_val)
            if num_fmt:
                cell.number_format = num_fmt

        try:
            wb.save(self.excel_path)
            wb.close()
        except PermissionError:
            wb.close()
            raise FileLockedError("File Excel đang mở. Vui lòng đóng Excel trước khi lưu!")

        return True

    def delete_record(self, row_idx):
        """
        Delete a citizen record at row_idx directly from Excel.
        - Creates a backup copy before deletion.
        - Deletes the row in Excel.
        - Re-sequences STT for all remaining data rows (1 to N).
        """
        self.flush_pending_writes()
        self.check_file_writable()
        if not self._backup_created_session:
            self.create_backup()
            self._backup_created_session = True

        wb = openpyxl.load_workbook(self.excel_path)
        ws = wb[self.sheet_name] if self.sheet_name in wb.sheetnames else wb.active

        # Delete specified row
        ws.delete_rows(row_idx)

        # Re-sequence STT for all remaining valid data rows
        stt_counter = 1
        max_c_limit = len(self.column_defs) if getattr(self, "column_defs", None) else 14
        cells_dict = getattr(ws, "_cells", None)
        for r in range(self.data_start_row, ws.max_row + 1):
            v2 = ws.cell(row=r, column=2).value
            if v2 is not None and str(v2).strip() != "":
                has_data = True
            elif cells_dict is not None:
                has_data = any(
                    cells_dict[(r, c)].value is not None and str(cells_dict[(r, c)].value).strip() != ""
                    for c in range(1, max_c_limit + 1)
                    if (r, c) in cells_dict
                )
            else:
                has_data = any(
                    ws.cell(row=r, column=c).value is not None and str(ws.cell(row=r, column=c).value).strip() != ""
                    for c in range(1, max_c_limit + 1)
                )
            if has_data:
                ws.cell(row=r, column=1, value=stt_counter)
                stt_counter += 1

        try:
            wb.save(self.excel_path)
            wb.close()
        except PermissionError:
            wb.close()
            raise FileLockedError("File Excel đang mở. Vui lòng đóng Excel trước khi lưu!")

        self.load_data()
        return True
