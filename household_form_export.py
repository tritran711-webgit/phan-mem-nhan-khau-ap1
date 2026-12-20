"""
Xuất "Phiếu hộ dân cư (A0/CTV)" cho 1 hộ gia đình ra file Excel theo đúng bố cục mẫu giấy:
  I   - Thông tin cơ bản của Hộ (bảng thành viên)
  II  - Theo dõi sử dụng BPTT
  III - Theo dõi các thay đổi (1. Trẻ mới sinh, 2. Người chết, 3. Bà mẹ mang thai,
        4. Chuyển đi khỏi xã, 5. Chuyển đến từ xã khác, 6. Thay đổi thông tin cơ bản)
"""
import datetime
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

from excel_handler import parse_dob, calculate_age, get_relationship_priority, calculate_tdvh

# Các cột bổ sung theo mẫu phiếu (thêm vào file gốc nếu chưa có)
FORM_EXTRA_COLUMNS = [
    "Số thẻ BHYT",
    "Dân tộc",
    "Trình độ văn hóa",
    "Tình trạng hôn nhân",
    # Ô 1: Trẻ sinh ra
    "Nơi đẻ",
    "Con thứ mấy",
    # Ô 2: Người chết
    "Ngày chết",
    "Ghi chú chết",
    # Ô 3: Chuyển đến & Ô 4: Chuyển đi
    "Ngày đi",
    "Nơi đi",
    "Nơi đến",
    "Ghi chú",
    # Ô 5: Thay đổi thông tin
    "Thông tin cũ",
    "Thông tin mới",
    # Ô 6: Mới sử dụng BPTT (5 giai đoạn cho phụ nữ 15-49 tuổi)
    "Ngày sử dụng",
    "BPTT mới sử dụng",
    "Ngày sử dụng 2",
    "BPTT mới sử dụng 2",
    "Ngày sử dụng 3",
    "BPTT mới sử dụng 3",
    "Ngày sử dụng 4",
    "BPTT mới sử dụng 4",
    "Ngày sử dụng 5",
    "BPTT mới sử dụng 5",
    # Ô 7: Thôi sử dụng BPTT (3 giai đoạn cho phụ nữ 15-49 tuổi)
    "Ngày thôi sử dụng",
    "BPTT thôi sử dụng",
    "Ngày thôi sử dụng 2",
    "BPTT thôi sử dụng 2",
    "Ngày thôi sử dụng 3",
    "BPTT thôi sử dụng 3",
    # Ô 8: Sự kiện thai sản
    "Ngày có sự kiện",
    "Sự kiện thai sản",
    "Mang thai lần thứ",
    "Cộng số người có sự kiện",
]

# 5 giai đoạn Ô 6 (Mới sử dụng BPTT) và 3 giai đoạn Ô 7 (Thôi sử dụng BPTT)
BPTT_START_SLOTS = [
    ("ngay_su_dung", "Ngày sử dụng", "bptt_moi", "BPTT mới sử dụng"),
    ("ngay_su_dung_2", "Ngày sử dụng 2", "bptt_moi_2", "BPTT mới sử dụng 2"),
    ("ngay_su_dung_3", "Ngày sử dụng 3", "bptt_moi_3", "BPTT mới sử dụng 3"),
    ("ngay_su_dung_4", "Ngày sử dụng 4", "bptt_moi_4", "BPTT mới sử dụng 4"),
    ("ngay_su_dung_5", "Ngày sử dụng 5", "bptt_moi_5", "BPTT mới sử dụng 5"),
]

BPTT_STOP_SLOTS = [
    ("ngay_thoi_su_dung", "Ngày thôi sử dụng", "bptt_thoi", "BPTT thôi sử dụng"),
    ("ngay_thoi_su_dung_2", "Ngày thôi sử dụng 2", "bptt_thoi_2", "BPTT thôi sử dụng 2"),
    ("ngay_thoi_su_dung_3", "Ngày thôi sử dụng 3", "bptt_thoi_3", "BPTT thôi sử dụng 3"),
]

# Các trường nhập tương ứng khi tích vào từng ô 1..8 (riêng ô 6 có 6.1..6.5 và ô 7 có 7.1..7.3)
SECTION_FIELDS = {
    1: [
        ("noi_de", "Nơi đẻ", "Nơi đẻ"),
        ("con_thu_may", "Con thứ mấy", "Con thứ mấy"),
    ],
    2: [
        ("ngay_chet", "Ngày chết", "Ngày chết"),
        ("ghi_chu_chet", "Ghi chú chết", "Ghi chú chết"),
    ],
    3: [
        ("ngay_di_3", "Ngày đi", "Ngày đi"),
        ("noi_di", "Nơi đi", "Nơi đi"),
    ],
    4: [
        ("ngay_di", "Ngày đi", "Ngày đi"),
        ("noi_den", "Nơi đến", "Nơi đến"),
        ("ghi_chu_di", "Ghi chú", "Ghi chú"),
    ],
    5: [
        ("thong_tin_cu", "Thông tin cũ", "Thông tin cũ"),
        ("thong_tin_moi", "Thông tin mới", "Thông tin mới"),
    ],
    6: [
        ("ngay_su_dung", "Ngày sử dụng", "Ngày sử dụng"),
        ("bptt_moi", "BPTT mới sử dụng", "BPTT mới sử dụng"),
    ],
    "6.1": [
        ("ngay_su_dung", "Ngày sử dụng (GĐ 1)", "Ngày sử dụng"),
        ("bptt_moi", "BPTT mới sử dụng (GĐ 1)", "BPTT mới sử dụng"),
    ],
    "6.2": [
        ("ngay_su_dung_2", "Ngày sử dụng (GĐ 2)", "Ngày sử dụng 2"),
        ("bptt_moi_2", "BPTT mới sử dụng (GĐ 2)", "BPTT mới sử dụng 2"),
    ],
    "6.3": [
        ("ngay_su_dung_3", "Ngày sử dụng (GĐ 3)", "Ngày sử dụng 3"),
        ("bptt_moi_3", "BPTT mới sử dụng (GĐ 3)", "BPTT mới sử dụng 3"),
    ],
    "6.4": [
        ("ngay_su_dung_4", "Ngày sử dụng (GĐ 4)", "Ngày sử dụng 4"),
        ("bptt_moi_4", "BPTT mới sử dụng (GĐ 4)", "BPTT mới sử dụng 4"),
    ],
    "6.5": [
        ("ngay_su_dung_5", "Ngày sử dụng (GĐ 5)", "Ngày sử dụng 5"),
        ("bptt_moi_5", "BPTT mới sử dụng (GĐ 5)", "BPTT mới sử dụng 5"),
    ],
    7: [
        ("ngay_thoi_su_dung", "Ngày thôi sử dụng (GĐ 1)", "Ngày thôi sử dụng"),
        ("bptt_thoi", "BPTT thôi sử dụng (GĐ 1)", "BPTT thôi sử dụng"),
    ],
    "7.1": [
        ("ngay_thoi_su_dung", "Ngày thôi sử dụng (GĐ 1)", "Ngày thôi sử dụng"),
        ("bptt_thoi", "BPTT thôi sử dụng (GĐ 1)", "BPTT thôi sử dụng"),
    ],
    "7.2": [
        ("ngay_thoi_su_dung_2", "Ngày thôi sử dụng (GĐ 2)", "Ngày thôi sử dụng 2"),
        ("bptt_thoi_2", "BPTT thôi sử dụng (GĐ 2)", "BPTT thôi sử dụng 2"),
    ],
    "7.3": [
        ("ngay_thoi_su_dung_3", "Ngày thôi sử dụng (GĐ 3)", "Ngày thôi sử dụng 3"),
        ("bptt_thoi_3", "BPTT thôi sử dụng (GĐ 3)", "BPTT thôi sử dụng 3"),
    ],
    8: [
        ("ngay_co_su_kien", "Ngày có sự kiện", "Ngày có sự kiện"),
        ("su_kien_thai_san", "Sự kiện thai sản", "Sự kiện thai sản"),
        ("mang_thai_lan_thu", "Mang thai lần thứ", "Mang thai lần thứ"),
        ("cong_so_nguoi_co_su_kien", "Cộng số người có sự kiện", "Cộng số người có sự kiện"),
    ],
}

FONT_NAME = "Times New Roman"
N_COLS = 42
THIN = Side(style="thin", color="000000")
BORDER_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

DOTS = "........................................"
DATE_DOTS = "........../........../.............."

# Section I column layout on a 42-column grid: (title, start_col, end_col)
SEC1_COLS = [
    ("Số\nTT", 1, 2),
    ("Họ và tên", 3, 11),
    ("Mã đối tượng\n(Số thẻ BHYT)", 12, 17),
    ("Quan hệ với\nchủ hộ", 18, 21),
    ("Giới\ntính", 22, 23),
    ("Ngày sinh,\ntháng, năm sinh", 24, 28),
    ("Dân tộc", 29, 31),
    ("Trình độ\nvăn hóa", 32, 34),
    ("Tình trạng\nhôn nhân", 35, 38),
    ("Tình trạng\ncư trú", 39, 42),
]


def _f(size=10, bold=False, italic=False):
    return Font(name=FONT_NAME, size=size, bold=bold, italic=italic)


def _put(ws, row, c1, c2, text, font=None, align="left", wrap=False, border=False, valign="center"):
    if c2 > c1:
        ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
    cell = ws.cell(row=row, column=c1, value=text)
    cell.font = font or _f()
    cell.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap)
    if border:
        for c in range(c1, c2 + 1):
            ws.cell(row=row, column=c).border = BORDER_ALL
    return cell


def _put_block(ws, r1, r2, c1, c2, text, font=None, align="center", wrap=True):
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    cell = ws.cell(row=r1, column=c1, value=text)
    cell.font = font or _f()
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).border = BORDER_ALL


def _val(rec, key):
    if not key:
        return ""
    return str(rec.get("col_values", {}).get(key, "") or "").strip()


def _format_cu_tru(raw_val):
    """Return blank when residence status is 'thường trú' on Phiếu hộ dân cư (A0/CTV)."""
    import unicodedata
    s = str(raw_val or "").strip()
    norm = unicodedata.normalize("NFC", s).lower()
    if norm in ("thường trú", "thuong tru", "thường trú thực tế"):
        return ""
    return s


def _or_dots(label, value, dots=DOTS):
    value = str(value or "").strip()
    return f"{label} {value}" if value else f"{label}{dots}"


def get_chu_ho_name(members):
    """Return name of the head of household (or first member)."""
    for m in members:
        if "chủ hộ" in str(m.get("quan_he", "")).lower():
            return str(m.get("ho_ten", "")).strip()
    return str(members[0].get("ho_ten", "")).strip() if members else ""


def extract_bptt_code(raw_val):
    """Extract only the short BPTT code (e.g. '1', '4', '1/1', '19', 'T', 'N', 'S', '0') from a BPTT string."""
    s = str(raw_val or "").strip()
    if not s:
        return ""
    for sep in ("–", "—", "-"):
        if sep in s:
            return s.split(sep, 1)[0].strip()
    try:
        from ui_components import BPTT_OPTIONS
        s_low = s.lower()
        for opt in BPTT_OPTIONS:
            for sep in ("–", "—", "-"):
                if sep in opt:
                    code, desc = [p.strip() for p in opt.split(sep, 1)]
                    if s_low == desc.lower() or s_low == code.lower():
                        return code
    except Exception:
        pass
    return s


def _parse_month_year(date_str):
    """Parse (year, month) from DD/MM/YYYY, MM/YYYY, YYYY-MM-DD, or YYYY."""
    import re
    s = str(date_str or "").strip()
    if not s:
        return None
    m = re.match(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$", s)
    if m:
        mm = int(m.group(2))
        yy = int(m.group(3))
        if yy < 100:
            yy += 2000
        if 1 <= mm <= 12 and 1900 <= yy <= 2100:
            return (yy, mm)
    m = re.match(r"^(\d{1,2})[/\-.](\d{4})$", s)
    if m:
        mm = int(m.group(1))
        yy = int(m.group(2))
        if 1 <= mm <= 12 and 1900 <= yy <= 2100:
            return (yy, mm)
    m = re.match(r"^(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})$", s)
    if m:
        yy = int(m.group(1))
        mm = int(m.group(2))
        if 1 <= mm <= 12 and 1900 <= yy <= 2100:
            return (yy, mm)
    m = re.match(r"^(\d{4})$", s)
    if m:
        yy = int(m.group(1))
        if 1900 <= yy <= 2100:
            return (yy, 1)
    return None


def is_female_reproductive_age(m):
    """Return True if member `m` is female and aged 15..49."""
    gt = str(m.get("gioi_tinh", "")).strip().lower()
    if gt not in ("nữ", "nu"):
        return False
    dob = parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
    age = calculate_age(dob)
    if age is None:
        return False
    return 15 <= age <= 49


def is_married_female_reproductive_age(m, members=None, manager=None):
    """
    Return True if member `m` is a female in reproductive age (15..49) who is married ('có chồng').
    Checks:
    1. Explicit 'Tình trạng hôn nhân' column if filled.
    2. Household relationship ('Quan hệ') and presence of spouse in `members`.
    """
    if not is_female_reproductive_age(m):
        return False

    import unicodedata

    def _norm(s):
        return unicodedata.normalize("NFC", str(s or "")).strip().lower()

    # 1. Check explicit marital status column ("Tình trạng hôn nhân")
    hn_val = ""
    col_vals = m.get("col_values", {})
    if manager is not None:
        hn_key = manager.find_col_key("hôn nhân")
        if hn_key:
            hn_val = _norm(col_vals.get(hn_key, ""))
    if not hn_val and col_vals:
        for v in col_vals.values():
            vn = _norm(v)
            if vn in ("có chồng", "có vợ", "có chồng/vợ", "độc thân", "chưa kết hôn", "góa", "ly hôn", "ly thân"):
                hn_val = vn
                break

    if hn_val:
        if any(k in hn_val for k in ("chưa", "độc thân", "doc than", "góa", "goa", "ly hôn", "ly hon", "ly thân", "ly than")):
            return False
        if any(k in hn_val for k in ("có chồng", "co chong", "có vợ", "co vo", "kết hôn", "ket hon", "lập gia đình", "chồng", "vợ")):
            return True

    # 2. Infer from household relationship ("Quan hệ") and household members
    qh = _norm(m.get("quan_he", ""))
    living = [x for x in (members or []) if not x.get("is_chet")]

    if qh in ("vợ", "vo") or "vợ" in qh:
        return True
    if "dâu" in qh:
        return True
    if "chủ hộ" in qh:
        for x in living:
            qhx = _norm(x.get("quan_he", ""))
            if "chồng" in qhx or "chông" in qhx:
                return True
            if qhx in ("vợ", "vo") and _norm(x.get("gioi_tinh", "")) == "nam":
                return True
        return False
    if qh in ("con", "con đẻ", "con gái", "con ruột", "con nuôi"):
        re_members = [
            x for x in living
            if ("rể" in _norm(x.get("quan_he", "")) or "rễ" in _norm(x.get("quan_he", "")))
            and "cháu" not in _norm(x.get("quan_he", ""))
        ]
        if re_members:
            fem_cons = [
                x for x in living
                if _norm(x.get("quan_he", "")) in ("con", "con đẻ", "con gái", "con ruột", "con nuôi")
                and _norm(x.get("gioi_tinh", "")) in ("nữ", "nu")
                and (calculate_age(parse_dob(x.get("ngay_sinh"), x.get("ngay_sinh_str"))) or 0) >= 18
            ]
            if len(fem_cons) <= len(re_members):
                return True
            m_age = calculate_age(parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))) or 0
            matched = set()
            for r_mem in re_members:
                r_age = calculate_age(parse_dob(r_mem.get("ngay_sinh"), r_mem.get("ngay_sinh_str"))) or 0
                best = min(fem_cons, key=lambda fc: abs((calculate_age(parse_dob(fc.get("ngay_sinh"), fc.get("ngay_sinh_str"))) or 0) - r_age))
                matched.add(best.get("row_idx"))
            if m.get("row_idx") in matched and m_age >= 18:
                return True
        return False
    if qh in ("mẹ", "má", "cha - mẹ"):
        for x in living:
            qhx = _norm(x.get("quan_he", ""))
            if qhx in ("cha", "bố", "ba", "cha - mẹ") and _norm(x.get("gioi_tinh", "")) == "nam":
                return True
        return False
    if "cháu" in qh:
        chau_re = [x for x in living if "cháu" in _norm(x.get("quan_he", "")) and ("rể" in _norm(x.get("quan_he", "")) or "rễ" in _norm(x.get("quan_he", "")))]
        if chau_re:
            fem_chaus = [
                x for x in living
                if "cháu" in _norm(x.get("quan_he", ""))
                and _norm(x.get("gioi_tinh", "")) in ("nữ", "nu")
                and (calculate_age(parse_dob(x.get("ngay_sinh"), x.get("ngay_sinh_str"))) or 0) >= 18
            ]
            if len(fem_chaus) <= len(chau_re):
                return True
    return False


def is_male_18_plus(m):
    """Return True if member `m` is male and aged >= 18."""
    gt = str(m.get("gioi_tinh", "")).strip().lower()
    if gt != "nam":
        return False
    dob = parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
    age = calculate_age(dob)
    if age is None:
        return False
    return age >= 18


def get_allowed_sections(m, month=None, year=None):
    """
    Return tuple of allowed section numbers (1..8) for member `m`:
    - Ô 1 (Trẻ sinh ra): chỉ hiện khi Ngày sinh có tháng & năm trùng với Tháng & Năm ở trên.
    - Nữ trong tuổi sinh đẻ (15-49 tuổi): hiện đến ô 8.
    - Nam từ 18 tuổi trở lên: bỏ ô 7, 8 (hiện đến ô 6; riêng ô 6 chỉ có Triệt sản Nam).
    - Các đối tượng còn lại (Nữ ngoài 15-49, Nam < 18): bỏ ô 6, 7, 8 (chỉ hiện đến ô 5).
    """
    today = datetime.date.today()
    ref_m = int(month) if month is not None else today.month
    ref_y = int(year) if year is not None else today.year
    dob = parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
    prefix = (1,) if (dob is not None and dob.month == ref_m and dob.year == ref_y) else ()

    if is_female_reproductive_age(m):
        return prefix + (2, 3, 4, 5, 6, 7, 8)
    if is_male_18_plus(m):
        return prefix + (2, 3, 4, 5, 6)
    return prefix + (2, 3, 4, 5)


def prepare_form_data(manager, members, ma_ho="", dia_chi=""):
    """Collect all data needed to render the household form (shared by Excel / PDF / preview)."""
    members = sorted(members, key=lambda m: (get_relationship_priority(m.get("quan_he", "")), m.get("row_idx", 0)))
    living = [m for m in members if not m.get("is_chet")]
    deceased = [m for m in members if m.get("is_chet")]

    key_bhyt = manager.find_col_key("bhyt", "mã đối tượng")
    key_dantoc = manager.find_col_key("dân tộc")
    key_tdvh = manager.find_col_key("trình độ", "văn hóa")
    key_honnhan = manager.find_col_key("hôn nhân")
    key_cutru = manager.find_col_key("tình trạng cư trú")

    excel_path = getattr(manager, "excel_path", None) if manager else None
    all_json_data = _load_all_marks(excel_path)
    title_to_fkey = {
        "Nơi đẻ": "noi_de",
        "Con thứ mấy": "con_thu_may",
        "Ngày chết": "ngay_chet",
        "Ghi chú chết": "ghi_chu_chet",
        "Ngày đi": "ngay_di",
        "Nơi đi": "noi_di",
        "Nơi đến": "noi_den",
        "Ghi chú": "ghi_chu_di",
        "Thông tin cũ": "thong_tin_cu",
        "Thông tin mới": "thong_tin_moi",
        "Ngày sử dụng": "ngay_su_dung",
        "BPTT mới sử dụng": "bptt_moi",
        "Ngày sử dụng 2": "ngay_su_dung_2",
        "BPTT mới sử dụng 2": "bptt_moi_2",
        "Ngày sử dụng 3": "ngay_su_dung_3",
        "BPTT mới sử dụng 3": "bptt_moi_3",
        "Ngày sử dụng 4": "ngay_su_dung_4",
        "BPTT mới sử dụng 4": "bptt_moi_4",
        "Ngày sử dụng 5": "ngay_su_dung_5",
        "BPTT mới sử dụng 5": "bptt_moi_5",
        "Ngày thôi sử dụng": "ngay_thoi_su_dung",
        "BPTT thôi sử dụng": "bptt_thoi",
        "Ngày thôi sử dụng 2": "ngay_thoi_su_dung_2",
        "BPTT thôi sử dụng 2": "bptt_thoi_2",
        "Ngày thôi sử dụng 3": "ngay_thoi_su_dung_3",
        "BPTT thôi sử dụng 3": "bptt_thoi_3",
        "Ngày có sự kiện": "ngay_co_su_kien",
        "Sự kiện thai sản": "su_kien_thai_san",
        "Mang thai lần thứ": "mang_thai_lan_thu",
        "Cộng số người có sự kiện": "cong_so_nguoi_co_su_kien",
    }

    def xval(m, title, fkey_override=None):
        find_fn = getattr(manager, "find_extra_col_key", None) or (manager.find_col_key if manager else None)
        ck = find_fn(title) if find_fn else None
        v = _val(m, ck) if ck else ""
        if v:
            return v
        fk = fkey_override or title_to_fkey.get(title)
        if fk and isinstance(all_json_data, dict):
            mk = member_key(m)
            for k_json in sorted(all_json_data.keys(), reverse=True):
                if k_json.endswith("_fields") and isinstance(all_json_data[k_json], dict):
                    mf = all_json_data[k_json].get(mk)
                    if isinstance(mf, dict) and mf.get(fk):
                        return str(mf[fk]).strip()
        return ""

    if not ma_ho and members:
        ma_ho = members[0].get("ma_ho", "")
    if not dia_chi and members:
        dia_chi = members[0].get("dia_chi", "")
    ap = members[0].get("ap", "") if members else ""
    dia_chi_full = dia_chi
    if ap and ap.lower() not in (dia_chi or "").lower():
        dia_chi_full = f"{dia_chi} ({ap})" if dia_chi else ap

    rows = []
    for i, m in enumerate(living):
        dob = parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
        dob_s = dob.strftime("%d/%m/%Y") if dob else m.get("ngay_sinh_str", "")
        cu_tru = _format_cu_tru(_val(m, key_cutru) if key_cutru else m.get("ghi_chu", ""))
        tdvh_v = _val(m, key_tdvh) or calculate_tdvh(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
        rows.append([f"{i + 1}.", m.get("ho_ten", ""), _val(m, key_bhyt), m.get("quan_he", ""),
                     m.get("gioi_tinh", ""), dob_s, _val(m, key_dantoc), tdvh_v,
                     _val(m, key_honnhan), cu_tru])

    today = datetime.date.today()
    newborns = []
    newborn_details = []
    for m in living:
        dob = parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
        dob_s = dob.strftime("%d/%m/%Y") if dob else m.get("ngay_sinh_str", "")
        noi_de = xval(m, "Nơi đẻ")
        con_thu = xval(m, "Con thứ mấy")
        if (dob and 0 <= (today - dob).days <= 365) or noi_de or con_thu:
            newborns.append((m.get("ho_ten", ""), dob_s))
            newborn_details.append((m.get("ho_ten", ""), dob_s, noi_de, con_thu))

    deceased_details = []
    seen_dec = set()
    for d in deceased + [m for m in members if xval(m, "Ngày chết") or xval(m, "Ghi chú chết")]:
        rid = d.get("row_idx")
        if rid not in seen_dec:
            seen_dec.add(rid)
            deceased_details.append((d.get("ho_ten", ""), xval(d, "Ngày chết")))

    pregnant_list = [
        (m.get("ho_ten", ""), xval(m, "Mang thai lần thứ"), xval(m, "Ngày có sự kiện"))
        for m in living
        if xval(m, "Mang thai lần thứ") or xval(m, "Sự kiện thai sản") or xval(m, "Ngày có sự kiện")
    ]
    move_out_list = [
        (m.get("ho_ten", ""), xval(m, "Ngày đi"), xval(m, "Nơi đến"))
        for m in members
        if xval(m, "Nơi đến")
    ]
    move_in_list = [
        (m.get("ho_ten", ""), xval(m, "Ngày đi"), xval(m, "Nơi đi"))
        for m in members
        if xval(m, "Nơi đi")
    ]
    changes_list = [
        ("", f"{xval(m, 'Thông tin cũ')} -> {xval(m, 'Thông tin mới')}".strip(" ->"), m.get("ho_ten", ""))
        for m in members
        if xval(m, "Thông tin cũ") or xval(m, "Thông tin mới")
    ]
    years = list(range(today.year - 4, today.year + 1))

    def _has_bptt_data(m):
        for fk_d, col_d, fk_b, col_b in BPTT_START_SLOTS + BPTT_STOP_SLOTS:
            if xval(m, col_d, fk_d) or xval(m, col_b, fk_b):
                return True
        if xval(m, "Ngày có sự kiện") and extract_bptt_code(xval(m, "Sự kiện thai sản")) in ("T", "N", "S"):
            return True
        return False

    def _is_female_15_49(m):
        if str(m.get("gioi_tinh", "")).strip().lower() not in ("nữ", "nu"):
            return False
        d = parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
        if not d:
            return False
        age_y = today.year - d.year
        return 15 <= age_y <= 49

    def _next_ym(ym_val):
        y_v, m_v = ym_val
        return (y_v, m_v + 1) if m_v < 12 else (y_v + 1, 1)

    def _prev_ym(ym_val):
        y_v, m_v = ym_val
        return (y_v, m_v - 1) if m_v > 1 else (y_v - 1, 12)

    bptt_candidates = [m for m in living if (6 in get_allowed_sections(m)) and _has_bptt_data(m)]
    bptt_member = next((m for m in bptt_candidates if is_female_reproductive_age(m)), None)
    if bptt_member is None and bptt_candidates:
        bptt_member = bptt_candidates[0]

    bptt_info = None
    if bptt_member:
        dob_b = parse_dob(bptt_member.get("ngay_sinh"), bptt_member.get("ngay_sinh_str"))
        timeline_events = []
        first_ngay_sd = ""
        first_bptt_moi = ""
        for idx_s, (fk_d, col_d, fk_b, col_b) in enumerate(BPTT_START_SLOTS):
            d_raw = xval(bptt_member, col_d, fk_d)
            b_raw = xval(bptt_member, col_b, fk_b)
            if not first_ngay_sd and d_raw:
                first_ngay_sd = d_raw
            if not first_bptt_moi and b_raw:
                first_bptt_moi = b_raw
            ym = _parse_month_year(d_raw)
            code = extract_bptt_code(b_raw)
            if ym and code != "":
                timeline_events.append((ym, 0, idx_s, False, code, d_raw, b_raw))

        for idx_t, (fk_d, col_d, fk_b, col_b) in enumerate(BPTT_STOP_SLOTS):
            d_raw = xval(bptt_member, col_d, fk_d)
            b_raw = xval(bptt_member, col_b, fk_b)
            ym = _parse_month_year(d_raw)
            code = extract_bptt_code(b_raw)
            if ym:
                timeline_events.append((ym, 1, idx_t, True, code if code != "" else "0", d_raw, b_raw))

        sk_ym = _parse_month_year(xval(bptt_member, "Ngày có sự kiện"))
        sk_code = extract_bptt_code(xval(bptt_member, "Sự kiện thai sản"))
        if sk_ym and sk_code in ("T", "N", "S"):
            timeline_events.append((
                sk_ym, 2, 0, sk_code in ("S", "N"), sk_code,
                xval(bptt_member, "Ngày có sự kiện"), xval(bptt_member, "Sự kiện thai sản")
            ))

        existing_s_months = {e[0] for e in timeline_events if e[4] == "S"}
        earliest_ym = min((e[0] for e in timeline_events), default=None)
        for ch_m in living:
            if _guess_mother(ch_m, members) is bptt_member:
                ch_dob = parse_dob(ch_m.get("ngay_sinh"), ch_m.get("ngay_sinh_str"))
                if ch_dob:
                    ch_ym = (ch_dob.year, ch_dob.month)
                    has_sec1 = bool(xval(ch_m, "Nơi đẻ") or xval(ch_m, "Con thứ mấy"))
                    if ch_ym not in existing_s_months and (has_sec1 or (earliest_ym and ch_ym >= earliest_ym)):
                        timeline_events.append((
                            ch_ym, 2, 1, True, "S",
                            ch_dob.strftime("%d/%m/%Y"), "S – Sinh con"
                        ))
                        existing_s_months.add(ch_ym)

        timeline_events.sort(key=lambda e: (e[0], e[1], e[2]))

        start_only = [e for e in timeline_events if not e[3] and e[4] not in ("0", "S", "N", "19", "79")]
        if start_only:
            first_ngay_sd = start_only[0][5] or first_ngay_sd
            first_bptt_moi = start_only[0][6] or first_bptt_moi
        elif timeline_events:
            first_ngay_sd = timeline_events[0][5] or first_ngay_sd
            first_bptt_moi = timeline_events[0][6] or first_bptt_moi

        bptt_grid = {}
        for k_ev, (ev_ym, _, _, is_stop, ev_code, _, _) in enumerate(timeline_events):
            # 1. Ghi mã sự kiện tại đúng tháng ev_ym
            if ev_ym[0] in years and 1 <= ev_ym[1] <= 12:
                bptt_grid[ev_ym] = ev_code

            # 2. Xác định mã duy trì cho các tháng kế tiếp (từ tháng sau ev_ym cho đến trước sự kiện kế tiếp)
            if ev_code in ("S", "N", "19", "79", "0") or is_stop:
                # Khi sinh con (S) hoặc thôi/không áp dụng BPTT -> tháng kế tiếp tự động ghi "0"
                # cho đến khi có áp dụng BPTT khác
                cont_code = "0"
            elif ev_code == "1/1":
                cont_code = "1"
            elif ev_code == "7/7":
                cont_code = "7"
            else:
                cont_code = ev_code

            next_ev_ym = timeline_events[k_ev + 1][0] if k_ev + 1 < len(timeline_events) else None
            fill_start = _next_ym(ev_ym)
            if next_ev_ym is not None:
                if next_ev_ym <= ev_ym:
                    continue
                fill_end = _prev_ym(next_ev_ym)
            else:
                fill_end = max((today.year, today.month), ev_ym)

            if fill_start <= fill_end:
                for yv in years:
                    for mth in range(1, 13):
                        if fill_start <= (yv, mth) <= fill_end:
                            bptt_grid[(yv, mth)] = cont_code

        bptt_info = {
            "ho_ten": bptt_member.get("ho_ten", ""),
            "nam_sinh": str(dob_b.year) if dob_b else bptt_member.get("ngay_sinh_str", ""),
            "ngay_su_dung": first_ngay_sd,
            "bptt_moi": first_bptt_moi,
            "bptt_code": extract_bptt_code(first_bptt_moi),
            "grid": bptt_grid,
        }

    return {
        "ma_ho": ma_ho or "",
        "dia_chi": dia_chi_full or "",
        "chu_ho": get_chu_ho_name(members),
        "rows": rows,
        "newborns": newborns[:2],
        "newborn_details": newborn_details[:2],
        "deceased": [d[0] for d in deceased_details][:2],
        "deceased_details": deceased_details[:2],
        "pregnant": pregnant_list[:1],
        "move_out": move_out_list[:2],
        "move_in": move_in_list[:2],
        "changes": changes_list,
        "bptt_info": bptt_info,
        "years": years,
    }


def export_household_form(manager, members, save_path, ma_ho="", dia_chi=""):
    """Generate the household form Excel file. Returns save_path."""
    members = sorted(members, key=lambda m: (get_relationship_priority(m.get("quan_he", "")), m.get("row_idx", 0)))
    living = [m for m in members if not m.get("is_chet")]
    deceased = [m for m in members if m.get("is_chet")]

    key_bhyt = manager.find_col_key("bhyt", "mã đối tượng")
    key_dantoc = manager.find_col_key("dân tộc")
    key_tdvh = manager.find_col_key("trình độ", "văn hóa")
    key_honnhan = manager.find_col_key("hôn nhân")
    # Tình trạng cư trú lấy từ cột "GHI CHÚ" (thường trú / tạm trú) trừ khi file có cột riêng
    key_cutru = manager.find_col_key("tình trạng cư trú")

    if not ma_ho and members:
        ma_ho = members[0].get("ma_ho", "")
    if not dia_chi and members:
        dia_chi = members[0].get("dia_chi", "")
    ap = members[0].get("ap", "") if members else ""
    dia_chi_full = dia_chi
    if ap and ap.lower() not in dia_chi.lower():
        dia_chi_full = f"{dia_chi} ({ap})" if dia_chi else ap

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Phieu ho"
    ws.sheet_view.showGridLines = False

    for c in range(1, N_COLS + 1):
        ws.column_dimensions[get_column_letter(c)].width = 3.3

    # ---------------- SECTION I ----------------
    r = 1
    _put(ws, r, 1, 15, _or_dots("I - Thông tin cơ bản của Hộ Số:", ma_ho, "..................."), _f(11, bold=True))
    _put(ws, r, 16, 26, "Phiếu hộ dân cư (A0/CTV)", _f(11, bold=True), align="center")
    _put(ws, r, 27, 42, _or_dots("Địa chỉ hộ:", dia_chi_full, "......................................................"),
         _f(11, bold=True), wrap=True)
    ws.row_dimensions[r].height = 22

    r = 2
    for title, c1, c2 in SEC1_COLS:
        _put(ws, r, c1, c2, title, _f(10, bold=True), align="center", wrap=True, border=True)
    ws.row_dimensions[r].height = 30

    n_rows = max(7, len(living))
    for i in range(n_rows):
        r = 3 + i
        m = living[i] if i < len(living) else None
        if m:
            dob = parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
            dob_s = dob.strftime("%d/%m/%Y") if dob else m.get("ngay_sinh_str", "")
            cu_tru = _format_cu_tru(_val(m, key_cutru) if key_cutru else m.get("ghi_chu", ""))
            tdvh_v = _val(m, key_tdvh) or calculate_tdvh(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
            values = [f"{i + 1}.", m.get("ho_ten", ""), _val(m, key_bhyt), m.get("quan_he", ""),
                      m.get("gioi_tinh", ""), dob_s, _val(m, key_dantoc), tdvh_v,
                      _val(m, key_honnhan), cu_tru]
        else:
            values = [f"{i + 1}."] + [""] * 9
        for (title, c1, c2), v in zip(SEC1_COLS, values):
            align = "left" if c1 in (3,) else "center"
            _put(ws, r, c1, c2, v, _f(10), align=align, wrap=True, border=True)
        ws.row_dimensions[r].height = 18

    # ---------------- BOTTOM SECTIONS ----------------
    R = 3 + n_rows + 1
    ws.row_dimensions[R - 1].height = 8
    line_h = 15.5
    for rr in range(R, R + 22):
        ws.row_dimensions[rr].height = line_h

    # II. THEO DÕI SỬ DỤNG BPTT (cols 1-12)
    form_data = prepare_form_data(manager, members, ma_ho, dia_chi)
    bptt_info = form_data.get("bptt_info") or {}
    bptt_grid = bptt_info.get("grid") or {}
    _put(ws, R, 1, 12, "II. THEO DÕI SỬ DỤNG BPTT", _f(11, bold=True))
    _put(ws, R + 1, 1, 12, _or_dots("Họ và tên:", bptt_info.get("ho_ten", ""), "." * 45), _f(10))
    _put(ws, R + 2, 1, 12, _or_dots("Năm sinh:", bptt_info.get("nam_sinh", ""), "." * 46), _f(10))
    _put(ws, R + 3, 1, 12, _or_dots("Tháng năm bắt đầu sử dụng BPTT:", bptt_info.get("ngay_su_dung", ""), " ......./......."), _f(10))
    years = form_data["years"]
    _put_block(ws, R + 5, R + 6, 1, 2, "Tháng", _f(10, bold=True))
    _put(ws, R + 5, 3, 12, "Năm", _f(10, bold=True), align="center", border=True)
    for j, y in enumerate(years):
        c1 = 3 + j * 2
        _put(ws, R + 6, c1, c1 + 1, str(y), _f(10, bold=True), align="center", border=True)
    for mth in range(1, 13):
        rr = R + 6 + mth
        _put(ws, rr, 1, 2, str(mth), _f(10), align="center", border=True)
        for j, y in enumerate(years):
            c1 = 3 + j * 2
            cell_code = bptt_grid.get((y, mth), "")
            _put(ws, rr, c1, c1 + 1, cell_code, _f(10, bold=bool(cell_code)), align="center", border=True)

    # III. THEO DÕI CÁC THAY ĐỔI
    _put(ws, R, 14, 31, "III. THEO DÕI CÁC THAY ĐỔI", _f(11, bold=True))

    # Column A (cols 14-22): 1. Trẻ mới sinh, 2. Người chết
    today = datetime.date.today()
    newborns = []
    for m in living:
        dob = parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
        if dob and 0 <= (today - dob).days <= 365:
            newborns.append((m, dob))
    newborns = newborns[:2]

    A1, A2 = 14, 22
    lines_a = [("1. Trẻ mới sinh", True)]
    for k in range(2):
        nb = newborns[k] if k < len(newborns) else None
        name = nb[0].get("ho_ten", "") if nb else ""
        dob_s = nb[1].strftime("%d/%m/%Y") if nb else ""
        lines_a += [
            (_or_dots(f"({k + 1}) Họ và tên:", name, "................................"), False),
            (_or_dots("Ngày sinh:", dob_s, " ........../........../.............."), False),
            ("Đẻ tại TYT [   ] nhà [   ] nơi khác........[   ]", False),
            ("      đẻ ngoài cơ sở y tế [   ]", False),
            ("Là con thứ ................. của bà mẹ", False),
            ("Đã SLSS ngày: ........./........./.............", False),
            ("cần theo dõi, quản lý [   ] không [   ]", False),
        ]
    lines_a.append(("", False))
    lines_a.append(("2. Người chết", True))
    for k in range(2):
        d = deceased[k] if k < len(deceased) else None
        lines_a += [
            (_or_dots(f"({k + 1}) Họ và tên:", d.get("ho_ten", "") if d else "", "................................"), False),
            ("      Ngày chết: ........./........./.............", False),
        ]
    for idx, (txt, bold) in enumerate(lines_a):
        _put(ws, R + 1 + idx, A1, A2, txt, _f(10, bold=bold))

    # Column B (cols 23-31): 3. Bà mẹ mang thai, 4. Chuyển đi, 5. Chuyển đến
    B1, B2 = 23, 31
    lines_b = [
        ("3. Bà mẹ mang thai", True),
        ("Họ và tên:" + "." * 34, False),
        ("Mang thai lần thứ:" + "." * 28, False),
        ("Ngày SLTS1: ........./........./.............", False),
        ("cần theo dõi, quản lý [   ] không [   ]", False),
        ("Ngày SLTS2: ........./........./.............", False),
        ("cần theo dõi, quản lý [   ] không [   ]", False),
        ("4. Chuyển đi khỏi xã", True),
        ("(1) Họ và tên:" + "." * 30, False),
        ("Ngày đi: ........./........./.............", False),
        ("Nơi đến:" + "." * 36, False),
        ("(2) Họ và tên:" + "." * 30, False),
        ("Ngày đi: ........./........./.............", False),
        ("Nơi đến:" + "." * 36, False),
        ("5. Chuyển đến từ xã khác", True),
        ("(1) Họ và tên:" + "." * 30, False),
        ("Ngày đến: ........./........./.............", False),
        ("Nơi đi:" + "." * 38, False),
        ("(2) Họ và tên:" + "." * 30, False),
        ("Ngày đến: ........./........./.............", False),
        ("Nơi đi:" + "." * 38, False),
    ]
    for idx, (txt, bold) in enumerate(lines_b):
        _put(ws, R + 1 + idx, B1, B2, txt, _f(10, bold=bold))

    # Column 6 (cols 32-42): 6. Thay đổi thông tin cơ bản
    C1, C2 = 32, 42
    lines_c = [
        ("6. Thay đổi thông tin cơ bản", True),
        ("- Họ, tên; ngày sinh; dân tộc; hôn nhân.", False),
        ("- Nhận con nuôi; quan hệ với chủ hộ;", False),
        ("- Ghi thông tin SLTS, SLSS", False),
        ("- Ghi thông tin tư vấn, KSK trước khi kết hôn", False),
        ("- Ghi thông tin KSK định kỳ cho người cao tuổi", False),
        ("- Sửa sai; xóa do ghi thừa; thêm do ghi thiếu", False),
    ]
    for idx, (txt, bold) in enumerate(lines_c):
        _put(ws, R + 1 + idx, C1, C2, txt, _f(9.5 if not bold else 10, bold=bold))

    th = R + 8
    _put(ws, th, 32, 34, "Ngày/tháng/năm", _f(8, bold=True), align="center", border=True)
    _put(ws, th, 35, 39, "Ghi thay đổi", _f(10, bold=True), align="center", border=True)
    _put(ws, th, 40, 42, "Tên", _f(10, bold=True), align="center", border=True)
    for rr in range(th + 1, R + 22):
        _put(ws, rr, 32, 34, "...../...../.......", _f(9), align="center", border=True)
        _put(ws, rr, 35, 39, "", _f(10), border=True)
        _put(ws, rr, 40, 42, "", _f(10), border=True)

    # Footer
    fr = R + 23
    _put(ws, fr, 1, N_COLS, "Cộng tác viên cập nhật thông tin hàng tháng", _f(14, bold=True, italic=True), align="center")
    ws.row_dimensions[fr].height = 24

    # Page setup: A4 landscape, fit on 1 page
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.35, bottom=0.35, header=0.1, footer=0.1)
    ws.print_options.horizontalCentered = True
    ws.print_area = f"A1:{get_column_letter(N_COLS)}{fr}"

    wb.save(save_path)
    wb.close()
    return save_path


# =====================================================================
#  PDF (vẽ trực tiếp theo tọa độ, giống mẫu phiếu giấy A4 ngang)
# =====================================================================
_PDF_FONTS = None


def _register_pdf_fonts():
    """Register Times New Roman (Vietnamese) fonts for reportlab. Returns dict of font names."""
    global _PDF_FONTS
    if _PDF_FONTS:
        return _PDF_FONTS
    import os
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    fdir = os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts")
    candidates = {
        "R": ["times.ttf", "arial.ttf", "segoeui.ttf"],
        "B": ["timesbd.ttf", "arialbd.ttf", "segoeuib.ttf"],
        "I": ["timesi.ttf", "ariali.ttf", "segoeuii.ttf"],
        "BI": ["timesbi.ttf", "arialbi.ttf", "segoeuiz.ttf"],
    }
    fonts = {}
    for style, files in candidates.items():
        name = f"PhieuHo-{style}"
        for fn in files:
            fp = os.path.join(fdir, fn)
            if os.path.exists(fp):
                try:
                    pdfmetrics.registerFont(TTFont(name, fp))
                    fonts[style] = name
                    break
                except Exception:
                    pass
        if style not in fonts:
            fonts[style] = fonts.get("R", "Helvetica")
    _PDF_FONTS = fonts
    return fonts


def export_household_form_pdf(manager, members, save_path, ma_ho="", dia_chi=""):
    """Draw the household form ('Phiếu hộ dân cư A0/CTV') as a single A4-landscape PDF page."""
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.pdfbase.pdfmetrics import stringWidth

    data = prepare_form_data(manager, members, ma_ho, dia_chi)
    F = _register_pdf_fonts()
    PW, PH = landscape(A4)  # 842 x 595
    c = rl_canvas.Canvas(save_path, pagesize=(PW, PH))
    c.setTitle(f"Phiếu hộ dân cư - {data['chu_ho']}")
    c.setLineWidth(0.6)

    def Y(y):  # convert top-based y to reportlab coordinates
        return PH - y

    def text(x, y, s, size=10, style="R"):
        c.setFont(F[style], size)
        c.drawString(x, Y(y), s)

    def text_c(xc, y, s, size=10, style="R"):
        c.setFont(F[style], size)
        c.drawCentredString(xc, Y(y), s)

    def fit(s, width, size, style="R", min_size=6):
        """Shrink font size so string fits width."""
        while size > min_size and stringWidth(s, F[style], size) > width:
            size -= 0.5
        return size

    def dotted(x, y, x_end, label, value="", size=10, label_style="R", value_style="B"):
        """Draw 'label' + value, or label followed by dots up to x_end."""
        c.setFont(F[label_style], size)
        c.drawString(x, Y(y), label)
        lx = x + stringWidth(label, F[label_style], size) + 2
        value = str(value or "").strip()
        if value:
            vs = fit(value, x_end - lx, size, value_style)
            c.setFont(F[value_style], vs)
            c.drawString(lx, Y(y), value)
        else:
            dw = stringWidth(".", F["R"], size)
            n = max(0, int((x_end - lx) / dw))
            c.setFont(F["R"], size)
            c.drawString(lx, Y(y), "." * n)

    def rect(x1, y1, x2, y2):
        c.rect(x1, Y(y2), x2 - x1, y2 - y1, stroke=1, fill=0)

    def hline(x1, x2, y):
        c.line(x1, Y(y), x2, Y(y))

    def vline(x, y1, y2):
        c.line(x, Y(y1), x, Y(y2))

    L, R = 22, PW - 22

    widths_px = [42, 213, 140, 93, 55, 109, 75, 81, 82, 83]
    scale = (R - L) / sum(widths_px)
    xs = [L]
    for w in widths_px:
        xs.append(xs[-1] + w * scale)
    xs[-1] = R

    def draw_header(page_label=""):
        dotted(L, 30, 300, "I - Thông tin cơ bản của Hộ Số:", data["ma_ho"], 11, "R", "B")
        text(318, 30, "Phiếu hộ dân cư (A0/CTV)", 11, "R")
        if page_label:
            c.setFont(F["I"], 9)
            c.drawRightString(R, 14, page_label)
        dotted(500, 30, R, "Địa chỉ hộ:", data["dia_chi"], 11, "R", "B")

    def draw_sec1(rows, n, row_h, t_top=38, h_head=30):
        """Draw Section I table with n rows (rows: list of value lists). Returns bottom y."""
        t_bot = t_top + h_head + row_h * n
        rect(L, t_top, R, t_bot)
        for x in xs[1:-1]:
            vline(x, t_top, t_bot)
        hline(L, R, t_top + h_head)
        for i in range(1, n):
            hline(L, R, t_top + h_head + row_h * i)

        for idx, (title, _, _) in enumerate(SEC1_COLS):
            parts = title.split("\n")
            xc = (xs[idx] + xs[idx + 1]) / 2
            if len(parts) == 1:
                text_c(xc, t_top + h_head / 2 + 3.5, parts[0], 10)
            else:
                text_c(xc, t_top + 12.5, parts[0], 10)
                text_c(xc, t_top + 24.5, parts[1], 10)

        fsize = min(10, row_h * 0.68)
        for i in range(n):
            yb = t_top + h_head + row_h * (i + 1) - (row_h - fsize * 0.7) / 2
            vals = rows[i] if i < len(rows) else [f"{i + 1}."] + [""] * 9
            for j, v in enumerate(vals):
                if not v:
                    continue
                cw = xs[j + 1] - xs[j] - 6
                s = fit(str(v), cw, fsize)
                if j == 1:
                    text(xs[j] + 4, yb, str(v), s)
                else:
                    text_c((xs[j] + xs[j + 1]) / 2, yb, str(v), s)
        return t_bot

    # ---------------- I. HEADER + TABLE ----------------
    FIRST_MAX, CONT_MAX = 10, 28
    all_rows = data["rows"]
    first_rows, rest_rows = all_rows[:FIRST_MAX], all_rows[FIRST_MAX:]
    n_pages = 1 + (len(rest_rows) + CONT_MAX - 1) // CONT_MAX
    draw_header(f"Trang 1/{n_pages}" if n_pages > 1 else "")
    n = max(7, len(first_rows))
    row_h = 17.0 if n <= 7 else 119.0 / n
    t_bot = draw_sec1(first_rows, n, row_h)

    # ---------------- BOTTOM SECTIONS ----------------
    top = t_bot + 16
    step = 15.2
    x_II, x_II_end = L, 222
    x_A, x_A_end = 233, 415
    x_B, x_B_end = 425, 592
    x_C, x_C_end = 602, R

    # II. THEO DÕI SỬ DỤNG BPTT
    bptt_info = data.get("bptt_info") or {}
    text(x_II, top, "II. THEO DÕI SỬ DỤNG BPTT", 11, "B")
    dotted(x_II, top + step + 2, x_II_end, "Họ và tên:", bptt_info.get("ho_ten", ""), size=9.5)
    dotted(x_II, top + 2 * step + 2, x_II_end, "Năm sinh:", bptt_info.get("nam_sinh", ""), size=9.5)
    if bptt_info.get("ngay_su_dung"):
        dotted(x_II, top + 3 * step + 2, x_II_end, "Tháng năm bắt đầu sử dụng BPTT:", bptt_info["ngay_su_dung"], size=9.5)
    else:
        text(x_II, top + 3 * step + 2, "Tháng năm bắt đầu sử dụng BPTT: ......./.......", 9.5)

    tb_top = top + 3 * step + 12
    tb_bot = top + 22 * step - 4
    hdr1, hdr2 = 14, 30
    month_h = (tb_bot - tb_top - hdr1 - hdr2) / 12
    col_m = 40
    yw = (x_II_end - x_II - col_m) / 5
    rect(x_II, tb_top, x_II_end, tb_bot)
    vline(x_II + col_m, tb_top, tb_bot)
    hline(x_II + col_m, x_II_end, tb_top + hdr1)
    for j in range(1, 5):
        vline(x_II + col_m + yw * j, tb_top + hdr1, tb_bot)
    for k in range(13):
        hline(x_II, x_II_end, tb_top + hdr1 + hdr2 + month_h * k)
    text_c(x_II + col_m / 2, tb_top + (hdr1 + hdr2) / 2 + 3.5, "Tháng", 10)
    text_c(x_II + col_m + yw * 2.5, tb_top + 10.5, "Năm", 10)
    for j, yv in enumerate(data["years"]):
        cx = x_II + col_m + yw * (j + 0.5)
        cy = tb_top + hdr1 + hdr2 / 2
        c.saveState()
        c.translate(cx + 3.5, Y(cy))
        c.rotate(90)
        c.setFont(F["B"], 9.5)
        c.drawCentredString(0, 0, str(yv))
        c.restoreState()
    bptt_grid = bptt_info.get("grid") or {}
    for k in range(12):
        row_cy = tb_top + hdr1 + hdr2 + month_h * (k + 0.5) + 3.5
        text_c(x_II + col_m / 2, row_cy, str(k + 1), 10)
        for j, yv in enumerate(data["years"]):
            code_val = bptt_grid.get((yv, k + 1), "")
            if code_val:
                cx = x_II + col_m + yw * (j + 0.5)
                text_c(cx, row_cy, str(code_val), fit(str(code_val), yw - 4, 9.5, "B"), "B")

    # III. THEO DÕI CÁC THAY ĐỔI
    text(x_A, top, "III. THEO DÕI CÁC THAY ĐỔI", 11, "B")

    def ly(i):
        return top + step * (i + 1) + 2

    # Column A: 1. Trẻ mới sinh / 2. Người chết
    fs = 9.5
    text(x_A, ly(0), "1. Trẻ mới sinh", 10, "B")
    i = 1
    nb_details = data.get("newborn_details") or []
    for k in range(2):
        nb = nb_details[k] if k < len(nb_details) else ("", "", "", "")
        dotted(x_A, ly(i), x_A_end, f"({k + 1}) Họ và tên:", nb[0], fs); i += 1
        if nb[1]:
            dotted(x_A, ly(i), x_A_end, "Ngày sinh:", nb[1], fs)
        else:
            text(x_A, ly(i), "Ngày sinh: ........../........../...................", fs)
        i += 1
        text(x_A, ly(i), "Đẻ tại TYT [   ] nhà [   ] nơi khác.........[   ]", fs); i += 1
        text(x_A + 14, ly(i), "đẻ ngoài cơ sở y tế [   ]", fs); i += 1
        if nb[3]:
            text(x_A, ly(i), f"Là con thứ {nb[3]} của bà mẹ", fs); i += 1
        else:
            text(x_A, ly(i), "Là con thứ ..................... của bà mẹ", fs); i += 1
        text(x_A, ly(i), "Đã SLSS ngày: ........../........./..................", fs); i += 1
        text(x_A, ly(i), "cần theo dõi, quản lý [   ] không [   ]", fs); i += 1
    i += 1
    text(x_A, ly(i), "2. Người chết", 10, "B"); i += 1
    dec_details = data.get("deceased_details") or []
    for k in range(2):
        dec = dec_details[k] if k < len(dec_details) else (data["deceased"][k] if k < len(data["deceased"]) else "", "")
        dotted(x_A, ly(i), x_A_end, f"({k + 1}) Họ và tên:", dec[0], fs); i += 1
        if dec[1]:
            dotted(x_A + 14, ly(i), x_A_end, "Ngày chết:", dec[1], fs); i += 1
        else:
            text(x_A + 14, ly(i), "Ngày chết: ........../........./..................", fs); i += 1

    # Column B: 3. Bà mẹ mang thai / 4. Chuyển đi / 5. Chuyển đến
    i = 0
    preg = (data.get("pregnant") or [("", "", "")])[0] if data.get("pregnant") else ("", "", "")
    text(x_B, ly(i), "3. Bà mẹ mang thai", 10, "B"); i += 1
    dotted(x_B, ly(i), x_B_end, "Họ và tên:", preg[0], size=fs); i += 1
    dotted(x_B, ly(i), x_B_end, "Mang thai lần thứ:", preg[1], size=fs); i += 1
    text(x_B, ly(i), "Ngày SLTS1: ........./........./................", fs); i += 1
    text(x_B, ly(i), "cần theo dõi, quản lý [   ] không [   ]", fs); i += 1
    text(x_B, ly(i), "Ngày SLTS2: ........./........./................", fs); i += 1
    text(x_B, ly(i), "cần theo dõi, quản lý [   ] không [   ]", fs); i += 1
    text(x_B, ly(i), "4. Chuyển đi khỏi xã", 10, "B"); i += 1
    mv_out = data.get("move_out") or []
    for k in range(2):
        mo = mv_out[k] if k < len(mv_out) else ("", "", "")
        dotted(x_B, ly(i), x_B_end, f"({k + 1}) Họ và tên:", mo[0], size=fs); i += 1
        if mo[1]:
            dotted(x_B, ly(i), x_B_end, "Ngày đi:", mo[1], size=fs); i += 1
        else:
            text(x_B, ly(i), "Ngày đi: ........./........./......................", fs); i += 1
        dotted(x_B, ly(i), x_B_end, "Nơi đến:", mo[2], size=fs); i += 1
    text(x_B, ly(i), "5. Chuyển đến từ xã khác", 10, "B"); i += 1
    mv_in = data.get("move_in") or []
    for k in range(2):
        mi = mv_in[k] if k < len(mv_in) else ("", "", "")
        dotted(x_B, ly(i), x_B_end, f"({k + 1}) Họ và tên:", mi[0], size=fs); i += 1
        if mi[1]:
            dotted(x_B, ly(i), x_B_end, "Ngày đến:", mi[1], size=fs); i += 1
        else:
            text(x_B, ly(i), "Ngày đến: ........./........./....................", fs); i += 1
        dotted(x_B, ly(i), x_B_end, "Nơi đi:", mi[2], size=fs); i += 1

    # Column C: 6. Thay đổi thông tin cơ bản
    text(x_C, ly(0), "6. Thay đổi thông tin cơ bản", 10, "B")
    bullets = [
        "- Họ, tên; ngày sinh; dân tộc; hôn nhân.",
        "- Nhận con nuôi; quan hệ với chủ hộ;",
        "- Ghi thông tin SLTS, SLSS",
        "- Ghi thông tin tư vấn, KSK trước khi kết hôn",
        "- Ghi thông tin KSK định kỳ cho người cao tuổi",
        "- Sửa sai; xóa do ghi thừa; thêm do ghi thiếu",
    ]
    for k, b in enumerate(bullets):
        text(x_C, ly(k + 1), b, fit(b, x_C_end - x_C, 9.5))

    ct_top = ly(6) + 10
    ct_bot = tb_bot
    ch = 20
    rows6 = 13
    rh6 = (ct_bot - ct_top - ch) / rows6
    w1 = (x_C_end - x_C) * 0.27
    w3 = (x_C_end - x_C) * 0.24
    xc1 = x_C + w1
    xc2 = x_C_end - w3
    rect(x_C, ct_top, x_C_end, ct_bot)
    vline(xc1, ct_top, ct_bot)
    vline(xc2, ct_top, ct_bot)
    for k in range(rows6):
        hline(x_C, x_C_end, ct_top + ch + rh6 * k)
    text_c((x_C + xc1) / 2, ct_top + 13.5, "Ngày/ tháng/ năm", fit("Ngày/ tháng/ năm", w1 - 4, 9))
    text_c((xc1 + xc2) / 2, ct_top + 13.5, "Ghi thay đổi", 9.5)
    text_c((xc2 + x_C_end) / 2, ct_top + 13.5, "Tên", 9.5)
    for k in range(rows6):
        text_c((x_C + xc1) / 2, ct_top + ch + rh6 * (k + 1) - 3.5, "......./......./..........", 8)

    # Footer
    text_c(PW / 2, min(PH - 18, tb_bot + 30), "Cộng tác viên cập nhật thông tin hàng tháng", 15, "BI")
    c.showPage()

    # Continuation pages (Section I only) for households with more than FIRST_MAX members
    for p in range(1, n_pages):
        chunk = rest_rows[(p - 1) * CONT_MAX: p * CONT_MAX]
        c.setLineWidth(0.6)
        draw_header(f"Trang {p + 1}/{n_pages} (tiếp theo danh sách thành viên)")
        draw_sec1(chunk, max(len(chunk), 1), 17.0)
        c.showPage()

    c.save()
    return save_path


def render_pdf_to_images(pdf_path, scale=1.5):
    """Render all pages of a PDF to PIL images (requires pypdfium2). Returns None if unavailable."""
    try:
        import pypdfium2 as pdfium
    except Exception:
        return None
    pdf = pdfium.PdfDocument(pdf_path)
    images = []
    try:
        for i in range(len(pdf)):
            page = pdf[i]
            images.append(page.render(scale=scale).to_pil())
            page.close()
        return images
    finally:
        pdf.close()


# =====================================================================
#  PHIẾU THU TIN VỀ DÂN SỐ THÁNG ... NĂM ... (Phiếu P0/CTV - tờ 1 & tờ 2)
# =====================================================================
XA_NAME = "Phú Hòa Đông"


def _guess_mother(child, members):
    """Best-effort guess of the mother of a child within the household (returns record or None)."""
    qh = str(child.get("quan_he", "")).lower()

    def females(pred):
        return [m for m in members if m is not child and not m.get("is_chet")
                and str(m.get("gioi_tinh", "")).lower() in ("nữ", "nu") and pred(str(m.get("quan_he", "")).lower())]

    cands = []
    if qh.startswith("con") and "dâu" not in qh and "rể" not in qh:
        cands = females(lambda q: "chủ hộ" in q or q == "vợ")
    elif "cháu nội" in qh:
        cands = females(lambda q: "dâu" in q)
    elif "cháu ngoại" in qh:
        cands = females(lambda q: q in ("con", "con đẻ"))
    return cands[0] if len(cands) == 1 else None


# ---------- Đánh dấu 8 phần của phiếu thu tin cho từng nhân khẩu (lưu theo tháng) ----------
REPORT_SECTIONS = {
    1: "Trẻ sinh ra",
    2: "Người chết",
    3: "Chuyển đến",
    4: "Chuyển đi",
    5: "Thay đổi thông tin",
    6: "Mới sử dụng BPTT",
    7: "Thôi sử dụng BPTT",
    8: "Sự kiện thai sản",
}


def marks_file_path(excel_path):
    """JSON file (next to the Excel file) that stores the 1-8 section marks."""
    import os
    if excel_path:
        return os.path.splitext(excel_path)[0] + "_phieu_thu_tin.json"
    from config import get_app_dir
    return os.path.join(get_app_dir(), "phieu_thu_tin.json")


def member_key(m):
    """Stable identity for a citizen record (CCCD, else name|dob|household)."""
    cccd = str(m.get("cccd", "") or "").strip()
    if cccd:
        return cccd
    return f"{str(m.get('ho_ten', '')).strip().upper()}|{m.get('ngay_sinh_str', '')}|{m.get('ma_ho', '')}"


_MARKS_JSON_CACHE = {"path": None, "mtime": None, "data": None}


def _load_all_marks(excel_path):
    import json
    import os
    p = marks_file_path(excel_path)
    if os.path.exists(p):
        try:
            mt = os.path.getmtime(p)
            if _MARKS_JSON_CACHE["path"] == p and _MARKS_JSON_CACHE["mtime"] == mt and _MARKS_JSON_CACHE["data"] is not None:
                return _MARKS_JSON_CACHE["data"]
            with open(p, "r", encoding="utf-8") as f:
                data = json.load(f)
            _MARKS_JSON_CACHE["path"] = p
            _MARKS_JSON_CACHE["mtime"] = mt
            _MARKS_JSON_CACHE["data"] = data
            return data
        except Exception:
            pass
    return {}


def load_marks(excel_path, month, year):
    """Return {member_key: set(sections)} for the given month/year."""
    data = _load_all_marks(excel_path).get(f"{int(year):04d}-{int(month):02d}", {})
    if not isinstance(data, dict):
        return {}
    return {k: set(int(x) for x in v) for k, v in data.items() if isinstance(v, (list, set, tuple))}


def save_member_marks(excel_path, month, year, key, sections):
    """Save the section marks of one member for the given month/year."""
    import json
    import os
    p = marks_file_path(excel_path)
    all_marks = _load_all_marks(excel_path)
    mk = f"{int(year):04d}-{int(month):02d}"
    month_data = all_marks.setdefault(mk, {})
    if sections:
        month_data[key] = sorted(int(s) for s in sections)
    else:
        month_data.pop(key, None)
    if not month_data:
        all_marks.pop(mk, None)
    with open(p, "w", encoding="utf-8") as f:
        json.dump(all_marks, f, ensure_ascii=False, indent=1)
    try:
        _MARKS_JSON_CACHE["path"] = p
        _MARKS_JSON_CACHE["mtime"] = os.path.getmtime(p)
        _MARKS_JSON_CACHE["data"] = all_marks
    except Exception:
        pass


def load_member_section_fields(excel_path, month, year):
    """Return {member_key: {field_key: value}} saved for the given month/year."""
    fk = f"{int(year):04d}-{int(month):02d}_fields"
    data = _load_all_marks(excel_path).get(fk, {})
    if not isinstance(data, dict):
        return {}
    return {k: dict(v) for k, v in data.items() if isinstance(v, dict)}


def save_member_section_fields(excel_path, month, year, key, fields_dict):
    """Save section field values for one member in the given month/year to the JSON file."""
    import json
    import os
    p = marks_file_path(excel_path)
    all_marks = _load_all_marks(excel_path)
    fk = f"{int(year):04d}-{int(month):02d}_fields"
    month_fields = all_marks.setdefault(fk, {})
    curr = month_fields.setdefault(key, {})
    if isinstance(fields_dict, dict):
        for k, v in fields_dict.items():
            curr[k] = str(v or "").strip()
    curr = {k: v for k, v in curr.items() if v != ""}
    if curr:
        month_fields[key] = curr
    else:
        month_fields.pop(key, None)
    if not month_fields:
        all_marks.pop(fk, None)
    with open(p, "w", encoding="utf-8") as f:
        json.dump(all_marks, f, ensure_ascii=False, indent=1)
    try:
        _MARKS_JSON_CACHE["path"] = p
        _MARKS_JSON_CACHE["mtime"] = os.path.getmtime(p)
        _MARKS_JSON_CACHE["data"] = all_marks
    except Exception:
        pass


def get_member_field_value(manager, m, field_key, col_title, saved_member_fields=None):
    """
    Get the value of a section field for member `m`:
    - Checks saved_member_fields (for monthly Phiếu thu tin JSON) and Excel column `col_title`.
    - Prefers Excel column value when present (except `ngay_di_3` if explicitly stored separately in JSON),
      falling back to saved_member_fields.
    """
    saved_val = ""
    if isinstance(saved_member_fields, dict):
        saved_val = str(saved_member_fields.get(field_key, "") or "").strip()
    col_val = ""
    if manager and col_title:
        find_fn = getattr(manager, "find_extra_col_key", None) or manager.find_col_key
        ckey = find_fn(col_title)
        if ckey:
            col_val = _val(m, ckey)
    if field_key == "ngay_di_3" and saved_val:
        return saved_val
    return col_val if col_val else saved_val


def prepare_report_data(manager, members, month, year, ma_ho="", dia_chi=""):
    """
    Collect data for 'Phiếu thu tin về dân số' of one household for the given month/year.
    Each member is listed in section N (1..8) when that number is ticked for the member
    in the household window for this month.
    """
    base = prepare_form_data(manager, members, ma_ho, dia_chi)
    key_bhyt = manager.find_col_key("bhyt", "mã đối tượng")
    key_dantoc = manager.find_col_key("dân tộc")
    key_tdvh = manager.find_col_key("trình độ", "văn hóa")
    key_honnhan = manager.find_col_key("hôn nhân")
    addr = (members[0].get("dia_chi", "") if members else "") or dia_chi
    ap = members[0].get("ap", "") if members else ""
    ho_so = base["ma_ho"]

    members = sorted(members, key=lambda m: (get_relationship_priority(m.get("quan_he", "")), m.get("row_idx", 0)))
    excel_path = getattr(manager, "excel_path", None)
    all_json_data = _load_all_marks(excel_path)
    marks = load_marks(excel_path, month, year)
    all_saved_fields = load_member_section_fields(excel_path, month, year)

    def dob_of(m):
        return parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))

    def fmt(d):
        return d.strftime("%d/%m/%Y") if d else ""

    def ticked(sec):
        return [m for m in members if (sec in get_allowed_sections(m, month, year)) and (sec in marks.get(member_key(m), set()))]

    def fval(m, field_key, col_title):
        mf = all_saved_fields.get(member_key(m), {})
        v = get_member_field_value(manager, m, field_key, col_title, mf)
        if v:
            return v
        if isinstance(all_json_data, dict):
            mk = member_key(m)
            for k_json in sorted(all_json_data.keys(), reverse=True):
                if k_json.endswith("_fields") and isinstance(all_json_data[k_json], dict):
                    mf_other = all_json_data[k_json].get(mk)
                    if isinstance(mf_other, dict) and mf_other.get(field_key):
                        return str(mf_other[field_key]).strip()
        return ""

    births = []
    for m in ticked(1):
        mother = _guess_mother(m, members)
        con_thu = fval(m, "con_thu_may", "Con thứ mấy")
        if not con_thu and mother is not None and str(m.get("quan_he", "")).lower().startswith("con"):
            sibs = sorted([x for x in members if str(x.get("quan_he", "")).lower() in ("con", "con đẻ") and dob_of(x)],
                          key=lambda x: dob_of(x))
            if m in sibs:
                con_thu = str(sibs.index(m) + 1)
        noi_de = fval(m, "noi_de", "Nơi đẻ")
        births.append([addr, ho_so, m.get("ho_ten", ""), m.get("gioi_tinh", ""), fmt(dob_of(m)), _val(m, key_dantoc),
                       mother.get("ho_ten", "") if mother else "",
                       _val(mother, key_bhyt) if mother else "",
                       fmt(dob_of(mother)) if mother else "", noi_de, con_thu])

    deaths = [[addr, ho_so, m.get("ho_ten", ""), _val(m, key_bhyt), m.get("quan_he", ""),
               m.get("gioi_tinh", ""), fmt(dob_of(m)),
               fval(m, "ngay_chet", "Ngày chết"),
               fval(m, "ghi_chu_chet", "Ghi chú chết")] for m in ticked(2)]

    move_in = [[addr, ho_so, m.get("ho_ten", ""), _val(m, key_bhyt), m.get("quan_he", ""), m.get("gioi_tinh", ""),
                fmt(dob_of(m)), _val(m, key_dantoc),
                _val(m, key_tdvh) or calculate_tdvh(m.get("ngay_sinh"), m.get("ngay_sinh_str")),
                _val(m, key_honnhan),
                fval(m, "ngay_di_3", "Ngày đi"),
                fval(m, "noi_di", "Nơi đi")]
               for m in ticked(3)]

    move_out = [[addr, ho_so, m.get("ho_ten", ""), _val(m, key_bhyt), m.get("quan_he", ""), m.get("gioi_tinh", ""),
                 fmt(dob_of(m)),
                 fval(m, "ngay_di", "Ngày đi"),
                 fval(m, "noi_den", "Nơi đến"),
                 fval(m, "ghi_chu_di", "Ghi chú")] for m in ticked(4)]

    changes = [[addr, ho_so, m.get("ho_ten", ""), _val(m, key_bhyt), m.get("gioi_tinh", ""), fmt(dob_of(m)),
                fval(m, "thong_tin_cu", "Thông tin cũ"),
                fval(m, "thong_tin_moi", "Thông tin mới"),
                ""] for m in ticked(5)]

    target_ym = (int(year), int(month))
    ticked_6_keys = {member_key(m) for m in ticked(6)}
    ticked_7_keys = {member_key(m) for m in ticked(7)}

    bptt_new = []
    for m in members:
        if 6 not in get_allowed_sections(m):
            continue
        male_only = is_male_18_plus(m)
        active_slots_6 = BPTT_START_SLOTS[:1] if male_only else BPTT_START_SLOTS
        slots_6 = []
        for fk_d, col_d, fk_b, col_b in active_slots_6:
            d_s = fval(m, fk_d, col_d)
            b_s = extract_bptt_code(fval(m, fk_b, col_b))
            if male_only and (d_s or b_s):
                b_s = "2"
            slots_6.append((d_s, b_s))
        filled_6 = [(d_s, b_s) for d_s, b_s in slots_6 if d_s or b_s]
        matched_6 = [(d_s, b_s) for d_s, b_s in filled_6 if _parse_month_year(d_s) == target_ym]
        if matched_6:
            chosen_6 = matched_6
        elif member_key(m) in ticked_6_keys:
            undated_6 = [(d_s, b_s) for d_s, b_s in filled_6 if not _parse_month_year(d_s)]
            default_empty = [("", "2" if male_only else "")]
            chosen_6 = undated_6 if undated_6 else (default_empty if not filled_6 else [])
        else:
            chosen_6 = []
        for d_s, b_s in chosen_6:
            bptt_new.append([addr, ho_so, m.get("ho_ten", ""), _val(m, key_bhyt), fmt(dob_of(m)), d_s, b_s])

    bptt_stop = []
    for m in members:
        if 7 not in get_allowed_sections(m):
            continue
        slots_7 = [
            (fval(m, fk_d, col_d), extract_bptt_code(fval(m, fk_b, col_b)))
            for fk_d, col_d, fk_b, col_b in BPTT_STOP_SLOTS
        ]
        filled_7 = [(d_s, b_s) for d_s, b_s in slots_7 if d_s or b_s]
        matched_7 = [(d_s, b_s) for d_s, b_s in filled_7 if _parse_month_year(d_s) == target_ym]
        if matched_7:
            chosen_7 = matched_7
        elif member_key(m) in ticked_7_keys:
            undated_7 = [(d_s, b_s) for d_s, b_s in filled_7 if not _parse_month_year(d_s)]
            chosen_7 = undated_7 if undated_7 else ([("", "")] if not filled_7 else [])
        else:
            chosen_7 = []
        for d_s, b_s in chosen_7:
            bptt_stop.append([addr, ho_so, m.get("ho_ten", ""), _val(m, key_bhyt), fmt(dob_of(m)), d_s, b_s])

    pregnancy = [[addr, ho_so, m.get("ho_ten", ""), _val(m, key_bhyt), fmt(dob_of(m)),
                  fval(m, "ngay_co_su_kien", "Ngày có sự kiện"),
                  fval(m, "su_kien_thai_san", "Sự kiện thai sản"),
                  fval(m, "mang_thai_lan_thu", "Mang thai lần thứ"),
                  fval(m, "cong_so_nguoi_co_su_kien", "Cộng số người có sự kiện")]
                 for m in ticked(8)]

    return {
        "month": month, "year": year, "ap": ap, "chu_ho": base["chu_ho"],
        "births": births, "deaths": deaths, "move_in": move_in, "move_out": move_out,
        "changes": changes, "bptt_new": bptt_new, "bptt_stop": bptt_stop, "pregnancy": pregnancy,
    }


REPORT_HEADER_DEFAULTS = {
    "nguoi_bao_cao": "",
    "noi_nhan": "Xã Phú Hòa Đông",
    "dia_ban": "",
    "khu_pho": "Ấp 1",
    "xa": "Phú Hòa Đông",
}


def load_report_header(members=None):
    """Header values for the P0/CTV form: saved values in config.json, falling back to defaults.
    "Địa bàn" defaults to the household's hamlet (ấp cũ) when not saved."""
    hdr = dict(REPORT_HEADER_DEFAULTS)
    try:
        from config import load_config
        saved = load_config().get("report_header", {}) or {}
        for k in hdr:
            if k in saved and saved[k] is not None:
                hdr[k] = str(saved[k])
    except Exception:
        pass
    if not hdr["dia_ban"] and members:
        hdr["dia_ban"] = members[0].get("ap", "") or ""
    return hdr


def save_report_header(hdr):
    """Persist header values (except Địa bàn, which depends on the household) into config.json."""
    try:
        from config import load_config, save_config
        cfg = load_config()
        cfg["report_header"] = {k: hdr.get(k, "") for k in REPORT_HEADER_DEFAULTS if k != "dia_ban"}
        save_config(cfg)
    except Exception:
        pass


def export_population_report_pdf(manager, members, save_path, month=None, year=None, ma_ho="", dia_chi="",
                                 header=None, day=None):
    """Draw 'PHIẾU THU TIN VỀ DÂN SỐ THÁNG ... NĂM ...' (Phiếu P0/CTV tờ 1 + tờ 2) on 2 A4-landscape pages."""
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.pdfbase.pdfmetrics import stringWidth
    from reportlab.lib.utils import simpleSplit

    today = datetime.date.today()
    day = int(day or today.day)
    month = int(month or today.month)
    year = int(year or today.year)
    data = prepare_report_data(manager, members, month, year, ma_ho, dia_chi)
    hdr = load_report_header(members)
    if header:
        hdr.update({k: str(v or "").strip() for k, v in header.items()})

    F = _register_pdf_fonts()
    PW, PH = landscape(A4)
    c = rl_canvas.Canvas(save_path, pagesize=(PW, PH))
    c.setTitle(f"Phiếu thu tin về dân số tháng {month:02d}/{year} - {data['chu_ho']}")
    L, R = 22, PW - 22

    def Y(y):
        return PH - y

    def text(x, y, s, size=10, style="R"):
        c.setFont(F[style], size)
        c.drawString(x, Y(y), s)

    def text_c(xc, y, s, size=10, style="R"):
        c.setFont(F[style], size)
        c.drawCentredString(xc, Y(y), s)

    def text_r(xr, y, s, size=10, style="R"):
        c.setFont(F[style], size)
        c.drawRightString(xr, Y(y), s)

    def fit(s, width, size, style="R", min_size=5.5):
        while size > min_size and stringWidth(s, F[style], size) > width:
            size -= 0.5
        return size

    def dots_to(x, y, x_end, size=10):
        dw = stringWidth(".", F["R"], size)
        n = max(0, int((x_end - x) / dw))
        c.setFont(F["R"], size)
        c.drawString(x, Y(y), "." * n)

    def label_dots(x, y, x_end, label, value="", size=10, style="R", vstyle="B"):
        c.setFont(F[style], size)
        c.drawString(x, Y(y), label)
        lx = x + stringWidth(label, F[style], size) + 2
        if value:
            c.setFont(F[vstyle], fit(value, x_end - lx, size, vstyle))
            c.drawString(lx, Y(y), value)
        else:
            dots_to(lx, y, x_end, size)

    def table(x1, x2, y_top, cols, header_h, rows, n_rows, row_h, date_cols=(), left_cols=(0, 2),
              hsize=9, special=None):
        """Generic bordered table. cols: [(title, weight)]. Returns bottom y."""
        n_rows = max(n_rows, len(rows))
        total = sum(w for _, w in cols)
        xs = [x1]
        for _, w in cols:
            xs.append(xs[-1] + (x2 - x1) * w / total)
        xs[-1] = x2
        y_bot = y_top + header_h + row_h * n_rows
        c.setLineWidth(0.6)
        c.rect(x1, Y(y_bot), x2 - x1, y_bot - y_top, stroke=1, fill=0)
        for x in xs[1:-1]:
            c.line(x, Y(y_top), x, Y(y_bot))
        for i in range(n_rows):
            yy = y_top + header_h + row_h * i
            c.line(x1, Y(yy), x2, Y(yy))
        # header (auto-wrap, centered)
        for j, (title, _) in enumerate(cols):
            cw = xs[j + 1] - xs[j] - 4
            lines = []
            for part in title.split("\n"):
                lines += simpleSplit(part, F["B"], hsize, cw) or [""]
            lh = hsize + 1.5
            y0 = y_top + header_h / 2 - (len(lines) * lh) / 2 + hsize - 1
            for k, ln in enumerate(lines):
                text_c((xs[j] + xs[j + 1]) / 2, y0 + k * lh, ln, fit(ln, cw, hsize, "B"), "B")
        # body
        fsz = min(9.5, row_h * 0.62)
        for i in range(n_rows):
            yb = y_top + header_h + row_h * (i + 1) - (row_h - fsz * 0.7) / 2
            vals = rows[i] if i < len(rows) else [""] * len(cols)
            for j in range(len(cols)):
                cw = xs[j + 1] - xs[j] - 5
                v = str(vals[j]) if j < len(vals) and vals[j] else ""
                if v:
                    s = fit(v, cw, fsz)
                    if stringWidth(v, F["R"], s) > cw + 1 and row_h >= 16:
                        w_lines = simpleSplit(v, F["R"], 6.5, cw)[:2]
                        lh_b = 7.0
                        y0_b = y_top + header_h + row_h * i + row_h / 2 - (len(w_lines) * lh_b) / 2 + 5.5
                        for k_b, ln_b in enumerate(w_lines):
                            s_b = fit(ln_b, cw, 6.5, "R", 4.5)
                            if j in left_cols:
                                text(xs[j] + 3, y0_b + k_b * lh_b, ln_b, s_b)
                            else:
                                text_c((xs[j] + xs[j + 1]) / 2, y0_b + k_b * lh_b, ln_b, s_b)
                    elif j in left_cols:
                        text(xs[j] + 3, yb, v, s)
                    else:
                        text_c((xs[j] + xs[j + 1]) / 2, yb, v, s)
                elif j in date_cols:
                    ph = "......./......./.........."
                    text_c((xs[j] + xs[j + 1]) / 2, yb + 1, ph, fit(ph, cw, min(7.5, fsz), "R", 4))
        if special:
            special(xs, y_top, header_h, row_h)
        return y_bot

    # ======================= TỜ 1 =======================
    text(L, 24, "Phiếu P0/CTV (tờ 1)", 10.5, "B")
    text(L, 37, "(Ban hành kèm theo Thông tư số 01/2022/TT-BYT", 9, "I")
    c.setFont(F["I"], 9)
    c.drawString(L, Y(50), "Thời điểm lập:")
    c.setFont(F["R"], 9)
    c.drawString(L + stringWidth("Thời điểm lập: ", F["I"], 9), Y(50), "Ngày 01 của tháng sau tháng báo cáo)")
    label_dots(450, 24, R, "Người báo cáo: ", hdr["nguoi_bao_cao"], size=10, style="I")
    label_dots(450, 48, R, "Nơi nhận báo cáo: ", hdr["noi_nhan"], size=10, style="I")

    title = f"PHIẾU THU TIN VỀ DÂN SỐ THÁNG {month:02d} NĂM {year}"
    text_c(PW / 2, 74, title, 15, "B")
    # Địa bàn ... Khu phố ... Xã ...
    seg_y = 90
    parts = [("Địa bàn ", hdr["dia_ban"], 120), ("  Khu phố ", hdr["khu_pho"], 120), ("  Xã ", hdr["xa"], 120)]
    total_w = sum(stringWidth(lb, F["R"], 10) + w for lb, _, w in parts)
    x = PW / 2 - total_w / 2
    for lb, val, w in parts:
        lw = stringWidth(lb, F["R"], 10)
        label_dots(x, seg_y, x + lw + w, lb, val, 10)
        x += lw + w

    rh = 17
    y = 108
    text(L, y, "1. Danh sách trẻ sinh ra", 11, "B")
    cols1 = [("Địa chỉ", 300), ("Hộ số", 150), ("Họ và tên con", 237), ("Giới tính", 93), ("Ngày sinh", 187),
             ("Dân tộc", 93), ("Họ và tên mẹ", 240), ("Số thẻ BHYT của mẹ", 255), ("Ngày sinh của mẹ", 180),
             ("Nơi đẻ", 120), ("Là con thứ mấy của mẹ", 112)]
    y = table(L, R, y + 5, cols1, 46, data["births"], 3, rh, date_cols=(4, 8), left_cols=(0, 2, 6))

    y += 15
    text(L, y, "2. Danh sách người chết", 11, "B")
    cols2 = [("Địa chỉ", 300), ("Hộ số", 150), ("Họ và tên người chết", 300), ("Số thẻ BHYT", 360),
             ("Quan hệ với chủ hộ", 180), ("Giới tính", 110), ("Ngày sinh", 190), ("Ngày chết", 180), ("Ghi chú", 200)]
    y = table(L, R, y + 5, cols2, 28, data["deaths"], 4, rh, date_cols=(6, 7))

    y += 15
    c.setFont(F["B"], 11)
    t3 = "3. Danh sách người chuyển đến từ xã khác "
    c.drawString(L, Y(y), t3)
    text(L + stringWidth(t3, F["B"], 11), y, "(Nếu chuyển đến cả hộ thì lập Phiếu hộ dân cư mới)", 11)
    cols3 = [("Địa chỉ", 280), ("Hộ số", 150), ("Họ và tên người đến", 272), ("Số thẻ BHYT", 200),
             ("Quan hệ với chủ hộ", 165), ("Giới tính", 87), ("Ngày sinh", 180), ("Dân tộc", 87),
             ("Trình độ học vấn", 140), ("Tình trạng hôn nhân", 145), ("Ngày đến", 172), ("Nơi đi", 85)]
    y = table(L, R, y + 5, cols3, 30, data["move_in"], 4, rh, date_cols=(6, 10))

    y += 15
    c.setFont(F["B"], 11)
    t4 = "4. Danh sách người chuyển đi khỏi xã "
    c.drawString(L, Y(y), t4)
    text(L + stringWidth(t4, F["B"], 11), y, "(Nếu chuyển đi cả hộ thì chuyển kèm theo Phiếu hộ dân cư)", 11)
    cols4 = [("Địa chỉ", 280), ("Hộ số", 150), ("Họ và tên người đi", 300), ("Số thẻ BHYT", 302),
             ("Quan hệ với chủ hộ", 150), ("Giới tính", 130), ("Ngày sinh", 167), ("Ngày đi", 175),
             ("Nơi đến", 108), ("Ghi chú", 205)]
    table(L, R, y + 5, cols4, 30, data["move_out"], 4, rh, date_cols=(6, 7))
    c.showPage()

    # ======================= TỜ 2 =======================
    text_r(R, 18, "Phiếu P0/CTV (tờ 2)", 9, "I")
    y = 34
    c.setFont(F["B"], 11)
    t5 = "5. Danh sách người thay đổi thông tin cơ bản "
    c.drawString(L, Y(y), t5)
    text(L + stringWidth(t5, F["B"], 11), y, "(Nếu thay đổi cả hộ thì chuyển Phiếu hộ dân cư có sửa)", 11)
    cols5 = [("Địa chỉ", 270), ("Hộ số", 150), ("Họ và tên người có thay đổi thông tin", 275), ("Số thẻ BHYT", 310),
             ("Giới tính", 148), ("Ngày sinh", 160), ("Thông tin cũ", 225), ("Thông tin mới", 230), ("Ghi chú", 165)]
    y = table(L, R, y + 5, cols5, 32, data["changes"], 5, 18, date_cols=(5,))

    y += 18
    mid = PW / 2
    text(L, y, "6. Danh sách cặp vợ chồng mới sử dụng BPTT", 11, "B")
    text(mid + 12, y, "7. Danh sách cặp vợ chồng thôi sử dụng BPTT", 11, "B")
    cols6 = [("Địa chỉ", 145), ("Hộ số", 95), ("Họ và tên người vợ (từ 15-49 tuổi)", 175), ("Số thẻ BHYT", 175),
             ("Ngày sinh", 100), ("Ngày sử dụng", 100), ("BPTT mới sử dụng", 120)]
    cols7 = [("Địa chỉ", 145), ("Hộ số", 95), ("Họ và tên người vợ (từ 15-49 tuổi)", 175), ("Số thẻ BHYT", 175),
             ("Ngày sinh", 100), ("Ngày thôi sử dụng", 100), ("BPTT thôi sử dụng", 120)]
    hh = 58
    y6 = table(L, mid - 12, y + 5, cols6, hh, data["bptt_new"], 4, 18, date_cols=(4, 5), hsize=8.5)
    table(mid + 12, R, y + 5, cols7, hh, data["bptt_stop"], 3, 24, date_cols=(4, 5), hsize=8.5)

    y = y6 + 18
    c.setFont(F["B"], 11)
    t8 = "8. Danh sách phụ nữ có thông tin mới về sự kiện thai sản "
    c.drawString(L, Y(y), t8)
    text(L + stringWidth(t8, F["B"], 11), y, "(mang thai, sảy thai, phá thai)", 11)
    cols8 = [("Địa chỉ", 266), ("Hộ số", 120), ("Họ và tên phụ nữ", 285), ("Số thẻ BHYT", 255), ("Ngày sinh", 182),
             ("Ngày có sự kiện", 175), ("Sự kiện thai sản", 118), ("Mang thai lần thứ", 133),
             ("Cộng số người có sự kiện thai sản", 390)]

    def special8(xs, y_top, header_h, row_h):
        x0, x1_ = xs[-2], xs[-1]
        r0_val = str(data["pregnancy"][0][8]).strip() if len(data["pregnancy"]) > 0 and len(data["pregnancy"][0]) > 8 else ""
        r1_val = str(data["pregnancy"][1][8]).strip() if len(data["pregnancy"]) > 1 and len(data["pregnancy"][1]) > 8 else ""
        text(x0 + 3, y_top + header_h + 9.5, "Số phụ nữ mang thai đến cuối tháng (T):", 7.5)
        if r0_val:
            text(x0 + 6, y_top + header_h + 17, r0_val, fit(r0_val, x1_ - x0 - 10, 8.5, "B"), "B")
        else:
            dots_to(x0 + 3, y_top + header_h + 17.5, x0 + 60, 7.5)
        text(x0 + 3, y_top + header_h + row_h + 9.5, "Số phụ nữ phá thai/sảy thai trong tháng (N):", 7.5)
        if r1_val:
            text(x0 + 6, y_top + header_h + row_h + 17, r1_val, fit(r1_val, x1_ - x0 - 10, 8.5, "B"), "B")

    preg_rows = [
        (r[:8] + [""] if idx < 2 else r)
        for idx, r in enumerate(data["pregnancy"])
    ]
    y = table(L, R, y + 5, cols8, 32, preg_rows, 5, 19, date_cols=(4, 5), special=special8)

    # Signatures
    y += 18
    c.setFont(F["I"], 10.5)
    sx = PW * 0.70
    xa_sig = (hdr.get("xa") or "").strip()
    loc_prefix = f"{xa_sig}," if xa_sig else ".....................,"
    sig_date_str = f"{loc_prefix} Ngày {day:02d} tháng {month:02d} năm {year}"
    text_c(sx, y, sig_date_str, 10.5, "I")
    text_c(PW * 0.25, y + 16, "Cán bộ dân số xã thẩm định", 11.5, "B")
    text_c(PW * 0.25, y + 30, "(Ký ghi rõ họ và tên)", 10.5, "I")
    text_c(sx, y + 16, "Cộng tác viên dân số lập phiếu", 11.5, "B")
    text_c(sx, y + 30, "(Ký ghi rõ họ và tên)", 10.5, "I")
    c.showPage()
    c.save()
    return save_path
