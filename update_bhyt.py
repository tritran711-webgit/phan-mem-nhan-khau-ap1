"""
Cập nhật "Số thẻ BHYT" cho file nhân khẩu (File 2) từ cột "Mã số BHXH" của file danh sách theo hộ (File 1).
- Ghép theo CCCD; nếu không có CCCD thì ghép theo Họ tên + Ngày sinh (chỉ khi duy nhất).
- Chỉ điền vào ô đang trống (không ghi đè giá trị đã có); tạo bản sao lưu trước khi ghi.
Cách dùng:  python update_bhyt.py [file1_nguon.xlsx] [file2_dich.xlsx]
"""
import os
import sys
import unicodedata
import openpyxl

from excel_handler import ExcelPopulationManager, parse_dob

BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "1.Data", "Toan-bo_Ap-29-10_Theo_Ho_Gop_Full_File2.xlsx")
DST = os.path.join(BASE, "1.Data", "NhanKhau_AP1_(20-9)_4071_MT_Cap_Nhat_Ma_Ho.xlsx")


def norm_cccd(v):
    s = "".join(ch for ch in str(v or "").strip() if ch.isalnum())
    if s.isdigit() and 9 <= len(s) < 12:
        s = s.zfill(12)
    return s


def norm_name(v):
    return " ".join(unicodedata.normalize("NFC", str(v or "")).upper().split())


def find_header(ws, keywords, max_scan=15):
    """Return (header_row, {lower_title: col_idx})."""
    for r in range(1, max_scan + 1):
        vals = [str(c.value).strip() if c.value is not None else "" for c in ws[r]]
        low = [v.lower() for v in vals]
        if all(any(k in v for v in low) for k in keywords):
            return r, {v.lower(): i + 1 for i, v in enumerate(vals) if v}
    raise ValueError(f"Không tìm thấy dòng tiêu đề chứa {keywords}")


def col_of(hmap, *keys):
    for title, idx in hmap.items():
        if any(k in title for k in keys):
            return idx
    return None


def main(src=SRC, dst=DST):
    # ---- Read source (File 1) ----
    wb1 = openpyxl.load_workbook(src, read_only=True, data_only=True)
    ws1 = wb1.worksheets[0]
    h1, m1 = find_header(ws1, ["họ và tên", "cccd"])
    c_name, c_dob, c_cccd = col_of(m1, "họ và tên"), col_of(m1, "ngày sinh"), col_of(m1, "cccd")
    c_bh = col_of(m1, "bhxh", "bhyt")
    by_cccd, by_name_dob = {}, {}
    for row in ws1.iter_rows(min_row=h1 + 1, values_only=True):
        bh = str(row[c_bh - 1] or "").strip() if c_bh else ""
        if not bh:
            continue
        cc = norm_cccd(row[c_cccd - 1])
        if cc:
            by_cccd.setdefault(cc, set()).add(bh)
        d = parse_dob(row[c_dob - 1]) if c_dob else None
        key = (norm_name(row[c_name - 1]), d)
        by_name_dob.setdefault(key, set()).add(bh)
    wb1.close()

    # ---- Target (File 2) ----
    mgr = ExcelPopulationManager(dst)
    from household_form_export import FORM_EXTRA_COLUMNS
    mgr.ensure_columns(FORM_EXTRA_COLUMNS)
    bh_key = mgr.find_col_key("bhyt")
    bh_col = next(c["col_idx"] for c in mgr.column_defs if c["key"] == bh_key)

    updates, stats = {}, {"cccd": 0, "ten_ngaysinh": 0, "da_co": 0, "khong_thay": 0, "trung_nhieu_ma": 0}
    for r in mgr.records:
        current = r["col_values"].get(bh_key, "").strip()
        cands = by_cccd.get(norm_cccd(r["cccd"])) if norm_cccd(r["cccd"]) else None
        how = "cccd"
        if not cands:
            cands = by_name_dob.get((norm_name(r["ho_ten"]), parse_dob(r["ngay_sinh"], r["ngay_sinh_str"])))
            how = "ten_ngaysinh"
        if not cands:
            stats["khong_thay"] += 1
            continue
        if len(cands) > 1:
            stats["trung_nhieu_ma"] += 1
            continue
        val = next(iter(cands))
        if current:
            stats["da_co"] += 1
            continue
        updates[r["row_idx"]] = val
        stats[how] += 1

    if updates:
        mgr.check_file_writable()
        backup = mgr.create_backup()
        wb = openpyxl.load_workbook(dst)
        ws = wb[mgr.sheet_name] if mgr.sheet_name in wb.sheetnames else wb.active
        for row_idx, val in updates.items():
            cell = ws.cell(row=row_idx, column=bh_col, value=val)
            cell.number_format = "@"
        wb.save(dst)
        wb.close()
        print("Bản sao lưu:", backup)

    print(f"Tổng nhân khẩu File 2: {len(mgr.records)}")
    print(f"Đã điền Số thẻ BHYT: {len(updates)}  (theo CCCD: {stats['cccd']}, theo Họ tên + Ngày sinh: {stats['ten_ngaysinh']})")
    print(f"Đã có sẵn (giữ nguyên): {stats['da_co']}")
    print(f"Không tìm thấy trong File 1 / File 1 không có mã: {stats['khong_thay']}")
    print(f"Bỏ qua do 1 người khớp nhiều mã khác nhau: {stats['trung_nhieu_ma']}")


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = sys.argv[1:]
    main(*(args[:2])) if len(args) >= 2 else main()
