"""
Cập nhật cột "Trình độ văn hóa" theo lứa tuổi tương ứng cấp học:
- Lớp 1 đến lớp 5 (6 đến 10 tuổi): "TH"
- Lớp 6 đến lớp 9 (11 đến 14 tuổi): "CS"
- Lớp 10 đến lớp 12 (15 đến 17 tuổi) và lớn hơn nữa (>= 18 tuổi): "PT"
- Nhỏ hơn lớp 1 (< 6 tuổi): để trống ""
Cách dùng: python update_tdvh.py [duong_dan_excel.xlsx]
"""
import os
import shutil
import sys
import openpyxl

from excel_handler import ExcelPopulationManager, FileLockedError, calculate_tdvh
from household_form_export import FORM_EXTRA_COLUMNS

BASE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_DST = os.path.join(BASE, "1.Data", "NhanKhau_AP1_(20-9)_4071_MT_Cap_Nhat_Ma_Ho.xlsx")


def main(dst=DEFAULT_DST):
    mgr = ExcelPopulationManager(dst)
    tdvh_key = mgr.find_col_key("trình độ", "văn hóa")
    if not tdvh_key:
        mgr.ensure_columns(FORM_EXTRA_COLUMNS)
        tdvh_key = mgr.find_col_key("trình độ", "văn hóa")
    tdvh_col = next(c["col_idx"] for c in mgr.column_defs if c["key"] == tdvh_key)

    backup = mgr.create_backup()

    wb = openpyxl.load_workbook(dst)
    ws = wb[mgr.sheet_name] if mgr.sheet_name in wb.sheetnames else wb.active

    counts = {"TH": 0, "CS": 0, "PT": 0, "": 0}
    for r in mgr.records:
        val = calculate_tdvh(r.get("ngay_sinh"), r.get("ngay_sinh_str"))
        counts[val] = counts.get(val, 0) + 1
        cell = ws.cell(row=r["row_idx"], column=tdvh_col, value=val if val else None)
        cell.number_format = "@"

    saved_to = dst
    try:
        wb.save(dst)
        wb.close()
    except PermissionError:
        base, ext = os.path.splitext(dst)
        alt_dst = f"{base}_CapNhat_TDVH{ext}"
        wb.save(alt_dst)
        wb.close()
        saved_to = alt_dst
        print(f"Lưu ý: File gốc đang mở trong Excel nên đã lưu bản cập nhật tại: {alt_dst}")

    print("Bản sao lưu:", backup)
    print("File đã lưu:", saved_to)
    print(f"Tổng số nhân khẩu: {len(mgr.records)}")
    print(f"  - TH (Lớp 1-5, 6-10 tuổi):  {counts['TH']}")
    print(f"  - CS (Lớp 6-9, 11-14 tuổi): {counts['CS']}")
    print(f"  - PT (Lớp 10-12 & lớn hơn): {counts['PT']}")
    print(f"  - Dưới tuổi đi học (<6 tuổi): {counts['']}")


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = sys.argv[1:]
    main(args[0]) if args else main()
