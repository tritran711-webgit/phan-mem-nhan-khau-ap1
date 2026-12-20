import openpyxl
import datetime
import shutil
import sys

sys.stdout.reconfigure(encoding='utf-8')

excel_path = r"D:\0.AI\2.PHAN MEM NHAN KHAU\NhanKhau_ AP1 (16-9).xlsx"
backup_path = r"D:\0.AI\2.PHAN MEM NHAN KHAU\NhanKhau_ AP1 (16-9)_backup_migration.xlsx"

# Restore from backup first to get pristine original data
shutil.copy2(backup_path, excel_path)
print("Restored original data from backup.")

wb = openpyxl.load_workbook(excel_path)
ws = wb['Sheet1']

# Read all original data rows (Rows 8 to max_row)
old_data = []
for r in range(8, ws.max_row + 1):
    vals = [ws.cell(row=r, column=c).value for c in range(1, 14)]
    if any(v is not None and str(v).strip() != "" for v in vals):
        old_data.append(vals)

print(f"Total original rows read: {len(old_data)}")

# New headers for Row 7 matching user screenshot exactly
new_headers = [
    "STT",             # Col 1 (A)
    "HỌ VÀ TÊN",       # Col 2 (B)
    "Ngày sinh",        # Col 3 (C)
    "GT",              # Col 4 (D)
    "CCCD",            # Col 5 (E)
    "Ngày cấp",        # Col 6 (F) - MỚI
    "NƠI ĐK CƯ TRÚ",   # Col 7 (G)
    "ẤP",              # Col 8 (H)
    "Cư trú",          # Col 9 (I)
    "SĐT",             # Col 10 (J) - MỚI
    "Ghi chú",         # Col 11 (K)
    "Trạng thái khám", # Col 12 (L)
    "Nơi khám / BHYT"  # Col 13 (M)
]

# Update Row 7 Headers
for c_idx, h_text in enumerate(new_headers, 1):
    ws.cell(row=7, column=c_idx, value=h_text)

# Clear all cells from row 8 downwards
for r in range(8, ws.max_row + 1):
    for c in range(1, 15):
        ws.cell(row=r, column=c).value = None

# Write re-mapped data rows
for idx, old_row in enumerate(old_data, 8):
    stt = old_row[0]
    ho_ten = old_row[1]
    ns = old_row[2]
    gt = old_row[3]
    cccd = str(old_row[4]).strip() if old_row[4] is not None else ""
    ngay_cap = ""  # New column 6 (empty for existing)
    dia_chi = old_row[5]
    ap = old_row[6]
    cu_tru = old_row[7]
    sdt = ""       # New column 10 (empty for existing)
    ghi_chu = old_row[10] if old_row[10] is not None else ""  # Old Col 11 ("Chết", "Học sinh", etc.)
    tt_kham = old_row[9] if old_row[9] is not None else ""   # Old Col 10 ("Đã khám", "Chưa khám")
    noi_kham = old_row[11] if old_row[11] is not None else "" # Old Col 12

    ws.cell(row=idx, column=1, value=stt)
    ws.cell(row=idx, column=2, value=ho_ten)
    ws.cell(row=idx, column=3, value=ns)
    ws.cell(row=idx, column=4, value=gt)
    
    cell_cccd = ws.cell(row=idx, column=5, value=cccd)
    cell_cccd.number_format = '@'

    ws.cell(row=idx, column=6, value=ngay_cap)
    ws.cell(row=idx, column=7, value=dia_chi)
    ws.cell(row=idx, column=8, value=ap)
    ws.cell(row=idx, column=9, value=cu_tru)

    cell_sdt = ws.cell(row=idx, column=10, value=sdt)
    cell_sdt.number_format = '@'

    ws.cell(row=idx, column=11, value=ghi_chu)
    ws.cell(row=idx, column=12, value=tt_kham)
    ws.cell(row=idx, column=13, value=noi_kham)

wb.save(excel_path)
wb.close()
print("Migration completed cleanly!")
