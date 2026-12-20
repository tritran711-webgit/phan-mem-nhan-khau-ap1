import openpyxl
import shutil
import sys

sys.stdout.reconfigure(encoding='utf-8')

excel_path = r"D:\0.AI\2.PHAN MEM NHAN KHAU\1.Data\NhanKhau_ AP1 (16-9).xlsx"
backup_path = r"D:\0.AI\2.PHAN MEM NHAN KHAU\1.Data\Backup_2026_09\NhanKhau_ AP1 (16-9)_backup_remove_kham.xlsx"

shutil.copy2(excel_path, backup_path)
print("Backup created:", backup_path)

wb = openpyxl.load_workbook(excel_path)
ws = wb['Sheet1']

# Delete Col 12 (Trạng thái khám)
ws.delete_cols(12)

# Update Row 7 Headers (Now 12 columns total)
new_headers = [
    "STT",             # Col 1 (A)
    "HỌ VÀ TÊN",       # Col 2 (B)
    "Ngày sinh",        # Col 3 (C)
    "GT",              # Col 4 (D)
    "CCCD",            # Col 5 (E)
    "Ngày cấp",        # Col 6 (F)
    "NƠI ĐK CƯ TRÚ",   # Col 7 (G)
    "ẤP",              # Col 8 (H)
    "Cư trú",          # Col 9 (I)
    "SĐT",             # Col 10 (J)
    "Ghi chú",         # Col 11 (K)
    "Nơi khám / BHYT"  # Col 12 (L)
]

for c_idx, h_text in enumerate(new_headers, 1):
    ws.cell(row=7, column=c_idx, value=h_text)

wb.save(excel_path)
wb.close()
print("Removed 'Trạng thái khám' column from Excel successfully!")
