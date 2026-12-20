import openpyxl
import sys
import shutil

sys.stdout.reconfigure(encoding='utf-8')

excel_path = r"D:\0.AI\2.PHAN MEM NHAN KHAU\1.Data\NhanKhau_ AP1 (16-9).xlsx"
backup_path = r"D:\0.AI\2.PHAN MEM NHAN KHAU\1.Data\Backup_2026_09\NhanKhau_ AP1 (16-9)_backup_regroup.xlsx"

shutil.copy2(excel_path, backup_path)
print("Backup created before regrouping:", backup_path)

wb = openpyxl.load_workbook(excel_path)
ws = wb['Sheet1']

# Move row 4084 (TEST) right after row 447 (TRẦN NGUYỄN MINH HƯƠNG)
# Read row 4084 values
test_vals = [ws.cell(row=4084, column=c).value for c in range(1, 14)]

# Delete row 4084 first
ws.delete_rows(4084)

# Insert new row at 448 (after row 447)
ws.insert_rows(448)

for c_idx in range(1, 14):
    cell = ws.cell(row=448, column=c_idx, value=test_vals[c_idx - 1])
    if c_idx in (5, 10) and test_vals[c_idx - 1] is not None:
        cell.number_format = '@'

# Re-sequence STT for all rows 8 to max_row
stt_counter = 1
for r in range(8, ws.max_row + 1):
    vals = [ws.cell(row=r, column=c).value for c in range(1, 14)]
    if any(v is not None and str(v).strip() != "" for v in vals):
        ws.cell(row=r, column=1, value=stt_counter)
        stt_counter += 1

wb.save(excel_path)
wb.close()
print("Regrouped existing TEST record and re-sequenced STTs successfully!")
