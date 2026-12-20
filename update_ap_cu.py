import openpyxl
import shutil
import sys

sys.stdout.reconfigure(encoding='utf-8')

excel_path = r"D:\0.AI\2.PHAN MEM NHAN KHAU\1.Data\NhanKhau_ AP1 (16-9).xlsx"
backup_path = r"D:\0.AI\2.PHAN MEM NHAN KHAU\1.Data\Backup_2026_09\NhanKhau_ AP1 (16-9)_backup_ap_cu.xlsx"

shutil.copy2(excel_path, backup_path)
print("Backup created:", backup_path)

wb = openpyxl.load_workbook(excel_path)
ws = wb['Sheet1']

# Update Row 7 Col 8 header to 'Tên Ấp cũ'
ws.cell(row=7, column=8, value="Tên Ấp cũ")

wb.save(excel_path)
wb.close()
print("Updated Row 7 Col 8 header to 'Tên Ấp cũ' successfully!")
