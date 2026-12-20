import os
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def is_khong_dia_phuong(rec):
    note = (str(rec.get('ghi_chu_khac', '')) + " " + str(rec.get('ghi_chu_extra', '')) + " " + str(rec.get('ghi_chu', ''))).lower()
    return any(k in note for k in ['không địa phương', 'không có ở địa phương', 'khong dia phuong', 'khong co o dia phuong'])

def is_nha_tro(rec):
    note = (str(rec.get('ghi_chu_khac', '')) + " " + str(rec.get('ghi_chu_extra', '')) + " " + str(rec.get('ghi_chu', '')) + " " + str(rec.get('dia_chi', ''))).lower()
    return 'nhà trọ' in note or 'nha tro' in note or 'ở trọ' in note or 'phòng trọ' in note or ' trọ' in note or note.strip() in ('trọ', 'tro')

def is_chet(rec):
    if rec.get('is_chet'):
        return True
    note = (str(rec.get('ghi_chu_khac', '')) + " " + str(rec.get('ghi_chu_extra', '')) + " " + str(rec.get('ghi_chu', ''))).lower()
    return any(k in note for k in ['chết', 'chet'])

import unicodedata

def is_chu_ho(rec):
    qh = unicodedata.normalize('NFC', str(rec.get('quan_he', ''))).lower()
    return 'chủ hộ' in qh or qh in ('chủ hộ', 'chu ho', 'chu_ho')

def get_household_records(recs):
    """
    Extract representative household records by identifying 'Chủ hộ' records.
    Each record where quan_he is 'Chủ hộ' represents 1 household,
    and members sharing the same address belong to that household.
    """
    return [r for r in recs if is_chu_ho(r)]

def calculate_summary_data(records):
    """
    Calculate summary metrics by hamlet from records.
    Returns: (hamlet_rows, total_row)
    """
    hamlet_order = ['Bến Cỏ', 'Bến Cỏ 2', 'Phú Bình', 'Ấp 1']
    hamlet_groups = {h: [] for h in hamlet_order}
    hamlet_groups['Khác'] = []

    for r in records:
        ap = str(r.get('ap', '')).strip()
        ap_lower = ap.lower()
        if 'bến cỏ 2' in ap_lower:
            hamlet_groups['Bến Cỏ 2'].append(r)
        elif 'bến cỏ' in ap_lower:
            hamlet_groups['Bến Cỏ'].append(r)
        elif 'phú bình' in ap_lower:
            hamlet_groups['Phú Bình'].append(r)
        elif '1' in ap_lower:
            hamlet_groups['Ấp 1'].append(r)
        else:
            hamlet_groups['Khác'].append(r)

    rows = []
    tot = {
        'ts_ho': 0, 'ho_tt': 0, 'ho_tam': 0, 'ho_kb': 0, 'ho_tro': 0, 'ho_kdp': 0,
        'ts_nk': 0, 'nam': 0, 'nu': 0, 'nk_tt': 0, 'nk_tam': 0, 'nk_kb': 0, 'nk_tro': 0, 'nk_kdp': 0, 'nk_chet': 0
    }

    for h_name in hamlet_order + (['Khác'] if hamlet_groups['Khác'] else []):
        recs = hamlet_groups[h_name]
        if not recs:
            continue

        ts_nk = len(recs)
        nam = sum(1 for r in recs if str(r.get('gioi_tinh', '')).strip().lower() == 'nam')
        nu = sum(1 for r in recs if str(r.get('gioi_tinh', '')).strip().lower() in ('nữ', 'nu'))

        # Household representatives
        ho_recs = get_household_records(recs)
        ts_ho = len(ho_recs)

        # Subcategories for Households
        ho_tt = sum(1 for r in ho_recs if str(r.get('ghi_chu', '')).strip().lower() == 'thường trú')
        ho_tam = sum(1 for r in ho_recs if str(r.get('ghi_chu', '')).strip().lower() == 'tạm trú')
        ho_kb = sum(1 for r in ho_recs if str(r.get('ghi_chu', '')).strip().lower() == 'khai báo')
        ho_tro = sum(1 for r in ho_recs if is_nha_tro(r))
        ho_kdp = sum(1 for r in ho_recs if is_khong_dia_phuong(r))

        # Subcategories for Citizens
        nk_tt = sum(1 for r in recs if str(r.get('ghi_chu', '')).strip().lower() == 'thường trú')
        nk_tam = sum(1 for r in recs if str(r.get('ghi_chu', '')).strip().lower() == 'tạm trú')
        nk_kb = sum(1 for r in recs if str(r.get('ghi_chu', '')).strip().lower() == 'khai báo')
        nk_tro = sum(1 for r in recs if is_nha_tro(r))
        nk_kdp = sum(1 for r in recs if is_khong_dia_phuong(r))
        nk_chet = sum(1 for r in recs if is_chet(r))

        row_data = {
            'ap': h_name,
            'ts_ho': ts_ho, 'ho_tt': ho_tt, 'ho_tam': ho_tam, 'ho_kb': ho_kb, 'ho_tro': ho_tro, 'ho_kdp': ho_kdp,
            'ts_nk': ts_nk, 'nam': nam, 'nu': nu, 'nk_tt': nk_tt, 'nk_tam': nk_tam, 'nk_kb': nk_kb, 'nk_tro': nk_tro, 'nk_kdp': nk_kdp, 'nk_chet': nk_chet
        }
        rows.append(row_data)

        for k in tot:
            tot[k] += row_data[k]

    tot_row = {'ap': 'Tổng'}
    tot_row.update(tot)
    return rows, tot_row

def export_summary_report_excel(records, save_path):
    """
    Generate and save formatted Excel report matching image structure.
    Title: BẢNG TỔNG HỢP NHÂN KHẨU ẤP 1
    """
    rows, tot_row = calculate_summary_data(records)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TongHopNhanHoKhau"
    ws.views.sheetView[0].showGridLines = True

    # Title matching image exactly
    title_text = "BẢNG TỔNG HỢP NHÂN KHẨU ẤP 1"
    ws.merge_cells("A2:P2")
    cell_title = ws["A2"]
    cell_title.value = title_text
    cell_title.font = Font(name="Times New Roman", size=16, bold=True)
    cell_title.alignment = Alignment(horizontal="center", vertical="center")

    thin_border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )
    font_bold_11 = Font(name="Times New Roman", size=11, bold=True)
    font_regular_11 = Font(name="Times New Roman", size=11)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Row 4: Group Headers
    ws.merge_cells("A4:A6")
    ws["A4"] = "Ấp"

    ws.merge_cells("B4:G4")
    ws["B4"] = "Tổng số hộ"

    ws.merge_cells("H4:P4")
    ws["H4"] = "Tổng số nhân khẩu"

    # Rows 5 & 6: Sub Headers
    sub_headers = [
        ("B5:B6", "TS hộ"),
        ("C5:C6", "Thường trú thực tế"),
        ("D5:D6", "Tạm trú"),
        ("E5:E6", "Khai báo"),
        ("F5:F6", "Nhà trọ"),
        ("G5:G6", "Không địa phương"),
        ("H5:H6", "TS nhân khẩu"),
        ("I5:I6", "Nam"),
        ("J5:J6", "Nữ"),
        ("K5:K6", "Thường trú thực tế"),
        ("L5:L6", "Tạm trú"),
        ("M5:M6", "Khai báo"),
        ("N5:N6", "Nhà trọ"),
        ("O5:O6", "Không địa phương"),
        ("P5:P6", "Chết")
    ]

    for cell_range, text in sub_headers:
        ws.merge_cells(cell_range)
        top_left_cell = cell_range.split(":")[0]
        ws[top_left_cell] = text

    # Apply styling to all header cells (Rows 4, 5, 6)
    for r in range(4, 7):
        ws.row_dimensions[r].height = 24
        for c in range(1, 17):
            cell = ws.cell(row=r, column=c)
            cell.font = font_bold_11
            cell.alignment = align_center
            cell.border = thin_border

    # Data Rows (starting row 7)
    curr_row = 7
    keys = ['ts_ho', 'ho_tt', 'ho_tam', 'ho_kb', 'ho_tro', 'ho_kdp', 'ts_nk', 'nam', 'nu', 'nk_tt', 'nk_tam', 'nk_kb', 'nk_tro', 'nk_kdp', 'nk_chet']

    for r_data in rows:
        ws.row_dimensions[curr_row].height = 22
        c_ap = ws.cell(row=curr_row, column=1, value=r_data['ap'])
        c_ap.font = font_bold_11
        c_ap.alignment = align_center
        c_ap.border = thin_border

        for idx, k in enumerate(keys, start=2):
            val = r_data[k]
            cell = ws.cell(row=curr_row, column=idx, value=val)
            cell.font = font_regular_11
            cell.alignment = align_center
            cell.border = thin_border
            cell.number_format = '#,##0'

        curr_row += 1

    # Total Row
    ws.row_dimensions[curr_row].height = 24
    c_tot = ws.cell(row=curr_row, column=1, value=tot_row['ap'])
    c_tot.font = font_bold_11
    c_tot.alignment = align_center
    c_tot.border = thin_border

    for idx, k in enumerate(keys, start=2):
        val = tot_row[k]
        cell = ws.cell(row=curr_row, column=idx, value=val)
        cell.font = font_bold_11
        cell.alignment = align_center
        cell.border = thin_border
        cell.number_format = '#,##0'

    # Set Column Widths
    col_widths = {
        1: 15,  # Ấp
        2: 12,  # TS hộ
        3: 14,  # Thường trú thực tế
        4: 11,  # Tạm trú
        5: 11,  # Khai báo
        6: 11,  # Nhà trọ
        7: 15,  # Không địa phương
        8: 13,  # TS nhân khẩu
        9: 9,   # Nam
        10: 9,  # Nữ
        11: 14, # Thường trú thực tế
        12: 11, # Tạm trú
        13: 11, # Khai báo
        14: 11, # Nhà trọ
        15: 15, # Không địa phương
        16: 10  # Chết
    }

    for col_idx, width in col_widths.items():
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width

    wb.save(save_path)
    wb.close()
    return save_path
