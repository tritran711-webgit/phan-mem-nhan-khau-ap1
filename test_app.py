import os
import sys
import shutil
import openpyxl

sys.stdout.reconfigure(encoding='utf-8')
from excel_handler import ExcelPopulationManager, normalize_address

def run_tests():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    excel_orig = os.path.join(base_dir, "1.Data", "NhanKhau_ AP1 (20-9)_4071_MT.xlsx")
    print(f"=== Testing household insertion & STT re-sequencing on: {excel_orig} ===")
    
    test_file = os.path.join(base_dir, "1.Data", "test_temp.xlsx")
    shutil.copy2(excel_orig, test_file)

    try:
        mgr = ExcelPopulationManager(test_file)
        init_count = len(mgr.records)
        print(f"Initial records: {init_count}")

        # Add a new person to 'Số nhà 38/1 đường 442, Ấp Bến Cỏ'
        target_addr = "Số nhà 38/1 đường 442, Ấp Bến Cỏ"
        members_before = mgr.get_household_members(target_addr)
        print(f"Household members count before add: {len(members_before)}")
        for m in members_before:
            print("  - STT:", m["stt"], "Row:", m["row_idx"], "Name:", m["ho_ten"])

        new_data = {
            "ho_ten": "NGUYỄN VĂN THÊM CÙNG HỘ",
            "ngay_sinh": "20/10/2000",
            "gioi_tinh": "Nam",
            "cccd": "079200099999",
            "ngay_cap": "01/01/2022",
            "dia_chi": target_addr,
            "ap": "Ấp Bến Cỏ",
            "ghi_chu": "thường trú",
            "sdt": "0911223344",
            "ghi_chu_khac": "",
            "col_j": "Chưa khám"
        }

        mgr.add_record(new_data)
        
        assert len(mgr.records) == init_count + 1, f"Expected {init_count + 1} records"

        members_after = mgr.get_household_members(target_addr)
        print(f"\nHousehold members count after add: {len(members_after)}")
        for m in members_after:
            print("  - STT:", m["stt"], "Row:", m["row_idx"], "Name:", m["ho_ten"])

        # Verify that all members are contiguous in row indices!
        rows = [m["row_idx"] for m in members_after]
        assert rows == list(range(rows[0], rows[0] + len(rows))), f"Rows must be contiguous! Got: {rows}"
        print(f"[PASS] Household rows are contiguous: {rows}")

        # Verify STTs are contiguous!
        stts = [int(m["stt"]) for m in members_after]
        assert stts == list(range(stts[0], stts[0] + len(stts))), f"STTs must be contiguous! Got: {stts}"
        print(f"[PASS] Household STTs are contiguous: {stts}")

        # Verify deletion of the newly added record
        added_rec = next(m for m in members_after if m["ho_ten"] == "NGUYỄN VĂN THÊM CÙNG HỘ")
        print(f"\nDeleting newly added record at row {added_rec['row_idx']}...")
        mgr.delete_record(added_rec["row_idx"])

        assert len(mgr.records) == init_count, f"Expected {init_count} records after delete"
        members_after_delete = mgr.get_household_members(target_addr)
        assert len(members_after_delete) == len(members_before), "Household count after delete should match initial"
        print(f"[PASS] Deletion successful and records restored to {init_count}!")

        # Dynamic Columns Test
        print("\n=== Testing Dynamic Column Discovery ===")
        wb = openpyxl.load_workbook(test_file)
        ws = wb.active
        ws.cell(row=7, column=15, value="Cột thử nghiệm")
        ws.cell(row=8, column=15, value="Test Value 123")
        wb.save(test_file)
        wb.close()

        mgr_dyn = ExcelPopulationManager(test_file)
        assert len(mgr_dyn.column_defs) == 15, f"Expected 15 column definitions, got {len(mgr_dyn.column_defs)}"
        assert mgr_dyn.column_defs[-1]["title"] == "Cột thử nghiệm", f"Expected title 'Cột thử nghiệm', got {mgr_dyn.column_defs[-1]['title']}"
        assert mgr_dyn.records[0]["col_values"]["col_15"] == "Test Value 123", f"Expected 'Test Value 123', got {mgr_dyn.records[0]['col_values']['col_15']}"
        print("[PASS] Dynamic column discovery succeeded with 15 columns!")

    finally:
        if os.path.exists(test_file):
            os.remove(test_file)

    print("\n✅ ALL TESTS (HOUSEHOLD ADJACENCY, STT RE-SEQUENCING, DELETION, DYNAMIC COLUMNS) PASSED!")

if __name__ == "__main__":
    run_tests()
