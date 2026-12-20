import tkinter as tk
from tkinter import ttk, messagebox
from excel_handler import get_relationship_priority, parse_dob, calculate_age

from dialogs import center_and_fit_window, maximize_window

class HouseholdDialog(tk.Toplevel):
    """
    Popup dialog window displaying members of the selected citizen's household (same address).
    Maintains all previous features of the household panel:
    - Displays Head of Household name, full address, and total member count.
    - Lists members sorted by relationship hierarchy.
    - Highlights deceased members in soft red.
    - Double-click to edit any member via CitizenDialog.
    - Action buttons to edit selected member, add new member to same household, or close dialog.
    """
    def __init__(self, master, manager, dia_chi="", members_list=None, on_update_callback=None, ma_ho=""):
        super().__init__(master)
        self.master = master
        self.manager = manager
        self.on_update_callback = on_update_callback
        self.current_dia_chi = dia_chi
        self.current_ma_ho = ma_ho
        self.current_ap = ""
        self.current_members = members_list or []
        self.selected_member = None
        self._sec_fields_member = None
        self._sec_field_entries = []
        self._sec_fields_dirty = False
        self._active_sec = None

        if self.manager and getattr(self.manager, "excel_path", None):
            try:
                from household_form_export import FORM_EXTRA_COLUMNS
                self.manager.ensure_columns(FORM_EXTRA_COLUMNS)
            except Exception:
                pass

        self.title("THÀNH VIÊN CÙNG HỘ GIA ĐÌNH (THEO MÃ HỘ HSCT)")
        self.resizable(True, True)
        self.transient(master)

        self._build_ui()
        if dia_chi or ma_ho or members_list:
            self.display_household(dia_chi, members_list or [], ma_ho=ma_ho)

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        center_and_fit_window(self, master, target_w=1060, target_h=540, maximize=True)
        self.after(50, self._update_sec1_green_badges)
        self.after(200, self._update_sec1_green_badges)

    def _build_ui(self):
        main_frame = ttk.Frame(self, padding=14)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 1. Header Frame
        header_frame = ttk.Frame(main_frame)
        header_frame.pack(fill=tk.X, pady=(0, 10))

        self.lbl_address = ttk.Label(
            header_frame,
            text="HỘ: (Vui lòng chọn 1 nhân khẩu trong bảng)",
            font=("Segoe UI", 11, "bold"),
            foreground="#0078D4"
        )
        self.lbl_address.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 1b. Tick legend + day/month/year selector for "Phiếu thu tin" (8 sections)
        import datetime
        from household_form_export import REPORT_SECTIONS
        today = datetime.date.today()
        self.var_mark_day = tk.StringVar(value=str(today.day))
        self.var_mark_month = tk.StringVar(value=str(today.month))
        self.var_mark_year = tk.StringVar(value=str(today.year))
        marks_frame = ttk.Frame(main_frame)
        marks_frame.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(marks_frame, text="Tích ô số dưới tên để đưa vào phần tương ứng của PHIẾU THU TIN  –  Ngày:",
                  font=("Segoe UI", 9, "bold"), foreground="#B45309").pack(side=tk.LEFT)
        for var, lo, hi, w, next_lbl in (
            (self.var_mark_day, 1, 31, 3, "Tháng:"),
            (self.var_mark_month, 1, 12, 3, "Năm:"),
            (self.var_mark_year, 2000, 2100, 5, None),
        ):
            sp = ttk.Spinbox(marks_frame, from_=lo, to=hi, width=w, textvariable=var,
                             command=self._on_mark_month_changed, font=("Segoe UI", 9))
            sp.pack(side=tk.LEFT, padx=(3, 0))
            sp.bind("<Return>", self._on_mark_month_changed)
            sp.bind("<FocusOut>", self._on_mark_month_changed)
            if next_lbl:
                ttk.Label(marks_frame, text=next_lbl, font=("Segoe UI", 9, "bold"),
                          foreground="#B45309").pack(side=tk.LEFT, padx=(6, 0))
        legend = "    ".join(f"{k}-{v}" for k, v in REPORT_SECTIONS.items())
        ttk.Label(marks_frame, text="   " + legend, font=("Segoe UI", 9), foreground="#374151").pack(side=tk.LEFT)

        # 2. Table Frame
        self.table_frame = ttk.LabelFrame(main_frame, text=" DANH SÁCH THÀNH VIÊN CÙNG HỘ ", padding=8)
        table_frame = self.table_frame
        table_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        columns = ("stt", "ma_ho", "ho_ten", "quan_he", "gioi_tinh", "ngay_sinh", "tuoi", "cccd", "sdt", "ghi_chu_khac", "ghi_chu_extra")
        # Taller rows: line 1 = name, line 2 = 8 tick boxes (sections of Phiếu thu tin)
        import tkinter.font as tkfont
        self.tree_font = tkfont.Font(family="Segoe UI", size=10)
        self.tree_font_bold = tkfont.Font(family="Segoe UI", size=10, weight="bold")
        st = ttk.Style(self)
        st.configure("Household.Treeview", rowheight=44, font=self.tree_font)
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="browse",
                                 style="Household.Treeview")

        self.tree.heading("stt", text="STT")
        self.tree.heading("ma_ho", text="Mã hộ (HSCT)")
        self.tree.heading("ho_ten", text="Họ và tên")
        self.tree.heading("quan_he", text="Quan hệ")
        self.tree.heading("gioi_tinh", text="Giới tính")
        self.tree.heading("ngay_sinh", text="Ngày sinh")
        self.tree.heading("tuoi", text="Tuổi")
        self.tree.heading("cccd", text="Số CCCD")
        self.tree.heading("sdt", text="SĐT")
        self.tree.heading("ghi_chu_khac", text="Lý do / Ghi chú")
        self.tree.heading("ghi_chu_extra", text="Ghi chú bổ sung")

        self.tree.column("stt", width=45, anchor="center")
        self.tree.column("ma_ho", width=110, anchor="center")
        self.tree.column("ho_ten", width=300, minwidth=280, anchor="w")
        self.tree.column("quan_he", width=95, anchor="center")
        self.tree.column("gioi_tinh", width=65, anchor="center")
        self.tree.column("ngay_sinh", width=95, anchor="center")
        self.tree.column("tuoi", width=55, anchor="center")
        self.tree.column("cccd", width=115, anchor="center")
        self.tree.column("sdt", width=105, anchor="center")
        self.tree.column("ghi_chu_khac", width=130, anchor="w")
        self.tree.column("ghi_chu_extra", width=130, anchor="w")

        # Highlight tag for deceased ("Chết") - Bold vibrant red font on soft red background
        self.tree.tag_configure("tag_chet", background="#FFE4E6", foreground="#B91C1C", font=("Segoe UI", 10, "bold"))

        v_scroll = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        h_scroll = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)

        def _on_vscroll(*args):
            v_scroll.set(*args)
            self.after_idle(self._update_sec1_green_badges)

        def _on_hscroll(*args):
            h_scroll.set(*args)
            self.after_idle(self._update_sec1_green_badges)

        self.tree.configure(yscrollcommand=_on_vscroll, xscrollcommand=_on_hscroll)

        self.tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<Configure>", lambda e: self.after_idle(self._update_sec1_green_badges), add="+")
        self.tree.bind("<Map>", lambda e: self.after(30, self._update_sec1_green_badges), add="+")
        self.tree.bind("<Button-1>", self._on_tree_click_mark, add="+")
        self.tree.bind("<Double-1>", self._on_tree_double_click)

        # 3. Action Buttons Frame
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(side=tk.BOTTOM, fill=tk.X, before=table_frame)

        # 2b. Fixed-size Section Fields Frame (always shown right above table with constant height)
        self.sec_fields_frame = tk.Frame(
            main_frame,
            bg="#FFFBEB",
            bd=2,
            relief="groove",
            highlightbackground="#F59E0B",
            highlightthickness=2,
            padx=12,
            pady=6,
            height=84
        )
        self.sec_fields_frame.pack_propagate(False)
        self.sec_fields_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 8), before=table_frame)

        sec_hdr = tk.Frame(self.sec_fields_frame, bg="#FFFBEB")
        sec_hdr.pack(fill=tk.X, pady=(0, 4))
        self.lbl_sec_member = tk.Label(
            sec_hdr,
            text="📝 NHẬP THÔNG TIN THEO Ô ĐÃ TÍCH",
            font=("Segoe UI", 10, "bold"),
            bg="#FFFBEB",
            fg="#B45309"
        )
        self.lbl_sec_member.pack(side=tk.LEFT)
        self.sec_tabs_frame = tk.Frame(sec_hdr, bg="#FFFBEB")
        self.sec_tabs_frame.pack(side=tk.LEFT, padx=(10, 0))
        self.btn_save_sec_fields = ttk.Button(
            sec_hdr,
            text="💾 LƯU VÀO PHIẾU & FILE GỐC",
            command=lambda: self._save_current_section_fields(show_msg=True),
            style="Save.TButton"
        )
        self.btn_save_sec_fields.pack(side=tk.LEFT, padx=(14, 8))
        self.lbl_sec_status = tk.Label(
            sec_hdr,
            text="",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFBEB",
            fg="#15803D"
        )
        self.lbl_sec_status.pack(side=tk.LEFT, padx=6)
        self.sec_fields_body = tk.Frame(self.sec_fields_frame, bg="#FFFBEB")
        self.sec_fields_body.pack(fill=tk.X)

        btn_edit = ttk.Button(btn_frame, text="✏️ SỬA NHÂN KHẨU", command=self._on_edit_member, style="Edit.TButton")
        btn_edit.pack(side=tk.LEFT, padx=(0, 6))

        btn_add = ttk.Button(btn_frame, text="➕ THÊM CÙNG HỘ", command=self._on_add_member_same_household, style="Add.TButton")
        btn_add.pack(side=tk.LEFT, padx=6)

        self.btn_preview = ttk.Button(btn_frame, text="👁️ XEM PHIẾU ▾", style="Report.TButton",
                                      command=lambda: self._post_menu(self.btn_preview, self.menu_preview))
        self.btn_preview.pack(side=tk.LEFT, padx=6)
        self.menu_preview = tk.Menu(self, tearoff=0, font=("Segoe UI", 10))
        self.menu_preview.add_command(label="📋  Xem phiếu hộ (A0/CTV)",
                                      command=lambda: self._on_preview_household_form(FORM_HO))
        self.menu_preview.add_command(label="📝  Xem phiếu thu tin (P0/CTV)",
                                      command=lambda: self._on_preview_household_form(FORM_THU_TIN))

        self.btn_pdf = ttk.Button(btn_frame, text="📄 XUẤT PDF ▾", style="Delete.TButton",
                                  command=lambda: self._post_menu(self.btn_pdf, self.menu_pdf))
        self.btn_pdf.pack(side=tk.LEFT, padx=6)
        self.menu_pdf = tk.Menu(self, tearoff=0, font=("Segoe UI", 10))
        self.menu_pdf.add_command(label="📋  PDF phiếu hộ (A0/CTV)",
                                  command=lambda: self._on_export_household_pdf(FORM_HO))
        self.menu_pdf.add_command(label="📝  PDF phiếu thu tin (P0/CTV) - tháng hiện tại",
                                  command=lambda: self._on_export_household_pdf(FORM_THU_TIN))

        btn_export_form = ttk.Button(btn_frame, text="📊 XUẤT EXCEL", command=self._on_export_household_form, style="Refresh.TButton")
        btn_export_form.pack(side=tk.LEFT, padx=6)

        btn_close = ttk.Button(btn_frame, text="❌ ĐÓNG", command=self._on_close, style="Cancel.TButton")
        btn_close.pack(side=tk.RIGHT)

    def display_household(self, dia_chi, members_list, ma_ho=""):
        """Update dialog to display all members sharing the specified Mã hộ (HSCT) or address."""
        self.current_dia_chi = dia_chi
        self.current_members = members_list or []
        prev_row_idx = self.selected_member["row_idx"] if self.selected_member else None
        self.selected_member = None

        if not ma_ho and self.current_members:
            ma_ho = self.current_members[0].get("ma_ho", "")
        self.current_ma_ho = ma_ho
        self.current_ap = self.current_members[0].get("ap", "") if self.current_members else ""

        for item in self.tree.get_children():
            self.tree.delete(item)

        if not dia_chi and not ma_ho and not members_list:
            self.lbl_address.config(text="HỘ: (Chưa chọn nhân khẩu)")
            self._refresh_section_fields_panel(None)
            return

        sorted_members = sorted(self.current_members, key=lambda m: (get_relationship_priority(m.get("quan_he", "")), m.get("row_idx", 0)))

        # Find Head of Household name ("Chủ hộ")
        chu_ho_name = ""
        for m in sorted_members:
            if "chủ hộ" in str(m.get("quan_he", "")).lower():
                chu_ho_name = m.get("ho_ten", "").strip()
                break
        if not chu_ho_name and sorted_members:
            chu_ho_name = sorted_members[0].get("ho_ten", "").strip()

        addr_str = dia_chi.strip() if dia_chi else (sorted_members[0].get("dia_chi", "").strip() if sorted_members else "Không xác định")
        ma_ho_str = f"  |  Mã hộ (HSCT): {ma_ho}" if ma_ho else ""

        if chu_ho_name:
            header_text = f"HỘ: {chu_ho_name}{ma_ho_str}  |  Địa chỉ: {addr_str} ({len(sorted_members)} thành viên)"
        else:
            header_text = f"HỘ:{ma_ho_str}  |  Địa chỉ: {addr_str} ({len(sorted_members)} thành viên)"

        self.lbl_address.config(text=header_text)

        for idx, m in enumerate(sorted_members, 1):
            tags = ("tag_chet",) if m.get("is_chet") else ()

            dob_dt = parse_dob(m.get("ngay_sinh"), m.get("ngay_sinh_str"))
            age = calculate_age(dob_dt)
            tuoi_str = f"{age} t" if age is not None else ""

            self.tree.insert(
                "",
                tk.END,
                iid=str(m["row_idx"]),
                values=(
                    idx,
                    m.get("ma_ho", ""),
                    self._name_cell_text(m),
                    m.get("quan_he", ""),
                    m.get("gioi_tinh", ""),
                    m.get("ngay_sinh_str", ""),
                    tuoi_str,
                    m.get("cccd", ""),
                    m.get("sdt", ""),
                    m.get("ghi_chu_khac", ""),
                    m.get("ghi_chu_extra", "")
                ),
                tags=tags
            )

        target_rec = None
        if prev_row_idx is not None:
            target_rec = next((m for m in sorted_members if m["row_idx"] == prev_row_idx), None)
        if target_rec is None:
            target_rec = next((m for m in sorted_members if self._member_marks(m)), None)
        if target_rec is not None:
            self.selected_member = target_rec
            iid = str(target_rec["row_idx"])
            if self.tree.exists(iid):
                self.tree.selection_set(iid)
        self._refresh_section_fields_panel(self.selected_member)
        self.after_idle(self._update_sec1_green_badges)
        self.after(60, self._update_sec1_green_badges)

    def _on_tree_select(self, event):
        """Track selected member in the household treeview."""
        selected_items = self.tree.selection()
        if not selected_items or not self.manager:
            return
        try:
            row_idx = int(selected_items[0])
            rec = next((r for r in self.manager.records if r["row_idx"] == row_idx), None)
            if rec:
                if self._sec_fields_member and self._sec_fields_member.get("row_idx") != rec.get("row_idx"):
                    self._auto_save_section_fields_if_dirty()
                self.selected_member = rec
                if not self._sec_fields_member or self._sec_fields_member.get("row_idx") != rec.get("row_idx"):
                    self._refresh_section_fields_panel(rec)
                self.after_idle(self._update_sec1_green_badges)
        except (ValueError, IndexError):
            pass

    def _on_edit_member(self):
        """Open CitizenDialog to edit the selected member."""
        self._auto_save_section_fields_if_dirty()
        if not self.selected_member:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn 1 thành viên trong bảng để sửa!", parent=self)
            return
        from dialogs import CitizenDialog
        CitizenDialog(self, self.manager, record=self.selected_member, on_success_callback=self._handle_data_changed)

    def _on_add_member_same_household(self):
        """Open CitizenDialog to add a new member with the current household's Mã hộ (HSCT), address, and hamlet pre-filled."""
        self._auto_save_section_fields_if_dirty()
        from dialogs import CitizenDialog
        CitizenDialog(
            self,
            self.manager,
            record=None,
            prefill_address=self.current_dia_chi,
            prefill_ma_ho=self.current_ma_ho,
            prefill_ap=self.current_ap,
            on_success_callback=self._handle_data_changed
        )

    def _on_export_household_form(self):
        """Export the current household to the 'Phiếu hộ dân cư (A0/CTV)' Excel form."""
        self._auto_save_section_fields_if_dirty()
        if not self.current_members or not self.manager:
            messagebox.showwarning("Cảnh báo", "Chưa có thành viên hộ để xuất phiếu!", parent=self)
            return
        import os
        import re
        from tkinter import filedialog
        from household_form_export import export_household_form

        chu_ho = ""
        for m in self.current_members:
            if "chủ hộ" in str(m.get("quan_he", "")).lower():
                chu_ho = m.get("ho_ten", "")
                break
        if not chu_ho:
            chu_ho = self.current_members[0].get("ho_ten", "")
        safe = re.sub(r'[\\/:*?"<>|]+', "_", f"Phieu_Ho_{self.current_ma_ho or ''}_{chu_ho}".strip("_"))
        init_dir = os.path.dirname(self.manager.excel_path) if self.manager.excel_path else None

        save_path = filedialog.asksaveasfilename(
            parent=self,
            title="Lưu phiếu hộ dân cư",
            defaultextension=".xlsx",
            initialdir=init_dir,
            initialfile=f"{safe}.xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not save_path:
            return
        try:
            export_household_form(self.manager, self.current_members, save_path,
                                  ma_ho=self.current_ma_ho, dia_chi=self.current_dia_chi)
        except PermissionError:
            messagebox.showerror("Lỗi", "File đích đang mở. Vui lòng đóng file rồi thử lại!", parent=self)
            return
        except Exception as e:
            messagebox.showerror("Lỗi xuất phiếu", f"Không thể xuất phiếu hộ: {e}", parent=self)
            return
        if messagebox.askyesno("Thành công", f"Đã xuất phiếu hộ:\n{save_path}\n\nMở file ngay?", parent=self):
            try:
                os.startfile(save_path)
            except Exception:
                pass

    # ---------------- 8 tick boxes (sections of Phiếu thu tin) ----------------
    MARK_SEP = "   "

    def _get_mark_day(self):
        import datetime
        try:
            d = int(self.var_mark_day.get())
            if 1 <= d <= 31:
                return d
        except (ValueError, AttributeError):
            pass
        return datetime.date.today().day

    def _get_mark_month(self):
        import datetime
        try:
            m, y = int(self.var_mark_month.get()), int(self.var_mark_year.get())
            if 1 <= m <= 12 and 1900 <= y <= 2200:
                return m, y
        except (ValueError, AttributeError):
            pass
        t = datetime.date.today()
        return t.month, t.year

    def _allowed_sections(self, m):
        from household_form_export import get_allowed_sections
        mm, yy = self._get_mark_month()
        return get_allowed_sections(m, month=mm, year=yy)

    def _member_marks(self, m):
        from household_form_export import load_marks, member_key
        mm, yy = self._get_mark_month()
        cache_key = (mm, yy)
        if getattr(self, "_marks_cache_key", None) != cache_key:
            self._marks_cache = load_marks(self.manager.excel_path if self.manager else None, mm, yy)
            self._marks_cache_key = cache_key
        raw = self._marks_cache.get(member_key(m), set())
        return raw & set(self._allowed_sections(m))

    def _mark_tokens(self, m):
        marks = self._member_marks(m)
        return [("☑" if i in marks else "☐") + str(i) for i in self._allowed_sections(m)]

    def _name_cell_text(self, m):
        return f"{m.get('ho_ten', '')}\n{self.MARK_SEP.join(self._mark_tokens(m))}"

    def _on_mark_month_changed(self, event=None):
        self._auto_save_section_fields_if_dirty()
        self._marks_cache_key = None
        for m in self.current_members:
            iid = str(m["row_idx"])
            if self.tree.exists(iid):
                self.tree.set(iid, "ho_ten", self._name_cell_text(m))
        self._refresh_section_fields_panel(self.selected_member)
        self.after_idle(self._update_sec1_green_badges)
        self.after(60, self._update_sec1_green_badges)

    def _switch_active_sec(self, sec):
        if self._sec_fields_member is None:
            return
        self._auto_save_section_fields_if_dirty()
        self._active_sec = sec
        self._refresh_section_fields_panel(self._sec_fields_member, focus_sec=sec)

    def _clear_sec_tabs_and_body(self):
        for child in self.sec_fields_body.winfo_children():
            child.destroy()
        for child in self.sec_tabs_frame.winfo_children():
            child.destroy()
        self._rendered_tab_ids = None
        self._tab_btn_widgets = {}
        self._body_sig = None
        self._body_widgets = None

    def _refresh_section_fields_panel(self, rec, focus_sec=None):
        """Update input fields inside the fixed-size `self.sec_fields_frame` without changing its height."""
        self._sec_field_entries = []
        self._sec_fields_dirty = False
        self._sec_fields_member = rec
        self.lbl_sec_status.config(text="")

        mm, yy = self._get_mark_month()

        if not rec:
            self._active_sec = None
            self._clear_sec_tabs_and_body()
            self.lbl_sec_member.config(
                text=f"📝 NHẬP THÔNG TIN THEO Ô ĐÃ TÍCH  (Tháng {mm:02d}/{yy})"
            )
            self.btn_save_sec_fields.config(state="disabled")
            row_f = tk.Frame(self.sec_fields_body, bg="#FFFBEB")
            row_f.pack(fill=tk.X, pady=3)
            tk.Label(
                row_f,
                text="👉 Hãy chọn nhân khẩu và tích ô số (1 → 8) dưới tên nhân khẩu để nhập thông tin vào phiếu & file gốc.",
                font=("Segoe UI", 9, "italic"),
                bg="#FFFBEB",
                fg="#6B7280",
                anchor="w"
            ).pack(side=tk.LEFT)
            return

        marks = sorted(self._member_marks(rec))
        if not marks:
            self._active_sec = None
            self._clear_sec_tabs_and_body()
            self.lbl_sec_member.config(
                text=f"📝 NHẬP THÔNG TIN THEO Ô ĐÃ TÍCH  —  👤 Nhân khẩu: {rec.get('ho_ten', '')}  (Tháng {mm:02d}/{yy})"
            )
            self.btn_save_sec_fields.config(state="disabled")
            row_f = tk.Frame(self.sec_fields_body, bg="#FFFBEB")
            row_f.pack(fill=tk.X, pady=3)
            tk.Label(
                row_f,
                text="👉 Chưa tích ô nào cho nhân khẩu này. Tích vào ô số (1 → 8) dưới họ tên trong bảng bên dưới để hiện trường nhập.",
                font=("Segoe UI", 9, "italic"),
                bg="#FFFBEB",
                fg="#6B7280",
                anchor="w"
            ).pack(side=tk.LEFT)
            return

        self.btn_save_sec_fields.config(state="normal")

        from household_form_export import (
            REPORT_SECTIONS,
            SECTION_FIELDS,
            load_member_section_fields,
            get_member_field_value,
            member_key,
            _guess_mother,
            is_female_reproductive_age,
            is_married_female_reproductive_age,
            is_male_18_plus,
        )

        is_fem_15_49 = is_female_reproductive_age(rec)
        is_fem_married = is_married_female_reproductive_age(rec, self.current_members, self.manager) if is_fem_15_49 else False
        is_male_adult = is_male_18_plus(rec)

        tab_list = []
        for s in marks:
            if s == 6:
                if is_fem_15_49:
                    for k in range(1, 6):
                        tab_list.append((f"6.{k}", f"Ô 6.{k}"))
                else:
                    tab_list.append((6, "Ô 6"))
            elif s == 7:
                if is_fem_15_49:
                    for k in range(1, 4):
                        tab_list.append((f"7.{k}", f"Ô 7.{k}"))
                else:
                    tab_list.append((7, "Ô 7"))
            else:
                tab_list.append((s, f"Ô {s}"))
        tab_ids = tuple(t[0] for t in tab_list)

        if focus_sec == 6 and is_fem_15_49:
            focus_sec = "6.1"
        elif focus_sec == 7 and is_fem_15_49:
            focus_sec = "7.1"

        if focus_sec in tab_ids:
            self._active_sec = focus_sec
        elif self._active_sec not in tab_ids:
            self._active_sec = tab_ids[0]

        excel_path = self.manager.excel_path if self.manager else None
        all_saved = load_member_section_fields(excel_path, mm, yy)
        saved_mf = all_saved.get(member_key(rec), {})

        dob_rec = parse_dob(rec.get("ngay_sinh"), rec.get("ngay_sinh_str"))
        age_rec = calculate_age(dob_rec)
        if is_fem_15_49 and age_rec is not None:
            age_badge = f" ({age_rec}t - Phụ nữ 15-49)"
        elif is_male_adult and age_rec is not None:
            age_badge = f" ({age_rec}t - Nam ≥18t)"
        elif age_rec is not None:
            age_badge = f" ({age_rec}t)"
        else:
            age_badge = ""

        if len(tab_list) > 4:
            self.lbl_sec_member.config(
                text=f"📝 👤 {rec.get('ho_ten', '')}{age_badge} (T{mm:02d}/{yy})"
            )
        else:
            self.lbl_sec_member.config(
                text=f"📝 NHẬP THÔNG TIN THEO Ô ĐÃ TÍCH  —  👤 Nhân khẩu: {rec.get('ho_ten', '')}{age_badge}  (Tháng {mm:02d}/{yy})"
            )

        # Reuse tab buttons when tab_ids has not changed (avoids HWND destroy/recreate lag)
        if getattr(self, "_rendered_tab_ids", None) != tab_ids:
            for child in self.sec_tabs_frame.winfo_children():
                child.destroy()
            self._tab_btn_widgets = {}
            for tab_id, tab_label in tab_list:
                btn_tab = tk.Button(
                    self.sec_tabs_frame,
                    text=tab_label,
                    font=("Segoe UI", 8, "bold"),
                    activebackground="#B45309",
                    activeforeground="#FFFFFF",
                    bd=1,
                    padx=5,
                    pady=1,
                    cursor="hand2",
                    command=lambda sec_key=tab_id: self._switch_active_sec(sec_key)
                )
                btn_tab.pack(side=tk.LEFT, padx=2)
                self._tab_btn_widgets[tab_id] = (btn_tab, tab_label)
            self._rendered_tab_ids = tab_ids

        for tab_id, (btn_tab, tab_label) in getattr(self, "_tab_btn_widgets", {}).items():
            is_act = (tab_id == self._active_sec)
            t_fields = SECTION_FIELDS.get(tab_id, [])
            has_val = any(
                bool(get_member_field_value(self.manager, rec, fk, ct, saved_mf))
                for fk, _, ct in t_fields
            )
            is_sub = isinstance(tab_id, str) and ("." in tab_id)
            chk = "☑" if (is_act or has_val or not is_sub) else "☐"
            if tab_id == 1:
                if is_act:
                    bg_c, fg_c, rel = "#15803D", "#FFFFFF", "sunken"
                else:
                    bg_c, fg_c, rel = "#22C55E", "#FFFFFF", "raised"
            elif is_act:
                bg_c, fg_c, rel = "#D97706", "#FFFFFF", "sunken"
            elif has_val:
                bg_c, fg_c, rel = "#BBF7D0", "#166534", "raised"
            else:
                bg_c, fg_c, rel = "#FDE68A", "#92400E", "raised"
            btn_tab.config(text=f"{chk} {tab_label}", bg=bg_c, fg=fg_c, relief=rel)

        sec = self._active_sec
        fields = SECTION_FIELDS.get(sec, [])
        focus_widget = None
        if fields:
            from ui_components import is_date_field, bind_date_auto_slash, is_bptt_field, BPTT_OPTIONS, BPTT_MALE_OPTIONS

            if isinstance(sec, str) and sec.startswith("6."):
                gd = sec.split(".")[1]
                sec_title = f"☑ Ô {sec} (Mới SD BPTT - GĐ {gd}):"
            elif isinstance(sec, str) and sec.startswith("7."):
                gd = sec.split(".")[1]
                sec_title = f"☑ Ô {sec} (Thôi SD BPTT - GĐ {gd}):"
            elif sec == 6 and is_male_adult:
                sec_title = "☑ Ô 6 (Mới SD BPTT - Nam ≥18t):"
            else:
                sec_title = f"☑ Ô {sec} ({REPORT_SECTIONS.get(sec, '')}):"

            sig = tuple((is_bptt_field(fk, fl), is_date_field(fk, fl)) for fk, fl, _ in fields)

            def _on_key(e=None):
                self._on_sec_field_edited(e)

            # Reuse body widgets when field signature matches (e.g. switching between Ô 6.1..6.5 and Ô 7.1..7.3)
            if getattr(self, "_body_sig", None) != sig or not getattr(self, "_body_widgets", None):
                for child in self.sec_fields_body.winfo_children():
                    child.destroy()
                row_f = tk.Frame(self.sec_fields_body, bg="#FFFBEB")
                row_f.pack(fill=tk.X, pady=3)
                lbl_sec_title = tk.Label(
                    row_f,
                    text=sec_title,
                    font=("Segoe UI", 9, "bold"),
                    bg="#FFFBEB",
                    fg="#B45309",
                    width=26,
                    anchor="w"
                )
                lbl_sec_title.pack(side=tk.LEFT)

                ent_w = 18 if len(fields) >= 3 else 26
                pairs = []
                for idx_f, (field_key, field_label, col_title) in enumerate(fields):
                    lbl_f = tk.Label(
                        row_f,
                        text=f"{field_label}:",
                        font=("Segoe UI", 9, "bold"),
                        bg="#FFFBEB",
                        fg="#1E293B"
                    )
                    lbl_f.pack(side=tk.LEFT, padx=(8 if idx_f > 0 else 2, 4))

                    if is_bptt_field(field_key, field_label):
                        ent = ttk.Combobox(row_f, values=BPTT_OPTIONS, font=("Segoe UI", 10), width=32)
                    else:
                        ent = ttk.Entry(row_f, font=("Segoe UI", 10), width=ent_w)
                    ent.pack(side=tk.LEFT, padx=(0, 6))

                    if is_date_field(field_key, field_label):
                        bind_date_auto_slash(ent, on_change=_on_key)
                    else:
                        ent.bind("<KeyRelease>", _on_key)
                    if is_bptt_field(field_key, field_label):
                        ent.bind("<<ComboboxSelected>>", lambda e: _on_key(None))
                    ent.bind("<Return>", lambda e: self._save_current_section_fields(show_msg=True))
                    pairs.append((lbl_f, ent))
                self._body_sig = sig
                self._body_widgets = (lbl_sec_title, pairs)

            lbl_sec_title, pairs = self._body_widgets
            lbl_sec_title.config(text=sec_title, fg=("#15803D" if sec == 1 else "#B45309"))
            for idx_f, ((field_key, field_label, col_title), (lbl_f, ent)) in enumerate(zip(fields, pairs)):
                lbl_f.config(text=f"{field_label}:")
                val = get_member_field_value(self.manager, rec, field_key, col_title, saved_mf)
                if not val and sec == 1 and field_key == "con_thu_may":
                    mother = _guess_mother(rec, self.current_members)
                    if mother is not None and str(rec.get("quan_he", "")).lower().startswith("con"):
                        sibs = sorted(
                            [
                                x for x in self.current_members
                                if str(x.get("quan_he", "")).lower() in ("con", "con đẻ")
                                and parse_dob(x.get("ngay_sinh"), x.get("ngay_sinh_str"))
                            ],
                            key=lambda x: parse_dob(x.get("ngay_sinh"), x.get("ngay_sinh_str"))
                        )
                        if rec in sibs:
                            val = str(sibs.index(rec) + 1)
                if is_bptt_field(field_key, field_label):
                    if is_male_adult:
                        ent.configure(values=BPTT_MALE_OPTIONS, state="readonly")
                        val = BPTT_MALE_OPTIONS[0]
                    else:
                        ent.configure(values=BPTT_OPTIONS, state="normal")
                    ent.set(val or "")
                else:
                    ent.delete(0, tk.END)
                    if val:
                        ent.insert(0, val)
                self._sec_field_entries.append((sec, field_key, col_title, ent))
                if idx_f == 0:
                    focus_widget = ent

        if focus_sec is not None and focus_widget is not None:
            def _focus_safe(w=focus_widget):
                try:
                    if w.winfo_exists():
                        w.focus_set()
                        w.icursor(tk.END)
                except Exception:
                    pass
            self.after(10, _focus_safe)

    def _on_sec_field_edited(self, e=None):
        if e is None or getattr(e, "keysym", "") not in ("Return", "Tab", "Shift_L", "Shift_R", "Control_L", "Control_R"):
            self._sec_fields_dirty = True
            self.lbl_sec_status.config(text="● Chưa lưu (Bấm Lưu hoặc Enter)", fg="#D97706")
            act = self._active_sec
            tab_widgets = getattr(self, "_tab_btn_widgets", {})
            if act in tab_widgets and act != 1:
                btn_tab, tab_label = tab_widgets[act]
                has_live = any(
                    bool(ent.get().strip())
                    for _, _, _, ent in getattr(self, "_sec_field_entries", [])
                )
                if has_live:
                    btn_tab.config(text=f"☑ {tab_label}", bg="#BBF7D0", fg="#166534", relief="sunken")
                else:
                    btn_tab.config(text=f"☑ {tab_label}", bg="#D97706", fg="#FFFFFF", relief="sunken")

    def _auto_save_section_fields_if_dirty(self):
        if self._sec_fields_dirty and self._sec_fields_member and self._sec_field_entries:
            self._save_current_section_fields(show_msg=False)

    def _save_current_section_fields(self, show_msg=False):
        """Save the input fields of the currently active member into both the Phiếu thu tin JSON and original Excel file."""
        rec = self._sec_fields_member
        if not rec or not self._sec_field_entries or not self.manager:
            return False

        from household_form_export import (
            SECTION_FIELDS,
            load_member_section_fields,
            save_member_section_fields,
            get_member_field_value,
            member_key,
        )
        from excel_handler import FileLockedError

        mm, yy = self._get_mark_month()
        excel_path = self.manager.excel_path
        mkey = member_key(rec)
        all_saved = load_member_section_fields(excel_path, mm, yy)
        fields_dict = dict(all_saved.get(mkey, {}))
        excel_col_updates = {}

        for sec, field_key, col_title, ent in self._sec_field_entries:
            try:
                val = ent.get().strip()
            except Exception:
                continue
            fields_dict[field_key] = val
            if col_title in excel_col_updates and excel_col_updates[col_title] and not val:
                continue
            excel_col_updates[col_title] = val

        try:
            save_member_section_fields(excel_path, mm, yy, mkey, fields_dict)
        except Exception as e:
            if show_msg:
                messagebox.showerror("Lỗi", f"Không thể lưu thông tin vào phiếu: {e}", parent=self)
            return False

        try:
            self.manager.update_member_extra_columns(rec["row_idx"], excel_col_updates, background=True)
        except FileLockedError as e:
            messagebox.showerror("File Excel Đang Mở", str(e), parent=self)
            return False
        except Exception as e:
            if show_msg:
                messagebox.showerror("Lỗi lưu file gốc", f"Không thể cập nhật cột trong file Excel gốc: {e}", parent=self)
            return False

        self._sec_fields_dirty = False
        self.lbl_sec_status.config(text="✔ Đã lưu vào phiếu & file gốc!", foreground="#15803D")

        if hasattr(self.manager, "refresh_member_deceased_flag"):
            self.manager.refresh_member_deceased_flag(rec)
            iid = str(rec["row_idx"])
            if self.tree.exists(iid):
                self.tree.item(iid, tags=("tag_chet",) if rec.get("is_chet") else ())
        if self.on_update_callback:
            self.on_update_callback()

        # Update tab button checkmarks/colors in-place (< 0.1ms)
        saved_mf = fields_dict
        for tab_id, (btn_tab, tab_label) in getattr(self, "_tab_btn_widgets", {}).items():
            is_act = (tab_id == self._active_sec)
            t_fields = SECTION_FIELDS.get(tab_id, [])
            has_val = any(
                bool(get_member_field_value(self.manager, rec, fk, ct, saved_mf))
                for fk, _, ct in t_fields
            )
            is_sub = isinstance(tab_id, str) and ("." in tab_id)
            chk = "☑" if (is_act or has_val or not is_sub) else "☐"
            if tab_id == 1:
                if is_act:
                    bg_c, fg_c, rel = "#15803D", "#FFFFFF", "sunken"
                else:
                    bg_c, fg_c, rel = "#22C55E", "#FFFFFF", "raised"
            elif is_act:
                bg_c, fg_c, rel = "#D97706", "#FFFFFF", "sunken"
            elif has_val:
                bg_c, fg_c, rel = "#BBF7D0", "#166534", "raised"
            else:
                bg_c, fg_c, rel = "#FDE68A", "#92400E", "raised"
            btn_tab.config(text=f"{chk} {tab_label}", bg=bg_c, fg=fg_c, relief=rel)

        if show_msg:
            messagebox.showinfo(
                "Đã lưu thành công",
                f"Đã lưu thông tin của '{rec.get('ho_ten', '')}' vào Phiếu thu tin và các cột tương ứng trong file Excel gốc!",
                parent=self
            )
        return True

    def _hit_mark(self, event):
        """Return (record, section_number) if the click is on one of the 8 tick boxes, else None."""
        if self.tree.identify_region(event.x, event.y) != "cell":
            return None
        if self.tree.identify_column(event.x) != "#3":  # ho_ten column
            return None
        iid = self.tree.identify_row(event.y)
        if not iid:
            return None
        bbox = self.tree.bbox(iid, "ho_ten")
        if not bbox:
            return None
        bx, by, bw, bh = bbox
        if event.y < by + bh / 2 - 2:  # first line (name) -> not a tick
            return None
        rec = next((r for r in self.current_members if str(r["row_idx"]) == iid), None)
        if rec is None:
            return None
        font = self.tree_font_bold if rec.get("is_chet") else self.tree_font
        allowed = self._allowed_sections(rec)
        tokens = self._mark_tokens(rec)
        sep_w = font.measure(self.MARK_SEP)
        x = bx + 4  # cell text padding
        centers = []
        for sec_num, t in zip(allowed, tokens):
            w = font.measure(t)
            centers.append((sec_num, x - sep_w / 2, x + w + sep_w / 2))
            x += w + sep_w
        for sec_num, lo, hi in centers:
            if lo <= event.x <= hi:
                return rec, sec_num
        return None

    def _update_sec1_green_badges(self, event=None):
        """
        Render highlight badges directly over tick boxes in the 'Họ và tên' column:
        - Ô 1 ('☐1'/'☑1'): green for newborns whose DOB matches (month, year).
        - Ô 6 ('☐6'/'☑6'): green for women in reproductive age (15-49),
                           orange for married women in reproductive age (15-49 có chồng).
        """
        if not hasattr(self, "tree") or not self.tree.winfo_exists():
            return
        from household_form_export import is_female_reproductive_age, is_married_female_reproductive_age

        old_badges = getattr(self, "_sec1_badge_widgets", {})
        active_keys = set()

        if self.current_members:
            first_iid = str(self.current_members[0]["row_idx"])
            if self.tree.exists(first_iid) and not self.tree.bbox(first_iid, "ho_ten"):
                self.after(50, self._update_sec1_green_badges)
                return

        for m in self.current_members:
            iid = str(m["row_idx"])
            if not self.tree.exists(iid):
                continue
            bbox = self.tree.bbox(iid, "ho_ten")
            if not bbox:
                continue
            bx, by, bw, bh = bbox
            if bh <= 0 or bw <= 0:
                continue

            allowed = self._allowed_sections(m)
            tokens = self._mark_tokens(m)
            marks = self._member_marks(m)
            font = self.tree_font_bold if m.get("is_chet") else self.tree_font
            sep_w = font.measure(self.MARK_SEP)

            is_fem = is_female_reproductive_age(m)
            is_married_fem = is_married_female_reproductive_age(m, self.current_members, self.manager) if is_fem else False

            cur_x = bx + 4
            for sec_num, tok_text in zip(allowed, tokens):
                w_tok = font.measure(tok_text)
                bg_c = None
                if sec_num == 1:
                    is_ticked = (1 in marks)
                    bg_c = "#15803D" if is_ticked else "#16A34A"
                elif sec_num == 6 and is_fem:
                    is_ticked = (6 in marks)
                    if is_married_fem:
                        bg_c = "#C2410C" if is_ticked else "#EA580C"
                    else:
                        bg_c = "#15803D" if is_ticked else "#16A34A"

                if bg_c is not None:
                    x_pos = cur_x - 2
                    y_pos = by + bh // 2 - 1
                    h_pos = max(17, bh // 2)
                    w_pos = w_tok + 6
                    if x_pos >= bx and x_pos + w_pos <= bx + bw + 2:
                        bkey = (iid, sec_num)
                        active_keys.add(bkey)
                        lbl = old_badges.get(bkey)
                        if lbl is None or not lbl.winfo_exists():
                            lbl = tk.Label(
                                self.tree,
                                text=tok_text,
                                font=("Segoe UI", 9, "bold"),
                                bg=bg_c,
                                fg="#FFFFFF",
                                bd=1,
                                relief="solid",
                                padx=1,
                                pady=0,
                                cursor="hand2",
                            )
                            old_badges[bkey] = lbl
                        else:
                            lbl.config(text=tok_text, bg=bg_c, fg="#FFFFFF")
                        lbl.bind("<Button-1>", lambda e, rec=m, s=sec_num: self._toggle_member_sec(rec, s))
                        lbl.bind("<Double-1>", lambda e, rec=m, s=sec_num: self._toggle_member_sec(rec, s))
                        lbl.place(x=x_pos, y=y_pos, width=w_pos, height=h_pos)
                        lbl.lift()

                cur_x += w_tok + sep_w

        for bkey in list(old_badges.keys()):
            if bkey not in active_keys:
                try:
                    old_badges[bkey].destroy()
                except Exception:
                    pass
                old_badges.pop(bkey, None)
        self._sec1_badge_widgets = old_badges

    def _toggle_member_sec(self, rec, sec):
        self._auto_save_section_fields_if_dirty()
        from household_form_export import member_key, save_member_marks
        marks = set(self._member_marks(rec))
        just_ticked = False
        if sec in marks:
            marks.discard(sec)
        else:
            marks.add(sec)
            just_ticked = True
        mm, yy = self._get_mark_month()
        try:
            save_member_marks(self.manager.excel_path, mm, yy, member_key(rec), marks)
            if sec == 2 and not just_ticked:
                from household_form_export import load_member_section_fields, save_member_section_fields
                mkey_2 = member_key(rec)
                f_cur = dict(load_member_section_fields(self.manager.excel_path, mm, yy).get(mkey_2, {}))
                if "ngay_chet" in f_cur or "ghi_chu_chet" in f_cur:
                    f_cur.pop("ngay_chet", None)
                    f_cur.pop("ghi_chu_chet", None)
                    save_member_section_fields(self.manager.excel_path, mm, yy, mkey_2, f_cur)
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể lưu đánh dấu: {e}", parent=self)
            return "break"
        self._marks_cache[member_key(rec)] = marks
        if hasattr(self.manager, "refresh_member_deceased_flag"):
            self.manager.refresh_member_deceased_flag(rec)
        self.selected_member = rec
        iid = str(rec["row_idx"])
        if self.tree.exists(iid):
            self.tree.set(iid, "ho_ten", self._name_cell_text(rec))
            self.tree.item(iid, tags=("tag_chet",) if rec.get("is_chet") else ())
            self.tree.selection_set(iid)
        self._refresh_section_fields_panel(rec, focus_sec=(sec if just_ticked else None))
        if sec == 2 and self.on_update_callback:
            self.on_update_callback()
        self.after_idle(self._update_sec1_green_badges)
        return "break"

    def _on_tree_click_mark(self, event):
        hit = self._hit_mark(event)
        if not hit:
            return None
        rec, sec = hit
        return self._toggle_member_sec(rec, sec)

    def _on_tree_double_click(self, event):
        # Tk delivers a fast second click on a tick box as <Double-1>: treat it as another toggle
        if self._hit_mark(event):
            return self._on_tree_click_mark(event)
        self._on_edit_member()

    def _post_menu(self, button, menu):
        """Show a dropdown menu right below the given button."""
        x = button.winfo_rootx()
        y = button.winfo_rooty() + button.winfo_height()
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()

    def _on_preview_household_form(self, form_type=None):
        """Open a preview window showing the selected form exactly as it will be printed."""
        self._auto_save_section_fields_if_dirty()
        if not self.current_members or not self.manager:
            messagebox.showwarning("Cảnh báo", "Chưa có thành viên hộ để xem phiếu!", parent=self)
            return
        HouseholdFormPreview(self, self.manager, self.current_members,
                             ma_ho=self.current_ma_ho, dia_chi=self.current_dia_chi,
                             form_type=form_type or FORM_HO, month_year=self._get_mark_month(),
                             day=self._get_mark_day())

    def _on_export_household_pdf(self, form_type=None):
        """Export the selected form to PDF; default file name = head of household's name."""
        self._auto_save_section_fields_if_dirty()
        if not self.current_members or not self.manager:
            messagebox.showwarning("Cảnh báo", "Chưa có thành viên hộ để xuất phiếu!", parent=self)
            return
        dd = self._get_mark_day()
        mm, yy = self._get_mark_month()
        export_household_pdf_dialog(self, self.manager, self.current_members,
                                    ma_ho=self.current_ma_ho, dia_chi=self.current_dia_chi,
                                    form_type=form_type or FORM_HO, month=mm, year=yy, day=dd)

    def _handle_data_changed(self):
        """Callback when data is added or edited."""
        if self.on_update_callback:
            self.on_update_callback()
        if (self.current_dia_chi or self.current_ma_ho) and self.manager:
            updated_members = self.manager.get_household_members(self.current_dia_chi, ma_ho=self.current_ma_ho)
            self.display_household(self.current_dia_chi, updated_members, ma_ho=self.current_ma_ho)

    def _on_close(self):
        """Close dialog."""
        self._auto_save_section_fields_if_dirty()
        self.destroy()

def _safe_filename(name):
    import re
    name = re.sub(r'[\\/:*?"<>|]+', "_", str(name or "")).strip().strip(".")
    return name or "Phieu_Ho"


FORM_HO = "ho"            # Phiếu hộ dân cư (A0/CTV)
FORM_THU_TIN = "thu_tin"  # Phiếu thu tin về dân số tháng ... năm ... (P0/CTV)


def _generate_form_pdf(form_type, manager, members, save_path, ma_ho="", dia_chi="", month=None, year=None,
                       header=None, day=None):
    from household_form_export import export_household_form_pdf, export_population_report_pdf
    if form_type == FORM_THU_TIN:
        return export_population_report_pdf(manager, members, save_path, month=month, year=year,
                                            ma_ho=ma_ho, dia_chi=dia_chi, header=header, day=day)
    return export_household_form_pdf(manager, members, save_path, ma_ho=ma_ho, dia_chi=dia_chi)


def export_household_pdf_dialog(parent, manager, members, ma_ho="", dia_chi="", form_type=FORM_HO,
                                month=None, year=None, header=None, day=None):
    """Ask where to save, then export the form PDF. File name defaults to the head of household's name."""
    import os
    import datetime
    from tkinter import filedialog
    from household_form_export import get_chu_ho_name

    chu_ho = _safe_filename(get_chu_ho_name(members))
    if form_type == FORM_THU_TIN:
        today = datetime.date.today()
        m, y = int(month or today.month), int(year or today.year)
        default_name = f"{chu_ho} - Phieu thu tin T{m:02d}-{y}.pdf"
        title, label = "Xuất phiếu thu tin ra PDF", "phiếu thu tin"
    else:
        default_name = f"{chu_ho}.pdf"
        title, label = "Xuất phiếu hộ ra PDF", "phiếu hộ"
    init_dir = os.path.dirname(manager.excel_path) if getattr(manager, "excel_path", None) else None
    save_path = filedialog.asksaveasfilename(
        parent=parent,
        title=title,
        defaultextension=".pdf",
        initialdir=init_dir,
        initialfile=default_name,
        filetypes=[("PDF", "*.pdf")]
    )
    if not save_path:
        return None
    try:
        _generate_form_pdf(form_type, manager, members, save_path, ma_ho=ma_ho, dia_chi=dia_chi,
                           month=month, year=year, header=header, day=day)
    except PermissionError:
        messagebox.showerror("Lỗi", "File PDF đang được mở. Vui lòng đóng file rồi thử lại!", parent=parent)
        return None
    except Exception as e:
        messagebox.showerror("Lỗi xuất PDF", f"Không thể xuất {label} PDF: {e}", parent=parent)
        return None
    if messagebox.askyesno("Thành công", f"Đã xuất {label} PDF:\n{save_path}\n\nMở file ngay?", parent=parent):
        try:
            os.startfile(save_path)
        except Exception:
            pass
    return save_path


class HouseholdFormPreview(tk.Toplevel):
    """Preview window that shows a form (rendered from the same PDF that is exported)."""

    def __init__(self, master, manager, members, ma_ho="", dia_chi="", form_type=FORM_HO, month_year=None, day=None):
        super().__init__(master)
        import os
        import datetime
        import tempfile
        from household_form_export import get_chu_ho_name

        self.manager = manager
        self.members = members
        self.ma_ho = ma_ho
        self.dia_chi = dia_chi
        self.form_type = form_type
        self.zoom = None  # None = fit to window
        self._photo_refs = []
        self._images = None
        today = datetime.date.today()
        dd = int(day or today.day)
        mm, yy = month_year if month_year else (today.month, today.year)
        self.var_day = tk.StringVar(value=str(dd))
        self.var_month = tk.StringVar(value=str(mm))
        self.var_year = tk.StringVar(value=str(yy))

        # Editable header fields of the P0/CTV form (saved to config.json)
        from household_form_export import load_report_header
        hdr = load_report_header(members)
        self.header_vars = {k: tk.StringVar(value=v) for k, v in hdr.items()}

        chu_ho = get_chu_ho_name(members)
        if form_type == FORM_THU_TIN:
            self.title(f"XEM PHIẾU THU TIN VỀ DÂN SỐ (P0/CTV) - {chu_ho}")
        else:
            self.title(f"XEM PHIẾU HỘ DÂN CƯ (A0/CTV) - {chu_ho}")
        self.transient(master)
        self.configure(bg="#6B7280")

        fd, self.tmp_pdf = tempfile.mkstemp(prefix="phieu_", suffix=".pdf")
        os.close(fd)
        if not self._generate():
            self.destroy()
            return

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = int(sw * 0.86), int(sh * 0.86)
        self.geometry(f"{w}x{h}+{(sw - w) // 2}+{max(0, (sh - h) // 2 - 20)}")
        maximize_window(self)
        self.after(120, self._render)

    def _get_header(self):
        return {k: v.get().strip() for k, v in self.header_vars.items()}

    def _get_day(self):
        import datetime
        try:
            d = int(self.var_day.get())
            if 1 <= d <= 31:
                return d
        except ValueError:
            pass
        return datetime.date.today().day

    def _get_month_year(self):
        try:
            m = int(self.var_month.get())
            y = int(self.var_year.get())
            if 1 <= m <= 12 and 1900 <= y <= 2200:
                return m, y
        except ValueError:
            pass
        return None, None

    def _state_key(self):
        d = self._get_day()
        m, y = self._get_month_year()
        return (d, m, y, tuple(sorted(self._get_header().items())))

    def _generate(self):
        d = self._get_day()
        m, y = self._get_month_year()
        try:
            _generate_form_pdf(self.form_type, self.manager, self.members, self.tmp_pdf,
                               ma_ho=self.ma_ho, dia_chi=self.dia_chi, month=m, year=y,
                               header=self._get_header(), day=d)
            self._last_state = self._state_key()
            return True
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể tạo phiếu: {e}", parent=self.master)
            return False

    def _on_month_year_changed(self, event=None):
        m, y = self._get_month_year()
        if m is None or self._state_key() == getattr(self, "_last_state", None):
            return
        from household_form_export import save_report_header
        save_report_header(self._get_header())
        if self._generate():
            self._render()

    def _build_ui(self):
        bar = ttk.Frame(self, padding=(10, 6))
        bar.pack(fill=tk.X)
        ttk.Button(bar, text="📄 XUẤT PDF", style="Delete.TButton",
                   command=lambda: export_household_pdf_dialog(self, self.manager, self.members,
                                                               ma_ho=self.ma_ho, dia_chi=self.dia_chi,
                                                               form_type=self.form_type,
                                                               month=self._get_month_year()[0],
                                                               year=self._get_month_year()[1],
                                                               header=self._get_header(),
                                                               day=self._get_day())
                   ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bar, text="🖨️ IN", style="Report.TButton", command=self._on_print).pack(side=tk.LEFT, padx=6)
        if self.form_type == FORM_THU_TIN:
            ttk.Label(bar, text="Ngày:", font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT, padx=(18, 2))
            sp_d = ttk.Spinbox(bar, from_=1, to=31, width=4, textvariable=self.var_day,
                               command=self._on_month_year_changed, font=("Segoe UI", 10))
            sp_d.pack(side=tk.LEFT)
            ttk.Label(bar, text="Tháng:", font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT, padx=(8, 2))
            sp_m = ttk.Spinbox(bar, from_=1, to=12, width=4, textvariable=self.var_month,
                               command=self._on_month_year_changed, font=("Segoe UI", 10))
            sp_m.pack(side=tk.LEFT)
            ttk.Label(bar, text="Năm:", font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT, padx=(8, 2))
            sp_y = ttk.Spinbox(bar, from_=1990, to=2100, width=6, textvariable=self.var_year,
                               command=self._on_month_year_changed, font=("Segoe UI", 10))
            sp_y.pack(side=tk.LEFT)
            for sp in (sp_d, sp_m, sp_y):
                sp.bind("<Return>", self._on_month_year_changed)
                sp.bind("<FocusOut>", self._on_month_year_changed)
        ttk.Button(bar, text="➖", width=4, command=lambda: self._change_zoom(1 / 1.2)).pack(side=tk.LEFT, padx=(18, 2))
        ttk.Button(bar, text="Vừa màn hình", command=self._fit).pack(side=tk.LEFT, padx=2)
        ttk.Button(bar, text="➕", width=4, command=lambda: self._change_zoom(1.2)).pack(side=tk.LEFT, padx=2)
        self.lbl_zoom = ttk.Label(bar, text="", font=("Segoe UI", 9))
        self.lbl_zoom.pack(side=tk.LEFT, padx=8)
        ttk.Button(bar, text="❌ ĐÓNG", style="Cancel.TButton", command=self._on_close).pack(side=tk.RIGHT)

        if self.form_type == FORM_THU_TIN:
            bar2 = ttk.Frame(self, padding=(10, 0, 10, 6))
            bar2.pack(fill=tk.X)
            fields = [
                ("Người báo cáo:", "nguoi_bao_cao", 22),
                ("Nơi nhận báo cáo:", "noi_nhan", 20),
                ("Địa bàn:", "dia_ban", 14),
                ("Khu phố:", "khu_pho", 12),
                ("Xã:", "xa", 16),
            ]
            for i, (label, key, width) in enumerate(fields):
                ttk.Label(bar2, text=label, font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT, padx=(0 if i == 0 else 12, 3))
                ent = ttk.Entry(bar2, textvariable=self.header_vars[key], width=width, font=("Segoe UI", 10))
                ent.pack(side=tk.LEFT)
                ent.bind("<Return>", self._on_month_year_changed)
                ent.bind("<FocusOut>", self._on_month_year_changed)
            ttk.Button(bar2, text="✔ ÁP DỤNG", style="Add.TButton",
                       command=self._on_month_year_changed).pack(side=tk.LEFT, padx=(12, 0))

        body = tk.Frame(self, bg="#6B7280")
        body.pack(fill=tk.BOTH, expand=True)
        self.canvas = tk.Canvas(body, bg="#6B7280", highlightthickness=0)
        vs = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.canvas.yview)
        hs = ttk.Scrollbar(body, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)

        self.canvas.bind("<MouseWheel>", self._on_wheel)
        self.canvas.bind("<Configure>", self._on_canvas_configure)

    def _on_canvas_configure(self, event=None):
        if self.zoom is not None:
            return
        if getattr(self, "_render_job", None):
            self.after_cancel(self._render_job)
        self._render_job = self.after(150, self._render)

    def _on_wheel(self, event):
        if event.state & 0x0004:  # Ctrl + wheel = zoom
            self._change_zoom(1.1 if event.delta > 0 else 1 / 1.1)
        else:
            self.canvas.yview_scroll(int(-event.delta / 120), "units")

    def _fit(self):
        self.zoom = None
        self._render()

    def _change_zoom(self, factor):
        base = self.zoom if self.zoom is not None else self._fit_scale()
        self.zoom = max(0.5, min(4.0, base * factor))
        self._render()

    def _fit_scale(self):
        cw = max(self.canvas.winfo_width() - 40, 200)
        ch = max(self.canvas.winfo_height() - 30, 150)
        return min(cw / 842.0, ch / 595.0)

    def _render(self):
        self._render_job = None
        if not self.winfo_exists():
            return
        from household_form_export import render_pdf_to_images
        scale = self.zoom if self.zoom is not None else self._fit_scale()
        images = render_pdf_to_images(self.tmp_pdf, scale=scale)
        self.canvas.delete("all")
        self._photo_refs = []
        if images is None:
            self.canvas.create_text(20, 20, anchor="nw", fill="white", font=("Segoe UI", 11),
                                    text="Không thể hiển thị xem trước (thiếu thư viện pypdfium2).\n"
                                         "Phiếu sẽ được mở bằng trình đọc PDF mặc định.")
            import os
            try:
                os.startfile(self.tmp_pdf)
            except Exception:
                pass
            return
        from PIL import ImageTk
        cw = self.canvas.winfo_width()
        y = 15
        max_w = 0
        for img in images:
            photo = ImageTk.PhotoImage(img)
            self._photo_refs.append(photo)
            x = max(15, (cw - img.width) // 2)
            self.canvas.create_rectangle(x + 4, y + 4, x + img.width + 4, y + img.height + 4, fill="#374151", outline="")
            self.canvas.create_image(x, y, anchor="nw", image=photo)
            y += img.height + 20
            max_w = max(max_w, img.width + 30)
        self.canvas.configure(scrollregion=(0, 0, max(max_w, cw), y))
        self.lbl_zoom.config(text=f"{int(scale / 1.333 * 100)}%" + (f"   ·   {len(images)} trang" if len(images) > 1 else ""))

    def _on_print(self):
        import os
        try:
            os.startfile(self.tmp_pdf, "print")
        except Exception:
            try:
                os.startfile(self.tmp_pdf)
            except Exception as e:
                messagebox.showerror("Lỗi in", f"Không thể in phiếu: {e}", parent=self)

    def _on_close(self):
        import os
        self.destroy()
        try:
            os.remove(self.tmp_pdf)
        except Exception:
            pass


# Keep HouseholdPanel class definition for backward compatibility if imported elsewhere
class HouseholdPanel(ttk.LabelFrame):
    def __init__(self, master, *args, **kwargs):
        super().__init__(master, text=" THÀNH VIÊN CÙNG HỘ GIA ĐÌNH ", padding=10, *args, **kwargs)
    def display_household(self, dia_chi, members_list):
        pass
