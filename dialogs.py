import os
import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from ui_components import AutocompleteEntry, is_date_field, bind_date_auto_slash, is_bptt_field, BPTT_OPTIONS
from excel_handler import FileLockedError
from report_generator import calculate_summary_data, export_summary_report_excel

def _get_work_area(window):
    """Return (x, y, w, h) of the usable screen area (excluding the Windows taskbar)."""
    try:
        import ctypes
        from ctypes import wintypes
        rect = wintypes.RECT()
        if ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0):  # SPI_GETWORKAREA
            return rect.left, rect.top, rect.right - rect.left, rect.bottom - rect.top
    except Exception:
        pass
    return 0, 0, window.winfo_screenwidth(), window.winfo_screenheight() - 48


def maximize_window(window):
    """
    Open window full screen within the usable area (taskbar stays visible, bottom buttons never hidden).
    Main window (Tk root) uses native 'zoomed'; popup Toplevels are sized to the work area explicitly,
    because 'zoomed' on transient popups can extend behind the taskbar.
    """
    if isinstance(window, tk.Tk):
        try:
            window.state("zoomed")
            return
        except Exception:
            pass
    x, y, w, h = _get_work_area(window)
    border, title_h = 8, 31
    window.geometry(f"{max(400, w - 2 * border)}x{max(300, h - title_h - border)}+{x}+{y}")


def center_and_fit_window(window, master=None, target_w=800, target_h=600, maximize=False):
    """
    Dynamically scale and center window geometry to fit within user's active screen boundaries.
    Prevents window overflow, off-screen buttons, and bottom truncation on smaller screen resolutions.
    If maximize=True, the window is opened maximized (full screen).
    """
    window.update_idletasks()
    sw = window.winfo_screenwidth()
    sh = window.winfo_screenheight()

    w = min(target_w, max(400, sw - 60))
    h = min(target_h, max(350, sh - 100))

    if master and hasattr(master, 'winfo_exists') and master.winfo_exists():
        try:
            mx = master.winfo_rootx()
            my = master.winfo_rooty()
            mw = master.winfo_width()
            mh = master.winfo_height()
            x = mx + (mw - w) // 2
            y = my + (mh - h) // 2
        except Exception:
            x = (sw - w) // 2
            y = (sh - h) // 2
    else:
        x = (sw - w) // 2
        y = (sh - h) // 2

    x = max(10, min(x, sw - w - 10))
    y = max(10, min(y, sh - h - 40))

    window.geometry(f"{w}x{h}+{x}+{y}")
    if maximize:
        maximize_window(window)

class CitizenDialog(tk.Toplevel):
    """
    Dialog for Adding or Editing a population record.
    Dynamically renders form fields for standard fields as well as any extra columns in the Excel file.
    """
    def __init__(self, master, manager, record=None, prefill_address=None, on_success_callback=None, prefill_ma_ho=None, prefill_ap=None):
        super().__init__(master)
        self.manager = manager
        self.record = record
        self.prefill_address = prefill_address
        self.prefill_ma_ho = prefill_ma_ho
        self.prefill_ap = prefill_ap
        self.on_success_callback = on_success_callback
        self.dynamic_entries = {}

        self.title("SỬA NHÂN KHẨU" if record else "THÊM NHÂN KHẨU MỚI")
        self.resizable(True, True)
        self.grab_set()

        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        self._build_ui()
        if record:
            self._fill_data(record)
        else:
            if prefill_address:
                self.ent_addr.delete(0, tk.END)
                self.ent_addr.insert(0, prefill_address)
            if prefill_ap:
                self.cmb_ap.set(prefill_ap)
            if prefill_ma_ho and self.manager and getattr(self.manager, "ma_ho_col_key", None):
                mk = self.manager.ma_ho_col_key
                if mk in self.dynamic_entries:
                    self.dynamic_entries[mk].delete(0, tk.END)
                    self.dynamic_entries[mk].insert(0, prefill_ma_ho)

        center_and_fit_window(self, master, target_w=1280, target_h=760, maximize=True)

    def _create_dyn_widget(self, parent, cdef, width=28):
        """Create and register a dynamic column input widget in self.dynamic_entries."""
        key = cdef["key"]
        title = cdef["title"]
        t_low = title.strip().lower()
        if is_bptt_field(key, title):
            w = ttk.Combobox(parent, values=BPTT_OPTIONS, font=("Segoe UI", 10), width=width)
        elif "trình độ" in t_low or "văn hóa" in t_low:
            w = ttk.Combobox(parent, values=["TH", "CS", "PT", "TC", "CĐ", "ĐH", "SĐH"], font=("Segoe UI", 10), width=width)
        elif "tình trạng hôn nhân" in t_low:
            w = ttk.Combobox(parent, values=["Độc thân", "Có Chồng", "Có Vợ", "Chưa kết hôn", "Có chồng/vợ", "Góa", "Ly hôn", "Ly thân"], font=("Segoe UI", 10), width=width)
        elif "sự kiện thai sản" in t_low:
            w = ttk.Combobox(parent, values=["T – Mang thai", "S – Sinh con", "N – Phá thai / sảy thai / thai chết lưu"], font=("Segoe UI", 10), width=width)
        else:
            w = ttk.Entry(parent, font=("Segoe UI", 10), width=width)
        if is_date_field(key, title):
            bind_date_auto_slash(w)
        self.dynamic_entries[key] = w
        return w

    def _build_ui(self):
        self.configure(bg="#F1F5F9")
        container = tk.Frame(self, bg="#F1F5F9")
        container.pack(fill=tk.BOTH, expand=True)

        # ── Top Header Banner ──
        hdr_bar = tk.Frame(container, bg="#0F172A", padx=20, pady=10)
        hdr_bar.pack(side=tk.TOP, fill=tk.X)

        if self.record:
            stt_val = self.record.get("stt", "")
            ho_ten_val = self.record.get("ho_ten", "")
            ma_ho_val = self.record.get("ma_ho", "")
            ap_val = self.record.get("ap", "")
            title_text = f"✏️  SỬA THÔNG TIN NHÂN KHẨU  —  STT: {stt_val}  |  {ho_ten_val}"
            sub_parts = []
            if ma_ho_val:
                sub_parts.append(f"Mã hộ (HSCT): {ma_ho_val}")
            if ap_val:
                sub_parts.append(f"Ấp cũ: {ap_val}")
            if self.record.get("dia_chi"):
                sub_parts.append(f"Địa chỉ: {self.record.get('dia_chi')}")
            sub_text = "   •   ".join(sub_parts) if sub_parts else "Chỉnh sửa thông tin chi tiết và nhấn Lưu dữ liệu để cập nhật vào file Excel gốc"
        else:
            title_text = "➕  THÊM NHÂN KHẨU MỚI"
            sub_text = "Nhập thông tin nhân khẩu mới (các mục có dấu * là bắt buộc)"

        hdr_left = tk.Frame(hdr_bar, bg="#0F172A")
        hdr_left.pack(side=tk.LEFT, fill=tk.X, expand=True)
        tk.Label(hdr_left, text=title_text, font=("Segoe UI", 13, "bold"), bg="#0F172A", fg="#38BDF8", anchor="w").pack(fill=tk.X)
        tk.Label(hdr_left, text=sub_text, font=("Segoe UI", 9), bg="#0F172A", fg="#CBD5E1", anchor="w").pack(fill=tk.X, pady=(2, 0))

        hdr_right = tk.Frame(hdr_bar, bg="#0F172A")
        hdr_right.pack(side=tk.RIGHT)
        ttk.Button(hdr_right, text="💾 LƯU DỮ LIỆU", command=self._on_save, style="Save.TButton").pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(hdr_right, text="✖ Hủy bỏ", command=self.destroy, style="Cancel.TButton").pack(side=tk.LEFT)

        # ── Bottom Action Buttons Bar (Fixed at bottom) ──
        btn_frame = tk.Frame(container, bg="#E2E8F0", padx=20, pady=8, highlightbackground="#CBD5E1", highlightthickness=1)
        btn_frame.pack(side=tk.BOTTOM, fill=tk.X)

        tk.Label(
            btn_frame,
            text="💡 Mẹo: Các ô ngày tháng chỉ cần gõ 8 chữ số liền nhau (VD: 01011973 ➔ 01/01/1973). Nhấn nút Lưu dữ liệu sau khi hoàn tất.",
            font=("Segoe UI", 9, "italic"),
            bg="#E2E8F0",
            fg="#475569"
        ).pack(side=tk.LEFT)

        btn_save = ttk.Button(btn_frame, text="💾 LƯU DỮ LIỆU", command=self._on_save, style="Save.TButton")
        btn_save.pack(side=tk.RIGHT, padx=5)

        btn_cancel = ttk.Button(btn_frame, text="✖ Hủy bỏ", command=self.destroy, style="Cancel.TButton")
        btn_cancel.pack(side=tk.RIGHT, padx=5)

        # ── Scrollable Canvas area for the 2-Column Card Grid ──
        canvas = tk.Canvas(container, borderwidth=0, highlightthickness=0, bg="#F1F5F9")
        v_scroll = ttk.Scrollbar(container, orient=tk.VERTICAL, command=canvas.yview)

        scroll_content = tk.Frame(canvas, bg="#F1F5F9", padx=14, pady=10)
        scroll_content.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas_window = canvas.create_window((0, 0), window=scroll_content, anchor="nw")

        def _on_canvas_resize(event):
            canvas.itemconfig(canvas_window, width=event.width)

        canvas.bind("<Configure>", _on_canvas_resize)
        canvas.configure(yscrollcommand=v_scroll.set)

        def _on_mousewheel(event):
            try:
                if canvas.winfo_exists():
                    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass

        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        self.bind("<Destroy>", lambda e: canvas.unbind_all("<MouseWheel>") if e.widget is self else None, add="+")

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        # Configure 2-column main grid inside scroll_content
        scroll_content.columnconfigure(0, weight=1, uniform="main_col")
        scroll_content.columnconfigure(1, weight=1, uniform="main_col")

        # Categorize dynamic extra columns (c > std_limit)
        self.dynamic_entries = {}
        has_qh = getattr(self.manager, "has_quan_he", True) if self.manager else True
        std_limit = 14 if has_qh else 12
        col_defs = getattr(self.manager, "column_defs", []) if self.manager else []
        extra_defs = [cdef for cdef in col_defs if cdef["col_idx"] > std_limit]

        import unicodedata
        def _norm_title(s):
            return unicodedata.normalize("NFC", str(s or "")).strip().lower()

        used_keys = set()
        def _pop_col_by_titles(*titles, allow_substr=False):
            norm_targets = [_norm_title(t) for t in titles]
            for cdef in extra_defs:
                if cdef["key"] in used_keys:
                    continue
                nt = _norm_title(cdef["title"])
                if nt in norm_targets:
                    used_keys.add(cdef["key"])
                    return cdef
            if allow_substr:
                for cdef in extra_defs:
                    if cdef["key"] in used_keys:
                        continue
                    nt = _norm_title(cdef["title"])
                    if any(t in nt for t in norm_targets):
                        used_keys.add(cdef["key"])
                        return cdef
            return None

        # Lookup known extra columns for Group 1 & Group 2
        cdef_ma_ho = _pop_col_by_titles("mã hộ (hsct)", "mã hộ", "hsct", allow_substr=True)
        cdef_bhyt = _pop_col_by_titles("số thẻ bhyt")
        cdef_dan_toc = _pop_col_by_titles("dân tộc")
        cdef_tdvh = _pop_col_by_titles("trình độ văn hóa", "trình độ", allow_substr=True)
        cdef_hon_nhan = _pop_col_by_titles("tình trạng hôn nhân")

        # Lookup known extra columns for Group 3 (Biến động & Thai sản)
        cdef_noi_de = _pop_col_by_titles("nơi đẻ")
        cdef_con_thu = _pop_col_by_titles("con thứ mấy")
        cdef_ngay_chet = _pop_col_by_titles("ngày chết")
        cdef_gc_chet = _pop_col_by_titles("ghi chú chết")
        cdef_ngay_di = _pop_col_by_titles("ngày đi")
        cdef_noi_di = _pop_col_by_titles("nơi đi")
        cdef_noi_den = _pop_col_by_titles("nơi đến")
        cdef_gc_di = _pop_col_by_titles("ghi chú")
        cdef_tt_cu = _pop_col_by_titles("thông tin cũ")
        cdef_tt_moi = _pop_col_by_titles("thông tin mới")
        cdef_ngay_sk = _pop_col_by_titles("ngày có sự kiện")
        cdef_sk_ts = _pop_col_by_titles("sự kiện thai sản")
        cdef_mang_thai = _pop_col_by_titles("mang thai lần thứ")
        cdef_cong_sk = _pop_col_by_titles("cộng số người có sự kiện")

        # Lookup known extra columns for Group 4 (BPTT Ô 6 & Ô 7)
        bptt_start_pairs = [
            (_pop_col_by_titles("ngày sử dụng"), _pop_col_by_titles("bptt mới sử dụng")),
            (_pop_col_by_titles("ngày sử dụng 2"), _pop_col_by_titles("bptt mới sử dụng 2")),
            (_pop_col_by_titles("ngày sử dụng 3"), _pop_col_by_titles("bptt mới sử dụng 3")),
            (_pop_col_by_titles("ngày sử dụng 4"), _pop_col_by_titles("bptt mới sử dụng 4")),
            (_pop_col_by_titles("ngày sử dụng 5"), _pop_col_by_titles("bptt mới sử dụng 5")),
        ]
        bptt_stop_pairs = [
            (_pop_col_by_titles("ngày thôi sử dụng"), _pop_col_by_titles("bptt thôi sử dụng")),
            (_pop_col_by_titles("ngày thôi sử dụng 2"), _pop_col_by_titles("bptt thôi sử dụng 2")),
            (_pop_col_by_titles("ngày thôi sử dụng 3"), _pop_col_by_titles("bptt thôi sử dụng 3")),
        ]

        remaining_defs = [cdef for cdef in extra_defs if cdef["key"] not in used_keys]

        def _make_card(parent, row, col, title, accent_fg="#0369A1", accent_bg="#E0F2FE", columnspan=1):
            outer = tk.Frame(parent, bg="#FFFFFF", bd=1, relief="solid", highlightbackground="#CBD5E1", highlightthickness=1)
            outer.grid(row=row, column=col, columnspan=columnspan, sticky="nsew", padx=6, pady=6)
            hdr = tk.Frame(outer, bg=accent_bg, padx=12, pady=6)
            hdr.pack(fill=tk.X)
            tk.Label(hdr, text=title, font=("Segoe UI", 10, "bold"), bg=accent_bg, fg=accent_fg, anchor="w").pack(fill=tk.X)
            body = tk.Frame(outer, bg="#FFFFFF", padx=12, pady=10)
            body.pack(fill=tk.BOTH, expand=True)
            body.columnconfigure(1, weight=1)
            body.columnconfigure(3, weight=1)
            return body

        def _lbl(parent, text, row, col, required=False, fg="#1E293B"):
            font_spec = ("Segoe UI", 9, "bold") if required else ("Segoe UI", 9)
            color = "#0F172A" if required else fg
            lbl = tk.Label(parent, text=text, font=font_spec, bg="#FFFFFF", fg=color, anchor="w")
            lbl.grid(row=row, column=col, sticky="w", padx=(6 if col > 0 else 0, 6), pady=4)
            return lbl

        # ══════════════════════════════════════════════════════════════════════
        # CARD 1 (Top-Left): THÔNG TIN NHÂN THÂN & ĐỊNH DANH
        # ══════════════════════════════════════════════════════════════════════
        card1 = _make_card(scroll_content, 0, 0, "👤  1. THÔNG TIN NHÂN THÂN & ĐỊNH DANH", accent_fg="#1D4ED8", accent_bg="#DBEAFE")

        # Row 0: Họ và tên (*) | Quan hệ với chủ hộ
        _lbl(card1, "Họ và tên (*):", 0, 0, required=True)
        self.ent_name = ttk.Entry(card1, font=("Segoe UI", 10, "bold"), width=28)
        self.ent_name.grid(row=0, column=1, sticky="ew", pady=4)

        _lbl(card1, "Quan hệ với chủ hộ:", 0, 2, required=True)
        qh_options = ["Chủ hộ", "Vợ", "Chồng", "Con", "Dâu", "Rể", "Cháu nội", "Cháu ngoại", "Cha", "Mẹ", "Anh", "Chị", "Em", "QHK"]
        self.cmb_quan_he = ttk.Combobox(card1, values=qh_options, font=("Segoe UI", 10), width=18)
        self.cmb_quan_he.grid(row=0, column=3, sticky="ew", pady=4)

        # Row 1: Ngày sinh | Giới tính (*)
        _lbl(card1, "Ngày sinh (DD/MM/YYYY):", 1, 0)
        self.ent_dob = ttk.Entry(card1, font=("Segoe UI", 10), width=18)
        self.ent_dob.grid(row=1, column=1, sticky="ew", pady=4)
        bind_date_auto_slash(self.ent_dob)

        _lbl(card1, "Giới tính (*):", 1, 2, required=True)
        self.cmb_gender = ttk.Combobox(card1, values=["Nam", "Nữ"], font=("Segoe UI", 10), state="readonly", width=16)
        self.cmb_gender.set("Nam")
        self.cmb_gender.grid(row=1, column=3, sticky="ew", pady=4)

        # Row 2: Số CCCD / CMND (*) | Ngày cấp CCCD
        _lbl(card1, "Số CCCD / CMND (*):", 2, 0, required=True)
        self.ent_cccd = ttk.Entry(card1, font=("Segoe UI", 10, "bold"), width=22)
        self.ent_cccd.grid(row=2, column=1, sticky="ew", pady=4)

        _lbl(card1, "Ngày cấp CCCD:", 2, 2)
        self.ent_ngay_cap = ttk.Entry(card1, font=("Segoe UI", 10), width=18)
        self.ent_ngay_cap.grid(row=2, column=3, sticky="ew", pady=4)
        bind_date_auto_slash(self.ent_ngay_cap)

        # Row 3: Số điện thoại | Dân tộc
        _lbl(card1, "Số điện thoại (SĐT):", 3, 0)
        self.ent_sdt = ttk.Entry(card1, font=("Segoe UI", 10), width=20)
        self.ent_sdt.grid(row=3, column=1, sticky="ew", pady=4)

        if cdef_dan_toc:
            _lbl(card1, f"{cdef_dan_toc['title']} (Cột {cdef_dan_toc['col_idx']}):", 3, 2)
            w_dt = self._create_dyn_widget(card1, cdef_dan_toc, width=18)
            w_dt.grid(row=3, column=3, sticky="ew", pady=4)

        # Row 4: Trình độ văn hóa | Tình trạng hôn nhân
        if cdef_tdvh:
            _lbl(card1, f"{cdef_tdvh['title']} (Cột {cdef_tdvh['col_idx']}):", 4, 0)
            w_td = self._create_dyn_widget(card1, cdef_tdvh, width=18)
            w_td.grid(row=4, column=1, sticky="ew", pady=4)

        if cdef_hon_nhan:
            _lbl(card1, f"{cdef_hon_nhan['title']} (Cột {cdef_hon_nhan['col_idx']}):", 4, 2)
            w_hn = self._create_dyn_widget(card1, cdef_hon_nhan, width=18)
            w_hn.grid(row=4, column=3, sticky="ew", pady=4)

        # ══════════════════════════════════════════════════════════════════════
        # CARD 2 (Top-Right): ĐỊA CHỈ CƯ TRÚ, HỘ GIA ĐÌNH & BHYT / GHI CHÚ
        # ══════════════════════════════════════════════════════════════════════
        card2 = _make_card(scroll_content, 0, 1, "🏠  2. CƯ TRÚ, HỘ GIA ĐÌNH, BHYT & GHI CHÚ", accent_fg="#047857", accent_bg="#D1FAE5")

        # Row 0: Địa chỉ cư trú (*) (Full width across columns 1..3)
        _lbl(card2, "Địa chỉ cư trú (*):", 0, 0, required=True)
        existing_addrs = self.manager.get_unique_addresses() if self.manager else []
        self.ent_addr = AutocompleteEntry(card2, complete_list=existing_addrs, font=("Segoe UI", 10, "bold"), width=48)
        self.ent_addr.grid(row=0, column=1, columnspan=3, sticky="ew", pady=4)

        # Row 1: Tên Ấp cũ (*) | Loại cư trú
        _lbl(card2, "Tên Ấp cũ (*):", 1, 0, required=True)
        hamlets = self.manager.get_unique_hamlets() if self.manager else []
        self.cmb_ap = ttk.Combobox(card2, values=hamlets, font=("Segoe UI", 10), width=20)
        if hamlets:
            self.cmb_ap.set(hamlets[0])
        self.cmb_ap.grid(row=1, column=1, sticky="ew", pady=4)

        _lbl(card2, "Loại cư trú:", 1, 2)
        self.cmb_ghi_chu = ttk.Combobox(
            card2,
            values=["Thường trú", "Tạm trú", "Tạm vắng", "Khai báo"],
            font=("Segoe UI", 10),
            width=18
        )
        self.cmb_ghi_chu.set("Thường trú")
        self.cmb_ghi_chu.grid(row=1, column=3, sticky="ew", pady=4)

        # Row 2: Mã hộ (HSCT) | Nơi khám / BHYT
        if cdef_ma_ho:
            _lbl(card2, f"{cdef_ma_ho['title']} (Cột {cdef_ma_ho['col_idx']}):", 2, 0, required=True)
            w_mh = self._create_dyn_widget(card2, cdef_ma_ho, width=20)
            w_mh.grid(row=2, column=1, sticky="ew", pady=4)
            lbl_ksk_col, ent_ksk_col = 2, 3
        else:
            lbl_ksk_col, ent_ksk_col = 0, 1

        _lbl(card2, "Nơi khám / BHYT:", 2, lbl_ksk_col)
        self.ent_col_l = ttk.Entry(card2, font=("Segoe UI", 10), width=20)
        self.ent_col_l.grid(row=2, column=ent_ksk_col, columnspan=(1 if cdef_ma_ho else 3), sticky="ew", pady=4)

        # Row 3: Số thẻ BHYT | Lý do / Ghi chú (Cột 13)
        if cdef_bhyt:
            _lbl(card2, f"{cdef_bhyt['title']} (Cột {cdef_bhyt['col_idx']}):", 3, 0)
            w_bhyt = self._create_dyn_widget(card2, cdef_bhyt, width=20)
            w_bhyt.grid(row=3, column=1, sticky="ew", pady=4)
            _lbl(card2, "Lý do / Ghi chú (Cột 13):", 3, 2)
            self.ent_ghi_chu_khac = ttk.Entry(card2, font=("Segoe UI", 10), width=20)
            self.ent_ghi_chu_khac.grid(row=3, column=3, sticky="ew", pady=4)
        else:
            _lbl(card2, "Lý do / Ghi chú (Cột 13):", 3, 0)
            self.ent_ghi_chu_khac = ttk.Entry(card2, font=("Segoe UI", 10), width=48)
            self.ent_ghi_chu_khac.grid(row=3, column=1, columnspan=3, sticky="ew", pady=4)

        # Row 4: Ghi chú bổ sung (Cột 14)
        _lbl(card2, "Ghi chú bổ sung (Cột 14):", 4, 0)
        self.ent_ghi_chu_extra = ttk.Entry(card2, font=("Segoe UI", 10), width=48)
        self.ent_ghi_chu_extra.grid(row=4, column=1, columnspan=3, sticky="ew", pady=4)

        # ══════════════════════════════════════════════════════════════════════
        # CARD 3 (Bottom-Left): BIẾN ĐỘNG DÂN CƯ & SỰ KIỆN THAI SẢN (PHIẾU THU TIN)
        # ══════════════════════════════════════════════════════════════════════
        has_group3 = any([
            cdef_noi_de, cdef_con_thu, cdef_ngay_chet, cdef_gc_chet,
            cdef_ngay_di, cdef_noi_di, cdef_noi_den, cdef_gc_di,
            cdef_tt_cu, cdef_tt_moi, cdef_ngay_sk, cdef_sk_ts, cdef_mang_thai, cdef_cong_sk
        ])
        if has_group3:
            card3 = _make_card(
                scroll_content, 1, 0,
                "📋  3. BIẾN ĐỘNG DÂN CƯ & THAI SẢN (Ô 1, 2, 3, 4, 5, 8 - PHIẾU THU TIN)",
                accent_fg="#B45309", accent_bg="#FEF3C7"
            )
            r3 = 0

            def _add_pair_row(parent, row_idx, badge_text, cdef_a, cdef_b):
                if not cdef_a and not cdef_b:
                    return row_idx
                if cdef_a:
                    lbl_a = f"{badge_text} {cdef_a['title']}:" if badge_text else f"{cdef_a['title']}:"
                    _lbl(parent, lbl_a, row_idx, 0, fg="#334155")
                    wa = self._create_dyn_widget(parent, cdef_a, width=20)
                    wa.grid(row=row_idx, column=1, sticky="ew", pady=3)
                if cdef_b:
                    _lbl(parent, f"{cdef_b['title']}:", row_idx, 2, fg="#334155")
                    wb = self._create_dyn_widget(parent, cdef_b, width=20)
                    wb.grid(row=row_idx, column=3, sticky="ew", pady=3)
                return row_idx + 1

            r3 = _add_pair_row(card3, r3, "[Ô 1 - Sinh]", cdef_noi_de, cdef_con_thu)
            r3 = _add_pair_row(card3, r3, "[Ô 2 - Chết]", cdef_ngay_chet, cdef_gc_chet)
            r3 = _add_pair_row(card3, r3, "[Ô 3,4 - Đi/Đến]", cdef_ngay_di, cdef_noi_di)
            r3 = _add_pair_row(card3, r3, "[Ô 3,4 - Đi/Đến]", cdef_noi_den, cdef_gc_di)
            r3 = _add_pair_row(card3, r3, "[Ô 5 - Đổi TT]", cdef_tt_cu, cdef_tt_moi)
            r3 = _add_pair_row(card3, r3, "[Ô 8 - Thai sản]", cdef_ngay_sk, cdef_sk_ts)
            r3 = _add_pair_row(card3, r3, "[Ô 8 - Thai sản]", cdef_mang_thai, cdef_cong_sk)

        # ══════════════════════════════════════════════════════════════════════
        # CARD 4 (Bottom-Right): THEO DÕI BIỆN PHÁP TRÁNH THAI (BPTT - Ô 6 & Ô 7)
        # ══════════════════════════════════════════════════════════════════════
        has_group4 = any(a or b for a, b in bptt_start_pairs + bptt_stop_pairs)
        if has_group4:
            card4 = _make_card(
                scroll_content, 1, 1,
                "💊  4. THEO DÕI BIỆN PHÁP TRÁNH THAI (Ô 6: MỚI SỬ DỤNG  •  Ô 7: THÔI SỬ DỤNG)",
                accent_fg="#6D28D9", accent_bg="#EDE9FE"
            )
            r4 = 0
            for idx, (c_date, c_bptt) in enumerate(bptt_start_pairs, 1):
                if not c_date and not c_bptt:
                    continue
                if c_date:
                    _lbl(card4, f"[Ô 6.{idx}] Ngày BĐ sử dụng:", r4, 0, fg="#4C1D95")
                    wd = self._create_dyn_widget(card4, c_date, width=16)
                    wd.grid(row=r4, column=1, sticky="ew", pady=3)
                if c_bptt:
                    _lbl(card4, f"BPTT mới (GĐ {idx}):", r4, 2, fg="#4C1D95")
                    wb = self._create_dyn_widget(card4, c_bptt, width=22)
                    wb.grid(row=r4, column=3, sticky="ew", pady=3)
                r4 += 1

            if any(a or b for a, b in bptt_stop_pairs):
                sep = ttk.Separator(card4, orient=tk.HORIZONTAL)
                sep.grid(row=r4, column=0, columnspan=4, sticky="ew", pady=5)
                r4 += 1

            for idx, (c_date, c_bptt) in enumerate(bptt_stop_pairs, 1):
                if not c_date and not c_bptt:
                    continue
                if c_date:
                    _lbl(card4, f"[Ô 7.{idx}] Ngày thôi SD:", r4, 0, fg="#9D174D")
                    wd = self._create_dyn_widget(card4, c_date, width=16)
                    wd.grid(row=r4, column=1, sticky="ew", pady=3)
                if c_bptt:
                    _lbl(card4, f"BPTT thôi (GĐ {idx}):", r4, 2, fg="#9D174D")
                    wb = self._create_dyn_widget(card4, c_bptt, width=22)
                    wb.grid(row=r4, column=3, sticky="ew", pady=3)
                r4 += 1

        # ══════════════════════════════════════════════════════════════════════
        # CARD 5 (Optional Full-Width): CÁC CỘT DỮ LIỆU MỞ RỘNG KHÁC (NẾU CÓ)
        # ══════════════════════════════════════════════════════════════════════
        if remaining_defs:
            next_row = 2 if (has_group3 or has_group4) else 1
            card5 = _make_card(
                scroll_content, next_row, 0,
                "📌  THÔNG TIN MỞ RỘNG KHÁC TRONG FILE EXCEL",
                accent_fg="#0F766E", accent_bg="#CCFBF1",
                columnspan=2
            )
            for idx, cdef in enumerate(remaining_defs):
                r5 = idx // 2
                c5_lbl = (idx % 2) * 2
                c5_ent = c5_lbl + 1
                _lbl(card5, f"{cdef['title']} (Cột {cdef['col_idx']}):", r5, c5_lbl)
                w_rem = self._create_dyn_widget(card5, cdef, width=28)
                w_rem.grid(row=r5, column=c5_ent, sticky="ew", pady=4)

    def _fill_data(self, record):
        """Populate form fields safely when editing an existing record."""
        def safe_str(val):
            if val is None:
                return ""
            return str(val).strip()

        def set_entry(entry_widget, val):
            try:
                entry_widget.delete(0, tk.END)
                s = safe_str(val)
                if s:
                    entry_widget.insert(0, s)
            except Exception as e:
                print(f"Error setting entry: {e}")

        def set_combo(combo_widget, val):
            try:
                s = safe_str(val)
                if s:
                    combo_widget.set(s)
            except Exception as e:
                print(f"Error setting combo: {e}")

        set_entry(self.ent_name, record.get("ho_ten"))
        set_combo(self.cmb_quan_he, record.get("quan_he"))
        set_entry(self.ent_dob, record.get("ngay_sinh_str"))
        set_combo(self.cmb_gender, record.get("gioi_tinh"))
        set_entry(self.ent_cccd, record.get("cccd"))
        set_entry(self.ent_ngay_cap, record.get("ngay_cap_str"))
        set_entry(self.ent_addr, record.get("dia_chi"))
        set_combo(self.cmb_ap, record.get("ap"))
        set_combo(self.cmb_ghi_chu, record.get("ghi_chu"))
        set_entry(self.ent_sdt, record.get("sdt"))
        set_entry(self.ent_ghi_chu_khac, record.get("ghi_chu_khac"))
        set_entry(self.ent_ghi_chu_extra, record.get("ghi_chu_extra"))
        set_entry(self.ent_col_l, record.get("col_l"))

        col_vals = record.get("col_values", {})
        for key, ent_widget in self.dynamic_entries.items():
            val = col_vals.get(key, record.get(key, ""))
            set_entry(ent_widget, val)

    def _on_save(self):
        """Validate form data and write to Excel."""
        ho_ten = self.ent_name.get().strip()
        quan_he = self.cmb_quan_he.get().strip()
        dob = self.ent_dob.get().strip()
        gioi_tinh = self.cmb_gender.get().strip()
        cccd = self.ent_cccd.get().strip()
        ngay_cap = self.ent_ngay_cap.get().strip()
        dia_chi = self.ent_addr.get().strip()
        ap = self.cmb_ap.get().strip()
        ghi_chu = self.cmb_ghi_chu.get().strip()
        sdt = self.ent_sdt.get().strip()
        ghi_chu_khac = self.ent_ghi_chu_khac.get().strip()
        ghi_chu_extra = self.ent_ghi_chu_extra.get().strip()
        col_l = self.ent_col_l.get().strip()

        if not ho_ten:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng nhập Họ và tên nhân khẩu!", parent=self)
            self.ent_name.focus()
            return

        if not cccd:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng nhập Số CCCD/CMND!", parent=self)
            self.ent_cccd.focus()
            return

        if not dia_chi:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng nhập Địa chỉ cư trú!", parent=self)
            self.ent_addr.focus()
            return

        # Check duplicate CCCD
        for r in self.manager.records:
            if r["cccd"] == cccd:
                if self.record and r["row_idx"] == self.record["row_idx"]:
                    continue
                resp = messagebox.askyesno(
                    "Cảnh báo trùng CCCD",
                    f"Số CCCD {cccd} đã tồn tại ở nhân khẩu '{r['ho_ten']}' (Địa chỉ: {r['dia_chi']}).\n"
                    f"Bạn có chắc chắn muốn tiếp tục lưu?",
                    parent=self
                )
                if not resp:
                    return
                break

        dynamic_cols = {}
        for key, ent_widget in self.dynamic_entries.items():
            dynamic_cols[key] = ent_widget.get().strip()

        data_dict = {
            "ho_ten": ho_ten,
            "quan_he": quan_he,
            "ngay_sinh": dob,
            "gioi_tinh": gioi_tinh,
            "cccd": cccd,
            "ngay_cap": ngay_cap,
            "dia_chi": dia_chi,
            "ap": ap,
            "ghi_chu": ghi_chu,
            "sdt": sdt,
            "ghi_chu_khac": ghi_chu_khac,
            "ghi_chu_extra": ghi_chu_extra,
            "col_l": col_l,
            "dynamic_cols": dynamic_cols
        }

        try:
            if self.record:
                self.manager.update_record(self.record["row_idx"], data_dict)
                target_rec = next((r for r in self.manager.records if r["row_idx"] == self.record["row_idx"]), self.record)
            else:
                self.manager.add_record(data_dict)
                target_rec = next((r for r in self.manager.records if str(r.get("cccd", "")).strip() == cccd), None)

            # Đồng bộ Ô 2 (Chết) sang _phieu_thu_tin.json và cờ is_chet khi nhập Ngày chết / Ghi chú chết
            if target_rec is not None:
                try:
                    import datetime as _dt
                    import household_form_export as hfe
                    k_nc = self.manager.find_extra_col_key("Ngày chết")
                    k_gc = self.manager.find_extra_col_key("Ghi chú chết")
                    val_nc = str(dynamic_cols.get(k_nc, "") if k_nc else "").strip()
                    val_gc = str(dynamic_cols.get(k_gc, "") if k_gc else "").strip()
                    mkey = hfe.member_key(target_rec)
                    if val_nc or val_gc:
                        parsed_ym = hfe._parse_month_year(val_nc)
                        if parsed_ym:
                            yy, mm = parsed_ym
                        else:
                            today_d = _dt.date.today()
                            mm, yy = today_d.month, today_d.year
                        cur_marks = set(hfe.load_marks(self.manager.excel_path, mm, yy).get(mkey, set()))
                        cur_marks.add(2)
                        hfe.save_member_marks(self.manager.excel_path, mm, yy, mkey, cur_marks)
                        hfe.save_member_section_fields(
                            self.manager.excel_path, mm, yy, mkey,
                            {"ngay_chet": val_nc, "ghi_chu_chet": val_gc}
                        )
                    else:
                        # Nếu cả 2 cột đều rỗng, xóa chi tiết Ô 2 ở các tháng không còn giá trị nếu vừa xóa sạch
                        all_json = hfe._load_all_marks(self.manager.excel_path)
                        if isinstance(all_json, dict) and (k_nc or k_gc):
                            had_prev_nc = bool(str((self.record or {}).get("col_values", {}).get(k_nc, "")).strip()) if k_nc else False
                            had_prev_gc = bool(str((self.record or {}).get("col_values", {}).get(k_gc, "")).strip()) if k_gc else False
                            if had_prev_nc or had_prev_gc:
                                changed_json = False
                                for jk in list(all_json.keys()):
                                    if jk.endswith("_fields") and isinstance(all_json[jk], dict) and mkey in all_json[jk]:
                                        mf = all_json[jk][mkey]
                                        if isinstance(mf, dict) and ("ngay_chet" in mf or "ghi_chu_chet" in mf):
                                            mf.pop("ngay_chet", None)
                                            mf.pop("ghi_chu_chet", None)
                                            if not mf:
                                                all_json[jk].pop(mkey, None)
                                            changed_json = True
                                    elif not jk.endswith("_fields") and isinstance(all_json[jk], dict) and mkey in all_json[jk]:
                                        if isinstance(all_json[jk][mkey], list) and 2 in all_json[jk][mkey]:
                                            new_list = [x for x in all_json[jk][mkey] if x != 2]
                                            if new_list:
                                                all_json[jk][mkey] = new_list
                                            else:
                                                all_json[jk].pop(mkey, None)
                                            changed_json = True
                                if changed_json:
                                    import json as _json
                                    mp = hfe.marks_file_path(self.manager.excel_path)
                                    with open(mp, "w", encoding="utf-8") as _f:
                                        _json.dump(all_json, _f, ensure_ascii=False, indent=1)
                                    hfe._MARKS_JSON_CACHE["path"] = None
                                    hfe._MARKS_JSON_CACHE["mtime"] = None
                                    hfe._MARKS_JSON_CACHE["data"] = None
                    if hasattr(self.manager, "refresh_member_deceased_flag"):
                        self.manager.refresh_member_deceased_flag(target_rec)
                except Exception as _sync_e:
                    print(f"Deceased Ô 2 sync warning: {_sync_e}")

            if self.record:
                messagebox.showinfo("Thành công", "Đã cập nhật thông tin nhân khẩu vào file Excel gốc!", parent=self)
            else:
                messagebox.showinfo("Thành công", "Đã thêm nhân khẩu mới vào file Excel gốc!", parent=self)

            if self.on_success_callback:
                self.on_success_callback()

            self.destroy()

        except FileLockedError as e:
            messagebox.showerror("File Excel Đang Mở", str(e), parent=self)
        except Exception as e:
            messagebox.showerror("Lỗi Lưu Dữ Liệu", f"Không thể ghi dữ liệu vào Excel: {e}", parent=self)


class SummaryReportDialog(tk.Toplevel):
    """
    Dialog for displaying and exporting the summary population report.
    """
    def __init__(self, master, manager):
        super().__init__(master)
        self.manager = manager
        self.last_exported_path = None

        self.title("BẢNG TỔNG HỢP NHÂN KHẨU ẤP 1")
        self.resizable(True, True)
        self.grab_set()

        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        self._build_ui()
        self._load_data()
        center_and_fit_window(self, master, target_w=1180, target_h=580, maximize=True)

    def _build_ui(self):
        main_frame = ttk.Frame(self, padding=16)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Header Title
        lbl_title = ttk.Label(
            main_frame,
            text="BẢNG TỔNG HỢP NHÂN KHẨU ẤP 1",
            font=("Segoe UI", 14, "bold"),
            foreground="#0078D4"
        )
        lbl_title.pack(anchor="center", pady=(0, 4))

        lbl_sub = ttk.Label(
            main_frame,
            text="Số liệu thống kê trực tiếp từ file Excel gốc (Nhà trọ & Chết lấy trong cột Ghi chú, nếu không có hiển thị 0)",
            font=("Segoe UI", 9, "italic"),
            foreground="#666666"
        )
        lbl_sub.pack(anchor="center", pady=(0, 12))

        # Table Treeview
        cols = (
            "ap", "ts_ho", "ho_tt", "ho_tam", "ho_tro", "ho_kdp",
            "ts_nk", "nam", "nu", "nk_tt", "nk_tam", "nk_tro", "nk_kdp", "nk_chet"
        )

        table_frame = ttk.Frame(main_frame)
        table_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 12))

        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", height=8)

        # Configure Headings
        self.tree.heading("ap", text="Ấp")
        self.tree.heading("ts_ho", text="TS Hộ")
        self.tree.heading("ho_tt", text="Thường Trú Hộ")
        self.tree.heading("ho_tam", text="Tạm Trú Hộ")
        self.tree.heading("ho_tro", text="Nhà Trọ Hộ")
        self.tree.heading("ho_kdp", text="Không ĐP Hộ")

        self.tree.heading("ts_nk", text="TS Nhân Khẩu")
        self.tree.heading("nam", text="Nam")
        self.tree.heading("nu", text="Nữ")
        self.tree.heading("nk_tt", text="Thường Trú NK")
        self.tree.heading("nk_tam", text="Tạm Trú NK")
        self.tree.heading("nk_tro", text="Nhà Trọ NK")
        self.tree.heading("nk_kdp", text="Không ĐP NK")
        self.tree.heading("nk_chet", text="Chết")

        # Column widths
        self.tree.column("ap", width=110, anchor="center")
        self.tree.column("ts_ho", width=70, anchor="center")
        self.tree.column("ho_tt", width=105, anchor="center")
        self.tree.column("ho_tam", width=85, anchor="center")
        self.tree.column("ho_tro", width=85, anchor="center")
        self.tree.column("ho_kdp", width=100, anchor="center")

        self.tree.column("ts_nk", width=105, anchor="center")
        self.tree.column("nam", width=60, anchor="center")
        self.tree.column("nu", width=60, anchor="center")
        self.tree.column("nk_tt", width=105, anchor="center")
        self.tree.column("nk_tam", width=85, anchor="center")
        self.tree.column("nk_tro", width=85, anchor="center")
        self.tree.column("nk_kdp", width=100, anchor="center")
        self.tree.column("nk_chet", width=65, anchor="center")

        self.tree.tag_configure("tag_total", font=("Segoe UI", 10, "bold"), background="#E2E8F0")

        v_scroll = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        h_scroll = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        # Bottom Buttons
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(side=tk.BOTTOM, fill=tk.X, before=table_frame)

        btn_export = ttk.Button(btn_frame, text="📁 XUẤT FILE EXCEL (.XLSX)", command=self._on_export_excel, style="Save.TButton")
        btn_export.pack(side=tk.LEFT, padx=(0, 8))

        btn_open = ttk.Button(btn_frame, text="👁️ MỞ FILE EXCEL VỪA XUẤT", command=self._on_open_excel, style="File.TButton")
        btn_open.pack(side=tk.LEFT, padx=8)

        btn_close = ttk.Button(btn_frame, text="✖ Đóng", command=self.destroy, style="Cancel.TButton")
        btn_close.pack(side=tk.RIGHT)

    def _load_data(self):
        if not self.manager:
            return
        rows, tot_row = calculate_summary_data(self.manager.records)
        keys = ['ts_ho', 'ho_tt', 'ho_tam', 'ho_tro', 'ho_kdp', 'ts_nk', 'nam', 'nu', 'nk_tt', 'nk_tam', 'nk_tro', 'nk_kdp', 'nk_chet']

        for r in rows:
            vals = [r['ap']] + [r[k] for k in keys]
            self.tree.insert("", tk.END, values=vals)

        tot_vals = [tot_row['ap']] + [tot_row[k] for k in keys]
        self.tree.insert("", tk.END, values=tot_vals, tags=("tag_total",))

    def _on_export_excel(self):
        if not self.manager:
            return
        default_name = "BaoCao_TongHop_NhanHoKhau_Ap1.xlsx"
        
        save_path = filedialog.asksaveasfilename(
            parent=self,
            title="Lưu Báo Cáo Tổng Hợp Excel",
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
        )
        if save_path:
            try:
                export_summary_report_excel(self.manager.records, save_path)
                self.last_exported_path = save_path
                messagebox.showinfo("Xuất Báo Cáo Thành Công", f"Đã xuất báo cáo tổng hợp chuẩn Excel tại:\n{save_path}", parent=self)
            except Exception as e:
                messagebox.showerror("Lỗi Xuất File", f"Không thể tạo file báo cáo Excel: {e}", parent=self)

    def _on_open_excel(self):
        if self.last_exported_path and os.path.exists(self.last_exported_path):
            try:
                os.startfile(self.last_exported_path)
            except Exception as e:
                messagebox.showerror("Lỗi Mở File", f"Không thể mở file Excel: {e}", parent=self)
        else:
            confirm = messagebox.askyesno("Chưa xuất file", "Bạn chưa xuất báo cáo ra file Excel. Bạn có muốn chọn nơi lưu để xuất file ngay không?", parent=self)
            if confirm:
                self._on_export_excel()
                if self.last_exported_path and os.path.exists(self.last_exported_path):
                    try:
                        os.startfile(self.last_exported_path)
                    except Exception:
                        pass


EXPORT_COLUMNS_DEF = [
    ("stt", "STT (Số thứ tự)", True),
    ("ho_ten", "Họ và tên", True),
    ("quan_he", "Quan hệ với chủ hộ", True),
    ("ngay_sinh_str", "Ngày sinh (NS)", True),
    ("tuoi_str", "Tuổi", True),
    ("gioi_tinh", "Giới tính", True),
    ("cccd", "Số CCCD / CMND", True),
    ("ngay_cap_str", "Ngày cấp CCCD", True),
    ("dia_chi", "Nơi ĐK cư trú (Địa chỉ)", True),
    ("ap", "Tên ấp cũ", True),
    ("ghi_chu", "Loại cư trú", True),
    ("sdt", "Số điện thoại (SĐT)", True),
    ("col_l", "Nơi khám / BHYT", True),
    ("ghi_chu_khac", "Lý do / Ghi chú (Cột 13)", True),
    ("ghi_chu_extra", "Ghi chú bổ sung (Cột 14)", True),
]

class ExportConfigDialog(tk.Toplevel):
    """
    Unified dialog allowing users to customize title, organization headers,
    date (editable), signer title (Trưởng ấp) and name, page orientation, and columns selection.
    Provides direct action buttons to export to either Excel (.xlsx) or PDF (.pdf).
    """
    def __init__(self, master, default_title="DANH SÁCH NHÂN KHẨU", 
                 default_org1="UBND XÃ PHÚ HÒA ĐÔNG", default_org2="BAN NHÂN DÂN ẤP 1",
                 default_date=None, default_signer_title="TRƯỞNG ẤP", default_signer_name="",
                 default_orientation="portrait",
                 column_defs=None, current_selected_keys=None, 
                 on_export_callback=None, on_export_excel_callback=None, on_export_pdf_callback=None, 
                 on_save_callback=None):
        super().__init__(master)
        self.master = master
        self.default_title = default_title
        self.default_org1 = default_org1
        self.default_org2 = default_org2
        
        if default_date is None:
            now = datetime.datetime.now()
            self.default_date = f"Phú Hòa Đông, ngày {now.day:02d} tháng {now.month:02d} năm {now.year}"
        else:
            self.default_date = default_date

        self.default_signer_title = default_signer_title or "TRƯỞNG ẤP"
        self.default_signer_name = default_signer_name or ""
        self.default_orientation = default_orientation or "portrait"

        self.column_defs = column_defs or EXPORT_COLUMNS_DEF
        
        # Callbacks
        self.on_export_excel_callback = on_export_excel_callback or on_export_callback
        self.on_export_pdf_callback = on_export_pdf_callback or on_export_callback
        self.on_save_callback = on_save_callback

        self.title("TÙY CHỈNH XUẤT FILE (EXCEL / PDF)")
        self.resizable(True, True)
        self.grab_set()
        self.transient(master)

        self.vars = {}
        curr_keys = set(current_selected_keys) if current_selected_keys is not None else set([col[0] for col in self.column_defs])

        self._build_ui(curr_keys)
        center_and_fit_window(self, master, target_w=980, target_h=680)

    def _build_ui(self, curr_keys):
        main_frame = ttk.Frame(self, padding=14)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # ── Top Header Row (Title + Immediate Export Buttons) ──
        top_hdr = ttk.Frame(main_frame)
        top_hdr.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        lbl_title = ttk.Label(
            top_hdr,
            text="CẤU HÌNH VĂN BẢN XUẤT FILE (EXCEL / PDF)",
            font=("Segoe UI", 11, "bold"),
            foreground="#0078D4"
        )
        lbl_title.pack(side=tk.LEFT, anchor="w")

        top_btns = ttk.Frame(top_hdr)
        top_btns.pack(side=tk.RIGHT)

        ttk.Button(
            top_btns,
            text="📊 XUẤT FILE EXCEL NGAY",
            command=self._on_export_excel,
            style="Add.TButton"
        ).pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(
            top_btns,
            text="📄 XUẤT FILE PDF",
            command=self._on_export_pdf,
            style="Delete.TButton"
        ).pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(
            top_btns,
            text="✖ Hủy bỏ",
            command=self.destroy,
            style="Cancel.TButton"
        ).pack(side=tk.LEFT)

        # ── Fixed Bottom Action Buttons Bar (Packed with side=BOTTOM BEFORE middle content so it is NEVER pushed off-screen) ──
        bottom_wrapper = ttk.Frame(main_frame)
        bottom_wrapper.pack(side=tk.BOTTOM, fill=tk.X, pady=(6, 0))

        ttk.Separator(bottom_wrapper, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 8))

        btn_frame = tk.Frame(bottom_wrapper, bg="#E2E8F0", padx=12, pady=8, highlightbackground="#94A3B8", highlightthickness=1)
        btn_frame.pack(fill=tk.X)

        btn_export_excel = ttk.Button(
            btn_frame,
            text="📊 XUẤT FILE EXCEL NGAY (.XLSX)",
            command=self._on_export_excel,
            style="Add.TButton"
        )
        btn_export_excel.pack(side=tk.LEFT, padx=(0, 10))

        btn_export_pdf = ttk.Button(
            btn_frame,
            text="📄 XUẤT FILE PDF NGAY (.PDF)",
            command=self._on_export_pdf,
            style="Delete.TButton"
        )
        btn_export_pdf.pack(side=tk.LEFT, padx=(0, 10))

        self.lbl_sel_col_count = tk.Label(
            btn_frame,
            text="",
            font=("Segoe UI", 9, "bold"),
            bg="#E2E8F0",
            fg="#0369A1"
        )
        self.lbl_sel_col_count.pack(side=tk.LEFT, padx=8)

        btn_cancel = ttk.Button(
            btn_frame,
            text="✖ Hủy bỏ",
            command=self.destroy,
            style="Cancel.TButton"
        )
        btn_cancel.pack(side=tk.RIGHT)

        # 1. Title section
        ttk.Label(
            main_frame,
            text="Tiêu đề danh sách (chỉnh sửa tùy ý theo nhu cầu):",
            font=("Segoe UI", 9, "bold")
        ).pack(anchor="w", pady=(0, 2))

        self.ent_title = ttk.Entry(main_frame, font=("Segoe UI", 10))
        self.ent_title.pack(fill=tk.X, pady=(0, 6))
        self.ent_title.insert(0, self.default_title)
        self.ent_title.select_range(0, tk.END)
        self.ent_title.focus()

        # 2. Side-by-Side: Đơn vị ban hành (trái) & Ngày tháng / Ký tên (phải)
        mid_frame = ttk.Frame(main_frame)
        mid_frame.pack(fill=tk.X, pady=(0, 6))

        # Left: Đơn vị ban hành (Góc trái trên)
        org_group = ttk.LabelFrame(mid_frame, text=" 🏛️ Đơn vị ban hành (Góc trái trên) ", padding=8)
        org_group.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 4))

        ttk.Label(org_group, text="Cấp xã / phường (Dòng 1):", font=("Segoe UI", 8, "bold")).grid(row=0, column=0, sticky="w", pady=2)
        self.ent_org1 = ttk.Entry(org_group, font=("Segoe UI", 9))
        self.ent_org1.grid(row=0, column=1, sticky="ew", padx=(6, 0), pady=2)
        self.ent_org1.insert(0, self.default_org1)

        ttk.Label(org_group, text="Ấp / Khu phố (Dòng 2):", font=("Segoe UI", 8, "bold")).grid(row=1, column=0, sticky="w", pady=2)
        self.ent_org2 = ttk.Entry(org_group, font=("Segoe UI", 9))
        self.ent_org2.grid(row=1, column=1, sticky="ew", padx=(6, 0), pady=2)
        self.ent_org2.insert(0, self.default_org2)
        org_group.columnconfigure(1, weight=1)

        # Right: Ngày tháng & Ký tên (Góc phải dưới)
        sig_group = ttk.LabelFrame(mid_frame, text=" ✍️ Ngày tháng & Ký tên (Góc phải dưới) ", padding=8)
        sig_group.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(4, 0))

        ttk.Label(sig_group, text="Địa điểm, ngày tháng:", font=("Segoe UI", 8, "bold")).grid(row=0, column=0, sticky="w", pady=2)
        self.ent_date = ttk.Entry(sig_group, font=("Segoe UI", 9))
        self.ent_date.grid(row=0, column=1, sticky="ew", padx=(6, 0), pady=2)
        self.ent_date.insert(0, self.default_date)

        ttk.Label(sig_group, text="Chức danh ký tên:", font=("Segoe UI", 8, "bold")).grid(row=1, column=0, sticky="w", pady=2)
        self.ent_signer_title = ttk.Entry(sig_group, font=("Segoe UI", 9))
        self.ent_signer_title.grid(row=1, column=1, sticky="ew", padx=(6, 0), pady=2)
        self.ent_signer_title.insert(0, self.default_signer_title)

        ttk.Label(sig_group, text="Họ tên người ký (tùy chọn):", font=("Segoe UI", 8)).grid(row=2, column=0, sticky="w", pady=2)
        self.ent_signer_name = ttk.Entry(sig_group, font=("Segoe UI", 9))
        self.ent_signer_name.grid(row=2, column=1, sticky="ew", padx=(6, 0), pady=2)
        self.ent_signer_name.insert(0, self.default_signer_name)
        sig_group.columnconfigure(1, weight=1)

        # 3. Orientation for PDF (Compact row)
        orient_frame = ttk.Frame(main_frame)
        orient_frame.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(orient_frame, text="Định dạng khi in/xuất PDF:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 10))
        self.var_orientation = tk.StringVar(value=self.default_orientation)
        rb_portrait = ttk.Radiobutton(orient_frame, text="📄 A4 Khổ Dọc (Chuẩn)", variable=self.var_orientation, value="portrait")
        rb_portrait.pack(side=tk.LEFT, padx=(0, 15))
        rb_landscape = ttk.Radiobutton(orient_frame, text="📃 A4 Khổ Ngang (Rộng)", variable=self.var_orientation, value="landscape")
        rb_landscape.pack(side=tk.LEFT)

        # 4. Columns Selection Header
        col_hdr_frame = ttk.Frame(main_frame)
        col_hdr_frame.pack(fill=tk.X, pady=(0, 4))

        ttk.Label(col_hdr_frame, text="Danh sách cột dữ liệu xuất ra:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)

        btn_select_all = ttk.Button(col_hdr_frame, text="✅ Chọn tất cả", command=self._select_all, style="Refresh.TButton")
        btn_select_all.pack(side=tk.RIGHT, padx=2)

        btn_select_basic = ttk.Button(col_hdr_frame, text="⭐ Cột cơ bản (1-14)", command=self._select_basic, style="Refresh.TButton")
        btn_select_basic.pack(side=tk.RIGHT, padx=2)

        btn_deselect_all = ttk.Button(col_hdr_frame, text="❌ Bỏ chọn", command=self._deselect_all, style="Refresh.TButton")
        btn_deselect_all.pack(side=tk.RIGHT, padx=2)

        # 5. Scrollable 3-Column Checkboxes Area
        chk_outer = tk.Frame(main_frame, bd=1, relief="solid", highlightbackground="#CBD5E1", highlightthickness=1)
        chk_outer.pack(fill=tk.BOTH, expand=True, pady=(0, 2))

        canvas = tk.Canvas(chk_outer, borderwidth=0, highlightthickness=0)
        v_scroll = ttk.Scrollbar(chk_outer, orient=tk.VERTICAL, command=canvas.yview)
        chk_frame = ttk.Frame(canvas, padding=(8, 6))

        chk_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas_win = canvas.create_window((0, 0), window=chk_frame, anchor="nw")

        def _on_canvas_configure(event):
            canvas.itemconfig(canvas_win, width=event.width)

        canvas.bind("<Configure>", _on_canvas_configure)
        canvas.configure(yscrollcommand=v_scroll.set)

        def _on_mousewheel(event):
            try:
                if canvas.winfo_exists():
                    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass

        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        self.bind("<Destroy>", lambda e: canvas.unbind_all("<MouseWheel>") if e.widget is self else None, add="+")

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        num_cols_grid = 3
        for c_i in range(num_cols_grid):
            chk_frame.columnconfigure(c_i, weight=1, uniform="chk_col")

        per_col = (len(self.column_defs) + num_cols_grid - 1) // num_cols_grid
        for idx, (key, label, default_st) in enumerate(self.column_defs):
            col_pos = min(num_cols_grid - 1, idx // max(1, per_col))
            row_pos = idx - col_pos * max(1, per_col)
            var = tk.BooleanVar(value=(key in curr_keys))
            self.vars[key] = var
            chk = ttk.Checkbutton(chk_frame, text=label, variable=var, command=self._update_sel_col_count)
            chk.grid(row=row_pos, column=col_pos, sticky="w", padx=6, pady=2)

        self._update_sel_col_count()

    def _update_sel_col_count(self):
        if hasattr(self, "lbl_sel_col_count"):
            cnt = sum(1 for v in self.vars.values() if v.get())
            tot = len(self.vars)
            self.lbl_sel_col_count.config(text=f"✔ Đang chọn: {cnt} / {tot} cột")

    def _select_all(self):
        for var in self.vars.values():
            var.set(True)
        self._update_sel_col_count()

    def _select_basic(self):
        basic_keys = {f"col_{i}" for i in range(1, 15)} | {
            "stt", "ho_ten", "quan_he", "ngay_sinh_str", "tuoi_str",
            "gioi_tinh", "cccd", "ngay_cap_str", "dia_chi", "ap",
            "ghi_chu", "sdt", "col_l", "ghi_chu_khac", "ghi_chu_extra"
        }
        for key, var in self.vars.items():
            var.set(key in basic_keys)
        self._update_sel_col_count()

    def _deselect_all(self):
        for var in self.vars.values():
            var.set(False)
        self._update_sel_col_count()

    def get_selected_keys(self):
        return [key for key, var in self.vars.items() if var.get()]

    def _get_common_values(self):
        selected_keys = self.get_selected_keys()
        title = self.ent_title.get().strip() or "DANH SÁCH NHÂN KHẨU"
        org1 = self.ent_org1.get().strip() or "UBND XÃ PHÚ HÒA ĐÔNG"
        org2 = self.ent_org2.get().strip() or "BAN NHÂN DÂN ẤP 1"
        date_text = self.ent_date.get().strip() or ""
        signer_title = self.ent_signer_title.get().strip() or "TRƯỞNG ẤP"
        signer_name = self.ent_signer_name.get().strip() or ""
        orientation = self.var_orientation.get()
        return {
            "selected_keys": selected_keys,
            "title": title,
            "org1": org1,
            "org2": org2,
            "date_text": date_text,
            "signer_title": signer_title,
            "signer_name": signer_name,
            "orientation": orientation
        }

    def _call_callback_safe(self, callback, **kwargs):
        if not callback:
            return
        import inspect
        sig = inspect.signature(callback)
        has_var_kw = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values())
        if has_var_kw:
            callback(**kwargs)
        else:
            filtered = {k: v for k, v in kwargs.items() if k in sig.parameters}
            callback(**filtered)

    def _on_export_excel(self):
        data = self._get_common_values()
        if not data["selected_keys"]:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn ít nhất 1 cột dữ liệu để xuất Excel!", parent=self)
            return
        if self.on_save_callback:
            self.on_save_callback(data["selected_keys"])
        self.destroy()
        self._call_callback_safe(
            self.on_export_excel_callback,
            title=data["title"],
            org1=data["org1"],
            org2=data["org2"],
            date_text=data["date_text"],
            signer_title=data["signer_title"],
            signer_name=data["signer_name"],
            selected_keys=data["selected_keys"],
            orientation=data["orientation"]
        )

    def _on_export_pdf(self):
        data = self._get_common_values()
        if not data["selected_keys"]:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn ít nhất 1 cột dữ liệu để xuất PDF!", parent=self)
            return
        if self.on_save_callback:
            self.on_save_callback(data["selected_keys"])
        self.destroy()
        self._call_callback_safe(
            self.on_export_pdf_callback,
            title=data["title"],
            org1=data["org1"],
            org2=data["org2"],
            orientation=data["orientation"],
            date_text=data["date_text"],
            signer_title=data["signer_title"],
            signer_name=data["signer_name"],
            selected_keys=data["selected_keys"]
        )

ExportExcelDialog = ExportConfigDialog
ExportColumnDialog = ExportConfigDialog
ExportPdfDialog = ExportConfigDialog


class SelectedCitizensDialog(tk.Toplevel):
    """
    Dedicated Dialog displaying all citizens currently checked/selected for export.
    Allows reviewing the full list, removing specific individuals, and directly exporting to Excel or PDF.
    """
    def __init__(self, master, manager, selected_records, on_remove_callback=None, on_clear_callback=None, on_export_excel_callback=None, on_export_pdf_callback=None, on_filter_main_callback=None):
        super().__init__(master)
        self.master = master
        self.manager = manager
        self.records = list(selected_records)
        self.on_remove_callback = on_remove_callback
        self.on_clear_callback = on_clear_callback
        self.on_export_excel_callback = on_export_excel_callback
        self.on_export_pdf_callback = on_export_pdf_callback
        self.on_filter_main_callback = on_filter_main_callback

        self.title(f"DANH SÁCH NHÂN KHẨU ĐÃ CHỌN ĐỂ XUẤT ({len(self.records)} nhân khẩu)")
        self.resizable(True, True)
        self.grab_set()
        self.transient(master)

        self._build_ui()
        self._load_data()

        center_and_fit_window(self, master, target_w=1120, target_h=620, maximize=True)

    def _build_ui(self):
        main_frame = ttk.Frame(self, padding=12)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Header Info Banner
        hdr_frame = ttk.Frame(main_frame)
        hdr_frame.pack(fill=tk.X, pady=(0, 6))

        lbl_title = ttk.Label(
            hdr_frame,
            text="DANH SÁCH NHÂN KHẨU ĐÃ CHỌN ĐỂ XUẤT",
            font=("Segoe UI", 12, "bold"),
            foreground="#0078D4"
        )
        lbl_title.pack(anchor="w")

        self.lbl_subtitle = ttk.Label(
            hdr_frame,
            text="Kiểm tra lại danh sách nhân khẩu đã chọn trước khi xuất file. Bạn có thể chọn dòng và bấm 'Bỏ chọn dòng này' để bớt người không cần xuất.",
            font=("Segoe UI", 9),
            foreground="#64748B"
        )
        self.lbl_subtitle.pack(anchor="w", pady=(2, 0))

        # Data Table Frame
        table_frame = ttk.Frame(main_frame)
        table_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 6))

        cols = ("stt", "ho_ten", "quan_he", "ngay_sinh", "tuoi", "gioi_tinh", "cccd", "ngay_cap", "dia_chi", "ap", "ghi_chu", "sdt", "ghi_chu_khac")
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", selectmode="browse")

        self.tree.heading("stt", text="STT")
        self.tree.heading("ho_ten", text="HỌ VÀ TÊN")
        self.tree.heading("quan_he", text="QUAN HỆ")
        self.tree.heading("ngay_sinh", text="NGÀY SINH (NS)")
        self.tree.heading("tuoi", text="TUỔI")
        self.tree.heading("gioi_tinh", text="GT")
        self.tree.heading("cccd", text="CCCD")
        self.tree.heading("ngay_cap", text="NGÀY CẤP")
        self.tree.heading("dia_chi", text="NƠI ĐK CƯ TRÚ (ĐỊA CHỈ)")
        self.tree.heading("ap", text="ẤP CŨ")
        self.tree.heading("ghi_chu", text="CƯ TRÚ")
        self.tree.heading("sdt", text="SĐT")
        self.tree.heading("ghi_chu_khac", text="GHI CHÚ")

        self.tree.column("stt", width=45, anchor="center")
        self.tree.column("ho_ten", width=170, anchor="w")
        self.tree.column("quan_he", width=85, anchor="center")
        self.tree.column("ngay_sinh", width=95, anchor="center")
        self.tree.column("tuoi", width=50, anchor="center")
        self.tree.column("gioi_tinh", width=55, anchor="center")
        self.tree.column("cccd", width=115, anchor="center")
        self.tree.column("ngay_cap", width=90, anchor="center")
        self.tree.column("dia_chi", width=230, anchor="w")
        self.tree.column("ap", width=95, anchor="w")
        self.tree.column("ghi_chu", width=90, anchor="center")
        self.tree.column("sdt", width=100, anchor="center")
        self.tree.column("ghi_chu_khac", width=130, anchor="w")

        self.tree.tag_configure("tag_chet", background="#FFE4E6", foreground="#B91C1C", font=("Segoe UI", 10, "bold"))

        v_scroll = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        h_scroll = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        # Summary line
        self.lbl_summary = ttk.Label(
            main_frame,
            text="",
            font=("Segoe UI", 10, "bold"),
            foreground="#0D9488"
        )
        self.lbl_summary.pack(anchor="w", pady=(0, 6))

        # Bottom Buttons
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(side=tk.BOTTOM, fill=tk.X, before=table_frame)

        # Left: Export buttons
        btn_export_excel = ttk.Button(
            btn_frame,
            text="📊 XUẤT EXCEL NGAY",
            command=self._on_export_excel,
            style="Add.TButton"
        )
        btn_export_excel.pack(side=tk.LEFT, padx=(0, 6))

        btn_export_pdf = ttk.Button(
            btn_frame,
            text="📄 XUẤT PDF NGAY",
            command=self._on_export_pdf,
            style="Delete.TButton"
        )
        btn_export_pdf.pack(side=tk.LEFT, padx=(0, 10))

        # Middle: Remove / Clear actions
        btn_remove = ttk.Button(
            btn_frame,
            text="🗑 BỎ CHỌN DÒNG NÀY",
            command=self._on_remove_selected,
            style="Refresh.TButton"
        )
        btn_remove.pack(side=tk.LEFT, padx=(0, 6))

        btn_clear = ttk.Button(
            btn_frame,
            text="🧹 BỎ CHỌN TẤT CẢ",
            command=self._on_clear_all,
            style="Refresh.TButton"
        )
        btn_clear.pack(side=tk.LEFT, padx=(0, 6))

        if self.on_filter_main_callback:
            btn_filter_main = ttk.Button(
                btn_frame,
                text="👁️ Lọc trên bảng chính",
                command=self._on_filter_main,
                style="ActiveFilter.TButton"
            )
            btn_filter_main.pack(side=tk.LEFT)

        # Right: Close button
        btn_close = ttk.Button(
            btn_frame,
            text="✖ Đóng",
            command=self.destroy,
            style="Cancel.TButton"
        )
        btn_close.pack(side=tk.RIGHT)

    def _load_data(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        for idx, r in enumerate(self.records, 1):
            tags = ("tag_chet",) if r.get("is_chet") else ()
            vals = (
                idx,
                r.get("ho_ten", ""),
                r.get("quan_he", ""),
                r.get("ngay_sinh_str", ""),
                r.get("tuoi_str", ""),
                r.get("gioi_tinh", ""),
                r.get("cccd", ""),
                r.get("ngay_cap_str", ""),
                r.get("dia_chi", ""),
                r.get("ap", ""),
                r.get("ghi_chu", ""),
                r.get("sdt", ""),
                r.get("ghi_chu_khac", "")
            )
            self.tree.insert("", tk.END, iid=str(r["row_idx"]), values=vals, tags=tags)

        self._update_stats_display()

    def _update_stats_display(self):
        total = len(self.records)
        nam = sum(1 for r in self.records if str(r.get("gioi_tinh", "")).strip().lower() == "nam")
        nu = sum(1 for r in self.records if str(r.get("gioi_tinh", "")).strip().lower() in ("nữ", "nu"))
        
        dia_chi_set = set(str(r.get("dia_chi", "")).strip().upper() for r in self.records if r.get("dia_chi"))
        ho_count = len(dia_chi_set)

        self.lbl_summary.config(
            text=f"📊 Tổng số đã chọn: {total} nhân khẩu (Nam: {nam} | Nữ: {nu})  •  Số hộ liên quan: {ho_count} hộ"
        )
        self.title(f"DANH SÁCH NHÂN KHẨU ĐÃ CHỌN ĐỂ XUẤT ({total} nhân khẩu)")

    def _on_remove_selected(self):
        selected_items = self.tree.selection()
        if not selected_items:
            messagebox.showwarning("Chưa chọn dòng", "Vui lòng bấm chọn một dòng nhân khẩu trong bảng để bỏ chọn!", parent=self)
            return

        item_id = selected_items[0]
        row_idx = int(item_id)

        self.records = [r for r in self.records if r["row_idx"] != row_idx]
        self.tree.delete(item_id)

        if self.on_remove_callback:
            self.on_remove_callback(row_idx)

        # Refresh STT numbering in table
        for idx, item in enumerate(self.tree.get_children(), 1):
            curr_vals = list(self.tree.item(item, "values"))
            curr_vals[0] = idx
            self.tree.item(item, values=curr_vals)

        self._update_stats_display()

        if not self.records:
            messagebox.showinfo("Thông báo", "Bạn đã bỏ chọn toàn bộ nhân khẩu trong danh sách!", parent=self)
            self.destroy()

    def _on_clear_all(self):
        confirm = messagebox.askyesno("Xác nhận", "Bạn có chắc chắn muốn bỏ chọn toàn bộ nhân khẩu trong danh sách không?", parent=self)
        if confirm:
            if self.on_clear_callback:
                self.on_clear_callback()
            self.destroy()

    def _on_filter_main(self):
        if self.on_filter_main_callback:
            self.on_filter_main_callback()
        self.destroy()

    def _on_export_excel(self):
        if not self.records:
            messagebox.showwarning("Cảnh báo", "Không có nhân khẩu nào trong danh sách để xuất!", parent=self)
            return
        if self.on_export_excel_callback:
            self.on_export_excel_callback(self.records)

    def _on_export_pdf(self):
        if not self.records:
            messagebox.showwarning("Cảnh báo", "Không có nhân khẩu nào trong danh sách để xuất!", parent=self)
            return
        if self.on_export_pdf_callback:
            self.on_export_pdf_callback(self.records)





