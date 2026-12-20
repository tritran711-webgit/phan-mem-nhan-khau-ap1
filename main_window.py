import os
import sys
import datetime
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import ctypes

from config import get_last_excel_path, set_last_excel_path, get_resource_path, load_config, save_config
from excel_handler import ExcelPopulationManager, FileLockedError
from ui_components import StatCard, bind_date_auto_slash
from household_panel import HouseholdPanel, HouseholdDialog
from dialogs import CitizenDialog, SummaryReportDialog, ExportColumnDialog, ExportExcelDialog, SelectedCitizensDialog, ExportPdfDialog, ExportConfigDialog, EXPORT_COLUMNS_DEF

# Enable High DPI Awareness & Custom Taskbar Icon Grouping on Windows 11
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass
try:
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("PhuHoaDong.PhanMemNhanKhau.Ap1")
except Exception:
    pass

def parse_dob(dob_val, dob_str=""):
    """Parse date of birth from datetime, date object, or string into a datetime.date object."""
    if isinstance(dob_val, datetime.datetime):
        return dob_val.date()
    if isinstance(dob_val, datetime.date):
        return dob_val
    s = str(dob_str or dob_val or "").strip()
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    m = re.search(r'\b(19\d\d|20\d\d)\b', s)
    if m:
        try:
            return datetime.date(int(m.group(1)), 1, 1)
        except Exception:
            pass
    return None

def calculate_age(dob_date):
    """Calculate integer age from birthdate."""
    if not dob_date:
        return None
    today = datetime.date.today()
    age = today.year - dob_date.year - ((today.month, today.day) < (dob_date.month, dob_date.day))
    return max(0, age)

def parse_user_date_input(date_str):
    """Parse user date input string (DD/MM/YYYY or YYYY-MM-DD) into a datetime.date object."""
    if not date_str or not str(date_str).strip():
        return None
    s = str(date_str).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None

class MainWindow(tk.Tk):
    """
    Main Application Window for Windows 11 Population Management Software.
    Updated: Column header for Hamlet renamed to TÊN ẤP CŨ.
    """
    def __init__(self):
        super().__init__()

        self.title("PHẦN MỀM QUẢN LÝ NHÂN KHẨU ẤP 1 - PHÚ HÒA ĐÔNG")
        self.geometry("1350x820")
        try:
            self.state("zoomed")
        except Exception:
            pass
        self.minsize(1024, 700)
        self._header_logo_photo = None
        self._icon_photos = []
        self._setup_window_icon()

        self.manager = None
        self.current_filtered_records = []
        self.selected_record = None
        self.household_dialog = None
        self.selected_export_row_indices = set()
        self.filter_only_selected = False
        self._filter_after_id = None
        self._tree_render_job = None
        self._cloud_session = None
        self._cloud_vault_pass = ""
        self._cloud_email = load_config().get("last_cloud_email", "")
        self._auto_cloud_push_enabled = True
        self._suppress_auto_cloud_push = False
        self._auto_push_running = False
        self._auto_push_pending = False
        self._last_cloud_extras = {}
        self._desktop_dirty_cloud = False

        self._setup_style()
        self._build_ui()
        self._load_initial_file()
        self._restore_cloud_session_bg()

    def _setup_window_icon(self):
        """Apply circular emblem icon to main window, taskbar, and child Toplevel dialogs."""
        ico_path = get_resource_path("logo_ap1.ico")
        png_path = get_resource_path("logo_ap1.png")
        applied_ico = False
        if os.path.exists(ico_path):
            try:
                self.iconbitmap(default=ico_path)
                applied_ico = True
            except Exception:
                pass
        if not applied_ico and os.path.exists(png_path):
            try:
                from PIL import Image, ImageTk
                src_img = Image.open(png_path)
                self._icon_photos = [
                    ImageTk.PhotoImage(src_img.resize((sz, sz), Image.Resampling.LANCZOS))
                    for sz in (256, 64, 32, 16)
                ]
                self.iconphoto(True, *self._icon_photos)
            except Exception:
                pass

    def _setup_style(self):
        """Set up clean modern styling for Tkinter widgets."""
        self.style = ttk.Style()
        try:
            self.style.theme_use("clam")
        except Exception:
            pass

        font_main = ("Segoe UI", 10)
        font_bold = ("Segoe UI", 10, "bold")

        self.style.configure(".", font=font_main)
        self.style.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"), foreground="#0078D4")
        self.style.configure("Treeview.Heading", font=font_bold, background="#F8FAFC", foreground="#1E293B")
        self.style.configure("Treeview", font=font_main, rowheight=27)
        self.style.map("Treeview", background=[("selected", "#0284C7")], foreground=[("selected", "white")])

        # Style dropdown popup listboxes for crisp bold 3D look
        self.option_add("*TCombobox*Listbox.font", ("Segoe UI", 10, "bold"))
        self.option_add("*TCombobox*Listbox.background", "#FFFFFF")
        self.option_add("*TCombobox*Listbox.foreground", "#0F172A")
        self.option_add("*TCombobox*Listbox.selectBackground", "#0284C7")
        self.option_add("*TCombobox*Listbox.selectForeground", "#FFFFFF")

        # 3D Vibrant Combobox Styles for Filter Bar
        for style_name, fg_col, btn_bg, border_col in [
            ("Ap3D.TCombobox", "#065F46", "#A7F3D0", "#34D399"),
            ("Res3D.TCombobox", "#5B21B6", "#DDD6FE", "#A78BFA"),
            ("Gender3D.TCombobox", "#92400E", "#FDE68A", "#FBBF24"),
            ("Age3D.TCombobox", "#075985", "#BAE6FD", "#38BDF8"),
            ("Ctv3D.TCombobox", "#0F766E", "#99F6E4", "#2DD4BF"),
        ]:
            self.style.configure(
                style_name,
                font=("Segoe UI", 10, "bold"),
                padding=(6, 3),
                relief="raised",
                borderwidth=2,
                bordercolor=border_col,
                lightcolor="#FFFFFF",
                darkcolor=border_col,
                arrowsize=14
            )
            self.style.map(
                style_name,
                fieldbackground=[("readonly", "#FFFFFF"), ("active", "#FFFFFF")],
                selectbackground=[("readonly", "#FFFFFF")],
                selectforeground=[("readonly", fg_col)],
                foreground=[("readonly", fg_col), ("active", fg_col)],
                background=[("readonly", btn_bg), ("active", btn_bg)]
            )

        # Modern Soft Pastel Button Styles
        # 1. Choose File Button (Pastel Lavender/Purple)
        self.style.configure(
            "File.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#EDE9FE",
            foreground="#6D28D9",
            bordercolor="#C4B5FD",
            lightcolor="#EDE9FE",
            darkcolor="#C4B5FD",
            padding=(10, 5)
        )
        self.style.map("File.TButton",
            background=[("active", "#DDD6FE"), ("pressed", "#C4B5FD")],
            foreground=[("active", "#5B21B6"), ("pressed", "#4C1D95")]
        )

        # 2. Refresh Button (Soft Slate)
        self.style.configure(
            "Refresh.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#F1F5F9",
            foreground="#334155",
            bordercolor="#CBD5E1",
            lightcolor="#F1F5F9",
            darkcolor="#CBD5E1",
            padding=(10, 5)
        )
        self.style.map("Refresh.TButton",
            background=[("active", "#E2E8F0"), ("pressed", "#CBD5E1")],
            foreground=[("active", "#1E293B"), ("pressed", "#0F172A")]
        )

        # 2a. Cloud Sync Button (Soft Royal Blue)
        self.style.configure(
            "Cloud.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#EFF6FF",
            foreground="#1D4ED8",
            bordercolor="#93C5FD",
            lightcolor="#EFF6FF",
            darkcolor="#93C5FD",
            padding=(10, 5)
        )
        self.style.map("Cloud.TButton",
            background=[("active", "#DBEAFE"), ("pressed", "#BFDBFE")],
            foreground=[("active", "#1E40AF"), ("pressed", "#1E3A8A")]
        )

        # 2b. Active Filter Button (Soft Sky Blue)
        self.style.configure(
            "ActiveFilter.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#E0F2FE",
            foreground="#0369A1",
            bordercolor="#38BDF8",
            lightcolor="#E0F2FE",
            darkcolor="#38BDF8",
            padding=(8, 4)
        )
        self.style.map("ActiveFilter.TButton",
            background=[("active", "#BAE6FD"), ("pressed", "#7DD3FC")],
            foreground=[("active", "#0284C7"), ("pressed", "#0369A1")]
        )

        # 3. Add Citizen Button (Soft Pastel Mint Green)
        self.style.configure(
            "Add.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#E6F4EA",
            foreground="#137333",
            bordercolor="#A8DAB5",
            lightcolor="#E6F4EA",
            darkcolor="#A8DAB5",
            padding=(10, 5)
        )
        self.style.map("Add.TButton",
            background=[("active", "#CEEAD6"), ("pressed", "#A8DAB5")],
            foreground=[("active", "#0D652D"), ("pressed", "#0B5124")]
        )

        # 4. Edit Citizen Button (Soft Pastel Sky Blue)
        self.style.configure(
            "Edit.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#E8F0FE",
            foreground="#1A73E8",
            bordercolor="#AECBFA",
            lightcolor="#E8F0FE",
            darkcolor="#AECBFA",
            padding=(10, 5)
        )
        self.style.map("Edit.TButton",
            background=[("active", "#D2E3FC"), ("pressed", "#AECBFA")],
            foreground=[("active", "#174EA6"), ("pressed", "#185ABC")]
        )

        # 5. Delete Citizen Button (Soft Pastel Soft Coral Red)
        self.style.configure(
            "Delete.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#FCE8E6",
            foreground="#C5221F",
            bordercolor="#F28B82",
            lightcolor="#FCE8E6",
            darkcolor="#F28B82",
            padding=(10, 5)
        )
        self.style.map("Delete.TButton",
            background=[("active", "#FAD2CF"), ("pressed", "#F28B82")],
            foreground=[("active", "#A50E0E"), ("pressed", "#8C1D18")]
        )

        # 6. Dialog Save Button (Pastel Mint Green)
        self.style.configure(
            "Save.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#DCFCE7",
            foreground="#15803D",
            bordercolor="#86EFAC",
            lightcolor="#DCFCE7",
            darkcolor="#86EFAC",
            padding=(10, 5)
        )
        self.style.map("Save.TButton",
            background=[("active", "#BBF7D0"), ("pressed", "#86EFAC")],
            foreground=[("active", "#166534"), ("pressed", "#14532D")]
        )

        # 7. Dialog Cancel Button (Soft Neutral Gray)
        self.style.configure(
            "Cancel.TButton",
            font=("Segoe UI", 10),
            background="#F8FAFC",
            foreground="#64748B",
            bordercolor="#E2E8F0",
            lightcolor="#F8FAFC",
            darkcolor="#E2E8F0",
            padding=(10, 5)
        )
        self.style.map("Cancel.TButton",
            background=[("active", "#F1F5F9"), ("pressed", "#E2E8F0")],
            foreground=[("active", "#475569"), ("pressed", "#334155")]
        )

        # 8. Summary Report Button (Soft Pastel Teal/Blue)
        self.style.configure(
            "Report.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#E0F2FE",
            foreground="#0369A1",
            bordercolor="#7DD3FC",
            lightcolor="#E0F2FE",
            darkcolor="#7DD3FC",
            padding=(10, 5)
        )
        self.style.map("Report.TButton",
            background=[("active", "#BAE6FD"), ("pressed", "#7DD3FC")],
            foreground=[("active", "#0284C7"), ("pressed", "#075985")]
        )

        # 9. Selected Citizens Dialog Button (Normal state)
        self.style.configure(
            "Selected.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#F1F5F9",
            foreground="#334155",
            bordercolor="#CBD5E1",
            lightcolor="#F1F5F9",
            darkcolor="#CBD5E1",
            padding=(8, 4)
        )
        self.style.map("Selected.TButton",
            background=[("active", "#E2E8F0"), ("pressed", "#CBD5E1")],
            foreground=[("active", "#1E293B"), ("pressed", "#0F172A")]
        )

        # 10. Selected Citizens Dialog Button (Active / Highlighted when items selected)
        self.style.configure(
            "SelectedActive.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#FEF3C7",
            foreground="#B45309",
            bordercolor="#F59E0B",
            lightcolor="#FEF3C7",
            darkcolor="#F59E0B",
            padding=(8, 4)
        )
        self.style.map("SelectedActive.TButton",
            background=[("active", "#FDE68A"), ("pressed", "#F59E0B")],
            foreground=[("active", "#92400E"), ("pressed", "#78350F")]
        )

    def _build_ui(self):
        # Top Frame: Brand Emblem, File selection & File path display
        top_frame = ttk.Frame(self, padding=(12, 8, 12, 5))
        top_frame.pack(fill=tk.X)

        png_logo_path = get_resource_path("logo_ap1.png")
        if os.path.exists(png_logo_path):
            try:
                from PIL import Image, ImageTk
                bg_color = self.style.lookup("TFrame", "background") or self.cget("bg")
                r16, g16, b16 = self.winfo_rgb(bg_color)
                bg_rgba = (r16 >> 8, g16 >> 8, b16 >> 8, 255)
                logo_src = Image.open(png_logo_path).convert("RGBA").resize((38, 38), Image.Resampling.LANCZOS)
                blended = Image.alpha_composite(Image.new("RGBA", (38, 38), bg_rgba), logo_src)
                self._header_logo_photo = ImageTk.PhotoImage(blended.convert("RGB"))
                lbl_logo = ttk.Label(top_frame, image=self._header_logo_photo)
                lbl_logo.pack(side=tk.LEFT, padx=(0, 8))
            except Exception:
                pass

        lbl_brand = ttk.Label(
            top_frame,
            text="NHÂN KHẨU ẤP 1",
            font=("Segoe UI", 11, "bold"),
            foreground="#0B3B75",
        )
        lbl_brand.pack(side=tk.LEFT, padx=(0, 10))

        sep_brand = ttk.Separator(top_frame, orient=tk.VERTICAL)
        sep_brand.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 12), pady=2)

        btn_select_file = ttk.Button(top_frame, text="📁 CHỌN FILE EXCEL", command=self._on_select_file, style="File.TButton")
        btn_select_file.pack(side=tk.LEFT, padx=(0, 10))

        btn_refresh = ttk.Button(top_frame, text="🔄 LÀM MỚI", command=self._on_refresh, style="Refresh.TButton")
        btn_refresh.pack(side=tk.RIGHT, padx=(4, 0))

        self.btn_cloud_sync = ttk.Button(top_frame, text="☁️ ĐỒNG BỘ CLOUD", command=self._on_open_cloud_sync, style="Cloud.TButton")
        self.btn_cloud_sync.pack(side=tk.RIGHT, padx=4)

        lbl_file_title = ttk.Label(top_frame, text="File đang sử dụng:", font=("Segoe UI", 10, "bold"))
        lbl_file_title.pack(side=tk.LEFT, padx=(0, 5))

        self.lbl_file_path = ttk.Label(top_frame, text="Chưa chọn file Excel", font=("Segoe UI", 10), foreground="#666666")
        self.lbl_file_path.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        # Statistics Bar: 13 Metrics matching user reference image exactly
        stats_outer = ttk.Frame(self, padding=(12, 2, 12, 6))
        stats_outer.pack(fill=tk.X)

        # 1. Households Group (6 columns)
        lf_ho = ttk.LabelFrame(stats_outer, text=" TỔNG SỐ HỘ ", padding=(4, 4))
        lf_ho.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 4))

        self.card_ho_ts = StatCard(lf_ho, "TS Hộ", "0", color="#16A34A", font_size=13, title_size=8)
        self.card_ho_ts.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_ho_tt = StatCard(lf_ho, "Thường trú", "0", color="#0D9488", font_size=13, title_size=8)
        self.card_ho_tt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_ho_tam = StatCard(lf_ho, "Tạm trú", "0", color="#2563EB", font_size=13, title_size=8)
        self.card_ho_tam.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_ho_kb = StatCard(lf_ho, "Khai báo", "0", color="#D97706", font_size=13, title_size=8)
        self.card_ho_kb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_ho_tro = StatCard(lf_ho, "Nhà trọ", "0", color="#64748B", font_size=13, title_size=8)
        self.card_ho_tro.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_ho_kdp = StatCard(lf_ho, "Không ĐP", "0", color="#7C3AED", font_size=13, title_size=8)
        self.card_ho_kdp.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        # 2. Citizens Group (9 columns)
        lf_nk = ttk.LabelFrame(stats_outer, text=" TỔNG SỐ NHÂN KHẨU ", padding=(4, 4))
        lf_nk.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(4, 0))

        self.card_nk_ts = StatCard(lf_nk, "TS NKhẩu", "0", color="#0284C7", font_size=13, title_size=8)
        self.card_nk_ts.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_nk_nam = StatCard(lf_nk, "Nam", "0", color="#4338CA", font_size=13, title_size=8)
        self.card_nk_nam.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_nk_nu = StatCard(lf_nk, "Nữ", "0", color="#DB2777", font_size=13, title_size=8)
        self.card_nk_nu.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_nk_tt = StatCard(lf_nk, "Thường trú", "0", color="#0D9488", font_size=13, title_size=8)
        self.card_nk_tt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_nk_tam = StatCard(lf_nk, "Tạm trú", "0", color="#2563EB", font_size=13, title_size=8)
        self.card_nk_tam.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_nk_kb = StatCard(lf_nk, "Khai báo", "0", color="#D97706", font_size=13, title_size=8)
        self.card_nk_kb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_nk_tro = StatCard(lf_nk, "Nhà trọ", "0", color="#64748B", font_size=13, title_size=8)
        self.card_nk_tro.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_nk_kdp = StatCard(lf_nk, "Không ĐP", "0", color="#7C3AED", font_size=13, title_size=8)
        self.card_nk_kdp.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        self.card_nk_chet = StatCard(lf_nk, "Chết", "0", color="#DC2626", font_size=13, title_size=8)
        self.card_nk_chet.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=1)

        # Filter & Action Control Bar (3-Row Spacious Layout)
        filter_frame = ttk.LabelFrame(self, text=" TÌM KIẾM & BỘ LỌC DỮ LIỆU NHÂN KHẨU ", padding=(12, 8, 12, 8))
        filter_frame.pack(fill=tk.X, padx=12, pady=(0, 8))

        # ── ROW 1: Search Box & Dropdown Filters (Ấp cũ, Cư trú, Giới tính) with 3D Card Styling ──
        row1_frame = ttk.Frame(filter_frame)
        row1_frame.pack(fill=tk.X, expand=True, pady=(0, 6))

        # 1. Search 3D Box (Blue)
        box_search = tk.Frame(row1_frame, bg="#EFF6FF", relief="raised", bd=2, highlightthickness=1, highlightbackground="#93C5FD", padx=8, pady=3)
        box_search.pack(side=tk.LEFT, padx=(0, 10))
        tk.Label(box_search, text="🔍 Tìm kiếm:", font=("Segoe UI", 10, "bold"), bg="#EFF6FF", fg="#1D4ED8").pack(side=tk.LEFT, padx=(0, 5))
        self.ent_search = tk.Entry(box_search, font=("Segoe UI", 10, "bold"), width=22, bg="#FFFFFF", fg="#0F172A", relief="sunken", bd=2)
        self.ent_search.pack(side=tk.LEFT)
        self.ent_search.bind("<KeyRelease>", self._schedule_apply_filters)
        self.ent_search.bind("<Return>", lambda e: self._apply_filters())

        # 2. Ấp cũ 3D Box (Emerald Teal)
        box_ap = tk.Frame(row1_frame, bg="#ECFDF5", relief="raised", bd=2, highlightthickness=1, highlightbackground="#6EE7B7", padx=8, pady=3)
        box_ap.pack(side=tk.LEFT, padx=(0, 10))
        tk.Label(box_ap, text="🏘️ Ấp cũ:", font=("Segoe UI", 10, "bold"), bg="#ECFDF5", fg="#047857").pack(side=tk.LEFT, padx=(0, 5))
        self.cmb_filter_ap = ttk.Combobox(
            box_ap,
            values=["Tất cả", "Bến Cỏ", "Bến Cỏ 2", "Phú Bình"],
            state="readonly",
            width=12,
            style="Ap3D.TCombobox",
            font=("Segoe UI", 10, "bold")
        )
        self.cmb_filter_ap.set("Tất cả")
        self.cmb_filter_ap.pack(side=tk.LEFT)
        self.cmb_filter_ap.bind("<<ComboboxSelected>>", lambda e: self._apply_filters())

        # 3. Cư trú 3D Box (Purple)
        box_res = tk.Frame(row1_frame, bg="#F5F3FF", relief="raised", bd=2, highlightthickness=1, highlightbackground="#C4B5FD", padx=8, pady=3)
        box_res.pack(side=tk.LEFT, padx=(0, 10))
        tk.Label(box_res, text="🏠 Cư trú:", font=("Segoe UI", 10, "bold"), bg="#F5F3FF", fg="#6D28D9").pack(side=tk.LEFT, padx=(0, 5))
        self.cmb_filter_res = ttk.Combobox(
            box_res,
            values=["Tất cả", "Thường trú", "Tạm trú", "Tạm vắng", "Khai báo", "Nhà trọ", "Không ĐP", "Chết"],
            state="readonly",
            width=12,
            style="Res3D.TCombobox",
            font=("Segoe UI", 10, "bold")
        )
        self.cmb_filter_res.set("Tất cả")
        self.cmb_filter_res.pack(side=tk.LEFT)
        self.cmb_filter_res.bind("<<ComboboxSelected>>", lambda e: self._apply_filters())

        # 4. Giới tính 3D Box (Amber Gold)
        box_gender = tk.Frame(row1_frame, bg="#FFFBEB", relief="raised", bd=2, highlightthickness=1, highlightbackground="#FCD34D", padx=8, pady=3)
        box_gender.pack(side=tk.LEFT, padx=(0, 10))
        tk.Label(box_gender, text="🚻 Giới tính:", font=("Segoe UI", 10, "bold"), bg="#FFFBEB", fg="#B45309").pack(side=tk.LEFT, padx=(0, 5))
        self.cmb_filter_gender = ttk.Combobox(
            box_gender,
            values=["Tất cả", "Nam", "Nữ"],
            state="readonly",
            width=8,
            style="Gender3D.TCombobox",
            font=("Segoe UI", 10, "bold")
        )
        self.cmb_filter_gender.set("Tất cả")
        self.cmb_filter_gender.pack(side=tk.LEFT)
        self.cmb_filter_gender.bind("<<ComboboxSelected>>", lambda e: self._apply_filters())

        btn_reset_filter = ttk.Button(
            row1_frame,
            text="✖ Xóa lọc",
            command=self._reset_all_filters,
            style="Delete.TButton"
        )
        btn_reset_filter.pack(side=tk.LEFT, padx=(2, 6))

        # 5. Result Count 3D Badge (Right)
        box_count = tk.Frame(row1_frame, bg="#E0F2FE", relief="raised", bd=2, highlightthickness=1, highlightbackground="#7DD3FC", padx=10, pady=4)
        box_count.pack(side=tk.RIGHT, padx=(4, 0))
        self.lbl_filter_count = tk.Label(
            box_count,
            text="",
            font=("Segoe UI", 10, "bold"),
            bg="#E0F2FE",
            fg="#0369A1"
        )
        self.lbl_filter_count.pack(side=tk.RIGHT)

        # ── ROW 2: Date of Birth Range, Age Group Dropdown & Custom Age Range Inputs (3D Styled) ──
        row2_frame = ttk.Frame(filter_frame)
        row2_frame.pack(fill=tk.X, expand=True, pady=(2, 6))

        # 1. Ngày sinh 3D Box (Rose Pink)
        box_dob = tk.Frame(row2_frame, bg="#FDF2F8", relief="raised", bd=2, highlightthickness=1, highlightbackground="#F9A8D4", padx=6, pady=3)
        box_dob.pack(side=tk.LEFT, padx=(0, 6))
        tk.Label(box_dob, text="📅 Ngày sinh từ:", font=("Segoe UI", 10, "bold"), bg="#FDF2F8", fg="#BE185D").pack(side=tk.LEFT, padx=(0, 5))
        self.ent_dob_from = tk.Entry(box_dob, font=("Segoe UI", 10, "bold"), width=11, bg="#FFFFFF", fg="#0F172A", relief="sunken", bd=2, justify="center")
        self.ent_dob_from.pack(side=tk.LEFT, padx=(0, 6))
        bind_date_auto_slash(self.ent_dob_from, on_change=self._schedule_apply_filters)
        self.ent_dob_from.bind("<Return>", lambda e: self._apply_filters())

        tk.Label(box_dob, text="đến:", font=("Segoe UI", 10, "bold"), bg="#FDF2F8", fg="#BE185D").pack(side=tk.LEFT, padx=(0, 5))
        self.ent_dob_to = tk.Entry(box_dob, font=("Segoe UI", 10, "bold"), width=11, bg="#FFFFFF", fg="#0F172A", relief="sunken", bd=2, justify="center")
        self.ent_dob_to.pack(side=tk.LEFT)
        bind_date_auto_slash(self.ent_dob_to, on_change=self._schedule_apply_filters)
        self.ent_dob_to.bind("<Return>", lambda e: self._apply_filters())

        # 2. Độ tuổi & Tự nhập số tuổi 3D Box (Sky Cyan)
        box_age = tk.Frame(row2_frame, bg="#F0F9FF", relief="raised", bd=2, highlightthickness=1, highlightbackground="#7DD3FC", padx=6, pady=3)
        box_age.pack(side=tk.LEFT, padx=(0, 6))

        tk.Label(box_age, text="⚡ Độ tuổi:", font=("Segoe UI", 10, "bold"), bg="#F0F9FF", fg="#0369A1").pack(side=tk.LEFT, padx=(0, 5))

        self.cmb_age_group = ttk.Combobox(
            box_age,
            values=[
                "Tất cả",
                "Trẻ em (< 6t)",
                "Đi học (6 - 18t)",
                "Lao động (18 - 60t)",
                "Cao tuổi (> 60t)",
                "Tự nhập số tuổi"
            ],
            state="readonly",
            width=17,
            style="Age3D.TCombobox",
            font=("Segoe UI", 10, "bold")
        )
        self.cmb_age_group.set("Tất cả")
        self.cmb_age_group.pack(side=tk.LEFT, padx=(0, 12))
        self.cmb_age_group.bind("<<ComboboxSelected>>", self._on_age_group_selected)

        tk.Label(box_age, text="Số tuổi từ:", font=("Segoe UI", 10, "bold"), bg="#F0F9FF", fg="#0369A1").pack(side=tk.LEFT, padx=(0, 5))
        self.ent_age_from = tk.Entry(box_age, font=("Segoe UI", 10, "bold"), width=6, bg="#FFFFFF", fg="#0369A1", relief="sunken", bd=2, justify="center")
        self.ent_age_from.pack(side=tk.LEFT, padx=(0, 6))
        self.ent_age_from.bind("<KeyRelease>", self._on_custom_age_key)

        tk.Label(box_age, text="đến:", font=("Segoe UI", 10, "bold"), bg="#F0F9FF", fg="#0369A1").pack(side=tk.LEFT, padx=(0, 5))
        self.ent_age_to = tk.Entry(box_age, font=("Segoe UI", 10, "bold"), width=6, bg="#FFFFFF", fg="#0369A1", relief="sunken", bd=2, justify="center")
        self.ent_age_to.pack(side=tk.LEFT, padx=(0, 4))
        self.ent_age_to.bind("<KeyRelease>", self._on_custom_age_key)

        tk.Label(box_age, text="(tuổi)", font=("Segoe UI", 9, "bold"), bg="#F0F9FF", fg="#0284C7").pack(side=tk.LEFT)

        # 2b. CTV_YT Dropdown 3D Box (Teal)
        box_ctv = tk.Frame(row2_frame, bg="#F0FDFA", relief="raised", bd=2, highlightthickness=1, highlightbackground="#5EEAD4", padx=6, pady=3)
        box_ctv.pack(side=tk.LEFT, padx=(0, 6))
        tk.Label(box_ctv, text="🩺 CTV_YT:", font=("Segoe UI", 10, "bold"), bg="#F0FDFA", fg="#0F766E").pack(side=tk.LEFT, padx=(0, 5))
        self.cmb_filter_ctv = ttk.Combobox(
            box_ctv,
            values=["Tất cả"],
            state="readonly",
            width=17,
            style="Ctv3D.TCombobox",
            font=("Segoe UI", 10, "bold")
        )
        self.cmb_filter_ctv.set("Tất cả")
        self.cmb_filter_ctv.pack(side=tk.LEFT)
        self.cmb_filter_ctv.bind("<<ComboboxSelected>>", lambda e: self._apply_filters())

        # 3. Bỏ người chết 3D Box (Right)
        box_chet = tk.Frame(row2_frame, bg="#FFF1F2", relief="raised", bd=2, highlightthickness=1, highlightbackground="#FDA4AF", padx=8, pady=3)
        box_chet.pack(side=tk.RIGHT, padx=(4, 0))
        self.var_hide_chet = tk.BooleanVar(value=True)
        self.chk_hide_chet = tk.Checkbutton(
            box_chet,
            text="Bỏ người chết",
            variable=self.var_hide_chet,
            command=self._apply_filters,
            font=("Segoe UI", 10, "bold"),
            bg="#FFF1F2",
            fg="#BE123C",
            activebackground="#FFE4E6",
            activeforeground="#9F1239",
            selectcolor="#FFFFFF"
        )
        self.chk_hide_chet.pack(side=tk.RIGHT)

        # ── Divider between filter rows and action buttons ──
        ttk.Separator(filter_frame, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(2, 6))

        # ── ROW 3: Citizen Management Actions (Left) & Export Controls (Right) ──
        row3_frame = ttk.Frame(filter_frame)
        row3_frame.pack(fill=tk.X, expand=True, pady=(0, 0))

        left_actions = ttk.Frame(row3_frame)
        left_actions.pack(side=tk.LEFT)

        btn_add = ttk.Button(left_actions, text="➕ THÊM", command=self._on_add_citizen, style="Add.TButton")
        btn_add.pack(side=tk.LEFT, padx=(0, 4))

        btn_edit = ttk.Button(left_actions, text="✏️ SỬA", command=self._on_edit_citizen, style="Edit.TButton")
        btn_edit.pack(side=tk.LEFT, padx=4)

        btn_delete = ttk.Button(left_actions, text="🗑️ XÓA", command=self._on_delete_citizen, style="Delete.TButton")
        btn_delete.pack(side=tk.LEFT, padx=4)

        btn_household = ttk.Button(left_actions, text="👨‍👩‍👧‍👦 CÙNG HỘ", command=self._on_open_household_dialog, style="Report.TButton")
        btn_household.pack(side=tk.LEFT, padx=4)

        btn_report = ttk.Button(left_actions, text="📊 BÁO CÁO TỔNG HỢP", command=self._on_open_report, style="Report.TButton")
        btn_report.pack(side=tk.LEFT, padx=4)

        export_actions = ttk.Frame(row3_frame)
        export_actions.pack(side=tk.RIGHT)

        self.btn_open_selected = ttk.Button(
            export_actions,
            text="📋 DS đã chọn để xuất",
            command=self._on_open_selected_dialog,
            style="Selected.TButton"
        )
        self.btn_open_selected.pack(side=tk.LEFT, padx=3)

        btn_deselect_all = ttk.Button(
            export_actions,
            text="☐ Bỏ chọn",
            command=self._deselect_all_for_export,
            style="Refresh.TButton"
        )
        btn_deselect_all.pack(side=tk.LEFT, padx=3)

        btn_select_cols = ttk.Button(
            export_actions,
            text="📋 CHỌN CỘT",
            command=self._on_open_select_columns,
            style="Refresh.TButton"
        )
        btn_select_cols.pack(side=tk.LEFT, padx=3)

        btn_export_excel = ttk.Button(
            export_actions,
            text="📊 XUẤT EXCEL",
            command=self._on_export_excel,
            style="Add.TButton"
        )
        btn_export_excel.pack(side=tk.LEFT, padx=3)

        btn_export_pdf = ttk.Button(
            export_actions,
            text="📄 XUẤT PDF",
            command=self._on_export_pdf,
            style="Delete.TButton"
        )
        btn_export_pdf.pack(side=tk.LEFT, padx=(3, 0))

        # Main Data Table Frame (fills 100% of remaining vertical space)
        table_frame = ttk.Frame(self, padding=(12, 0, 12, 12))
        table_frame.pack(fill=tk.BOTH, expand=True)

        cols = ("chon", "stt", "ho_ten", "quan_he", "ngay_sinh", "tuoi", "gioi_tinh", "cccd", "ngay_cap", "dia_chi", "ap", "ghi_chu", "sdt", "ghi_chu_khac", "col_l", "ghi_chu_extra")
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", selectmode="browse")

        self.tree.heading("chon", text="☐", command=self._toggle_select_all)
        self.tree.column("chon", width=42, minwidth=38, stretch=False, anchor="center")

        self.tree.heading("stt", text="STT")
        self.tree.heading("ho_ten", text="HỌ VÀ TÊN")
        self.tree.heading("quan_he", text="QUAN HỆ")
        self.tree.heading("ngay_sinh", text="NGÀY SINH (NS)")
        self.tree.heading("tuoi", text="TUỔI")
        self.tree.heading("gioi_tinh", text="GT")
        self.tree.heading("cccd", text="CCCD")
        self.tree.heading("ngay_cap", text="NGÀY CẤP")
        self.tree.heading("dia_chi", text="NƠI ĐK CƯ TRÚ (ĐỊA CHỈ)")
        self.tree.heading("ap", text="TÊN ẤP CŨ")
        self.tree.heading("ghi_chu", text="CƯ TRÚ")
        self.tree.heading("sdt", text="SĐT")
        self.tree.heading("ghi_chu_khac", text="LÝ DO / GHI CHÚ")
        self.tree.heading("col_l", text="NƠI KHÁM / BHYT")
        self.tree.heading("ghi_chu_extra", text="GHI CHÚ BỔ SUNG")

        self.tree.column("stt", width=45, anchor="center")
        self.tree.column("ho_ten", width=170, anchor="w")
        self.tree.column("quan_he", width=85, anchor="center")
        self.tree.column("ngay_sinh", width=95, anchor="center")
        self.tree.column("tuoi", width=50, anchor="center")
        self.tree.column("gioi_tinh", width=55, anchor="center")
        self.tree.column("cccd", width=115, anchor="center")
        self.tree.column("ngay_cap", width=90, anchor="center")
        self.tree.column("dia_chi", width=240, anchor="w")
        self.tree.column("ap", width=100, anchor="w")
        self.tree.column("ghi_chu", width=90, anchor="center")
        self.tree.column("sdt", width=105, anchor="center")
        self.tree.column("ghi_chu_khac", width=130, anchor="w")
        self.tree.column("col_l", width=130, anchor="w")
        self.tree.column("ghi_chu_extra", width=140, anchor="w")

        # Configure red highlight tag for "Chết" (Bold vibrant red font on soft red background)
        self.tree.tag_configure("tag_chet", background="#FFE4E6", foreground="#B91C1C", font=("Segoe UI", 10, "bold"))

        v_scroll = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        h_scroll = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<Button-1>", self._on_tree_click, add="+")
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<space>", self._on_tree_space)

    def _load_initial_file(self):
        """Check for last used Excel file path or search 1.Data folder for Excel files."""
        last_path = get_last_excel_path()
        target_path = ""

        if last_path and os.path.exists(last_path):
            target_path = last_path
        else:
            exe_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
            search_dirs = [
                os.path.join(exe_dir, "1.Data"),
                os.path.join(os.getcwd(), "1.Data"),
                r"D:\0.AI\2.PHAN MEM NHAN KHAU\1.Data",
                exe_dir,
                os.getcwd(),
                r"D:\0.AI\2.PHAN MEM NHAN KHAU"
            ]
            
            seen_dirs = set()
            for d in search_dirs:
                if not d or d in seen_dirs or not os.path.exists(d):
                    continue
                seen_dirs.add(d)
                
                try:
                    files = [
                        os.path.join(d, f) for f in os.listdir(d)
                        if f.lower().endswith(('.xlsx', '.xlsm')) and not f.startswith('~$') and 'backup' not in f.lower()
                    ]
                    if files:
                        nk_files = [f for f in files if 'nhankhau' in os.path.basename(f).lower()]
                        target_path = nk_files[0] if nk_files else files[0]
                        break
                except Exception:
                    pass

        if target_path and os.path.exists(target_path):
            self._load_excel_file(target_path)
        else:
            self.lbl_file_path.config(
                text="Vui lòng bấm nút '[ CHỌN FILE EXCEL ]' để mở file dữ liệu!",
                foreground="#D83B01"
            )

    def _update_overall_stats(self):
        """Update top 13 stat cards with overall database totals continuously formatted with dot separator."""
        if not self.manager:
            return
        from report_generator import calculate_summary_data
        _, tot = calculate_summary_data(self.manager.records)

        def fmt(val):
            return "{:,}".format(val).replace(",", ".")

        # 1. Household cards (6)
        self.card_ho_ts.update_value(fmt(tot["ts_ho"]))
        self.card_ho_tt.update_value(fmt(tot["ho_tt"]))
        self.card_ho_tam.update_value(fmt(tot["ho_tam"]))
        self.card_ho_kb.update_value(fmt(tot["ho_kb"]))
        self.card_ho_tro.update_value(fmt(tot["ho_tro"]))
        self.card_ho_kdp.update_value(fmt(tot["ho_kdp"]))

        # 2. Citizen cards (9)
        self.card_nk_ts.update_value(fmt(tot["ts_nk"]))
        self.card_nk_nam.update_value(fmt(tot["nam"]))
        self.card_nk_nu.update_value(fmt(tot["nu"]))
        self.card_nk_tt.update_value(fmt(tot["nk_tt"]))
        self.card_nk_tam.update_value(fmt(tot["nk_tam"]))
        self.card_nk_kb.update_value(fmt(tot["nk_kb"]))
        self.card_nk_tro.update_value(fmt(tot["nk_tro"]))
        self.card_nk_kdp.update_value(fmt(tot["nk_kdp"]))
        self.card_nk_chet.update_value(fmt(tot["nk_chet"]))

    def _load_excel_file(self, file_path):
        """Load Excel file using ExcelPopulationManager and refresh UI."""
        try:
            self.manager = ExcelPopulationManager(file_path)
            # Bổ sung các cột theo mẫu Phiếu hộ dân cư (A0/CTV) nếu file gốc còn thiếu
            try:
                from household_form_export import FORM_EXTRA_COLUMNS
                added = self.manager.ensure_columns(FORM_EXTRA_COLUMNS)
                if added:
                    messagebox.showinfo("Bổ sung cột", "Đã thêm các cột theo mẫu phiếu hộ vào file gốc:\n- " + "\n- ".join(added))
            except Exception as e:
                print(f"Không thể bổ sung cột mẫu phiếu hộ: {e}")
            self.lbl_file_path.config(text=file_path, foreground="#0078D4")
            set_last_excel_path(file_path)

            self._reconfigure_treeview_columns()

            hamlets = ["Tất cả", "Bến Cỏ", "Bến Cỏ 2", "Phú Bình"]
            self.cmb_filter_ap.config(values=hamlets)
            self.cmb_filter_ap.set("Tất cả")

            if hasattr(self, "cmb_filter_res"):
                self.cmb_filter_res.set("Tất cả")
            self.cmb_filter_gender.set("Tất cả")
            self.ent_search.delete(0, tk.END)
            if hasattr(self, "ent_dob_from"):
                self.ent_dob_from.delete(0, tk.END)
            if hasattr(self, "ent_dob_to"):
                self.ent_dob_to.delete(0, tk.END)
            if hasattr(self, "cmb_age_group"):
                self.cmb_age_group.set("Tất cả")
            if hasattr(self, "ent_age_from"):
                self.ent_age_from.delete(0, tk.END)
            if hasattr(self, "ent_age_to"):
                self.ent_age_to.delete(0, tk.END)
            self._refresh_ctv_filter_options(keep_selection=False)

            self._update_overall_stats()
            self.filter_only_selected = False
            self.selected_export_row_indices.clear()
            self._update_selected_count_label()
            self._apply_filters()

        except Exception as e:
            messagebox.showerror("Lỗi đọc File Excel", f"Không thể đọc dữ liệu từ file Excel:\n{e}")
            self.lbl_file_path.config(text="Lỗi nạp file Excel", foreground="red")

    def _reconfigure_treeview_columns(self):
        """Dynamically re-configure Treeview columns, headings, and widths based on manager.column_defs."""
        if not self.manager or not self.manager.column_defs:
            return

        new_cols = ["chon"]
        for col in self.manager.column_defs:
            new_cols.append(col["key"])
            if col["key"] == "col_4" or "ns" in col["title"].lower() or "ngày sinh" in col["title"].lower():
                if "tuoi" not in new_cols:
                    new_cols.append("tuoi")

        self.tree.configure(columns=new_cols)

        # 0. Selection checkbox column
        self.tree.heading("chon", text="☐", command=self._toggle_select_all)
        self.tree.column("chon", width=42, minwidth=38, stretch=False, anchor="center")

        for col in self.manager.column_defs:
            key = col["key"]
            title = col["title"].upper()
            self.tree.heading(key, text=title)

            t_lower = title.lower()
            if key == "col_1" or "stt" in t_lower:
                w, anchor = 50, "center"
            elif "họ" in t_lower or "tên" in t_lower:
                w, anchor = 170, "w"
            elif "quan hệ" in t_lower or "qh" in t_lower:
                w, anchor = 85, "center"
            elif "ns" in t_lower or "ngày sinh" in t_lower:
                w, anchor = 95, "center"
            elif "gt" in t_lower or "giới tính" in t_lower:
                w, anchor = 55, "center"
            elif "cccd" in t_lower or "cmnd" in t_lower or "ddcn" in t_lower:
                w, anchor = 115, "center"
            elif "ngày cấp" in t_lower or "ngay cap" in t_lower:
                w, anchor = 90, "center"
            elif "cư trú" in t_lower or "địa chỉ" in t_lower or "nơiđkcưtrú" in t_lower:
                w, anchor = 240, "w"
            elif "ấp" in t_lower:
                w, anchor = 100, "w"
            elif "ghi chú" in t_lower:
                w, anchor = 95, "center"
            elif "sdt" in t_lower or "sđt" in t_lower:
                w, anchor = 105, "center"
            elif "ctv" in t_lower:
                w, anchor = 145, "w"
            else:
                w, anchor = 120, "w"

            self.tree.column(key, width=w, anchor=anchor)

        if "tuoi" in new_cols:
            self.tree.heading("tuoi", text="TUỔI")
            self.tree.column("tuoi", width=50, anchor="center")

    def _on_select_file(self):
        """Handle CHỌN FILE EXCEL button click."""
        file_path = filedialog.askopenfilename(
            title="Chọn File Excel Dữ Liệu Nhân Khẩu",
            filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls"), ("All Files", "*.*")]
        )
        if file_path:
            self._load_excel_file(file_path)

    def _on_refresh(self):
        """Reload current Excel file."""
        if self.manager and self.manager.excel_path:
            self._load_excel_file(self.manager.excel_path)
            messagebox.showinfo("Làm mới", "Đã nạp lại toàn bộ dữ liệu từ file Excel!")

    def _reset_all_filters(self):
        """Reset all search and filter fields back to default."""
        self.ent_search.delete(0, tk.END)
        self.cmb_filter_ap.set("Tất cả")
        if hasattr(self, "cmb_filter_res"):
            self.cmb_filter_res.set("Tất cả")
        self.cmb_filter_gender.set("Tất cả")
        self.ent_dob_from.delete(0, tk.END)
        self.ent_dob_to.delete(0, tk.END)
        if hasattr(self, "cmb_age_group"):
            self.cmb_age_group.set("Tất cả")
        if hasattr(self, "ent_age_from"):
            self.ent_age_from.delete(0, tk.END)
        if hasattr(self, "ent_age_to"):
            self.ent_age_to.delete(0, tk.END)
        if hasattr(self, "cmb_filter_ctv"):
            self.cmb_filter_ctv.set("Tất cả")
        self.filter_only_selected = False
        self._apply_filters()

    def _refresh_ctv_filter_options(self, keep_selection=False):
        """Populate CTV_YT dropdown values from currently loaded Excel records."""
        if not hasattr(self, "cmb_filter_ctv") or not self.manager:
            return
        prev_sel = self.cmb_filter_ctv.get().strip() if keep_selection else "Tất cả"
        ctv_names = self.manager.get_unique_ctv_yt() if hasattr(self.manager, "get_unique_ctv_yt") else []
        options = ["Tất cả"] + ctv_names + ["Chưa có CTV"]
        self.cmb_filter_ctv.config(values=options)
        if keep_selection and prev_sel in options:
            self.cmb_filter_ctv.set(prev_sel)
        else:
            self.cmb_filter_ctv.set("Tất cả")

    def _on_age_group_selected(self, event=None):
        """Handle selection from the Age Group dropdown."""
        sel = self.cmb_age_group.get().strip()
        self.ent_age_from.delete(0, tk.END)
        self.ent_age_to.delete(0, tk.END)

        if sel == "Trẻ em (< 6t)":
            self.ent_age_from.insert(0, "0")
            self.ent_age_to.insert(0, "5")
        elif sel == "Đi học (6 - 18t)":
            self.ent_age_from.insert(0, "6")
            self.ent_age_to.insert(0, "18")
        elif sel == "Lao động (18 - 60t)":
            self.ent_age_from.insert(0, "18")
            self.ent_age_to.insert(0, "60")
        elif sel == "Cao tuổi (> 60t)":
            self.ent_age_from.insert(0, "61")
        elif sel == "Tự nhập số tuổi":
            self.ent_age_from.focus_set()

        self._apply_filters()

    def _schedule_apply_filters(self, event=None):
        """Debounce filter application while typing so Vietnamese IME and rapid keystrokes never lag."""
        if event is not None and getattr(event, "keysym", "") in (
            "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R",
            "Left", "Right", "Up", "Down", "Home", "End", "Caps_Lock", "Tab", "Escape"
        ):
            return
        if self._filter_after_id is not None:
            try:
                self.after_cancel(self._filter_after_id)
            except Exception:
                pass
            self._filter_after_id = None
        self._filter_after_id = self.after(160, self._apply_filters)

    def _on_data_modified(self):
        """Refresh both overall statistics and filtered table when records are added/edited."""
        self._refresh_ctv_filter_options(keep_selection=True)
        self._update_overall_stats()
        self._apply_filters()
        if not getattr(self, "_suppress_auto_cloud_push", False):
            self._trigger_auto_cloud_push()

    def _restore_cloud_session_bg(self):
        """Silently restore 10-day Supabase Cloud login session in the background (no password stored)."""
        import threading
        import cloud_sync_desktop as csd

        def worker():
            try:
                session = csd.restore_desktop_cloud_session()
                if session:
                    self.after(0, lambda s=session: self._on_cloud_session_restored(s))
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def _on_cloud_session_restored(self, session):
        self._cloud_session = session
        self._cloud_email = session["user"].get("email", self._cloud_email)
        try:
            if self._desktop_dirty_cloud or not self._cloud_vault_pass:
                self.btn_cloud_sync.config(text="☁️ ĐỒNG BỘ CLOUD (Mở khóa)")
        except Exception:
            pass

    def _trigger_auto_cloud_push(self):
        """Silently push Desktop changes to Cloud when a Cloud session is active in this window."""
        if not getattr(self, "_auto_cloud_push_enabled", True):
            return
        if not getattr(self, "_cloud_session", None) or not getattr(self, "_cloud_vault_pass", ""):
            self._desktop_dirty_cloud = True
            try:
                self.btn_cloud_sync.config(text="☁️ ĐỒNG BỘ CLOUD (Chưa đẩy)")
            except Exception:
                pass
            return
        if not self.manager or not self.manager.excel_path:
            return
        if getattr(self, "_auto_push_running", False):
            self._auto_push_pending = True
            return

        import threading
        import cloud_sync_desktop as csd

        self._auto_push_running = True
        self._auto_push_pending = False
        session = self._cloud_session
        vault_pass = self._cloud_vault_pass
        try:
            self.btn_cloud_sync.config(text="☁️ Đang đồng bộ...")
        except Exception:
            pass

        def worker():
            try:
                self.manager.flush_pending_writes()
                existing_extras = dict(getattr(self, "_last_cloud_extras", {}) or {})
                try:
                    existing_res = csd.pull_encrypted_vault(session, vault_pass)
                    ep = existing_res.get("payload") or {}
                    if isinstance(ep.get("meetings"), list):
                        existing_extras["meetings"] = ep["meetings"]
                    if isinstance(ep.get("reportHeader"), dict):
                        existing_extras["reportHeader"] = ep["reportHeader"]
                    self._last_cloud_extras = existing_extras
                except Exception:
                    pass
                payload = csd.export_desktop_to_cloud_payload(self.manager, existing_cloud_payload=existing_extras)
                csd.push_encrypted_vault(session, vault_pass, payload)
                self.after(0, lambda: self._finish_auto_cloud_push(True))
            except Exception as exc:
                self.after(0, lambda m=str(exc): self._finish_auto_cloud_push(False, m))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_auto_cloud_push(self, ok, err_msg=""):
        self._auto_push_running = False
        try:
            if ok:
                self._desktop_dirty_cloud = False
                self.btn_cloud_sync.config(text="☁️ ĐỒNG BỘ CLOUD ✔")
            else:
                self._desktop_dirty_cloud = True
                self.btn_cloud_sync.config(text="☁️ ĐỒNG BỘ CLOUD !")
                print(f"Auto cloud push warning: {err_msg}")
        except Exception:
            pass
        if getattr(self, "_auto_push_pending", False):
            self._auto_push_pending = False
            self._trigger_auto_cloud_push()

    def _on_custom_age_key(self, event=None):
        """Update dropdown indicator when user manually types custom age bounds."""
        af = self.ent_age_from.get().strip()
        at = self.ent_age_to.get().strip()
        if hasattr(self, "cmb_age_group"):
            if not af and not at:
                self.cmb_age_group.set("Tất cả")
            elif (af, at) == ("0", "5"):
                self.cmb_age_group.set("Trẻ em (< 6t)")
            elif (af, at) == ("6", "18"):
                self.cmb_age_group.set("Đi học (6 - 18t)")
            elif (af, at) == ("18", "60"):
                self.cmb_age_group.set("Lao động (18 - 60t)")
            elif af == "61" and not at:
                self.cmb_age_group.set("Cao tuổi (> 60t)")
            else:
                self.cmb_age_group.set("Tự nhập số tuổi")
        self._schedule_apply_filters(event)

    @staticmethod
    def _ensure_record_cache(r):
        if "_dob_dt" not in r:
            dob_dt = parse_dob(r.get("ngay_sinh"), r.get("ngay_sinh_str"))
            age = calculate_age(dob_dt)
            r["_dob_dt"] = dob_dt
            r["tuoi"] = age
            r["tuoi_str"] = f"{age} t" if age is not None else ""
        if "_search_blob" not in r:
            parts = []
            if "col_values" in r:
                for v in r["col_values"].values():
                    if v:
                        parts.append(str(v))
            for k in ("ho_ten", "quan_he", "cccd", "sdt", "dia_chi", "ghi_chu", "ghi_chu_khac", "ghi_chu_extra"):
                v = r.get(k)
                if v:
                    parts.append(str(v))
            r["_search_blob"] = "\n".join(parts).lower()

    def _apply_filters(self):
        """Filter population records based on search text, hamlet, residence status, gender, and DOB/age range filters."""
        if self._filter_after_id is not None:
            try:
                self.after_cancel(self._filter_after_id)
            except Exception:
                pass
            self._filter_after_id = None

        if not self.manager:
            return

        from report_generator import is_nha_tro, is_khong_dia_phuong

        search_query = self.ent_search.get().strip().lower()
        filter_ap = self.cmb_filter_ap.get().strip()
        filter_res = self.cmb_filter_res.get().strip() if hasattr(self, "cmb_filter_res") else "Tất cả"
        filter_gender = self.cmb_filter_gender.get().strip()
        filter_ctv = self.cmb_filter_ctv.get().strip() if hasattr(self, "cmb_filter_ctv") else "Tất cả"

        dob_from_str = self.ent_dob_from.get().strip() if hasattr(self, 'ent_dob_from') else ""
        dob_to_str = self.ent_dob_to.get().strip() if hasattr(self, 'ent_dob_to') else ""
        date_from = parse_user_date_input(dob_from_str)
        date_to = parse_user_date_input(dob_to_str)

        age_from_val = None
        age_to_val = None
        if hasattr(self, "ent_age_from"):
            af_s = self.ent_age_from.get().strip()
            if af_s.isdigit():
                age_from_val = int(af_s)
        if hasattr(self, "ent_age_to"):
            at_s = self.ent_age_to.get().strip()
            if at_s.isdigit():
                age_to_val = int(at_s)

        if self.filter_only_selected:
            filtered = [r for r in self.manager.records if r["row_idx"] in self.selected_export_row_indices]
            for r in filtered:
                self._ensure_record_cache(r)
            self.current_filtered_records = filtered
            self._render_treeview(filtered)
            if hasattr(self, "lbl_filter_count"):
                total_cnt = len(self.manager.records)
                self.lbl_filter_count.config(text=f"Đang lọc DS đã chọn: {len(filtered):,}/{total_cnt:,} người".replace(",", "."))
            return

        filtered = []
        hide_chet = self.var_hide_chet.get() if hasattr(self, "var_hide_chet") else True
        searching_chet = search_query in ("chết", "chet", "tử vong", "tu vong") or filter_res == "Chết"
        f_ap = filter_ap.lower() if filter_ap != "Tất cả" else ""
        f_gender = filter_gender.lower() if filter_gender != "Tất cả" else ""

        for r in self.manager.records:
            if hide_chet and not searching_chet and r.get("is_chet"):
                continue

            self._ensure_record_cache(r)

            if search_query and search_query not in r["_search_blob"]:
                continue

            if f_ap:
                r_ap = r["ap"].strip().lower()
                if f_ap == "bến cỏ":
                    if r_ap not in ("bến cỏ", "ấp bến cỏ", "ấp bến cỏ cũ"):
                        continue
                elif f_ap == "bến cỏ 2":
                    if "bến cỏ 2" not in r_ap:
                        continue
                elif f_ap == "phú bình":
                    if "phú bình" not in r_ap:
                        continue
                else:
                    if r_ap != f_ap:
                        continue

            if filter_res != "Tất cả":
                res_val = str(r.get("ghi_chu", "")).strip().lower()
                if filter_res == "Thường trú" and res_val != "thường trú":
                    continue
                elif filter_res == "Tạm trú" and res_val != "tạm trú":
                    continue
                elif filter_res == "Tạm vắng" and res_val != "tạm vắng":
                    continue
                elif filter_res == "Khai báo" and res_val != "khai báo":
                    continue
                elif filter_res == "Nhà trọ" and not is_nha_tro(r):
                    continue
                elif filter_res == "Không ĐP" and not is_khong_dia_phuong(r):
                    continue
                elif filter_res == "Chết" and not r.get("is_chet"):
                    continue

            if f_gender and r["gioi_tinh"].lower() != f_gender:
                continue

            if filter_ctv != "Tất cả":
                r_ctv = str(r.get("ctv_yt", "") or "").strip()
                if not r_ctv and getattr(self.manager, "ctv_yt_col_key", None):
                    r_ctv = str(r.get("col_values", {}).get(self.manager.ctv_yt_col_key, "") or "").strip()
                if filter_ctv == "Chưa có CTV":
                    if r_ctv:
                        continue
                else:
                    if r_ctv.lower() != filter_ctv.lower():
                        continue

            dob_dt = r["_dob_dt"]
            if date_from:
                if not dob_dt or dob_dt < date_from:
                    continue
            if date_to:
                if not dob_dt or dob_dt > date_to:
                    continue

            age = r["tuoi"]
            if age_from_val is not None:
                if age is None or age < age_from_val:
                    continue
            if age_to_val is not None:
                if age is None or age > age_to_val:
                    continue

            filtered.append(r)

        self.current_filtered_records = filtered
        self._render_treeview(filtered)
        if hasattr(self, "lbl_filter_count"):
            total_cnt = len(self.manager.records)
            self.lbl_filter_count.config(text=f"Kết quả: {len(filtered):,} / {total_cnt:,} người".replace(",", "."))

    def _render_treeview(self, records):
        """Render records into Treeview widget progressively in non-blocking chunks."""
        if self._tree_render_job is not None:
            try:
                self.after_cancel(self._tree_render_job)
            except Exception:
                pass
            self._tree_render_job = None

        children = self.tree.get_children()
        if children:
            self.tree.delete(*children)

        cols = self.tree["columns"]
        selected_set = self.selected_export_row_indices

        def _insert_slice(start_idx, count):
            end_idx = min(start_idx + count, len(records))
            for idx in range(start_idx, end_idx):
                r = records[idx]
                tags = ("tag_chet",) if r.get("is_chet") else ()
                col_vals = r.get("col_values", {})
                vals = []
                for col_key in cols:
                    if col_key == "chon":
                        vals.append("☑" if r["row_idx"] in selected_set else "☐")
                    elif col_key == "tuoi":
                        vals.append(r.get("tuoi_str", ""))
                    elif col_key in col_vals:
                        vals.append(col_vals[col_key])
                    else:
                        vals.append(r.get(col_key, ""))

                self.tree.insert(
                    "",
                    tk.END,
                    iid=str(r["row_idx"]),
                    values=vals,
                    tags=tags
                )
            if end_idx < len(records):
                self._tree_render_job = self.after(10, lambda s=end_idx: _insert_slice(s, 400))
            else:
                self._tree_render_job = None

        _insert_slice(0, 160)

        self.selected_record = None
        self._update_select_all_header()
        self._update_selected_count_label()

    def _toggle_filter_selected(self):
        """Toggle between showing all filtered records and only selected/checked records."""
        if not self.filter_only_selected:
            if not self.selected_export_row_indices:
                messagebox.showinfo("Thông báo", "Chưa có nhân khẩu nào được tích chọn!\n\nVui lòng tích chọn ít nhất 1 nhân khẩu trong bảng trước.")
                return
            self.filter_only_selected = True
        else:
            self.filter_only_selected = False

        self._apply_filters()

    def _toggle_row_selection(self, row_idx):
        """Toggle checkbox state for a single row index."""
        if row_idx in self.selected_export_row_indices:
            self.selected_export_row_indices.remove(row_idx)
            is_chk = False
        else:
            self.selected_export_row_indices.add(row_idx)
            is_chk = True

        item_id = str(row_idx)
        if self.tree.exists(item_id):
            self.tree.set(item_id, "chon", "☑" if is_chk else "☐")

        self._update_select_all_header()
        self._update_selected_count_label()

        # If in "Hiện đã chọn" mode and no more records selected, revert to all
        if self.filter_only_selected and not self.selected_export_row_indices:
            self.filter_only_selected = False
            self._apply_filters()

    def _select_all_for_export(self):
        """Select all currently filtered records for export."""
        if not self.current_filtered_records:
            return
        for r in self.current_filtered_records:
            self.selected_export_row_indices.add(r["row_idx"])
            item_id = str(r["row_idx"])
            if self.tree.exists(item_id):
                self.tree.set(item_id, "chon", "☑")
        self._update_select_all_header()
        self._update_selected_count_label()

    def _deselect_all_for_export(self):
        """Deselect all records for export."""
        self.selected_export_row_indices.clear()
        if self.filter_only_selected:
            self.filter_only_selected = False
            self._apply_filters()
        else:
            for item_id in self.tree.get_children():
                self.tree.set(item_id, "chon", "☐")
            self._update_select_all_header()
            self._update_selected_count_label()

    def _toggle_select_all(self):
        """Toggle select/deselect all for currently visible filtered records."""
        if not self.current_filtered_records:
            return
        visible_indices = set(r["row_idx"] for r in self.current_filtered_records)
        all_visible_selected = visible_indices.issubset(self.selected_export_row_indices)
        if all_visible_selected:
            for r in self.current_filtered_records:
                self.selected_export_row_indices.discard(r["row_idx"])
                item_id = str(r["row_idx"])
                if self.tree.exists(item_id):
                    self.tree.set(item_id, "chon", "☐")
        else:
            for r in self.current_filtered_records:
                self.selected_export_row_indices.add(r["row_idx"])
                item_id = str(r["row_idx"])
                if self.tree.exists(item_id):
                    self.tree.set(item_id, "chon", "☑")
        self._update_select_all_header()
        self._update_selected_count_label()

    def _update_select_all_header(self):
        """Update checkbox icon in column heading based on selection state."""
        if not self.current_filtered_records:
            self.tree.heading("chon", text="☐")
            return
        visible_indices = set(r["row_idx"] for r in self.current_filtered_records)
        if visible_indices and visible_indices.issubset(self.selected_export_row_indices):
            self.tree.heading("chon", text="☑")
        else:
            self.tree.heading("chon", text="☐")

    def _update_selected_count_label(self):
        """Update button state and counter showing number of selected citizens."""
        count = len(self.selected_export_row_indices)
        if hasattr(self, 'btn_open_selected'):
            if count > 0:
                self.btn_open_selected.config(
                    text=f"📋 DS đã chọn ({count})",
                    style="SelectedActive.TButton"
                )
            else:
                self.btn_open_selected.config(
                    text="📋 DS đã chọn để xuất",
                    style="Selected.TButton"
                )
        if hasattr(self, 'lbl_selected_count'):
            if count > 0:
                self.lbl_selected_count.config(text=f"Đã chọn: {count} NK", foreground="#0D9488")
            else:
                self.lbl_selected_count.config(text="Đã chọn: 0 NK", foreground="#64748B")

    def _on_open_selected_dialog(self):
        """Open dedicated popup dialog displaying all selected/checked citizens for export."""
        if not self.selected_export_row_indices:
            messagebox.showinfo(
                "Danh Sách Đã Chọn Để Xuất",
                "Chưa có nhân khẩu nào được tích chọn!\n\n"
                "Cách sử dụng:\n"
                "1. Tích vào ô vuông [ ☐ ] ở đầu dòng của các nhân khẩu cần xuất.\n"
                "2. Bạn có thể tìm kiếm, lọc theo nhiều tiêu chí khác nhau và tích chọn từng người.\n"
                "3. Bấm nút này để xem toàn bộ danh sách đã chọn và xuất file Excel / PDF."
            )
            return

        if not self.manager:
            return

        selected_records = [r for r in self.manager.records if r["row_idx"] in self.selected_export_row_indices]
        for r in selected_records:
            if "tuoi" not in r or r["tuoi"] is None:
                dob_dt = parse_dob(r.get("ngay_sinh"), r.get("ngay_sinh_str"))
                age = calculate_age(dob_dt)
                r["tuoi"] = age
                r["tuoi_str"] = f"{age} t" if age is not None else ""

        SelectedCitizensDialog(
            self,
            self.manager,
            selected_records=selected_records,
            on_remove_callback=self._on_remove_selected_from_dialog,
            on_clear_callback=self._deselect_all_for_export,
            on_export_excel_callback=lambda recs: self._on_export_excel(records_to_export=recs),
            on_export_pdf_callback=lambda recs: self._on_export_pdf(records_to_export=recs),
            on_filter_main_callback=self._filter_main_to_selected
        )

    def _on_remove_selected_from_dialog(self, row_idx):
        """Callback from SelectedCitizensDialog when user removes a single record."""
        self.selected_export_row_indices.discard(row_idx)
        item_id = str(row_idx)
        if self.tree.exists(item_id):
            self.tree.set(item_id, "chon", "☐")
        self._update_select_all_header()
        self._update_selected_count_label()

    def _filter_main_to_selected(self):
        """Filter main treeview to show only selected records."""
        self.filter_only_selected = True
        self._apply_filters()

    def _get_records_for_export(self):
        """Retrieve list of records to export: selected checked records, or confirm to export all filtered."""
        if not self.current_filtered_records:
            messagebox.showwarning("Cảnh báo", "Không có dữ liệu nhân khẩu nào trong danh sách hiện tại!")
            return None

        if self.selected_export_row_indices:
            # First check if visible filtered records contain selections
            selected = [r for r in self.current_filtered_records if r["row_idx"] in self.selected_export_row_indices]
            if not selected and self.manager:
                # Selections may come from other filter states
                selected = [r for r in self.manager.records if r["row_idx"] in self.selected_export_row_indices]
            return selected

        # If no checkbox is checked, ask confirmation to export all currently filtered records
        confirm = messagebox.askyesno(
            "Xác nhận xuất dữ liệu",
            f"Bạn chưa tích chọn nhân khẩu cụ thể nào.\n\n"
            f"Bạn có muốn xuất TOÀN BỘ {len(self.current_filtered_records)} nhân khẩu trong danh sách hiện tại không?"
        )
        if confirm:
            return self.current_filtered_records
        return None

    def _on_tree_click(self, event):
        """Handle click on treeview, especially checkbox column."""
        region = self.tree.identify_region(event.x, event.y)
        if region == "heading":
            col = self.tree.identify_column(event.x)
            if col == "#1":
                self._toggle_select_all()
                return "break"
        elif region == "cell":
            col = self.tree.identify_column(event.x)
            if col == "#1":
                row_id = self.tree.identify_row(event.y)
                if row_id:
                    try:
                        r_idx = int(row_id)
                        self._toggle_row_selection(r_idx)
                        if self.manager:
                            self.selected_record = next((r for r in self.manager.records if r["row_idx"] == r_idx), None)
                    except ValueError:
                        pass
                    return "break"

    def _on_tree_double_click(self, event):
        """Prevent double-click on checkbox column from opening edit dialog."""
        col = self.tree.identify_column(event.x)
        if col == "#1":
            return "break"
        self._on_edit_citizen()

    def _on_tree_space(self, event):
        """Toggle checkbox for currently selected item(s) when space is pressed."""
        sel = self.tree.selection()
        if sel:
            for item_id in sel:
                try:
                    self._toggle_row_selection(int(item_id))
                except ValueError:
                    pass
            return "break"

    def _on_open_select_columns(self):
        """Open dialog to configure export options and customize title/columns."""
        self._show_export_dialog()

    def _set_selected_export_columns(self, selected_keys):
        """Save active selected export column keys."""
        self.selected_export_columns = selected_keys

    def _on_export_excel(self, records_to_export=None):
        """Open export configuration dialog to customize title, date, signature, and export to Excel or PDF."""
        self._show_export_dialog(records_to_export)

    def _on_export_pdf(self, records_to_export=None):
        """Open export configuration dialog to customize title, date, signature, and export to Excel or PDF."""
        self._show_export_dialog(records_to_export)

    def _show_export_dialog(self, records_to_export=None):
        """Show configuration dialog to edit title, organization headers, date, signer, and columns, then export to Excel or PDF."""
        if records_to_export is None:
            records_to_export = self._get_records_for_export()
        if not records_to_export:
            return

        col_defs = self.manager.get_export_column_defs() if self.manager else None
        curr_keys = getattr(self, 'selected_export_columns', [c[0] for c in col_defs] if col_defs else [col[0] for col in EXPORT_COLUMNS_DEF])

        filter_ap = self.cmb_filter_ap.get().strip() if hasattr(self, 'cmb_filter_ap') else ""
        if filter_ap and filter_ap != "Tất cả":
            default_org2 = f"BAN NHÂN DÂN {filter_ap.upper()}"
            if "ẤP" not in default_org2 and "KHU PHỐ" not in default_org2:
                default_org2 = f"BAN NHÂN DÂN ẤP {filter_ap.upper()}"
        else:
            default_org2 = getattr(self, 'last_export_org2', getattr(self, 'excel_org2', getattr(self, 'pdf_org2', "BAN NHÂN DÂN ẤP 1")))

        default_org1 = getattr(self, 'last_export_org1', getattr(self, 'excel_org1', getattr(self, 'pdf_org1', "UBND XÃ PHÚ HÒA ĐÔNG")))
        default_title = getattr(self, 'last_export_title', getattr(self, 'excel_title', getattr(self, 'pdf_title', "DANH SÁCH NHÂN KHẨU")))

        now = datetime.datetime.now()
        default_date = getattr(self, 'last_export_date', f"Phú Hòa Đông, ngày {now.day:02d} tháng {now.month:02d} năm {now.year}")
        default_signer_title = getattr(self, 'last_export_signer_title', "TRƯỞNG ẤP")
        default_signer_name = getattr(self, 'last_export_signer_name', "")
        default_orientation = getattr(self, 'last_export_orientation', getattr(self, 'pdf_orientation', "portrait"))

        def _do_excel(title, org1, org2, date_text, signer_title, signer_name, selected_keys, orientation="portrait", **kwargs):
            self.last_export_title = title
            self.last_export_org1 = org1
            self.last_export_org2 = org2
            self.last_export_date = date_text
            self.last_export_signer_title = signer_title
            self.last_export_signer_name = signer_name
            self.last_export_orientation = orientation
            self.selected_export_columns = selected_keys
            self._generate_excel_file(records_to_export, title, org1, org2, date_text, signer_title, signer_name, selected_keys)

        def _do_pdf(title, org1, org2, orientation, date_text, signer_title, signer_name, selected_keys, **kwargs):
            self.last_export_title = title
            self.last_export_org1 = org1
            self.last_export_org2 = org2
            self.last_export_date = date_text
            self.last_export_signer_title = signer_title
            self.last_export_signer_name = signer_name
            self.last_export_orientation = orientation
            self.selected_export_columns = selected_keys
            self._generate_pdf_file(records_to_export, title, org1, org2, orientation, date_text, signer_title, signer_name, selected_keys)

        dlg_cls = ExportConfigDialog
        if not getattr(sys, "frozen", False):
            try:
                import importlib
                import dialogs as _dialogs_mod
                importlib.reload(_dialogs_mod)
                dlg_cls = _dialogs_mod.ExportConfigDialog
            except Exception:
                pass

        dlg_cls(
            self,
            default_title=default_title,
            default_org1=default_org1,
            default_org2=default_org2,
            default_date=default_date,
            default_signer_title=default_signer_title,
            default_signer_name=default_signer_name,
            default_orientation=default_orientation,
            column_defs=col_defs,
            current_selected_keys=curr_keys,
            on_export_excel_callback=_do_excel,
            on_export_pdf_callback=_do_pdf,
            on_save_callback=self._set_selected_export_columns
        )

    def _generate_excel_file(self, records_to_export, title, org1, org2, date_text, signer_title, signer_name, selected_keys):
        """Generate and save the Excel (.xlsx) file with custom title, organization headers, date, signature, and selected columns."""
        desktop_dir = os.path.join(os.path.expanduser("~"), "Desktop")
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_title = re.sub(r'[\/:*?"<>| ]', '_', title.strip()) or "DanhSach_NhanKhau"
        default_file = os.path.join(desktop_dir, f"{safe_title}_{timestamp}.xlsx")

        file_path = filedialog.asksaveasfilename(
            title="Lưu File Excel",
            initialdir=desktop_dir,
            initialfile=os.path.basename(default_file),
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
        )
        if not file_path:
            return

        try:
            import openpyxl
            from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
            from openpyxl.utils import get_column_letter

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "NhanKhau"
            ws.views.sheetView[0].showGridLines = True

            ws.cell(row=1, column=1, value=org1.upper()).font = Font(name="Calibri", size=11, bold=True)
            ws.cell(row=2, column=1, value=org2.upper()).font = Font(name="Calibri", size=10, italic=True)

            num_cols = len(selected_keys)
            end_col_letter = get_column_letter(max(1, num_cols))

            # National Motto at top right if table is wide enough
            if num_cols >= 5:
                start_motto = max(1, num_cols - 2)
                if num_cols > start_motto:
                    ws.merge_cells(start_row=1, start_column=start_motto, end_row=1, end_column=num_cols)
                    ws.merge_cells(start_row=2, start_column=start_motto, end_row=2, end_column=num_cols)
                m1 = ws.cell(row=1, column=start_motto, value="CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")
                m1.font = Font(name="Calibri", size=10, bold=True)
                m1.alignment = Alignment(horizontal="center", vertical="center")
                m2 = ws.cell(row=2, column=start_motto, value="Độc lập - Tự do - Hạnh phúc")
                m2.font = Font(name="Calibri", size=10, bold=True)
                m2.alignment = Alignment(horizontal="center", vertical="center")

            ws.merge_cells(f"A4:{end_col_letter}4")
            title_c = ws.cell(row=4, column=1, value=title.upper())
            title_c.font = Font(name="Calibri", size=16, bold=True, color="1E40AF")
            title_c.alignment = Alignment(horizontal="center", vertical="center")

            col_def_dict = {}
            if self.manager and self.manager.column_defs:
                for cdef in self.manager.column_defs:
                    col_def_dict[cdef["key"]] = cdef["title"]
            col_def_dict["tuoi_str"] = "Tuổi"
            for k, lbl, _ in EXPORT_COLUMNS_DEF:
                if k not in col_def_dict:
                    col_def_dict[k] = lbl

            headers = [col_def_dict.get(k, k) for k in selected_keys]

            fill_hdr = PatternFill(start_color="1E40AF", end_color="1E40AF", fill_type="solid")
            font_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            thin_side = Side(style='thin', color='CBD5E1')
            border_c = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

            for col_i, h in enumerate(headers, 1):
                cell = ws.cell(row=6, column=col_i, value=h)
                cell.fill = fill_hdr
                cell.font = font_hdr
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = border_c

            r_idx = 7
            for idx, r in enumerate(records_to_export, 1):
                row_vals = []
                for k in selected_keys:
                    k_str = str(k).strip()
                    if k in ("stt", "col_1") or col_def_dict.get(k, "").strip().upper() == "STT":
                        row_vals.append(idx)
                    elif k in ("tuoi_str", "tuoi") or "tuổi" in col_def_dict.get(k, "").lower():
                        val = r.get("tuoi_str") or r.get("tuoi")
                        if not val:
                            dob_dt = parse_dob(r.get("ngay_sinh"), r.get("ngay_sinh_str"))
                            age = calculate_age(dob_dt)
                            val = f"{age} t" if age is not None else ""
                        row_vals.append(str(val or ""))
                    elif "col_values" in r and k in r["col_values"] and r["col_values"][k] is not None and str(r["col_values"][k]).strip() != "":
                        row_vals.append(r["col_values"][k])
                    elif k in r and r[k] is not None and str(r[k]).strip() != "":
                        row_vals.append(r[k])
                    else:
                        key_map = {
                            "col_2": "ho_ten", "col_3": "quan_he", "col_4": "ngay_sinh_str",
                            "col_5": "gioi_tinh", "col_6": "cccd", "col_7": "ngay_cap_str",
                            "col_8": "dia_chi", "col_9": "ap", "col_10": "ghi_chu",
                            "col_11": "sdt", "col_12": "col_l", "col_13": "ghi_chu_khac", "col_14": "ghi_chu_extra"
                        }
                        mapped = key_map.get(k)
                        row_vals.append(r.get(mapped, "") if mapped else "")

                for col_i, val in enumerate(row_vals, 1):
                    key = selected_keys[col_i - 1]
                    c = ws.cell(row=r_idx, column=col_i, value=val)
                    c.font = Font(name="Calibri", size=10)
                    c.border = border_c
                    if key in ("stt", "quan_he", "ngay_sinh_str", "tuoi_str", "gioi_tinh", "cccd", "ngay_cap_str", "ap", "ghi_chu", "sdt"):
                        c.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        c.alignment = Alignment(horizontal="left", vertical="center")
                r_idx += 1

            sum_row = r_idx + 1
            ws.merge_cells(start_row=sum_row, start_column=1, end_row=sum_row, end_column=num_cols)
            s_cell = ws.cell(row=sum_row, column=1, value=f"TỔNG CỘNG: {len(records_to_export)} nhân khẩu")
            s_cell.font = Font(name="Calibri", size=11, bold=True, color="1E40AF")
            s_cell.alignment = Alignment(horizontal="left", vertical="center")

            # Signatures block
            sig_row = sum_row + 2
            
            def set_sig_cell(r, start_c, end_c, text, font, alignment):
                if end_c > start_c:
                    ws.merge_cells(start_row=r, start_column=start_c, end_row=r, end_column=end_c)
                c = ws.cell(row=r, column=start_c, value=text)
                c.font = font
                c.alignment = alignment

            # Left side: NGƯỜI LẬP BIỂU
            left_start = 1
            left_end = min(2, num_cols) if num_cols >= 4 else 1
            set_sig_cell(sig_row + 1, left_start, left_end, "NGƯỜI LẬP BIỂU", Font(name="Calibri", size=11, bold=True), Alignment(horizontal="center", vertical="center"))
            set_sig_cell(sig_row + 2, left_start, left_end, "(Ký, ghi rõ họ tên)", Font(name="Calibri", size=10, italic=True), Alignment(horizontal="center", vertical="center"))

            # Right side: Ngày tháng & TRƯỞNG ẤP
            right_start = max(left_end + 1, num_cols - 2 if num_cols >= 6 else (num_cols - 1 if num_cols >= 4 else num_cols))
            right_end = num_cols
            if date_text:
                set_sig_cell(sig_row, right_start, right_end, date_text, Font(name="Calibri", size=11, italic=True), Alignment(horizontal="center", vertical="center"))
            set_sig_cell(sig_row + 1, right_start, right_end, (signer_title or "TRƯỞNG ẤP").upper(), Font(name="Calibri", size=11, bold=True), Alignment(horizontal="center", vertical="center"))
            set_sig_cell(sig_row + 2, right_start, right_end, "(Ký, ghi rõ họ tên)", Font(name="Calibri", size=10, italic=True), Alignment(horizontal="center", vertical="center"))
            if signer_name:
                set_sig_cell(sig_row + 6, right_start, right_end, signer_name, Font(name="Calibri", size=11, bold=True), Alignment(horizontal="center", vertical="center"))

            for col in ws.columns:
                max_len = max(len(str(cell.value or '')) for cell in col if cell.row <= sum_row)
                col_letter = get_column_letter(col[0].column)
                ws.column_dimensions[col_letter].width = max(max_len + 3, 11)

            wb.save(file_path)

            resp = messagebox.askyesno(
                "Xuất Excel Thành Công",
                f"Đã xuất danh sách {len(records_to_export)} nhân khẩu ({num_cols} cột) ra file Excel:\n{file_path}\n\nBạn có muốn mở file Excel vừa xuất ngay bây giờ không?"
            )
            if resp:
                try:
                    os.startfile(file_path)
                except Exception:
                    pass

        except Exception as e:
            messagebox.showerror("Lỗi Xuất Excel", f"Không thể xuất file Excel: {e}")

    def _generate_pdf_file(self, records_to_export, title, org1, org2, orientation="portrait", date_text="", signer_title="TRƯỞNG ẤP", signer_name="", selected_keys=None):
        """Generate and save the PDF file with custom title, organization headers, date, signature, and orientation."""
        desktop_dir = os.path.join(os.path.expanduser("~"), "Desktop")
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_title = re.sub(r'[\/:*?"<>| ]', '_', title.strip()) or "DanhSach_NhanKhau"
        default_file = os.path.join(desktop_dir, f"{safe_title}_{timestamp}.pdf")

        file_path = filedialog.asksaveasfilename(
            title="Lưu File PDF",
            initialdir=desktop_dir,
            initialfile=os.path.basename(default_file),
            defaultextension=".pdf",
            filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")]
        )
        if not file_path:
            return

        try:
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib import colors
            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
            from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
            from reportlab.pdfbase import pdfmetrics
            from reportlab.pdfbase.ttfonts import TTFont

            def register_font():
                font_paths = [
                    "C:\\Windows\\Fonts\\arial.ttf",
                    "C:\\Windows\\Fonts\\segoeui.ttf",
                    "C:\\Windows\\Fonts\\times.ttf"
                ]
                for fp in font_paths:
                    if os.path.exists(fp):
                        try:
                            pdfmetrics.registerFont(TTFont('VietnameseFont', fp))
                            return 'VietnameseFont'
                        except Exception:
                            pass
                return 'Helvetica'

            font_name = register_font()

            # Orientation & Layout setup
            if orientation == "landscape":
                page_size = landscape(A4)
                right_margin, left_margin = 25, 25
                top_margin, bottom_margin = 25, 25
                avail_w = 792
                hdr_col_widths = [390, 402]
                sig_col_widths = [390, 402]
            else:
                page_size = A4
                right_margin, left_margin = 20, 20
                top_margin, bottom_margin = 25, 25
                avail_w = 555
                hdr_col_widths = [265, 290]
                sig_col_widths = [270, 285]

            doc = SimpleDocTemplate(
                file_path, pagesize=page_size,
                rightMargin=right_margin, leftMargin=left_margin,
                topMargin=top_margin, bottomMargin=bottom_margin
            )
            elements = []
            styles = getSampleStyleSheet()

            hdr_left = ParagraphStyle('HLeft', parent=styles['Normal'], fontName=font_name, fontSize=9.5, leading=14)
            hdr_right = ParagraphStyle('HRight', parent=styles['Normal'], fontName=font_name, fontSize=9.5, leading=14, alignment=1)

            l_text = f"<b>{org1.upper()}</b><br/><b>{org2.upper()}</b>"
            r_text = "<b>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b><br/><b>Độc lập - Tự do - Hạnh phúc</b><br/>-------------------"

            t_hdr = Table([[Paragraph(l_text, hdr_left), Paragraph(r_text, hdr_right)]], colWidths=hdr_col_widths)
            t_hdr.setStyle(TableStyle([
                ('VALIGN', (0,0), (-1,-1), 'TOP'),
                ('ALIGN', (1,0), (1,0), 'CENTER'),
            ]))
            elements.append(t_hdr)
            elements.append(Spacer(1, 14))

            # Custom Title (No subtitle "Tất cả nhân khẩu" as requested by user!)
            title_style = ParagraphStyle(
                'DocTitle', parent=styles['Heading1'],
                fontName=font_name, fontSize=15, leading=18,
                alignment=1, textColor=colors.HexColor('#1E40AF')
            )
            elements.append(Paragraph(title.upper(), title_style))
            elements.append(Spacer(1, 14))

            # Build title mapping from manager or fallback definitions
            cdef_title_map = {}
            if self.manager and self.manager.column_defs:
                for cdef in self.manager.column_defs:
                    cdef_title_map[cdef["key"]] = cdef["title"]
            cdef_title_map["tuoi_str"] = "Tuổi"
            cdef_title_map["stt"] = "STT"

            for k, lbl, _ in EXPORT_COLUMNS_DEF:
                if k not in cdef_title_map:
                    clean_lbl = re.sub(r'\(.*?\)', '', lbl).strip()
                    cdef_title_map[k] = clean_lbl

            active_keys = list(selected_keys) if selected_keys else []
            if not active_keys:
                active_keys = ["col_1", "col_2", "col_3", "col_4", "tuoi_str", "col_5", "col_6", "col_8", "col_9", "col_10"]

            pdf_cols = []
            for k in active_keys:
                clean_title = cdef_title_map.get(k, k)
                if clean_title.startswith("col_"):
                    clean_title = f"Cột {k.replace('col_', '')}"
                
                t_low = clean_title.lower()
                k_low = str(k).lower()

                # Dynamic column weight
                if any(w in t_low for w in ["địa chỉ", "nơi đk", "nơi thường trú", "dia_chi", "nơi ở"]):
                    weight = 135
                elif any(w in t_low for w in ["họ và tên", "họ tên", "ho_ten"]):
                    weight = 110
                elif any(w in t_low for w in ["cccd", "cmnd", "ddcn", "định danh"]):
                    weight = 75
                elif any(w in t_low for w in ["stt"]) or k_low in ("stt", "col_1"):
                    weight = 26
                elif any(w in t_low for w in ["tuổi"]) or k_low in ("tuoi_str", "tuoi"):
                    weight = 28
                elif any(w in t_low for w in ["giới tính"]) or clean_title.strip().upper() == "GT" or k_low in ("gt", "gioi_tinh", "col_5"):
                    weight = 26
                elif any(w in t_low for w in ["ngày sinh", "ngày cấp"]) or clean_title.strip().upper() == "NS" or k_low in ("ns", "ngay_sinh", "ngay_sinh_str", "ngay_cap", "ngay_cap_str"):
                    weight = 52
                elif any(w in t_low for w in ["cư trú", "quan hệ", "ấp", "sđt", "ksk"]):
                    weight = 55
                elif any(w in t_low for w in ["ghi chú", "lý do", "chính sách"]):
                    weight = 85
                else:
                    weight = 65

                # Dynamic text alignment
                if any(w in t_low for w in ["họ và tên", "họ tên", "địa chỉ", "nơi đk", "nơi ở", "lý do", "chính sách"]):
                    align = "left"
                elif any(w in t_low for w in ["ghi chú"]) and not any(w in t_low for w in ["loại cư trú", "cư trú"]):
                    align = "left"
                else:
                    align = "center"

                def make_extractor(col_key, title_text):
                    t_l = title_text.lower()
                    def _extract(idx, r):
                        if col_key in ("stt", "col_1") or t_l.strip().upper() == "STT":
                            return str(idx)
                        if col_key in ("tuoi_str", "tuoi") or "tuổi" in t_l:
                            val = r.get("tuoi_str") or r.get("tuoi")
                            if not val:
                                dob_dt = parse_dob(r.get("ngay_sinh"), r.get("ngay_sinh_str"))
                                age = calculate_age(dob_dt)
                                val = f"{age} t" if age is not None else ""
                            return str(val or "")
                        # 1. Dynamic excel col_values
                        if "col_values" in r and col_key in r["col_values"]:
                            v = r["col_values"][col_key]
                            if v is not None and str(v).strip() != "":
                                return str(v).strip()
                        # 2. Direct attribute in r
                        if col_key in r and r[col_key] is not None and str(r[col_key]).strip() != "":
                            return str(r[col_key]).strip()
                        # 3. Fallback standard mappings
                        key_map = {
                            "col_2": "ho_ten", "col_3": "quan_he", "col_4": "ngay_sinh_str",
                            "col_5": "gioi_tinh", "col_6": "cccd", "col_7": "ngay_cap_str",
                            "col_8": "dia_chi", "col_9": "ap", "col_10": "ghi_chu",
                            "col_11": "sdt", "col_12": "col_l", "col_13": "ghi_chu_khac", "col_14": "ghi_chu_extra"
                        }
                        mapped_attr = key_map.get(col_key)
                        if mapped_attr and mapped_attr in r:
                            v = r.get(mapped_attr)
                            if v is not None:
                                return str(v).strip()
                        return ""
                    return _extract

                pdf_cols.append({
                    "key": k,
                    "title": clean_title,
                    "weight": weight,
                    "align": align,
                    "extractor": make_extractor(k, clean_title)
                })

            # Calculate proportional widths to fill available table width
            total_weight = sum(col["weight"] for col in pdf_cols)
            col_widths = [max(20, int((col["weight"] / total_weight) * avail_w)) for col in pdf_cols]
            widest_idx = max(range(len(pdf_cols)), key=lambda i: pdf_cols[i]["weight"])
            col_widths[widest_idx] += (avail_w - sum(col_widths))

            headers = [col["title"] for col in pdf_cols]
            col_hdr_s = ParagraphStyle('CHdr', parent=styles['Normal'], fontName=font_name, fontSize=8.5, leading=10, alignment=1, textColor=colors.white)
            col_cell_s = ParagraphStyle('CCell', parent=styles['Normal'], fontName=font_name, fontSize=8, leading=10)
            col_cell_c = ParagraphStyle('CCellC', parent=styles['Normal'], fontName=font_name, fontSize=8, leading=10, alignment=1)

            import html
            table_data = [[Paragraph(f"<b>{html.escape(h)}</b>", col_hdr_s) for h in headers]]

            for idx, r in enumerate(records_to_export, 1):
                row = []
                for col in pdf_cols:
                    raw_val = col["extractor"](idx, r)
                    val_str = html.escape(str(raw_val or "")).replace("\n", "<br/>")
                    style_to_use = col_cell_s if col["align"] == "left" else col_cell_c
                    row.append(Paragraph(val_str, style_to_use))
                table_data.append(row)

            t_table = Table(table_data, colWidths=col_widths, repeatRows=1)
            t_table.setStyle(TableStyle([
                ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1E40AF')),
                ('ALIGN', (0,0), (-1,0), 'CENTER'),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#CBD5E1')),
                ('TOPPADDING', (0,0), (-1,-1), 3),
                ('BOTTOMPADDING', (0,0), (-1,-1), 3),
            ]))
            elements.append(t_table)
            elements.append(Spacer(1, 10))

            sum_s = ParagraphStyle('SumS', parent=styles['Normal'], fontName=font_name, fontSize=9.5, leading=13)
            elements.append(Paragraph(f"<b>Tổng số nhân khẩu:</b> {len(records_to_export)} người", sum_s))
            elements.append(Spacer(1, 15))

            now_str = date_text or datetime.datetime.now().strftime("Ngày %d tháng %m năm %Y")
            signer_lbl = (signer_title or "TRƯỞNG ẤP").upper()

            sig_cell_l = ParagraphStyle('SigL', parent=styles['Normal'], fontName=font_name, fontSize=9.5, leading=14, alignment=1)
            sig_cell_r = ParagraphStyle('SigR', parent=styles['Normal'], fontName=font_name, fontSize=9.5, leading=14, alignment=1)

            sig_l = "<b>NGƯỜI LẬP BIỂU</b><br/><i>(Ký, ghi rõ họ tên)</i>"
            sig_r = f"<i>{now_str}</i><br/><b>{signer_lbl}</b><br/><i>(Ký, ghi rõ họ tên)</i>"

            if signer_name:
                sig_r += f"<br/><br/><br/><br/><b>{signer_name}</b>"
            else:
                sig_r += "<br/><br/><br/><br/>"

            t_sig = Table([[Paragraph(sig_l, sig_cell_l), Paragraph(sig_r, sig_cell_r)]], colWidths=sig_col_widths)
            t_sig.setStyle(TableStyle([
                ('VALIGN', (0,0), (-1,-1), 'TOP'),
                ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ]))
            elements.append(t_sig)

            doc.build(elements)

            resp = messagebox.askyesno(
                "Xuất PDF Thành Công",
                f"Đã xuất {len(records_to_export)} nhân khẩu ra file PDF:\n{file_path}\n\nBạn có muốn mở file PDF vừa xuất ngay bây giờ không?"
            )
            if resp:
                try:
                    os.startfile(file_path)
                except Exception:
                    pass

        except Exception as e:
            messagebox.showerror("Lỗi Xuất PDF", f"Không thể xuất file PDF: {e}")

    def _on_tree_select(self, event):
        """Triggered when a row is selected in the main data table."""
        selected_items = self.tree.selection()
        if not selected_items or not self.manager:
            return

        row_idx = int(selected_items[0])
        rec = next((r for r in self.manager.records if r["row_idx"] == row_idx), None)
        if rec:
            self.selected_record = rec
            # Only update Household Dialog if it is already opened by the user
            if hasattr(self, 'household_dialog') and self.household_dialog and self.household_dialog.winfo_exists():
                ma_ho = rec.get("ma_ho", "")
                members = self.manager.get_household_members(rec["dia_chi"], ma_ho=ma_ho)
                self.household_dialog.display_household(rec["dia_chi"], members, ma_ho=ma_ho)
                self.household_dialog.lift()

    def _show_household_dialog(self, dia_chi, members, ma_ho=""):
        """Open or update HouseholdDialog popup window."""
        if hasattr(self, 'household_dialog') and self.household_dialog and self.household_dialog.winfo_exists():
            self.household_dialog.display_household(dia_chi, members, ma_ho=ma_ho)
            self.household_dialog.lift()
        else:
            dlg_cls = HouseholdDialog
            if not getattr(sys, "frozen", False):
                try:
                    import importlib
                    import household_form_export
                    import household_panel
                    importlib.reload(household_form_export)
                    importlib.reload(household_panel)
                    dlg_cls = household_panel.HouseholdDialog
                except Exception:
                    pass
            self.household_dialog = dlg_cls(
                self,
                self.manager,
                dia_chi=dia_chi,
                members_list=members,
                on_update_callback=self._on_data_modified,
                ma_ho=ma_ho
            )

    def _on_open_household_dialog(self):
        """Explicitly open household dialog for selected record."""
        if not self.selected_record:
            selected_items = self.tree.selection()
            if selected_items and self.manager:
                row_idx = int(selected_items[0])
                self.selected_record = next((r for r in self.manager.records if r["row_idx"] == row_idx), None)
        if not self.selected_record:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn một nhân khẩu trong bảng trước!")
            return
        ma_ho = self.selected_record.get("ma_ho", "")
        members = self.manager.get_household_members(self.selected_record["dia_chi"], ma_ho=ma_ho)
        self._show_household_dialog(self.selected_record["dia_chi"], members, ma_ho=ma_ho)

    def _on_add_citizen(self):
        """Open dialog to add a new citizen."""
        if not self.manager:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn file Excel dữ liệu trước!")
            return
        CitizenDialog(self, self.manager, record=None, on_success_callback=self._on_data_modified)

    def _get_currently_selected_record(self):
        """Retrieve active selected record from either Household dialog or Main tree."""
        if not self.manager:
            return None

        # Check Household Dialog selection first if open
        try:
            if hasattr(self, 'household_dialog') and self.household_dialog and self.household_dialog.winfo_exists():
                if self.household_dialog.selected_member:
                    return self.household_dialog.selected_member
        except Exception:
            pass

        # Check Main Tree selection
        try:
            main_sel = self.tree.selection()
            if main_sel:
                row_idx = int(main_sel[0])
                rec = next((r for r in self.manager.records if r["row_idx"] == row_idx), None)
                if rec:
                    return rec
        except Exception:
            pass

        return self.selected_record

    def _on_edit_citizen(self):
        """Open dialog to edit selected citizen."""
        if not self.manager:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn file Excel dữ liệu trước!")
            return

        rec = self._get_currently_selected_record()
        if not rec:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn một nhân khẩu trong bảng để sửa!")
            return

        self.selected_record = rec
        CitizenDialog(self, self.manager, record=rec, on_success_callback=self._on_data_modified)

    def _on_delete_citizen(self):
        """Delete selected citizen directly from Excel file after confirmation."""
        if not self.manager:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn file Excel dữ liệu trước!")
            return

        rec = self._get_currently_selected_record()
        if not rec:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn một nhân khẩu trong bảng để xóa!")
            return

        self.selected_record = rec
        confirm = messagebox.askyesno(
            "Xác nhận xóa nhân khẩu",
            f"Bạn có chắc chắn muốn xóa nhân khẩu sau khỏi file Excel?\n\n"
            f"• Họ và tên: {rec.get('ho_ten', '')}\n"
            f"• CCCD: {rec.get('cccd', '')}\n"
            f"• Địa chỉ: {rec.get('dia_chi', '')}\n\n"
            f"Hành động này sẽ xóa trực tiếp dòng dữ liệu trong file Excel và tự động đánh lại số thứ tự (STT)."
        )
        if not confirm:
            return

        try:
            success = self.manager.delete_record(rec["row_idx"])
            if success:
                messagebox.showinfo("Thành công", f"Đã xóa nhân khẩu '{rec.get('ho_ten', '')}' thành công!\nFile Excel và bản sao lưu đã được cập nhật.")
                self.selected_export_row_indices.discard(rec["row_idx"])
                self._on_data_modified()
            else:
                messagebox.showerror("Lỗi xóa dữ liệu", "Không thể xóa dòng dữ liệu trong file Excel.")
        except FileLockedError as fe:
            messagebox.showerror("File đang mở", str(fe))
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể xóa nhân khẩu: {e}")

    def _on_open_report(self):
        """Open summary population report dialog."""
        if not self.manager:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn file Excel dữ liệu trước!")
            return
        SummaryReportDialog(self, self.manager)

    def _on_open_cloud_sync(self):
        """Open 2-way Supabase Cloud Sync dialog (AES-256-GCM)."""
        if not self.manager or not self.manager.excel_path:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn file Excel dữ liệu trước khi đồng bộ Cloud!")
            return
        CloudSyncDialog(self, self.manager, on_synced_callback=self._on_data_modified)


class CloudSyncDialog(tk.Toplevel):
    """Hộp thoại đồng bộ 2 chiều Supabase Cloud (AES-256-GCM) giữa Điện thoại và Phần mềm Máy tính."""

    def __init__(self, parent, manager, on_synced_callback=None):
        super().__init__(parent)
        self.parent = parent
        self.manager = manager
        self.on_synced_callback = on_synced_callback
        self._busy = False

        self.title("☁️ ĐỒNG BỘ CLOUD (ĐIỆN THOẠI ⇄ MÁY TÍNH)")
        self.resizable(True, True)
        self.transient(parent)
        self.grab_set()
        self.configure(bg="#F8FAFC")

        self._build_ui()
        self._fit_and_center_window()

    def _safe_after(self, fn):
        try:
            if self.winfo_exists():
                self.after(0, fn)
        except Exception:
            pass

    def _fit_and_center_window(self):
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(max(600, self.winfo_reqwidth() + 24), sw - 60)
        h = min(max(580, self.winfo_reqheight() + 24), sh - 80)
        self.minsize(560, min(560, h))
        pw, ph = self.parent.winfo_width(), self.parent.winfo_height()
        px, py = self.parent.winfo_rootx(), self.parent.winfo_rooty()
        x = max(10, min(px + (pw - w) // 2, sw - w - 10))
        y = max(10, min(py + (ph - h) // 2, sh - h - 40))
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        hdr = tk.Frame(self, bg="#0B3D91", padx=18, pady=12)
        hdr.pack(fill=tk.X)
        tk.Label(
            hdr,
            text="☁️ ĐỒNG BỘ DỮ LIỆU MÃ HÓA (AES-256-GCM)",
            font=("Segoe UI", 12, "bold"),
            bg="#0B3D91",
            fg="#FFFFFF",
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            hdr,
            text="Đồng bộ nhân khẩu & Phiếu thu tin Ô 1–8 giữa App điện thoại và file Excel máy tính.",
            font=("Segoe UI", 9),
            bg="#0B3D91",
            fg="#DBEAFE",
            anchor="w",
        ).pack(fill=tk.X, pady=(2, 0))

        body = tk.Frame(self, bg="#F8FAFC", padx=18, pady=14)
        body.pack(fill=tk.BOTH, expand=True)

        # Credentials Box
        cred_box = tk.LabelFrame(
            body,
            text=" Tài khoản Cloud Supabase ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#0B3D91",
            padx=12,
            pady=10,
        )
        cred_box.pack(fill=tk.X, pady=(0, 10))

        self.var_email = tk.StringVar(value=getattr(self.parent, "_cloud_email", "") or "")
        self.var_password = tk.StringVar(value="")
        self.var_vault_pass = tk.StringVar(value=getattr(self.parent, "_cloud_vault_pass", "") or "")

        tk.Label(cred_box, text="Email tài khoản Cloud:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#334155").grid(row=0, column=0, sticky="w", pady=4)
        ent_email = tk.Entry(cred_box, textvariable=self.var_email, font=("Segoe UI", 10), width=36, relief="solid", bd=1)
        ent_email.grid(row=0, column=1, sticky="ew", padx=(8, 0), pady=4)

        has_session = bool(getattr(self.parent, "_cloud_session", None))
        lbl_pw_text = "Mật khẩu đăng nhập:" if not has_session else "Mật khẩu đăng nhập (để trống nếu giữ phiên):"
        tk.Label(cred_box, text=lbl_pw_text, font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#334155").grid(row=1, column=0, sticky="w", pady=4)
        ent_pw = tk.Entry(cred_box, textvariable=self.var_password, show="•", font=("Segoe UI", 10), width=36, relief="solid", bd=1)
        ent_pw.grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=4)

        tk.Label(cred_box, text="Mật khẩu khóa dữ liệu Cloud:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#334155").grid(row=2, column=0, sticky="w", pady=4)
        ent_vp = tk.Entry(cred_box, textvariable=self.var_vault_pass, show="•", font=("Segoe UI", 10), width=36, relief="solid", bd=1)
        ent_vp.grid(row=2, column=1, sticky="ew", padx=(8, 0), pady=4)

        cred_box.columnconfigure(1, weight=1)

        # Auto-push toggle
        self.var_auto_push = tk.BooleanVar(value=bool(getattr(self.parent, "_auto_cloud_push_enabled", True)))
        chk_auto = tk.Checkbutton(
            body,
            text="Tự động đẩy lên Cloud mỗi khi lưu trên máy tính (sau khi đã đăng nhập Cloud)",
            variable=self.var_auto_push,
            command=lambda: setattr(self.parent, "_auto_cloud_push_enabled", bool(self.var_auto_push.get())),
            font=("Segoe UI", 9, "bold"),
            bg="#F8FAFC",
            fg="#0F172A",
            activebackground="#F8FAFC",
            selectcolor="#FFFFFF",
            anchor="w",
        )
        chk_auto.pack(fill=tk.X, pady=(0, 6))

        # Status & Check button
        meta_row = tk.Frame(body, bg="#F8FAFC")
        meta_row.pack(fill=tk.X, pady=(0, 8))
        self.lbl_meta = tk.Label(
            meta_row,
            text="Trạng thái: Chưa kiểm tra bản dữ liệu trên Cloud." if not has_session else f"Đang đăng nhập: {self.parent._cloud_session['user']['email']}",
            font=("Segoe UI", 9, "italic"),
            bg="#F8FAFC",
            fg="#475569",
            anchor="w",
        )
        self.lbl_meta.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.btn_check = ttk.Button(meta_row, text="Kiểm tra Cloud", command=self._on_check_cloud, style="Refresh.TButton")
        self.btn_check.pack(side=tk.RIGHT)

        # Action Buttons
        btn_frame = tk.Frame(body, bg="#F8FAFC")
        btn_frame.pack(fill=tk.X, pady=(4, 8))

        self.btn_pull = tk.Button(
            btn_frame,
            text="⬇  1. TẢI CẬP NHẬT TỪ ĐIỆN THOẠI / CLOUD VỀ MÁY TÍNH",
            font=("Segoe UI", 10, "bold"),
            bg="#1D4ED8",
            fg="#FFFFFF",
            activebackground="#1E40AF",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=12,
            pady=10,
            cursor="hand2",
            command=self._on_pull,
        )
        self.btn_pull.pack(fill=tk.X, pady=(0, 8))

        self.btn_push = tk.Button(
            btn_frame,
            text="⬆  2. ĐẨY DỮ LIỆU MÁY TÍNH LÊN CLOUD (SANG ĐIỆN THOẠI)",
            font=("Segoe UI", 10, "bold"),
            bg="#D97706",
            fg="#FFFFFF",
            activebackground="#B45309",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=12,
            pady=10,
            cursor="hand2",
            command=self._on_push,
        )
        self.btn_push.pack(fill=tk.X)

        self.progress = ttk.Progressbar(body, mode="indeterminate")
        self.progress.pack(fill=tk.X, pady=(10, 0))

        self.lbl_status = tk.Label(
            body,
            text="Lưu ý: Khi tải về máy tính, phần mềm tự động sao lưu Excel vào thư mục Backup_YYYY_MM.\nKhi đẩy lên Cloud, Lịch họp trên điện thoại luôn được giữ nguyên.",
            font=("Segoe UI", 9),
            bg="#EFF6FF",
            fg="#1E3A8A",
            justify="left",
            anchor="w",
            padx=10,
            pady=8,
            relief="solid",
            bd=1,
            wraplength=540,
        )
        self.lbl_status.pack(fill=tk.X, pady=(6, 0))

        foot = tk.Frame(body, bg="#F8FAFC")
        foot.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(foot, text="Đóng", command=self.destroy, style="Cancel.TButton").pack(side=tk.RIGHT)

        if not self.var_email.get().strip():
            ent_email.focus_set()
        elif not has_session and not self.var_password.get():
            ent_pw.focus_set()
        else:
            ent_vp.focus_set()

    def _set_busy(self, busy, status_text=None, fg="#1E3A8A"):
        self._busy = busy
        state_str = "disabled" if busy else "normal"
        for w in (self.btn_pull, self.btn_push, self.btn_check):
            try:
                w.config(state=state_str)
            except Exception:
                pass
        try:
            if busy:
                self.progress.start(12)
            else:
                self.progress.stop()
        except Exception:
            pass
        if status_text is not None:
            try:
                self.lbl_status.config(text=status_text, fg=fg)
            except Exception:
                pass

    def _show_error(self, err_msg, prefix="Lỗi"):
        self._set_busy(False, f"❌ {prefix}: {err_msg}", fg="#BE123C")
        try:
            messagebox.showerror("Lỗi đồng bộ Cloud", f"{prefix}:\n\n{err_msg}", parent=self)
        except Exception:
            pass

    def _ensure_session(self, email, pw, current_session):
        """Pure helper — safe to call from a background thread (never touches tk widgets/StringVars)."""
        import cloud_sync_desktop as csd

        email = str(email or "").strip()
        pw = str(pw or "")
        if (
            current_session
            and (not email or email.lower() == str(current_session["user"].get("email", "")).lower())
            and not pw
        ):
            return current_session, False
        if not email or not pw:
            raise ValueError("Vui lòng nhập Email và Mật khẩu đăng nhập Cloud.")
        session = csd.sign_in_supabase(email, pw)
        csd.save_desktop_cloud_session(session, remember_days=10)
        return session, True

    def _store_session_on_main(self, session):
        self.parent._cloud_session = session
        self.parent._cloud_email = session["user"]["email"]

    def _on_check_cloud(self):
        if self._busy:
            return
        import threading
        import cloud_sync_desktop as csd

        email = self.var_email.get().strip()
        pw = self.var_password.get()
        cur_session = getattr(self.parent, "_cloud_session", None)
        self._set_busy(True, "1/2 Đang xác thực tài khoản Cloud...")

        def worker():
            try:
                session, _is_new = self._ensure_session(email, pw, cur_session)
                self._safe_after(lambda s=session: self._store_session_on_main(s))
                self._safe_after(lambda: self.lbl_status.config(text="2/2 Đang kiểm tra dữ liệu trên Cloud..."))
                meta = csd.fetch_cloud_vault_meta(session)
                self._safe_after(lambda s=session, m=meta: self._finish_check(s, m))
            except Exception as e:
                err_msg = str(e)
                self._safe_after(lambda em=err_msg: self._show_error(em, "Không thể kiểm tra Cloud"))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_check(self, session, meta):
        self._store_session_on_main(session)
        if meta.get("exists"):
            upd = meta.get("updated_at", "")
            by = meta.get("updated_by_name", "")
            cnt = meta.get("record_count", 0)
            self.lbl_meta.config(text=f"Cloud: {cnt:,} hồ sơ · Cập nhật: {upd[:19].replace('T', ' ')} ({by})")
            self._set_busy(False, f"✔ Đã kết nối tài khoản {session['user']['email']}. Phát hiện {cnt:,} hồ sơ trên Cloud.", fg="#047857")
        else:
            self.lbl_meta.config(text="Cloud: Chưa có dữ liệu.")
            self._set_busy(False, f"✔ Đã kết nối {session['user']['email']}, chưa có bản dữ liệu nào trên Cloud.", fg="#B45309")

    def _on_pull(self):
        if self._busy:
            return
        email = self.var_email.get().strip()
        pw = self.var_password.get()
        vault_pass = self.var_vault_pass.get()
        cur_session = getattr(self.parent, "_cloud_session", None)
        if len(vault_pass.strip()) < 6:
            messagebox.showwarning("Thiếu mật khẩu khóa", "Vui lòng nhập Mật khẩu khóa dữ liệu Cloud (tối thiểu 6 ký tự).", parent=self)
            return
        try:
            self.manager.check_file_writable()
        except FileLockedError as fe:
            messagebox.showerror("File Excel đang mở", str(fe), parent=self)
            return

        import threading
        import cloud_sync_desktop as csd

        self._set_busy(True, "1/3 Đang đăng nhập tài khoản Cloud...")

        def worker():
            try:
                session, _is_new = self._ensure_session(email, pw, cur_session)
                self._safe_after(lambda s=session: self._store_session_on_main(s))
                self._safe_after(lambda: self.lbl_status.config(text="2/3 Đang tải & giải mã AES-256-GCM từ Cloud..."))
                res = csd.pull_encrypted_vault(session, vault_pass)
                self._safe_after(lambda: self.lbl_status.config(text="3/3 Đang cập nhật Excel & Phiếu thu tin..."))
                stats = csd.apply_cloud_payload_to_desktop(
                    self.manager,
                    res["payload"],
                    progress_cb=lambda msg: self._safe_after(lambda m=msg: self.lbl_status.config(text=m)),
                )
                self._safe_after(lambda s=session, vp=vault_pass, r=res, st=stats: self._finish_pull(s, vp, r, st))
            except Exception as e:
                err_msg = str(e)
                self._safe_after(lambda em=err_msg: self._show_error(em, "Lỗi tải cập nhật"))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_pull(self, session, vault_pass, res, stats):
        self._store_session_on_main(session)
        self.parent._cloud_vault_pass = vault_pass
        ep = res.get("payload") or {}
        extras = {}
        if isinstance(ep.get("meetings"), list):
            extras["meetings"] = ep["meetings"]
        if isinstance(ep.get("reportHeader"), dict):
            extras["reportHeader"] = ep["reportHeader"]
        self.parent._last_cloud_extras = extras

        self.parent._suppress_auto_cloud_push = True
        try:
            if callable(self.on_synced_callback):
                self.on_synced_callback()
        finally:
            self.parent._suppress_auto_cloud_push = False
        try:
            self.parent._desktop_dirty_cloud = False
            self.parent.btn_cloud_sync.config(text="☁️ ĐỒNG BỘ CLOUD ✔")
        except Exception:
            pass
        msg = (
            f"Đã tải cập nhật từ Cloud ({res.get('scope_key', '')}) thành công!\n\n"
            f"• Nhân khẩu cập nhật: {stats['updated_citizens']}\n"
            f"• Nhân khẩu thêm mới: {stats['added_citizens']}\n"
            f"• Ô 1–8 (đánh dấu tháng): {stats['synced_marks']}\n"
            f"• Chi tiết ô (Ngày chết, BPTT...): {stats['synced_fields']}\n"
            f"• Tổng số dòng hiện tại: {stats['desktop_total']:,}"
        )
        if stats.get("backup_path"):
            msg += f"\n\nBản sao lưu an toàn đã tạo tại:\n{stats['backup_path']}"
        self._set_busy(False, f"✔ Đã đồng bộ xong về máy tính ({stats['updated_citizens']} cập nhật, {stats['added_citizens']} mới, {stats['synced_marks']} mục Ô 1–8).", fg="#047857")
        messagebox.showinfo("Đồng bộ thành công", msg, parent=self)

    def _on_push(self):
        if self._busy:
            return
        email = self.var_email.get().strip()
        pw = self.var_password.get()
        vault_pass = self.var_vault_pass.get()
        cur_session = getattr(self.parent, "_cloud_session", None)
        if len(vault_pass.strip()) < 6:
            messagebox.showwarning("Thiếu mật khẩu khóa", "Vui lòng nhập Mật khẩu khóa dữ liệu Cloud (tối thiểu 6 ký tự).", parent=self)
            return

        import threading
        import cloud_sync_desktop as csd

        self._set_busy(True, "1/3 Đang đăng nhập tài khoản Cloud...")

        def worker():
            try:
                session, _is_new = self._ensure_session(email, pw, cur_session)
                self._safe_after(lambda s=session: self._store_session_on_main(s))
                self._safe_after(lambda: self.lbl_status.config(text="2/3 Đang đọc Excel + Phiếu thu tin & giữ nguyên Lịch họp..."))
                existing_payload = None
                try:
                    existing_res = csd.pull_encrypted_vault(session, vault_pass)
                    existing_payload = existing_res.get("payload")
                except Exception:
                    existing_payload = None
                self.manager.flush_pending_writes()
                payload = csd.export_desktop_to_cloud_payload(self.manager, existing_cloud_payload=existing_payload)
                self._safe_after(lambda: self.lbl_status.config(text="3/3 Đang mã hóa AES-256-GCM và đẩy lên Cloud..."))
                res = csd.push_encrypted_vault(session, vault_pass, payload)
                kept = bool(existing_payload and existing_payload.get("meetings"))
                self._safe_after(lambda s=session, vp=vault_pass, r=res, k=kept: self._finish_push(s, vp, r, k))
            except Exception as e:
                err_msg = str(e)
                self._safe_after(lambda em=err_msg: self._show_error(em, "Lỗi đẩy lên Cloud"))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_push(self, session, vault_pass, res, kept_meetings):
        self._store_session_on_main(session)
        self.parent._cloud_vault_pass = vault_pass
        self.parent._desktop_dirty_cloud = False
        try:
            self.parent.btn_cloud_sync.config(text="☁️ ĐỒNG BỘ CLOUD ✔")
        except Exception:
            pass
        note = " (đã giữ nguyên Lịch họp trên Cloud)" if kept_meetings else ""
        self._set_busy(
            False,
            f"✔ Đã mã hóa & đẩy {res['record_count']:,} hồ sơ lên Cloud{note}.",
            fg="#047857",
        )
        messagebox.showinfo(
            "Đẩy dữ liệu thành công",
            f"Đã mã hóa AES-256-GCM và đẩy {res['record_count']:,} hồ sơ (kèm Phiếu thu tin Ô 1–8) lên Cloud{note}!\n\nMở lại app điện thoại để xem dữ liệu mới nhất.",
            parent=self,
        )

