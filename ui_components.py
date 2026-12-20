import tkinter as tk
from tkinter import ttk

class AutocompleteEntry(ttk.Entry):
    """
    Custom Entry widget with autocomplete dropdown suggestion list.
    Filtered dynamically from existing Excel addresses.
    """
    def __init__(self, master, complete_list=None, *args, **kwargs):
        super().__init__(master, *args, **kwargs)
        self.complete_list = complete_list or []
        self._listbox = None
        self._top = None

        self.bind("<KeyRelease>", self._on_keyrelease)
        self.bind("<FocusOut>", self._on_focus_out)
        self.bind("<Down>", self._on_arrow_down)
        self.bind("<Escape>", lambda e: self.hide_popup())

    def set_completion_list(self, completion_list):
        self.complete_list = completion_list or []

    def _on_keyrelease(self, event):
        if event.keysym in ("Up", "Down", "Return", "Escape", "Tab"):
            return

        typed_text = self.get().strip()
        if not typed_text or len(typed_text) < 1:
            self.hide_popup()
            return

        # Filter matches (case-insensitive substring matching)
        typed_upper = typed_text.upper()
        matches = [addr for addr in self.complete_list if typed_upper in addr.upper()]

        if matches:
            self._show_popup(matches[:15])  # Show top 15 suggestions
        else:
            self.hide_popup()

    def _show_popup(self, matches):
        if self._top is None:
            self._top = tk.Toplevel(self.winfo_toplevel())
            self._top.wm_overrideredirect(True)
            self._top.wm_attributes("-topmost", True)

            self._listbox = tk.Listbox(
                self._top,
                font=("Segoe UI", 10),
                selectbackground="#0078D4",
                selectforeground="white",
                activestyle="none",
                bd=1,
                relief="solid"
            )
            self._listbox.pack(fill=tk.BOTH, expand=True)

            self._listbox.bind("<ButtonRelease-1>", self._on_listbox_select)
            self._listbox.bind("<Return>", self._on_listbox_select)
            self._listbox.bind("<Escape>", lambda e: self.hide_popup())

        # Update position below entry
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height()
        w = max(self.winfo_width(), 350)
        h = min(len(matches) * 24 + 10, 250)

        self._top.wm_geometry(f"{w}x{h}+{x}+{y}")
        
        self._listbox.delete(0, tk.END)
        for item in matches:
            self._listbox.insert(tk.END, item)

        self._top.deiconify()

    def hide_popup(self):
        if self._top is not None:
            self._top.withdraw()

    def _on_listbox_select(self, event=None):
        if self._listbox and self._listbox.curselection():
            index = self._listbox.curselection()[0]
            selected_text = self._listbox.get(index)
            self.delete(0, tk.END)
            self.insert(0, selected_text)
            self.hide_popup()
            self.icursor(tk.END)

    def _on_arrow_down(self, event):
        if self._top and self._top.winfo_viewable() and self._listbox:
            self._listbox.focus_set()
            if self._listbox.size() > 0:
                self._listbox.selection_set(0)
                self._listbox.activate(0)

    def _on_focus_out(self, event):
        # Delay hiding to allow mouse click on listbox
        self.after(200, self._check_focus)

    def _check_focus(self):
        focus = self.winfo_toplevel().focus_get()
        if focus != self and focus != self._listbox:
            self.hide_popup()


class StatCard(ttk.Frame):
    """Card widget for displaying a single key metric."""
    def __init__(self, master, title, value="0", color="#0078D4", font_size=13, title_size=8, *args, **kwargs):
        super().__init__(master, *args, **kwargs)
        
        self.config(padding=(4, 4), relief="ridge", borderwidth=1)
        
        lbl_title = ttk.Label(self, text=title, font=("Segoe UI", title_size, "bold"), foreground="#475569", anchor="center", justify="center")
        lbl_title.pack(fill=tk.X, anchor="center")

        self.lbl_val = ttk.Label(self, text=str(value), font=("Segoe UI", font_size, "bold"), foreground=color, anchor="center", justify="center")
        self.lbl_val.pack(fill=tk.X, anchor="center", pady=(1, 0))

    def update_value(self, new_val):
        self.lbl_val.config(text=str(new_val))


def is_date_field(field_key="", label_or_title=""):
    """Return True if a field key or label/column title represents a date input."""
    fk = str(field_key or "").strip().lower()
    lbl = str(label_or_title or "").strip().lower()
    if fk.startswith("ngay_") or fk in ("dob", "ngay_sinh", "ngay_cap"):
        return True
    if lbl.startswith("ngày ") or lbl in ("ngày sinh", "ngày chết", "ngày đi", "ngày cấp"):
        return True
    return False


BPTT_OPTIONS = [
    "0 – Không sử dụng",
    "1 – Vòng tránh thai",
    "2 – Triệt sản nam",
    "3 – Triệt sản nữ",
    "4 – Bao cao su",
    "5 – Thuốc uống tránh thai",
    "6 – Thuốc tiêm tránh thai",
    "7 – Thuốc cấy tránh thai",
    "8 – Biện pháp tránh thai khác",
    "1/1 – Thay vòng tránh thai",
    "7/7 – Thay thuốc cấy tránh thai",
    "19 – Thôi sử dụng vòng tránh thai",
    "79 – Thôi sử dụng thuốc cấy tránh thai",
    "T – Mang thai",
    "N – Phá thai / sảy thai / thai chết lưu",
    "S – Sinh con",
]

BPTT_MALE_OPTIONS = [
    "2 – Triệt sản nam",
]


def is_bptt_field(field_key="", label_or_title=""):
    """Return True if a field key or label/column title represents a BPTT (contraceptive method) input."""
    fk = str(field_key or "").strip().lower()
    lbl = str(label_or_title or "").strip().lower()
    return "bptt" in fk or "bptt" in lbl


def bind_date_auto_slash(entry, on_change=None):
    """
    Auto-insert '/' after typing DD and MM in a date Entry widget (DD/MM/YYYY).
    User only needs to type 8 digits (e.g. 15102026 -> 15/10/2026).
    Also supports typing '/' after a 1-digit day/month (e.g. '5/' -> '05/')
    and collapses duplicate slashes if user types '/' right after an auto-inserted '/'.
    """
    def _on_date_keyrelease(event):
        keysym = event.keysym
        ch = event.char or ""

        # Allow navigation and deletion without forcing slashes back in
        if keysym in (
            "BackSpace", "Delete", "Left", "Right", "Up", "Down",
            "Home", "End", "Tab", "Return", "Escape",
            "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R"
        ):
            if keysym in ("BackSpace", "Delete") and callable(on_change):
                on_change(event)
            return

        val = entry.get()
        if not val:
            return

        # Only auto-format if content looks like a date (digits and '/')
        if not all(c.isdigit() or c == "/" for c in val):
            if callable(on_change):
                on_change(event)
            return

        if ch == "/":
            # Collapse '//' if user pressed '/' after auto-slash, or pad 1-digit day/month
            while "//" in val:
                val = val.replace("//", "/")
            parts = val.split("/")
            if len(parts) >= 2 and len(parts[0]) == 1 and parts[0].isdigit():
                parts[0] = "0" + parts[0]
            if len(parts) >= 3 and len(parts[1]) == 1 and parts[1].isdigit():
                parts[1] = "0" + parts[1]
            new_val = "/".join(parts[:3])
            if new_val != entry.get():
                entry.delete(0, tk.END)
                entry.insert(0, new_val)
                entry.icursor(tk.END)
            if callable(on_change):
                on_change(event)
            return

        if ch.isdigit() or (keysym.lower() == "v" and (event.state & 0x4)):
            # Preserve any already padded single-digit segments before extracting digits
            parts = val.split("/")
            if len(parts) >= 2 and len(parts[0]) == 1 and parts[0].isdigit():
                parts[0] = "0" + parts[0]
            if len(parts) >= 3 and len(parts[1]) == 1 and parts[1].isdigit():
                parts[1] = "0" + parts[1]
            norm_val = "/".join(parts)
            digits = "".join(c for c in norm_val if c.isdigit())[:8]

            if len(digits) < 2:
                new_val = digits
            elif len(digits) == 2:
                new_val = f"{digits}/"
            elif len(digits) < 4:
                new_val = f"{digits[:2]}/{digits[2:]}"
            elif len(digits) == 4:
                new_val = f"{digits[:2]}/{digits[2:4]}/"
            else:
                new_val = f"{digits[:2]}/{digits[2:4]}/{digits[4:8]}"

            if new_val != entry.get():
                entry.delete(0, tk.END)
                entry.insert(0, new_val)
                entry.icursor(tk.END)

        if callable(on_change):
            on_change(event)

    entry.bind("<KeyRelease>", _on_date_keyrelease, add="+")

