import ctypes
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")


def create_desktop_shortcut():
    """Remove old cached shortcut and create fresh Unicode Desktop shortcut with logo_ap1.ico."""
    app_dir = os.path.dirname(os.path.abspath(__file__))
    exe_path = os.path.join(app_dir, "PhanMemNhanKhau.exe")
    ico_path = os.path.join(app_dir, "logo_ap1.ico")

    # Resolve real Windows Desktop path (supports OneDrive Desktop redirection)
    buf = ctypes.create_unicode_buffer(260)
    ctypes.windll.shell32.SHGetFolderPathW(0, 0x0000, 0, 0, buf)  # CSIDL_DESKTOP
    desktop_dir = buf.value or os.path.join(os.path.expanduser("~"), "Desktop")

    # Remove old shortcuts if present so stale icon cache is cleared
    for old_name in (
        "PhanMemNhanKhau.exe - Shortcut.lnk",
        "PhanMemNhanKhau.lnk",
        "Nhan Khau Ap 1.lnk",
    ):
        old_lnk = os.path.join(desktop_dir, old_name)
        if os.path.exists(old_lnk):
            try:
                os.remove(old_lnk)
                print(f"🗑️ Đã xóa shortcut cũ: {old_lnk}")
            except Exception as e:
                print(f"Không thể xóa shortcut cũ {old_lnk}: {e}")

    shortcut_path = os.path.join(desktop_dir, "Nhân Khẩu Ấp 1.lnk")
    icon_target = ico_path if os.path.exists(ico_path) else exe_path

    try:
        import pythoncom
        from win32com.shell import shell

        shortcut = pythoncom.CoCreateInstance(
            shell.CLSID_ShellLink,
            None,
            pythoncom.CLSCTX_INPROC_SERVER,
            shell.IID_IShellLinkW,
        )
        shortcut.SetPath(exe_path)
        shortcut.SetWorkingDirectory(app_dir)
        shortcut.SetIconLocation(icon_target, 0)
        shortcut.SetDescription("Phần Mềm Quản Lý Nhân Khẩu Ấp 1 - Phú Hòa Đông")

        persist_file = shortcut.QueryInterface(pythoncom.IID_IPersistFile)
        persist_file.Save(shortcut_path, 0)
    except Exception:
        # Fallback: save to ASCII path via WScript.Shell then rename with Win32 Unicode os.replace
        import win32com.client

        tmp_ascii_lnk = os.path.join(desktop_dir, "_tmp_nhankhau_ap1.lnk")
        wsh = win32com.client.Dispatch("WScript.Shell")
        sc = wsh.CreateShortcut(tmp_ascii_lnk)
        sc.TargetPath = exe_path
        sc.WorkingDirectory = app_dir
        sc.IconLocation = f"{icon_target},0"
        sc.Save()
        os.replace(tmp_ascii_lnk, shortcut_path)

    # Notify Windows Shell to refresh Desktop & Icon cache immediately
    ctypes.windll.shell32.SHChangeNotify(0x08000000, 0x0000, None, None)
    print(f"✅ Đã tạo Shortcut ngoài Desktop: {shortcut_path}")
    return shortcut_path


if __name__ == "__main__":
    create_desktop_shortcut()
