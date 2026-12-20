import os
import sys
import subprocess

sys.stdout.reconfigure(encoding='utf-8')

def build():
    print("=== ĐANG ĐÓNG GÓI PHẦN MỀM THÀNH FILE .EXE ===")
    
    current_dir = os.path.dirname(os.path.abspath(__file__))
    main_py = os.path.join(current_dir, "main.py")
    icon_ico = os.path.join(current_dir, "logo_ap1.ico")
    icon_png = os.path.join(current_dir, "logo_ap1.png")
    
    cmd = [
        "pyinstaller",
        "--noconsole",
        "--onefile",
        "--name=PhanMemNhanKhau",
        f"--distpath={os.path.join(current_dir, 'dist')}",
        f"--workpath={os.path.join(current_dir, 'build')}",
        "--clean",
        "--collect-all=pypdfium2",
        "--collect-all=pypdfium2_raw",
        "--hidden-import=PIL.ImageTk",
        "--hidden-import=cryptography",
        "--hidden-import=cryptography.hazmat.primitives.ciphers.aead",
        "--hidden-import=requests",
    ]
    if os.path.exists(icon_ico):
        cmd.extend([f"--icon={icon_ico}", f"--add-data={icon_ico};."])
    if os.path.exists(icon_png):
        cmd.append(f"--add-data={icon_png};.")
    cmd.append(main_py)
    
    print("Executing command:", " ".join(cmd))
    res = subprocess.run(cmd, cwd=current_dir)
    if res.returncode == 0:
        exe_path = os.path.join(current_dir, "dist", "PhanMemNhanKhau.exe")
        root_exe = os.path.join(current_dir, "PhanMemNhanKhau.exe")
        print("\n✅ ĐÓNG GÓI THÀNH CÔNG!")
        print(f"File EXE nằm tại: {exe_path}")
        
        # Try copying to project root
        try:
            subprocess.run(["taskkill", "/F", "/IM", "PhanMemNhanKhau.exe"], capture_output=True)
            import shutil
            shutil.copy2(exe_path, root_exe)
            print(f"✅ ĐÃ ĐƯA FILE EXE RA NGOÀI THƯ MỤC GỐC: {root_exe}")
            from create_shortcut import create_desktop_shortcut
            create_desktop_shortcut()
        except Exception as e:
            print(f"Không thể chép ra root: {e}")
    else:
        print("\n❌ LỖI ĐÓNG GÓI PYINSTALLER!")

if __name__ == "__main__":
    build()
