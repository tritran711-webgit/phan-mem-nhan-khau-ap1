import sys
import os
import tkinter as tk
from tkinter import messagebox

# Add project root directory to sys.path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from main_window import MainWindow

def main():
    try:
        app = MainWindow()
        app.mainloop()
    except Exception as e:
        messagebox.showerror("Lỗi Ứng Dụng", f"Đã xảy ra lỗi không mong muốn:\n{e}")
        sys.exit(1)

if __name__ == "__main__":
    main()
