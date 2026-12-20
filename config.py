import os
import sys
import json

def get_app_dir():
    """Get directory of the executable or script file."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

def get_resource_path(relative_path):
    """Get path to bundled resource (supports PyInstaller --onefile and source mode)."""
    if hasattr(sys, "_MEIPASS"):
        bundled_path = os.path.join(sys._MEIPASS, relative_path)
        if os.path.exists(bundled_path):
            return bundled_path
    return os.path.join(get_app_dir(), relative_path)

CONFIG_FILE = os.path.join(get_app_dir(), "config.json")

def load_config():
    """Load configuration from config.json."""
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def save_config(config_data):
    """Save configuration to config.json."""
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config_data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"Error saving config: {e}")

def get_last_excel_path():
    """Retrieve the path of the last used Excel file."""
    config = load_config()
    path = config.get("last_excel_path", "")
    if path and os.path.exists(path):
        return path
    return ""

def set_last_excel_path(path):
    """Save the path of the last used Excel file."""
    config = load_config()
    config["last_excel_path"] = path
    save_config(config)
