import sys
from pathlib import Path
from streamlit.web import cli as stcli

def resolve_path(path):
    """Tìm đường dẫn file code bên trong gói nén PyInstaller"""
    if getattr(sys, "frozen", False):
        base_dir = Path(sys._MEIPASS)
    else:
        base_dir = Path(__file__).parent
    return str(base_dir / path)

if __name__ == "__main__":
    app_path = resolve_path("bai_11_app_cau_hinh_dong.py")
    sys.argv = [
        "streamlit",
        "run",
        app_path,
        "--global.developmentMode=false",
        "--server.headless=false"
    ]
    sys.exit(stcli.main())