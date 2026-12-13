# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files, collect_submodules, copy_metadata

datas = [
    ("bai_11_app_cau_hinh_dong.py", "."),
]
datas += collect_data_files("streamlit")
datas += copy_metadata("streamlit")
datas += copy_metadata("pandas")
datas += copy_metadata("openpyxl")

# Gom toàn bộ các module con ẩn của streamlit (fix lỗi magic_funcs)
hidden_imports = collect_submodules("streamlit") + [
    "pandas",
    "openpyxl",
    "pyarrow",
]

a = Analysis(
    ["launcher.py"],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=hidden_imports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="Tram_Dieu_Phoi_Kiem_Ke",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=True,
)