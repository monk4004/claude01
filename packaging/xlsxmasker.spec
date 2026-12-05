# -*- mode: python ; coding: utf-8 -*-
# 빌드: pyinstaller packaging/xlsxmasker.spec  (저장소 최상위에서 실행)
# 결과: dist/XlsxMasker.exe (Windows) 또는 dist/XlsxMasker (맥·리눅스)
import os

ROOT = os.path.abspath(os.path.join(SPECPATH, ".."))

a = Analysis(
    [os.path.join(SPECPATH, "launcher.py")],
    pathex=[ROOT],
    datas=[(os.path.join(ROOT, "xlsxmasker", "static"), "static")],
    hiddenimports=[
        "msoffcrypto", "msoffcrypto.format.ooxml",
        "openpyxl", "openpyxl.styles",
    ],
    excludes=["tkinter", "pytest"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="XlsxMasker",
    console=True,          # 주소 안내와 종료 메시지를 보여 주는 창
    upx=False,             # 백신 오탐을 줄이기 위해 압축하지 않음
    debug=False,
    strip=False,
)
