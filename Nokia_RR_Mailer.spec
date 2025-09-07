# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['launcher.py'],
    pathex=[],
    binaries=[],
    datas=[('templates', 'templates'), ('static', 'static'), ('uploads', 'uploads'), ('candidate_uploads', 'candidate_uploads'), ('app.py', '.')],
    hiddenimports=['pandas', 'numpy', 'openpyxl', 'flask_cors', 'requests', 'msal', 'smtplib', 'email', 'email.mime', 'email.mime.text', 'email.mime.multipart', 'ssl', 'logging', 'datetime', 'os', 'tempfile', 'json', 'pathlib', 'threading', 'webbrowser', 'shutil', 'importlib.util', 'subprocess', 'time', 'sys', 'importlib', 'flask', 'werkzeug', 'jinja2', 'markupsafe', 'win32com', 'win32com.client', 'pythoncom', 'pywintypes', 'win32api', 'win32con', 'win32gui', 'win32clipboard'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=['pyi_rth_win32com.py'],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='Nokia_RR_Mailer',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
