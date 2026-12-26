# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['D:/앱 개발/Free Office/installer/setup_gui.py'],
    pathex=[],
    binaries=[],
    datas=[('D:/앱 개발/Free Office/installer/app_payload.zip', '.'), ('D:/앱 개발/Free Office/FreeO.ico', '.'), ('D:/앱 개발/Free Office/installer/uninstall.exe', '.')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['torch', 'torchvision', 'torchaudio', 'tensorflow', 'keras', 'scipy', 'pandas', 'polars', 'pyarrow', 'playwright', 'imageio', 'imageio_ffmpeg', 'moviepy', 'llvmlite', 'numba', 'bitsandbytes', 'onnxruntime', 'sympy', 'cv2', 'sklearn', 'transformers', 'diffusers', 'IPython', 'jupyter', 'pytest', 'tkinter', 'llama_cpp', 'matplotlib', 'fitz', 'docx', 'openpyxl', 'pptx', 'reportlab', 'numpy'],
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
    name='setup',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['D:/앱 개발/Free Office/FreeO.ico'],
)
