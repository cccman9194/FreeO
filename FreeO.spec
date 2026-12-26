# -*- mode: python ; coding: utf-8 -*-
import os

BASE_DIR = os.path.abspath(SPECPATH)

extra_datas = [
    ('app', 'app'),
    ('samples', 'samples'),
    ('FreeO.ico', '.'),
    ('FreeO.png', '.'),
    ('app_config.json', '.'),
]
extra_binaries = []

a = Analysis(
    ['main.py'],
    pathex=[BASE_DIR],
    binaries=extra_binaries,
    datas=extra_datas,
    hiddenimports=[
        'PyQt6.QtPrintSupport',
        'reportlab',
        'reportlab.pdfgen',
        'reportlab.platypus',
        'reportlab.lib.pagesizes',
        'reportlab.lib.styles',
        'fitz',
        'docx',
        'openpyxl',
        'pptx',
        'matplotlib',
        'matplotlib.pyplot',
        'matplotlib.backends.backend_agg',
        'win32com.client',
        'app.core.hwp5_parser',
        'app.core.formula_engine',
        'app.core.chart_generator',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'torch', 'torchvision', 'torchaudio', 'tensorflow', 'keras',
        'scipy', 'pandas', 'polars', '_polars_runtime_32', 'pyarrow',
        'playwright', 'imageio', 'imageio_ffmpeg', 'moviepy',
        'llvmlite', 'numba', 'bitsandbytes', 'onnxruntime',
        'sympy', 'cv2', 'sklearn', 'transformers', 'diffusers',
        'accelerate', 'IPython', 'jupyter', 'notebook', 'pytest',
        'tkinter', 'unittest', 'pydoc', 'llama_cpp',
    ],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='FreeO',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['FreeO.ico'],
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='FreeO',
)
