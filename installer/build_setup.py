# -*- coding: utf-8 -*-
"""
build_setup.py - Free Office 3.0 정식 배포용 초슬림 단일 설치 파일(setup.exe) 및 uninstall.exe 자동 통합 빌더
- 동적 프로젝트 경로 탐색 (드라이브 문자 하드코딩 배제)
- 현재 활성 Python 인터프리터(sys.executable -m PyInstaller)를 사용하여 격리 .venv 환경에서
  torch/polars/playwright/ffmpeg/CUDA 등 불필요한 거대 패키지가 유입되지 않도록 초경량 빌드 수행
"""

import os
import sys
import shutil
import zipfile
import subprocess
import time

INSTALLER_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_DIR = os.path.dirname(INSTALLER_DIR)
DIST_DIR = os.path.join(BASE_DIR, "dist", "FreeO")
PAYLOAD_ZIP = os.path.join(INSTALLER_DIR, "app_payload.zip")
SETUP_GUI = os.path.join(INSTALLER_DIR, "setup_gui.py")
UNINSTALL_PY = os.path.join(INSTALLER_DIR, "uninstall.py")
UNINSTALL_EXE = os.path.join(INSTALLER_DIR, "uninstall.exe")
ICO_PATH = os.path.join(BASE_DIR, "FreeO.ico")
SPEC_PATH = os.path.join(BASE_DIR, "FreeO.spec")

PYI_CMD = [sys.executable, "-m", "PyInstaller"]

COMMON_EXCLUDES = [
    "torch", "torchvision", "torchaudio", "tensorflow", "keras",
    "scipy", "pandas", "polars", "pyarrow", "playwright",
    "imageio", "imageio_ffmpeg", "moviepy", "llvmlite", "numba",
    "bitsandbytes", "onnxruntime", "sympy", "cv2", "sklearn",
    "transformers", "diffusers", "IPython", "jupyter", "pytest",
    "tkinter", "llama_cpp",
]


def _exclude_args(extra=None):
    args = []
    for mod in COMMON_EXCLUDES + (extra or []):
        args.extend(["--exclude-module", mod])
    return args


def build_uninstall_exe():
    print("\n" + "=" * 60)
    print("[1/5] Compiling uninstall.exe with PyInstaller...")
    print("=" * 60)
    cmd = (
        PYI_CMD
        + [
            "--noconfirm",
            "--onefile",
            "--windowed",
            "--name", "uninstall",
            "--icon", ICO_PATH,
            "--distpath", INSTALLER_DIR,
            "--workpath", os.path.join(BASE_DIR, "build", "uninstall"),
            "--specpath", INSTALLER_DIR,
        ]
        + _exclude_args(["matplotlib", "fitz", "docx", "openpyxl", "pptx", "reportlab", "numpy"])
        + [UNINSTALL_PY]
    )
    print("Running:", " ".join(cmd))
    res = subprocess.run(cmd, cwd=BASE_DIR, text=True)
    if res.returncode != 0 or not os.path.exists(UNINSTALL_EXE):
        raise RuntimeError("Failed to build uninstall.exe!")
    size_mb = os.path.getsize(UNINSTALL_EXE) / (1024 * 1024)
    print(f"[+] uninstall.exe built successfully! ({size_mb:.2f} MB)")
    return True


def build_main_freeo():
    print("\n" + "=" * 60)
    print("[2/5] Compiling FreeO (main.py) with PyInstaller FreeO.spec...")
    print("=" * 60)
    if os.path.exists(DIST_DIR):
        shutil.rmtree(DIST_DIR, ignore_errors=True)
    cmd = PYI_CMD + ["--noconfirm", "--clean", SPEC_PATH]
    print("Running:", " ".join(cmd))
    res = subprocess.run(cmd, cwd=BASE_DIR, text=True)
    freeo_exe = os.path.join(DIST_DIR, "FreeO.exe")
    if res.returncode != 0 or not os.path.exists(freeo_exe):
        raise RuntimeError("Failed to build dist/FreeO from main.py!")
    total_mb = sum(
        os.path.getsize(os.path.join(r, f))
        for r, _, fs in os.walk(DIST_DIR)
        for f in fs
    ) / (1024 * 1024)
    print(f"[+] dist/FreeO built successfully! Total unpacked size: {total_mb:.2f} MB")
    return True


def sync_dist_uninstaller():
    print("\n" + "=" * 60)
    print("[3/5] Deploying uninstall.exe and FreeO.ico into dist/FreeO...")
    print("=" * 60)
    shutil.copy2(UNINSTALL_EXE, os.path.join(DIST_DIR, "uninstall.exe"))
    shutil.copy2(ICO_PATH, os.path.join(DIST_DIR, "FreeO.ico"))
    print(f"[+] Copied uninstall.exe and FreeO.ico to {DIST_DIR}")


def create_payload_zip():
    print("\n" + "=" * 60)
    print(f"[4/5] Packaging {DIST_DIR} into {PAYLOAD_ZIP}...")
    print("=" * 60)
    if not os.path.exists(DIST_DIR):
        raise FileNotFoundError(f"Source dist folder not found: {DIST_DIR}")
    if os.path.exists(PAYLOAD_ZIP):
        os.remove(PAYLOAD_ZIP)

    with zipfile.ZipFile(PAYLOAD_ZIP, 'w', compression=zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        for root, dirs, files in os.walk(DIST_DIR):
            for f in files:
                full_path = os.path.join(root, f)
                rel_path = os.path.relpath(full_path, DIST_DIR)
                z.write(full_path, rel_path)

    zip_size_mb = os.path.getsize(PAYLOAD_ZIP) / (1024 * 1024)
    print(f"[+] app_payload.zip created successfully! ({zip_size_mb:.2f} MB)")


def compile_setup_exe():
    print("\n" + "=" * 60)
    print("[5/5] Compiling setup.exe with PyInstaller...")
    print("=" * 60)
    cmd = (
        PYI_CMD
        + [
            "--noconfirm",
            "--onefile",
            "--windowed",
            "--name", "setup",
            "--icon", ICO_PATH,
            "--add-data", f"{PAYLOAD_ZIP};.",
            "--add-data", f"{ICO_PATH};.",
            "--add-data", f"{UNINSTALL_EXE};.",
            "--distpath", BASE_DIR,
            "--workpath", os.path.join(BASE_DIR, "build", "setup"),
        ]
        + _exclude_args(["matplotlib", "fitz", "docx", "openpyxl", "pptx", "reportlab", "numpy"])
        + [SETUP_GUI]
    )
    print("Running:", " ".join(cmd))
    res = subprocess.run(cmd, cwd=BASE_DIR, text=True)
    if res.returncode == 0:
        setup_exe = os.path.join(BASE_DIR, "setup.exe")
        if os.path.exists(setup_exe):
            size_mb = os.path.getsize(setup_exe) / (1024 * 1024)
            print(f"\n[SUCCESS] setup.exe generated successfully at: {setup_exe} ({size_mb:.2f} MB)")
            return True
    raise RuntimeError("setup.exe compilation failed.")


if __name__ == "__main__":
    t0 = time.time()
    build_uninstall_exe()
    build_main_freeo()
    sync_dist_uninstaller()
    create_payload_zip()
    compile_setup_exe()
    print(f"\n[COMPLETE] Total build time: {time.time() - t0:.1f} seconds")
