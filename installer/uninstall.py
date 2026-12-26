# -*- coding: utf-8 -*-
r"""
uninstall.py - Free Office (자유 AI 오피스) 전용 완벽 제거 관리자 (Uninstaller)
- 제어판(프로그램 및 기능) 및 Windows 설정(설치된 앱)에서 "제거" 클릭 시 호출
- 실행 중인 Free Office 프로세스 자동 감지 및 안전 종료
- 윈도우 파일 잠금 방지를 위한 임시 폴더(%TEMP%) 자동 복사 및 분리 실행
- 제어판 레지스트리 키(HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\FreeOffice) 완벽 삭제
- 바탕화면 바로가기 및 시작 메뉴 폴더/아이콘 완전 삭제
- Free Office 설치 디렉터리 및 임시 파일 완전 영구 삭제
- 셀프 클린업(자체 삭제) 수행
"""

import sys
import os
import shutil
import time
import subprocess
import argparse
import winreg
import ctypes
from pathlib import Path

REG_UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\FreeOffice"


def kill_running_processes():
    """실행 중인 Free Office 관련 프로세스 강제 종료"""
    try:
        CREATE_NO_WINDOW = 0x08000000
        subprocess.run(
            ["taskkill", "/F", "/IM", "FreeO.exe", "/T"],
            capture_output=True, text=True, creationflags=CREATE_NO_WINDOW
        )
    except Exception:
        pass


def remove_registry_entry():
    """Windows 제어판 프로그램 등록 레지스트리 키 삭제"""
    try:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, REG_UNINSTALL_KEY)
    except FileNotFoundError:
        pass
    except Exception as e:
        print(f"HKCU 레지스트리 삭제 중 예외: {e}")

    try:
        winreg.DeleteKey(winreg.HKEY_LOCAL_MACHINE, REG_UNINSTALL_KEY)
    except Exception:
        pass


def get_desktop_paths():
    paths = set()
    userprofile = os.environ.get("USERPROFILE", "")
    if userprofile:
        paths.add(os.path.join(userprofile, "Desktop"))
        paths.add(os.path.join(userprofile, "OneDrive", "Desktop"))
        paths.add(os.path.join(userprofile, "OneDrive", "바탕 화면"))
        paths.add(os.path.join(userprofile, "바탕 화면"))
    public_profile = os.environ.get("PUBLIC", "")
    if public_profile:
        paths.add(os.path.join(public_profile, "Desktop"))
    return [p for p in paths if os.path.exists(p)]


def remove_shortcuts():
    """바탕화면 및 시작 메뉴 바로가기 제거"""
    # 1. 바탕화면 바로가기 삭제
    for d in get_desktop_paths():
        for name in ["Free Office (FreeO).lnk", "Free Office.lnk", "FreeO.lnk"]:
            lnk = os.path.join(d, name)
            if os.path.exists(lnk):
                try:
                    os.remove(lnk)
                except Exception:
                    pass

    # 2. 시작 메뉴 바로가기 및 폴더 삭제
    appdata = os.environ.get("APPDATA", "")
    if appdata:
        programs_dir = os.path.join(appdata, "Microsoft", "Windows", "Start Menu", "Programs")
        free_office_folder = os.path.join(programs_dir, "Free Office")
        if os.path.exists(free_office_folder):
            try:
                shutil.rmtree(free_office_folder, ignore_errors=True)
            except Exception:
                pass
        for name in ["Free Office (FreeO).lnk", "Free Office.lnk", "FreeO.lnk"]:
            lnk = os.path.join(programs_dir, name)
            if os.path.exists(lnk):
                try:
                    os.remove(lnk)
                except Exception:
                    pass

    # 3. Windows 셸 바로가기/아이콘 캐시 알림
    try:
        ctypes.windll.shell32.SHChangeNotify(0x08000000, 0x0000, None, None)
    except Exception:
        pass


def remove_install_directory(target_dir: str) -> bool:
    """설치 폴더 완전 삭제 (재시도 루프 및 PowerShell 폴백 포함)"""
    if not target_dir or not os.path.exists(target_dir):
        return True

    CREATE_NO_WINDOW = 0x08000000
    for _ in range(6):
        try:
            shutil.rmtree(target_dir, ignore_errors=False)
            if not os.path.exists(target_dir):
                return True
        except Exception:
            time.sleep(0.5)

    if os.path.exists(target_dir):
        try:
            ps_cmd = f'Remove-Item -LiteralPath "{target_dir}" -Recurse -Force -ErrorAction SilentlyContinue'
            subprocess.run(["powershell", "-NoProfile", "-Command", ps_cmd], capture_output=True, creationflags=CREATE_NO_WINDOW)
        except Exception:
            pass

    return not os.path.exists(target_dir)


def run_child_uninstall(target_dir: str, silent: bool = False):
    """임시 폴더(%TEMP%)에서 실행되는 실제 삭제 루틴 (분리 실행)"""
    # 1. 부모 프로세스 파일 락 해제 대기
    time.sleep(1.2)

    # 2. 실행 중인 Free Office 종료
    kill_running_processes()

    # 3. 제어판 레지스트리 키 삭제
    remove_registry_entry()

    # 4. 바로가기 삭제
    remove_shortcuts()

    # 5. 설치 디렉터리 삭제
    if target_dir and os.path.exists(target_dir):
        remove_install_directory(target_dir)

    # 6. 임시 캐시 디렉터리 정리
    local_app = os.environ.get("LOCALAPPDATA", "")
    if local_app:
        chart_dir = os.path.join(local_app, "FreeOffice")
        if os.path.exists(chart_dir):
            try:
                shutil.rmtree(chart_dir, ignore_errors=True)
            except Exception:
                pass

    # 7. 완료 팝업 (비-사일런트 모드일 때)
    if not silent:
        try:
            ctypes.windll.user32.MessageBoxW(
                0,
                "Free Office (자유 AI 오피스)가 컴퓨터에서 성공적으로 완전히 제거되었습니다.",
                "Free Office 제거 완료",
                0x40 | 0x00010000  # MB_ICONINFORMATION | MB_SETFOREGROUND
            )
        except Exception:
            pass

    # 8. Uninstaller 자체 삭제 예약
    try:
        CREATE_NO_WINDOW = 0x08000000
        exe_path = sys.executable
        if getattr(sys, 'frozen', False):
            cmd = f'cmd.exe /c timeout /t 2 /nobreak > NUL & del /f /q "{exe_path}"'
            subprocess.Popen(cmd, shell=True, creationflags=CREATE_NO_WINDOW)
    except Exception:
        pass

    sys.exit(0)


def show_gui_confirmation(target_dir: str) -> bool:
    """Tkinter 기반의 모던 다크 테마 제거 확인 창"""
    import tkinter as tk
    from tkinter import ttk

    result = {"confirm": False}

    root = tk.Tk()
    root.title("Free Office 제거 관리자")
    root.geometry("500x290")
    root.resizable(False, False)
    root.configure(bg="#0F172A")

    # 화면 중앙 배치
    root.update_idletasks()
    w = root.winfo_width()
    h = root.winfo_height()
    x = (root.winfo_screenwidth() // 2) - (w // 2)
    y = (root.winfo_screenheight() // 2) - (h // 2)
    root.geometry(f"{w}x{h}+{x}+{y}")

    # 스타일 설정
    style = ttk.Style()
    style.theme_use('clam')
    style.configure("Dark.TFrame", background="#0F172A")
    style.configure("Card.TFrame", background="#1E293B", relief="flat")

    main_frame = ttk.Frame(root, style="Dark.TFrame", padding=20)
    main_frame.pack(fill=tk.BOTH, expand=True)

    # 헤더
    header_lbl = tk.Label(
        main_frame, text="🗑️ Free Office (자유 AI 오피스) 제거",
        font=("맑은 고딕", 14, "bold"), fg="#F87171", bg="#0F172A"
    )
    header_lbl.pack(anchor="w", pady=(0, 6))

    sub_lbl = tk.Label(
        main_frame, text="선택한 프로그램 및 모든 관련 구성 요소를 컴퓨터에서 완전히 삭제합니다.",
        font=("맑은 고딕", 9), fg="#94A3B8", bg="#0F172A"
    )
    sub_lbl.pack(anchor="w", pady=(0, 14))

    # 정보 카드 박스
    card = tk.Frame(main_frame, bg="#1E293B", bd=1, relief="solid")
    card.pack(fill=tk.X, pady=(0, 16), ipady=8, ipadx=10)

    target_display = target_dir if len(target_dir) <= 50 else (target_dir[:47] + "...")
    info_text = (
        f"• 대상 폴더: {target_display}\n"
        f"• 제어판 프로그램 등록 정보 및 레지스트리 키 영구 삭제\n"
        f"• 바탕화면 및 시작 메뉴 바로가기 아이콘 완전 삭제"
    )
    info_lbl = tk.Label(
        card, text=info_text, justify="left",
        font=("맑은 고딕", 9), fg="#E2E8F0", bg="#1E293B"
    )
    info_lbl.pack(anchor="w", padx=6)

    # 버튼 프레임
    btn_frame = tk.Frame(main_frame, bg="#0F172A")
    btn_frame.pack(fill=tk.X, pady=(10, 0))

    def on_confirm():
        result["confirm"] = True
        root.destroy()

    def on_cancel():
        result["confirm"] = False
        root.destroy()

    btn_del = tk.Button(
        btn_frame, text="지금 완전히 제거", command=on_confirm,
        bg="#DC2626", fg="white", activebackground="#EF4444", activeforeground="white",
        font=("맑은 고딕", 10, "bold"), relief="flat", padx=16, pady=6, cursor="hand2"
    )
    btn_del.pack(side=tk.RIGHT, padx=(8, 0))

    btn_can = tk.Button(
        btn_frame, text="취소", command=on_cancel,
        bg="#334155", fg="white", activebackground="#475569", activeforeground="white",
        font=("맑은 고딕", 10), relief="flat", padx=16, pady=6, cursor="hand2"
    )
    btn_can.pack(side=tk.RIGHT)

    root.protocol("WM_DELETE_WINDOW", on_cancel)
    root.mainloop()

    return result["confirm"]


def main():
    parser = argparse.ArgumentParser(description="Free Office Uninstaller")
    parser.add_argument("--child", action="store_true", help="내부 분리 실행 플래그")
    parser.add_argument("--install-dir", type=str, default="", help="설치 디렉터리 경로")
    parser.add_argument("/silent", "--silent", "-s", action="store_true", help="무음 제거 모드")
    args, unknown = parser.parse_known_args()

    # 사일런트 옵션 인자 호환
    is_silent = args.silent or any("/silent" in u.lower() for u in unknown)

    # 설치 디렉터리 감지
    if args.install_dir:
        install_dir = args.install_dir
    else:
        # 실행 중인 uninstall.exe의 부모 디렉터리
        if getattr(sys, 'frozen', False):
            install_dir = os.path.dirname(os.path.abspath(sys.executable))
        else:
            # 스크립트 실행 시 상위 Free Office 또는 디렉터리
            candidate = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
            install_dir = candidate

    # 1. 분리 실행된 Child 모드일 때
    if args.child:
        run_child_uninstall(install_dir, silent=is_silent)
        return

    # 2. 메인 모드 (부모 프로세스)
    if not is_silent:
        confirmed = show_gui_confirmation(install_dir)
        if not confirmed:
            sys.exit(0)

    # 3. 자기 자신을 %TEMP%로 복사 후 detached child로 실행
    CREATE_NO_WINDOW = 0x08000000
    temp_dir = os.environ.get("TEMP", tempfile.gettempdir() if 'tempfile' in locals() else "C:\\Windows\\Temp")
    temp_uninstaller = os.path.join(temp_dir, f"FreeOffice_Uninstall_{os.getpid()}.exe")

    if getattr(sys, 'frozen', False):
        try:
            shutil.copy2(sys.executable, temp_uninstaller)
            child_cmd = [temp_uninstaller, "--child", "--install-dir", install_dir]
            if is_silent:
                child_cmd.append("--silent")
            subprocess.Popen(child_cmd, close_fds=True, creationflags=CREATE_NO_WINDOW)
            sys.exit(0)
        except Exception as e:
            print(f"임시 복사 실행 실패: {e}")
            # 폴백: 직접 실행
            run_child_uninstall(install_dir, silent=is_silent)
    else:
        # 개발 스크립트 모드
        run_child_uninstall(install_dir, silent=is_silent)


if __name__ == "__main__":
    main()
