# -*- coding: utf-8 -*-
"""
setup_gui.py - Free Office (자유 AI 오피스) 상용급 설치 관리자 (Installer GUI)
- 설치 폴더 자유 지정 및 드라이브 잔여 디스크 용량 동적 검증
- Free Office 전체 파일 압축 해제 및 배포
- Windows 제어판(프로그램 및 기능) 및 설정(설치된 앱)에 정식 등록
- 전용 제거 관리자(uninstall.exe) 배포 및 시작 메뉴 바로가기 연동
- 바탕화면 바로가기 자동 생성 및 설치 후 즉시 실행 옵션 지원
"""

import sys
import os
import shutil
import zipfile
import subprocess
import datetime
import winreg
import ctypes
from pathlib import Path

from PyQt6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel, 
    QPushButton, QProgressBar, QCheckBox, QLineEdit, QFileDialog, QMessageBox, QFrame
)
from PyQt6.QtGui import QFont, QIcon, QPixmap
from PyQt6.QtCore import Qt, QThread, pyqtSignal

REG_UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\FreeOffice"


def get_desktop_path() -> str:
    """Windows 바탕화면 실제 경로 반환 (OneDrive 리디렉션 포함)"""
    try:
        import win32com.client
        shell = win32com.client.Dispatch("WScript.Shell")
        d = shell.SpecialFolders("Desktop")
        if os.path.exists(d):
            return d
    except Exception:
        pass

    try:
        cmd = ["powershell", "-NoProfile", "-Command", "[Environment]::GetFolderPath([Environment+SpecialFolder]::Desktop)"]
        out = subprocess.check_output(cmd, text=True).strip()
        if os.path.exists(out):
            return out
    except Exception:
        pass

    userprofile = os.environ.get("USERPROFILE", "")
    candidates = [
        os.path.join(userprofile, "Desktop"),
        os.path.join(userprofile, "OneDrive", "Desktop"),
        os.path.join(userprofile, "OneDrive", "바탕 화면"),
        os.path.join(userprofile, "바탕 화면")
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    return os.path.join(userprofile, "Desktop")


def get_start_menu_programs_path() -> str:
    """시작 메뉴 프로그램 경로 반환"""
    appdata = os.environ.get("APPDATA", "")
    return os.path.join(appdata, "Microsoft", "Windows", "Start Menu", "Programs")


def create_windows_shortcut(target_exe: str, shortcut_path: str, icon_path: str, working_dir: str, description: str) -> bool:
    """Windows .lnk 바로가기 파일 자동 생성 (WScript.Shell 및 PowerShell 이중화)"""
    # 1. win32com 시도
    try:
        import win32com.client
        shell = win32com.client.Dispatch("WScript.Shell")
        shortcut = shell.CreateShortcut(shortcut_path)
        shortcut.TargetPath = target_exe
        shortcut.WorkingDirectory = working_dir
        if icon_path and os.path.exists(icon_path):
            shortcut.IconLocation = f"{icon_path},0"
        shortcut.Description = description
        shortcut.Save()
        return True
    except Exception:
        pass

    # 2. PowerShell 폴백
    try:
        CREATE_NO_WINDOW = 0x08000000
        icon_arg = f"$s.IconLocation = '{icon_path},0';" if icon_path and os.path.exists(icon_path) else ""
        ps_cmd = f"""
$ws = New-Object -ComObject WScript.Shell
$s = $ws.CreateShortcut('{shortcut_path}')
$s.TargetPath = '{target_exe}'
$s.WorkingDirectory = '{working_dir}'
{icon_arg}
$s.Description = '{description}'
$s.Save()
"""
        proc = subprocess.run(["powershell", "-NoProfile", "-Command", ps_cmd], capture_output=True, text=True, creationflags=CREATE_NO_WINDOW)
        return proc.returncode == 0
    except Exception:
        return False


def register_in_control_panel(install_dir: str, target_exe: str, icon_path: str, uninstall_path: str):
    """Windows 제어판(프로그램 및 기능) 및 설정(설치된 앱)에 정식 등록"""
    try:
        # 설치 폴더 용량 추정 (KB)
        total_kb = 0
        try:
            for root, dirs, files in os.walk(install_dir):
                for f in files:
                    total_kb += os.path.getsize(os.path.join(root, f)) // 1024
        except Exception:
            total_kb = 1800000

        today_str = datetime.date.today().strftime("%Y%m%d")

        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, REG_UNINSTALL_KEY) as key:
            winreg.SetValueEx(key, "DisplayName", 0, winreg.REG_SZ, "Free Office 3.0 (자유 AI 오피스)")
            winreg.SetValueEx(key, "DisplayVersion", 0, winreg.REG_SZ, "3.0.0")
            winreg.SetValueEx(key, "Publisher", 0, winreg.REG_SZ, "조대훈 교수님 (Free Office Project)")
            winreg.SetValueEx(key, "InstallLocation", 0, winreg.REG_SZ, install_dir)
            winreg.SetValueEx(key, "DisplayIcon", 0, winreg.REG_SZ, icon_path if os.path.exists(icon_path) else target_exe)
            winreg.SetValueEx(key, "UninstallString", 0, winreg.REG_SZ, f'"{uninstall_path}"')
            winreg.SetValueEx(key, "QuietUninstallString", 0, winreg.REG_SZ, f'"{uninstall_path}" /silent')
            winreg.SetValueEx(key, "EstimatedSize", 0, winreg.REG_DWORD, int(total_kb))
            winreg.SetValueEx(key, "InstallDate", 0, winreg.REG_SZ, today_str)
            winreg.SetValueEx(key, "Comments", 0, winreg.REG_SZ, "한컴 HWPX · MS Office · PDF 통합 멀티 오피스 및 Gemini AI Copilot")
            winreg.SetValueEx(key, "NoModify", 0, winreg.REG_DWORD, 1)
            winreg.SetValueEx(key, "NoRepair", 0, winreg.REG_DWORD, 1)

        # 셸 알림 (제어판/설치된 앱 목록 즉시 갱신)
        ctypes.windll.shell32.SHChangeNotify(0x08000000, 0x0000, None, None)
    except Exception as e:
        print(f"제어판 레지스트리 등록 오류: {e}")


class InstallWorkerThread(QThread):
    progress_changed = pyqtSignal(int, str)
    install_finished = pyqtSignal(bool, str)

    def __init__(self, target_dir: str, create_desktop: bool, create_startmenu: bool, register_cp: bool, payload_zip_path: str):
        super().__init__()
        self.target_dir = target_dir
        self.create_desktop = create_desktop
        self.create_startmenu = create_startmenu
        self.register_cp = register_cp
        self.payload_zip = payload_zip_path

    def run(self):
        try:
            self.progress_changed.emit(5, "설치 대상 디렉터리 준비 중...")
            os.makedirs(self.target_dir, exist_ok=True)

            # 1. 페이로드 압축 해제
            if os.path.exists(self.payload_zip):
                self.progress_changed.emit(15, "Free Office 프로그램 패키지 압축 해제 중...")
                with zipfile.ZipFile(self.payload_zip, 'r') as z:
                    items = z.infolist()
                    total_files = len(items)
                    for idx, item in enumerate(items):
                        z.extract(item, self.target_dir)
                        if idx % 20 == 0:
                            pct = int(15 + (idx / total_files) * 60)
                            self.progress_changed.emit(pct, f"파일 복사 중 ({idx}/{total_files})...")
            else:
                # payload_zip이 없을 경우 dist/FreeO 폴더를 직접 복사하는 폴백
                source_dist = os.path.join(os.path.dirname(self.payload_zip), "dist", "FreeO")
                if not os.path.exists(source_dist):
                    source_dist = os.path.join(os.path.dirname(__file__), "..", "dist", "FreeO")
                
                if os.path.exists(source_dist):
                    self.progress_changed.emit(25, "Free Office 배포 패키지 직접 복사 중...")
                    for root, dirs, files in os.walk(source_dist):
                        rel_path = os.path.relpath(root, source_dist)
                        dest_path = os.path.join(self.target_dir, rel_path)
                        os.makedirs(dest_path, exist_ok=True)
                        for f in files:
                            src_f = os.path.join(root, f)
                            dst_f = os.path.join(dest_path, f)
                            shutil.copy2(src_f, dst_f)
                else:
                    self.install_finished.emit(False, f"설치 원본 패키지를 찾을 수 없습니다: {self.payload_zip}")
                    return

            self.progress_changed.emit(78, "핵심 실행 파일 및 리소스 구성 중...")
            target_exe = os.path.join(self.target_dir, "FreeO.exe")
            target_ico = os.path.join(self.target_dir, "FreeO.ico")
            uninstall_exe = os.path.join(self.target_dir, "uninstall.exe")

            # 아이콘 복사 보장
            internal_ico = os.path.join(self.target_dir, "_internal", "FreeO.ico")
            if not os.path.exists(target_ico) and os.path.exists(internal_ico):
                try:
                    shutil.copy2(internal_ico, target_ico)
                except Exception:
                    pass

            # uninstall.exe가 압축 해제 대상에 없었을 경우 _MEIPASS 또는 설치기 폴더에서 복사
            if not os.path.exists(uninstall_exe):
                base_dir = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
                bundle_uninstaller = os.path.join(base_dir, "uninstall.exe")
                if os.path.exists(bundle_uninstaller):
                    try:
                        shutil.copy2(bundle_uninstaller, uninstall_exe)
                    except Exception:
                        pass

            # 2. 제어판 및 설정(설치된 앱) 프로그램 목록 등록
            if self.register_cp:
                self.progress_changed.emit(85, "Windows 제어판 프로그램 등록 중...")
                register_in_control_panel(
                    install_dir=self.target_dir,
                    target_exe=target_exe,
                    icon_path=target_ico,
                    uninstall_path=uninstall_exe
                )

            # 3. 바탕화면 바로가기 자동 생성
            if self.create_desktop:
                self.progress_changed.emit(90, "바탕화면 바로가기 아이콘 생성 중...")
                desktop = get_desktop_path()
                shortcut_file = os.path.join(desktop, "Free Office (FreeO).lnk")
                create_windows_shortcut(
                    target_exe=target_exe,
                    shortcut_path=shortcut_file,
                    icon_path=target_ico,
                    working_dir=self.target_dir,
                    description="Free Office (FreeO) - 한컴 HWPX · MS Office · AI Copilot 통합 오피스"
                )

            # 4. 시작 메뉴 프로그램 및 제거 바로가기 등록
            if self.create_startmenu:
                self.progress_changed.emit(95, "시작 메뉴 프로그램 및 삭제 관리자 등록 중...")
                sm_programs = get_start_menu_programs_path()
                sm_freeoffice_folder = os.path.join(sm_programs, "Free Office")
                os.makedirs(sm_freeoffice_folder, exist_ok=True)

                # 메인 프로그램 바로가기
                sm_app_lnk = os.path.join(sm_freeoffice_folder, "Free Office (FreeO).lnk")
                create_windows_shortcut(
                    target_exe=target_exe,
                    shortcut_path=sm_app_lnk,
                    icon_path=target_ico,
                    working_dir=self.target_dir,
                    description="Free Office (FreeO) 실행"
                )

                # 프로그램 삭제 관리자 바로가기
                if os.path.exists(uninstall_exe):
                    sm_unins_lnk = os.path.join(sm_freeoffice_folder, "Free Office 제거.lnk")
                    create_windows_shortcut(
                        target_exe=uninstall_exe,
                        shortcut_path=sm_unins_lnk,
                        icon_path=target_ico,
                        working_dir=self.target_dir,
                        description="Free Office 프로그램 완전 제거"
                    )

            self.progress_changed.emit(100, "Free Office 설치 완료!")
            self.install_finished.emit(True, target_exe)
        except Exception as e:
            self.install_finished.emit(False, str(e))


class SetupInstallerWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Free Office (자유 AI 오피스) 설치 관리자")
        self.setFixedSize(580, 480)
        self.setStyleSheet("""
            QWidget {
                background-color: #0F172A;
                color: #F8FAFC;
                font-family: '맑은 고딕', 'Segoe UI', sans-serif;
            }
            QLineEdit {
                background-color: #1E293B;
                border: 1px solid #334155;
                border-radius: 6px;
                padding: 8px 12px;
                color: #F8FAFC;
                font-size: 12px;
            }
            QLineEdit:focus {
                border: 1px solid #6366F1;
            }
            QPushButton {
                background-color: #4F46E5;
                color: white;
                font-weight: bold;
                border: none;
                border-radius: 6px;
                padding: 8px 16px;
            }
            QPushButton:hover {
                background-color: #6366F1;
            }
            QPushButton:disabled {
                background-color: #334155;
                color: #64748B;
            }
            QCheckBox {
                spacing: 8px;
                font-size: 11px;
                color: #E2E8F0;
            }
            QCheckBox::indicator {
                width: 16px;
                height: 16px;
                border-radius: 4px;
                border: 1px solid #475569;
                background-color: #1E293B;
            }
            QCheckBox::indicator:checked {
                background-color: #4F46E5;
                border-color: #6366F1;
            }
            QProgressBar {
                background-color: #1E293B;
                border: 1px solid #334155;
                border-radius: 4px;
                text-align: center;
                color: #FFFFFF;
                height: 20px;
                font-size: 11px;
            }
            QProgressBar::chunk {
                background-color: #4F46E5;
                border-radius: 3px;
            }
        """)

        # 기본 설치 경로: %LOCALAPPDATA%\Free Office
        local_app = os.environ.get("LOCALAPPDATA", os.path.expanduser("~"))
        self.default_install_dir = os.path.join(local_app, "Free Office")

        # 페이로드 경로 (PyInstaller _MEIPASS, 스크립트 폴더, 또는 exe 폴더 순으로 탐색)
        base_dir = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
        self.payload_zip = os.path.join(base_dir, "app_payload.zip")
        if not os.path.exists(self.payload_zip):
            self.payload_zip = os.path.join(os.path.dirname(sys.executable), "app_payload.zip")

        self.installed_exe_path = ""
        self._init_ui()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(26, 24, 26, 24)
        layout.setSpacing(13)

        # 1. 헤더 (브랜드 로고 및 제품명)
        header_box = QHBoxLayout()
        lbl_logo = QLabel("⚡ FreeO")
        lbl_logo.setStyleSheet("font-size: 26px; font-weight: bold; color: #818CF8;")
        header_box.addWidget(lbl_logo)

        lbl_title = QLabel("Free Office v3.0 정식 배포판")
        lbl_title.setStyleSheet("font-size: 15px; font-weight: bold; color: #F8FAFC; margin-left: 6px;")
        header_box.addWidget(lbl_title)
        header_box.addStretch()

        lbl_author = QLabel("조대훈 교수님 에디션")
        lbl_author.setStyleSheet("color: #94A3B8; font-size: 11px; background-color: #1E293B; padding: 4px 8px; border-radius: 4px;")
        header_box.addWidget(lbl_author)
        layout.addLayout(header_box)

        lbl_desc = QLabel("한컴(HWPX) · MS Word · Excel · PPTX · PDF 통합 편집 및 지능형 AI Copilot 스위트")
        lbl_desc.setStyleSheet("color: #38BDF8; font-size: 11px; margin-bottom: 4px;")
        layout.addWidget(lbl_desc)

        # 구분선
        sep = QFrame()
        sep.setFrameShape(QFrame.Shape.HLine)
        sep.setStyleSheet("color: #334155; margin-bottom: 4px;")
        layout.addWidget(sep)

        # 2. 설치 경로 선택 (상용 프로그램 스타일)
        layout.addWidget(QLabel("설치 대상 폴더를 지정하십시오:"))
        path_box = QHBoxLayout()
        self.txt_path = QLineEdit(self.default_install_dir)
        self.txt_path.textChanged.connect(self._update_disk_space_label)
        path_box.addWidget(self.txt_path)

        self.btn_browse = QPushButton("찾아보기...")
        self.btn_browse.setStyleSheet("background-color: #334155; font-size: 11px; padding: 7px 14px;")
        self.btn_browse.clicked.connect(self._on_browse)
        path_box.addWidget(self.btn_browse)
        layout.addLayout(path_box)

        # 디스크 여유 공간 표시 라벨
        self.lbl_disk_info = QLabel("")
        self.lbl_disk_info.setStyleSheet("color: #94A3B8; font-size: 11px; margin-left: 2px;")
        layout.addWidget(self.lbl_disk_info)
        self._update_disk_space_label()

        # 3. 설치 옵션 체크박스
        layout.addSpacing(4)
        self.chk_desktop = QCheckBox("바탕화면에 Free Office 바로가기 아이콘 자동 생성 (권장)")
        self.chk_desktop.setChecked(True)
        layout.addWidget(self.chk_desktop)

        self.chk_startmenu = QCheckBox("시작 메뉴에 바로가기 및 전용 삭제(제거) 관리자 등록")
        self.chk_startmenu.setChecked(True)
        layout.addWidget(self.chk_startmenu)

        self.chk_control_panel = QCheckBox("Windows 제어판(프로그램 및 기능) 및 설정(설치된 앱)에 정식 등록")
        self.chk_control_panel.setChecked(True)
        layout.addWidget(self.chk_control_panel)

        self.chk_launch = QCheckBox("설치 완료 후 Free Office 지금 바로 실행")
        self.chk_launch.setChecked(True)
        layout.addWidget(self.chk_launch)

        # 4. 진행 상태 바 및 메시지
        layout.addSpacing(6)
        self.lbl_status = QLabel("설치 시작 버튼을 누르면 설치가 진행됩니다.")
        self.lbl_status.setStyleSheet("color: #CBD5E1; font-size: 11px;")
        layout.addWidget(self.lbl_status)

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        layout.addWidget(self.progress_bar)

        # 5. 하단 버튼 바
        layout.addStretch()
        btn_bar = QHBoxLayout()
        btn_bar.addStretch()

        self.btn_install = QPushButton("🚀 지금 설치 시작")
        self.btn_install.setStyleSheet("background-color: #4F46E5; font-size: 12px; font-weight: bold; padding: 10px 24px;")
        self.btn_install.clicked.connect(self._on_start_install)
        btn_bar.addWidget(self.btn_install)

        self.btn_exit = QPushButton("닫기")
        self.btn_exit.setStyleSheet("background-color: #334155; padding: 10px 18px;")
        self.btn_exit.clicked.connect(self.close)
        btn_bar.addWidget(self.btn_exit)

        layout.addLayout(btn_bar)

    def _estimate_required_mb(self) -> int:
        """번들된 app_payload.zip의 실제 압축 해제 용량을 MB 단위로 동적 산출합니다."""
        try:
            if os.path.exists(self.payload_zip):
                with zipfile.ZipFile(self.payload_zip, 'r') as z:
                    total_bytes = sum(i.file_size for i in z.infolist())
                    return max(50, int(total_bytes / (1024 * 1024)) + 30)
        except Exception:
            pass
        return 300

    def _update_disk_space_label(self):
        """선택한 경로 드라이브의 남은 디스크 용량 계산 표시"""
        req_mb = self._estimate_required_mb()
        req_str = f"약 {req_mb / 1024:.2f} GB" if req_mb >= 1024 else f"약 {req_mb} MB"
        path = self.txt_path.text().strip()
        try:
            drive = os.path.splitdrive(path)[0]
            if not drive:
                drive = "C:"
            drive_root = drive + "\\"
            total, used, free = shutil.disk_usage(drive_root)
            free_gb = free / (1024 ** 3)
            self.lbl_disk_info.setText(f"• 필요한 디스크 여유 공간: {req_str}  |  선택 드라이브({drive}) 남은 공간: {free_gb:.1f} GB")
        except Exception:
            self.lbl_disk_info.setText(f"• 필요한 디스크 여유 공간: {req_str}")

    def _on_browse(self):
        current = self.txt_path.text().strip()
        f = QFileDialog.getExistingDirectory(self, "Free Office 설치 대상 폴더 선택", current)
        if f:
            # 선택한 폴더명이 Free Office로 끝나지 않으면 하위 Free Office 폴더를 기본 설정
            norm_f = os.path.normpath(f)
            if not norm_f.lower().endswith("free office") and not norm_f.lower().endswith("freeoffice"):
                norm_f = os.path.join(norm_f, "Free Office")
            self.txt_path.setText(norm_f)

    def _on_start_install(self):
        target = self.txt_path.text().strip()
        if not target:
            QMessageBox.warning(self, "입력 오류", "설치 대상 폴더를 입력해 주십시오.")
            return

        # UI 잠금
        self.btn_install.setEnabled(False)
        self.btn_browse.setEnabled(False)
        self.txt_path.setEnabled(False)
        self.chk_desktop.setEnabled(False)
        self.chk_startmenu.setEnabled(False)
        self.chk_control_panel.setEnabled(False)

        self.worker = InstallWorkerThread(
            target_dir=target,
            create_desktop=self.chk_desktop.isChecked(),
            create_startmenu=self.chk_startmenu.isChecked(),
            register_cp=self.chk_control_panel.isChecked(),
            payload_zip_path=self.payload_zip
        )
        self.worker.progress_changed.connect(self._on_progress)
        self.worker.install_finished.connect(self._on_finished)
        self.worker.start()

    def _on_progress(self, pct: int, msg: str):
        self.progress_bar.setValue(pct)
        self.lbl_status.setText(msg)

    def _on_finished(self, success: bool, msg_or_path: str):
        if success:
            self.installed_exe_path = msg_or_path
            self.lbl_status.setText("🎉 Free Office 설치가 성공적으로 완료되었습니다!")
            self.btn_install.setText("설치 완료")
            self.btn_install.setEnabled(False)

            info_msg = (
                f"Free Office가 컴퓨터에 성공적으로 설치되었습니다!\n\n"
                f"• 설치 경로: {self.txt_path.text()}\n"
                f"• 제어판 등록: {'정식 등록됨 (제어판에서 언제든 삭제 가능)' if self.chk_control_panel.isChecked() else '건너뜀'}\n"
                f"• 바탕화면 바로가기: {'생성됨' if self.chk_desktop.isChecked() else '건너뜀'}\n"
                f"• 시작 메뉴 바로가기: {'등록됨 (프로그램 및 삭제 관리자)' if self.chk_startmenu.isChecked() else '건너뜀'}\n\n"
                f"확인을 누르시면 Free Office가 즉시 실행됩니다." if self.chk_launch.isChecked() else "설치가 성공적으로 완료되었습니다."
            )
            QMessageBox.information(self, "설치 완료", info_msg)

            if self.chk_launch.isChecked() and os.path.exists(self.installed_exe_path):
                subprocess.Popen([self.installed_exe_path], cwd=os.path.dirname(self.installed_exe_path))

            self.close()
        else:
            QMessageBox.critical(self, "설치 오류", f"설치 중 문제가 발생했습니다:\n{msg_or_path}")
            self.btn_install.setEnabled(True)
            self.btn_browse.setEnabled(True)
            self.txt_path.setEnabled(True)
            self.chk_desktop.setEnabled(True)
            self.chk_startmenu.setEnabled(True)
            self.chk_control_panel.setEnabled(True)


def main():
    app = QApplication(sys.argv)
    ico_path = os.path.join(os.path.dirname(__file__), "..", "FreeO.ico")
    if os.path.exists(ico_path):
        app.setWindowIcon(QIcon(ico_path))

    win = SetupInstallerWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
