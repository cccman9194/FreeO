# -*- coding: utf-8 -*-
"""
main.py - FreeO (자유 AI 오피스) 메인 진입점
FreeO 스플래시 로고 화면, High DPI 스케일링 및 전용 아이콘 적용
"""

import sys
import os
import time

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
PARENT_DIR = os.path.dirname(CURRENT_DIR)
for p in [CURRENT_DIR, PARENT_DIR]:
    if p not in sys.path:
        sys.path.insert(0, p)

from PyQt6.QtWidgets import QApplication
from PyQt6.QtGui import QIcon
from PyQt6.QtCore import Qt

try:
    from ui.main_window import MainWindow
    from ui.splash_screen import FreeOSplashScreen
except ImportError:
    from app.ui.main_window import MainWindow
    from app.ui.splash_screen import FreeOSplashScreen


def main():
    if hasattr(Qt.ApplicationAttribute, 'AA_EnableHighDpiScaling'):
        QApplication.setAttribute(Qt.ApplicationAttribute.AA_EnableHighDpiScaling, True)
    if hasattr(Qt.ApplicationAttribute, 'AA_UseHighDpiPixmaps'):
        QApplication.setAttribute(Qt.ApplicationAttribute.AA_UseHighDpiPixmaps, True)

    app = QApplication(sys.argv)
    app.setApplicationName("FreeO")
    app.setOrganizationName("FreeO Lab")

    # 애플리케이션 전용 FreeO.ico 아이콘 적용
    icon_path = os.path.join(PARENT_DIR, "FreeO.ico")
    if not os.path.exists(icon_path):
        icon_path = os.path.join(CURRENT_DIR, "assets", "FreeO.ico")
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))

    # 첫 실행 시 세련된 "FreeO" 스플래시 로고 화면 표시
    splash = FreeOSplashScreen()
    splash.show()
    app.processEvents()

    splash.update_status("한컴 OWPML 및 MS 오피스 코어 엔진 로드 중...")
    app.processEvents()
    time.sleep(0.35)

    splash.update_status("Semantic AST 및 HAction 디스패처 준비 중...")
    app.processEvents()
    time.sleep(0.35)

    window = MainWindow()
    if os.path.exists(icon_path):
        window.setWindowIcon(QIcon(icon_path))

    splash.update_status("FreeO 작업공간 로드 완료!")
    app.processEvents()
    time.sleep(0.35)

    window.show()
    splash.finish(window)

    sys.exit(app.exec())


if __name__ == "__main__":
    main()
