# -*- coding: utf-8 -*-
"""
splash_screen.py - FreeO 시작 스플래시 화면
미려한 로고 브랜딩, 로딩 진행 표시 및 세련된 첫 실행 화면 제공
"""

import os
import time
from PyQt6.QtWidgets import QSplashScreen, QWidget, QVBoxLayout, QLabel, QProgressBar
from PyQt6.QtGui import QPixmap, QFont, QColor, QPainter, QBrush, QPen
from PyQt6.QtCore import Qt, QTimer


class FreeOSplashScreen(QSplashScreen):
    def __init__(self):
        # 520 x 320 픽셀의 프리미엄 스플래시 캔버스 생성
        w, h = 520, 320
        pixmap = QPixmap(w, h)
        pixmap.fill(Qt.GlobalColor.transparent)

        # 둥근 모서리와 딥 슬레이트 그라데이션 그리기
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        # 배경 둥근 사각형
        painter.setBrush(QBrush(QColor("#0F172A")))
        painter.setPen(QPen(QColor("#6366F1"), 2))
        painter.drawRoundedRect(2, 2, w - 4, h - 4, 16, 16)

        # 내부 은은한 글로우 영역
        painter.setBrush(QBrush(QColor("#1E1B4B")))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawRoundedRect(10, 10, w - 20, 180, 12, 12)

        # FreeO 아이콘 로고 임베딩 (FreeO.png)
        logo_path = os.path.join(os.path.dirname(__file__), "..", "..", "FreeO.png")
        if not os.path.exists(logo_path):
            logo_path = os.path.join(os.path.dirname(__file__), "..", "assets", "FreeO.ico")

        if os.path.exists(logo_path):
            icon_pix = QPixmap(logo_path).scaled(80, 80, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            painter.drawPixmap(40, 48, icon_pix)

        # "FreeO" 대형 로고 텍스트
        font_title = QFont("맑은 고딕", 36, QFont.Weight.Bold)
        painter.setFont(font_title)
        painter.setPen(QColor("#FFFFFF"))
        painter.drawText(140, 95, "FreeO")

        # "자유로운 AI 오피스 스위트" 서브타이틀
        font_sub = QFont("맑은 고딕", 12, QFont.Weight.DemiBold)
        painter.setFont(font_sub)
        painter.setPen(QColor("#38BDF8"))
        painter.drawText(142, 128, "자유로운 AI 오피스 스위트")

        font_desc = QFont("맑은 고딕", 9)
        painter.setFont(font_desc)
        painter.setPen(QColor("#94A3B8"))
        painter.drawText(142, 150, "한컴(HWPX) · MS오피스 · PDF · 지능형 Copilot")

        painter.end()

        super().__init__(pixmap, Qt.WindowType.FramelessWindowHint | Qt.WindowType.WindowStaysOnTopHint)
        self.showMessage("FreeO 초기화 중...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignHCenter, QColor("#818CF8"))

    def update_status(self, message: str):
        """로딩 진행 상태 문구 갱신"""
        self.showMessage(
            f"⚡ {message}",
            Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignHCenter,
            QColor("#818CF8")
        )
