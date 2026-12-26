# -*- coding: utf-8 -*-
"""
shortcuts_dialog.py - 한컴오피스 / MS Word 단축키 가이드 대화상자
"""

from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, 
    QTableWidget, QTableWidgetItem, QHeaderView, QPushButton, QTabWidget, QWidget
)
from PyQt6.QtGui import QFont
from PyQt6.QtCore import Qt


class ShortcutsGuideDialog(QDialog):
    """한컴 및 MS 오피스 표준 단축키 안내 창"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Free Office 단축키 안내")
        self.resize(600, 520)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 14, 14, 14)

        tabs = QTabWidget()

        # 탭 1: 문서 및 편집
        tab1 = self._create_table([
            ("F7", "편집 용지 설정 (A4/B5, 상하좌우 여백 mm 설정)"),
            ("Ctrl + N", "새 문서 만들기 다이얼로그 호출"),
            ("Ctrl + O", "문서 파일 열기 (HWPX, DOCX, XLSX, PPTX, PDF)"),
            ("Ctrl + S", "현재 열린 문서 저장"),
            ("Ctrl + Shift + S", "다른 이름으로 저장"),
            ("Ctrl + P", "인쇄 (Windows 프린터 스풀러 출력)"),
            ("Ctrl + W", "현재 탭 닫기"),
            ("Ctrl + Z", "실행 취소 (Undo)"),
            ("Ctrl + Y", "다시 실행 (Redo)"),
            ("Ctrl + F", "텍스트 찾기"),
            ("Ctrl + H", "텍스트 찾기 및 바꾸기"),
            ("F3 / Shift + F3", "다음 찾기 / 이전 찾기"),
            ("Ctrl + Q, I", "문서 정보 및 분량 통계 (글자수, 원고지 매수)"),
            ("Ctrl + Space", "AI 코파일럿 패널 표시/숨김 토글"),
            ("Ctrl + T", "테마 전환 (다크모드 / 라이트모드)"),
        ])
        tabs.addTab(tab1, "📄 문서 & 일반")

        # 탭 2: 글자 서식
        tab2 = self._create_table([
            ("Ctrl + B / Alt + Shift + B", "글자 굵게 (Bold)"),
            ("Ctrl + I / Alt + Shift + I", "기울임 (Italic)"),
            ("Ctrl + U / Alt + Shift + U", "밑줄 (Underline)"),
            ("Alt + Shift + E 또는 C", "글자 크기 1pt 확대 (한컴 표준)"),
            ("Alt + Shift + R 또는 N", "글자 크기 1pt 축소 (한컴 표준)"),
            ("Alt + L", "글자 모양 대화상자"),
            ("Ctrl + L / Ctrl + Alt + L", "문단 왼쪽 정렬"),
            ("Ctrl + E / Ctrl + Alt + C", "문단 가운데 정렬"),
            ("Ctrl + R / Ctrl + Alt + R", "문단 오른쪽 정렬"),
            ("Ctrl + J / Ctrl + Alt + A", "문단 양쪽 정렬"),
        ])
        tabs.addTab(tab2, "✍️ 글자 & 문단")

        # 탭 3: 표(Table)
        tab3 = self._create_table([
            ("Ctrl + N, T", "표 만들기 대화상자 (줄/칸 수 지정)"),
            ("Ctrl + N, K 또는 P", "표/셀 속성 대화상자 (위치/크기/정렬/테두리)"),
            ("마우스 드래그 (열 경계선)", "열 너비 실시간 마우스 리사이징"),
            ("마우스 드래그 (표 우측 끝)", "표 전체 너비 실시간 마우스 리사이징"),
            ("Alt + Shift + Up", "표 전체를 이전 문단 위로 이동"),
            ("Alt + Shift + Down", "표 전체를 다음 문단 아래로 이동"),
            ("Tab", "다음 셀 이동 (마지막 셀에서 새 행 자동 추가)"),
            ("Shift + Tab", "이전 셀로 이동"),
            ("M (셀 선택 시)", "선택된 셀 합치기"),
            ("S (셀 커서 시)", "현재 셀 분할"),
        ])
        tabs.addTab(tab3, "📊 표(Table)")

        layout.addWidget(tabs)

        btn_box = QHBoxLayout()
        btn_box.addStretch()
        btn_close = QPushButton("닫기(&C)")
        btn_close.setStyleSheet("background-color: #4F46E5; color: white; padding: 6px 18px; font-weight: bold;")
        btn_close.clicked.connect(self.accept)
        btn_box.addWidget(btn_close)
        layout.addLayout(btn_box)

    def _create_table(self, rows_data):
        tbl = QTableWidget(len(rows_data), 2)
        tbl.setHorizontalHeaderLabels(["단축키", "기능 설명"])
        tbl.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        tbl.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        tbl.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        tbl.setAlternatingRowColors(True)

        for r_idx, (k, desc) in enumerate(rows_data):
            it_k = QTableWidgetItem(k)
            it_k.setFont(QFont("Consolas", 10, QFont.Weight.Bold))
            it_k.setForeground(Qt.GlobalColor.cyan)
            it_d = QTableWidgetItem(desc)
            tbl.setItem(r_idx, 0, it_k)
            tbl.setItem(r_idx, 1, it_d)

        return tbl
