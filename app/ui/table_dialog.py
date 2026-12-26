# -*- coding: utf-8 -*-
"""
table_dialog.py - 한컴오피스 표준 Ctrl+N, T 표 만들기 다이얼로그
HTableCreation 역설계 규격 기반 줄(행)/칸(열) 수, 너비/높이 및 헤더 서식 설정
"""

from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QSpinBox, 
    QCheckBox, QComboBox, QPushButton, QGroupBox, QGridLayout
)
from PyQt6.QtGui import QFont
from PyQt6.QtCore import Qt


class TableCreationDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("표 만들기 (한컴 Ctrl+N, T 표준)")
        self.resize(380, 320)
        self.setModal(True)
        self._init_ui()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        # 1. 크기 지정 그룹
        grp_size = QGroupBox("표 크기 지정")
        grid_size = QGridLayout(grp_size)

        grid_size.addWidget(QLabel("줄 수 (행, Rows):"), 0, 0)
        self.spin_rows = QSpinBox()
        self.spin_rows.setRange(1, 100)
        self.spin_rows.setValue(5)
        grid_size.addWidget(self.spin_rows, 0, 1)

        grid_size.addWidget(QLabel("칸 수 (열, Cols):"), 1, 0)
        self.spin_cols = QSpinBox()
        self.spin_cols.setRange(1, 50)
        self.spin_cols.setValue(5)
        grid_size.addWidget(self.spin_cols, 1, 1)

        layout.addWidget(grp_size)

        # 2. 서식 및 속성 그룹
        grp_opt = QGroupBox("표 서식 및 배치")
        v_opt = QVBoxLayout(grp_opt)

        self.chk_header = QCheckBox("첫 번째 줄을 제목(헤더) 스타일로 지정 (배경 음영)")
        self.chk_header.setChecked(True)
        v_opt.addWidget(self.chk_header)

        self.chk_autofit = QCheckBox("너비 맞춤: 본문 여백 폭에 100% 균등 분할")
        self.chk_autofit.setChecked(True)
        v_opt.addWidget(self.chk_autofit)

        layout.addWidget(grp_opt)

        # 3. 하단 버튼 바
        layout.addStretch()
        btn_box = QHBoxLayout()
        btn_box.addStretch()

        self.btn_ok = QPushButton("만들기 (Enter)")
        self.btn_ok.setStyleSheet("background-color: #4F46E5; color: white; font-weight: bold; padding: 6px 18px;")
        self.btn_ok.clicked.connect(self.accept)
        btn_box.addWidget(self.btn_ok)

        self.btn_cancel = QPushButton("취소 (Esc)")
        self.btn_cancel.clicked.connect(self.reject)
        btn_box.addWidget(self.btn_cancel)

        layout.addLayout(btn_box)

    def get_result(self):
        """(줄수, 칸수, 헤더여부, 너비자동맞춤) 튜플 반환"""
        return (
            self.spin_rows.value(),
            self.spin_cols.value(),
            self.chk_header.isChecked(),
            self.chk_autofit.isChecked()
        )
