# -*- coding: utf-8 -*-
"""
page_setup_dialog.py - 한컴오피스 표준 F7 편집 용지 설정 다이얼로그
HPageDef 및 HwpTemplate 역설계 규격 기반 용지 종류, 방향, 여백(mm) 정밀 제어
"""

from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QComboBox, 
    QDoubleSpinBox, QRadioButton, QButtonGroup, QGroupBox, 
    QPushButton, QFrame, QGridLayout
)
from PyQt6.QtGui import QFont
from PyQt6.QtCore import Qt

try:
    from core.hwp_spec import STANDARD_PAPERS, STANDARD_MARGINS, PageMargins
except ImportError:
    from app.core.hwp_spec import STANDARD_PAPERS, STANDARD_MARGINS, PageMargins


class PageSetupDialog(QDialog):
    def __init__(self, current_paper="A4", current_margins: PageMargins = None, is_landscape=False, parent=None):
        super().__init__(parent)
        self.setWindowTitle("편집 용지 설정 (한컴 F7 표준)")
        self.resize(460, 480)
        self.setModal(True)

        self.selected_paper = current_paper
        self.is_landscape = is_landscape
        self.margins = current_margins or STANDARD_MARGINS["public_default"]

        self._init_ui()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        # 1. 용지 종류 및 방향 그룹
        grp_paper = QGroupBox("용지 종류 및 방향")
        grid_paper = QGridLayout(grp_paper)

        grid_paper.addWidget(QLabel("용지 종류:"), 0, 0)
        self.combo_paper = QComboBox()
        for p_name in STANDARD_PAPERS.keys():
            p = STANDARD_PAPERS[p_name]
            self.combo_paper.addItem(f"{p.name} ({p.width_mm} × {p.height_mm} mm)", p_name)
        
        idx = self.combo_paper.findData(self.selected_paper)
        if idx >= 0:
            self.combo_paper.setCurrentIndex(idx)
        grid_paper.addWidget(self.combo_paper, 0, 1)

        grid_paper.addWidget(QLabel("용지 방향:"), 1, 0)
        orient_box = QHBoxLayout()
        self.rb_portrait = QRadioButton("좁게 (세로)")
        self.rb_landscape = QRadioButton("넓게 (가로)")
        if self.is_landscape:
            self.rb_landscape.setChecked(True)
        else:
            self.rb_portrait.setChecked(True)
        
        orient_group = QButtonGroup(self)
        orient_group.addButton(self.rb_portrait)
        orient_group.addButton(self.rb_landscape)
        orient_box.addWidget(self.rb_portrait)
        orient_box.addWidget(self.rb_landscape)
        orient_box.addStretch()
        grid_paper.addLayout(orient_box, 1, 1)

        layout.addWidget(grp_paper)

        # 2. 여백 프리셋 선택
        preset_box = QHBoxLayout()
        preset_box.addWidget(QLabel("여백 프리셋:"))
        self.combo_preset = QComboBox()
        self.combo_preset.addItem("사용자 지정", "custom")
        for key, m in STANDARD_MARGINS.items():
            self.combo_preset.addItem(m.name, key)
        self.combo_preset.currentIndexChanged.connect(self._on_preset_changed)
        preset_box.addWidget(self.combo_preset)
        layout.addLayout(preset_box)

        # 3. 용지 여백 그룹 (mm 단위)
        grp_margin = QGroupBox("용지 여백 (mm)")
        grid_margin = QGridLayout(grp_margin)

        # 위쪽 / 아래쪽
        grid_margin.addWidget(QLabel("위쪽:"), 0, 0)
        self.spin_top = self._create_mm_spinbox(self.margins.top_mm)
        grid_margin.addWidget(self.spin_top, 0, 1)

        grid_margin.addWidget(QLabel("아래쪽:"), 0, 2)
        self.spin_bottom = self._create_mm_spinbox(self.margins.bottom_mm)
        grid_margin.addWidget(self.spin_bottom, 0, 3)

        # 왼쪽 / 오른쪽
        grid_margin.addWidget(QLabel("왼쪽:"), 1, 0)
        self.spin_left = self._create_mm_spinbox(self.margins.left_mm)
        grid_margin.addWidget(self.spin_left, 1, 1)

        grid_margin.addWidget(QLabel("오른쪽:"), 1, 2)
        self.spin_right = self._create_mm_spinbox(self.margins.right_mm)
        grid_margin.addWidget(self.spin_right, 1, 3)

        # 머리말 / 꼬리말
        grid_margin.addWidget(QLabel("머리말:"), 2, 0)
        self.spin_header = self._create_mm_spinbox(self.margins.header_mm)
        grid_margin.addWidget(self.spin_header, 2, 1)

        grid_margin.addWidget(QLabel("꼬리말:"), 2, 2)
        self.spin_footer = self._create_mm_spinbox(self.margins.footer_mm)
        grid_margin.addWidget(self.spin_footer, 2, 3)

        # 제본
        grid_margin.addWidget(QLabel("제본:"), 3, 0)
        self.spin_gutter = self._create_mm_spinbox(self.margins.gutter_mm)
        grid_margin.addWidget(self.spin_gutter, 3, 1)

        layout.addWidget(grp_margin)

        # 4. 하단 버튼 바 (확인, 취소)
        layout.addStretch()
        btn_box = QHBoxLayout()
        btn_box.addStretch()

        self.btn_ok = QPushButton("설정 적용 (Enter)")
        self.btn_ok.setStyleSheet("background-color: #4F46E5; color: white; font-weight: bold; padding: 6px 18px;")
        self.btn_ok.clicked.connect(self.accept)
        btn_box.addWidget(self.btn_ok)

        self.btn_cancel = QPushButton("취소 (Esc)")
        self.btn_cancel.clicked.connect(self.reject)
        btn_box.addWidget(self.btn_cancel)

        layout.addLayout(btn_box)

    def _create_mm_spinbox(self, initial_val: float) -> QDoubleSpinBox:
        spin = QDoubleSpinBox()
        spin.setRange(0.0, 150.0)
        spin.setSingleStep(1.0)
        spin.setDecimals(1)
        spin.setSuffix(" mm")
        spin.setValue(initial_val)
        return spin

    def _on_preset_changed(self, idx: int):
        key = self.combo_preset.currentData()
        if key in STANDARD_MARGINS:
            m = STANDARD_MARGINS[key]
            self.spin_top.setValue(m.top_mm)
            self.spin_bottom.setValue(m.bottom_mm)
            self.spin_left.setValue(m.left_mm)
            self.spin_right.setValue(m.right_mm)
            self.spin_header.setValue(m.header_mm)
            self.spin_footer.setValue(m.footer_mm)
            self.spin_gutter.setValue(m.gutter_mm)

    def get_result(self):
        """설정된 편집 용지 및 여백 객체 반환"""
        paper_key = self.combo_paper.currentData()
        landscape = self.rb_landscape.isChecked()
        margins = PageMargins(
            name="사용자 설정",
            top_mm=self.spin_top.value(),
            bottom_mm=self.spin_bottom.value(),
            left_mm=self.spin_left.value(),
            right_mm=self.spin_right.value(),
            header_mm=self.spin_header.value(),
            footer_mm=self.spin_footer.value(),
            gutter_mm=self.spin_gutter.value()
        )
        return paper_key, landscape, margins
