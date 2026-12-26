# -*- coding: utf-8 -*-
"""
page_setup_dialog.py - 한컴오피스 표준 F7 편집 용지 설정 다이얼로그
HPageDef 및 HwpTemplate 역설계 규격 기반 용지 종류, 방향, 여백(mm) 정밀 제어 및 실시간 미리보기
"""

from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QComboBox,
    QDoubleSpinBox, QRadioButton, QButtonGroup, QGroupBox,
    QPushButton, QGridLayout, QWidget, QMessageBox
)
from PyQt6.QtGui import QPainter, QColor, QPen, QFont
from PyQt6.QtCore import Qt, QRectF

try:
    from core.hwp_spec import STANDARD_PAPERS, STANDARD_MARGINS, PageMargins, get_paper_dimensions_mm, get_standard_margins
except ImportError:
    from app.core.hwp_spec import STANDARD_PAPERS, STANDARD_MARGINS, PageMargins, get_paper_dimensions_mm, get_standard_margins


class PagePreviewWidget(QWidget):
    """용지 규격·방향·여백 비율을 실시간으로 시각화하는 미니 미리보기 위젯"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumSize(140, 175)
        self.paper_name = "A4"
        self.is_landscape = False
        self.margins = get_standard_margins("public_default")

    def update_preview(self, paper_name: str, is_landscape: bool, margins: PageMargins):
        self.paper_name = paper_name
        self.is_landscape = is_landscape
        self.margins = margins
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        w_mm, h_mm = get_paper_dimensions_mm(self.paper_name, self.is_landscape)
        avail_w = self.width() - 24
        avail_h = self.height() - 32
        scale = min(avail_w / max(1.0, w_mm), avail_h / max(1.0, h_mm))
        pw = w_mm * scale
        ph = h_mm * scale
        px = (self.width() - pw) / 2.0
        py = (self.height() - 18 - ph) / 2.0

        # 종이 그림자 & 용지 본체
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(0, 0, 0, 70))
        painter.drawRoundedRect(QRectF(px + 3, py + 3, pw, ph), 3, 3)

        painter.setPen(QPen(QColor("#94A3B8"), 1.2))
        painter.setBrush(QColor("#FFFFFF"))
        painter.drawRoundedRect(QRectF(px, py, pw, ph), 2, 2)

        # 본문 인쇄 영역 (여백 반영)
        lm = (self.margins.left_mm + self.margins.gutter_mm) * scale
        rm = self.margins.right_mm * scale
        tm = (self.margins.top_mm + self.margins.header_mm) * scale
        bm = (self.margins.bottom_mm + self.margins.footer_mm) * scale
        body_w = max(4.0, pw - lm - rm)
        body_h = max(4.0, ph - tm - bm)
        body_rect = QRectF(px + lm, py + tm, body_w, body_h)

        painter.setPen(QPen(QColor("#6366F1"), 1.0, Qt.PenStyle.DashLine))
        painter.setBrush(QColor(99, 102, 241, 28))
        painter.drawRect(body_rect)

        # 본문 모의 텍스트 줄
        painter.setPen(QPen(QColor("#64748B"), 1.0))
        line_y = body_rect.top() + 5
        while line_y < body_rect.bottom() - 4:
            painter.drawLine(int(body_rect.left() + 3), int(line_y), int(body_rect.right() - 3), int(line_y))
            line_y += 5

        # 하단 치수 라벨
        painter.setPen(QColor("#94A3B8"))
        painter.setFont(QFont("맑은 고딕", 8))
        orient_txt = "가로" if self.is_landscape else "세로"
        painter.drawText(
            QRectF(0, self.height() - 20, self.width(), 18),
            Qt.AlignmentFlag.AlignCenter,
            f"{self.paper_name} {orient_txt} ({w_mm:.0f}×{h_mm:.0f}mm)",
        )
        painter.end()


class PageSetupDialog(QDialog):
    def __init__(self, current_paper="A4", current_margins: PageMargins = None, is_landscape=False, parent=None):
        super().__init__(parent)
        self.setWindowTitle("편집 용지 설정 (한컴 F7 표준)")
        self.resize(560, 480)
        self.setModal(True)

        self.selected_paper = current_paper if current_paper in STANDARD_PAPERS else "A4"
        self.is_landscape = bool(is_landscape)
        self.margins = current_margins.clone() if current_margins else get_standard_margins("public_default")

        self._init_ui()
        self._sync_preview()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        top_split = QHBoxLayout()
        left_col = QVBoxLayout()
        left_col.setSpacing(10)

        # 1. 용지 종류 및 방향 그룹
        grp_paper = QGroupBox("용지 종류 및 방향")
        grid_paper = QGridLayout(grp_paper)

        grid_paper.addWidget(QLabel("용지 종류:"), 0, 0)
        self.combo_paper = QComboBox()
        for p_name, p in STANDARD_PAPERS.items():
            self.combo_paper.addItem(f"{p.name} ({p.width_mm} × {p.height_mm} mm)", p_name)

        idx = self.combo_paper.findData(self.selected_paper)
        if idx >= 0:
            self.combo_paper.setCurrentIndex(idx)
        self.combo_paper.currentIndexChanged.connect(self._sync_preview)
        grid_paper.addWidget(self.combo_paper, 0, 1)

        grid_paper.addWidget(QLabel("용지 방향:"), 1, 0)
        orient_box = QHBoxLayout()
        self.rb_portrait = QRadioButton("좁게 (세로)")
        self.rb_landscape = QRadioButton("넓게 (가로)")
        if self.is_landscape:
            self.rb_landscape.setChecked(True)
        else:
            self.rb_portrait.setChecked(True)

        self.orient_group = QButtonGroup(self)
        self.orient_group.addButton(self.rb_portrait)
        self.orient_group.addButton(self.rb_landscape)
        self.rb_portrait.toggled.connect(self._sync_preview)
        self.rb_landscape.toggled.connect(self._sync_preview)
        orient_box.addWidget(self.rb_portrait)
        orient_box.addWidget(self.rb_landscape)
        orient_box.addStretch()
        grid_paper.addLayout(orient_box, 1, 1)

        left_col.addWidget(grp_paper)

        # 2. 여백 프리셋 선택
        preset_box = QHBoxLayout()
        preset_box.addWidget(QLabel("여백 프리셋:"))
        self.combo_preset = QComboBox()
        self.combo_preset.addItem("사용자 지정", "custom")
        for key, m in STANDARD_MARGINS.items():
            self.combo_preset.addItem(m.name, key)
        self.combo_preset.currentIndexChanged.connect(self._on_preset_changed)
        preset_box.addWidget(self.combo_preset)
        left_col.addLayout(preset_box)

        top_split.addLayout(left_col, 3)

        # 실시간 미니 용지 미리보기
        grp_preview = QGroupBox("용지 미리보기")
        pv_lay = QVBoxLayout(grp_preview)
        self.preview_widget = PagePreviewWidget(grp_preview)
        pv_lay.addWidget(self.preview_widget)
        top_split.addWidget(grp_preview, 2)

        layout.addLayout(top_split)

        # 3. 용지 여백 그룹 (mm 단위)
        grp_margin = QGroupBox("용지 여백 (mm)")
        grid_margin = QGridLayout(grp_margin)

        grid_margin.addWidget(QLabel("위쪽:"), 0, 0)
        self.spin_top = self._create_mm_spinbox(self.margins.top_mm)
        grid_margin.addWidget(self.spin_top, 0, 1)

        grid_margin.addWidget(QLabel("아래쪽:"), 0, 2)
        self.spin_bottom = self._create_mm_spinbox(self.margins.bottom_mm)
        grid_margin.addWidget(self.spin_bottom, 0, 3)

        grid_margin.addWidget(QLabel("왼쪽:"), 1, 0)
        self.spin_left = self._create_mm_spinbox(self.margins.left_mm)
        grid_margin.addWidget(self.spin_left, 1, 1)

        grid_margin.addWidget(QLabel("오른쪽:"), 1, 2)
        self.spin_right = self._create_mm_spinbox(self.margins.right_mm)
        grid_margin.addWidget(self.spin_right, 1, 3)

        grid_margin.addWidget(QLabel("머리말:"), 2, 0)
        self.spin_header = self._create_mm_spinbox(self.margins.header_mm)
        grid_margin.addWidget(self.spin_header, 2, 1)

        grid_margin.addWidget(QLabel("꼬리말:"), 2, 2)
        self.spin_footer = self._create_mm_spinbox(self.margins.footer_mm)
        grid_margin.addWidget(self.spin_footer, 2, 3)

        grid_margin.addWidget(QLabel("제본:"), 3, 0)
        self.spin_gutter = self._create_mm_spinbox(self.margins.gutter_mm)
        grid_margin.addWidget(self.spin_gutter, 3, 1)

        self.lbl_body_dim = QLabel("")
        self.lbl_body_dim.setStyleSheet("color: #38BDF8; font-size: 9.5pt; font-weight: 600;")
        grid_margin.addWidget(self.lbl_body_dim, 3, 2, 1, 2)

        layout.addWidget(grp_margin)

        # 4. 하단 버튼 바 (확인, 취소)
        layout.addStretch()
        btn_box = QHBoxLayout()
        btn_box.addStretch()

        self.btn_ok = QPushButton("설정 적용 (Enter)")
        self.btn_ok.setDefault(True)
        self.btn_ok.setStyleSheet("background-color: #4F46E5; color: white; font-weight: bold; padding: 6px 18px;")
        self.btn_ok.clicked.connect(self._validate_and_accept)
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
        spin.setValue(float(initial_val))
        spin.valueChanged.connect(self._sync_preview)
        return spin

    def _on_preset_changed(self, idx: int):
        key = self.combo_preset.currentData()
        if key in STANDARD_MARGINS:
            m = STANDARD_MARGINS[key]
            for sp, val in (
                (self.spin_top, m.top_mm),
                (self.spin_bottom, m.bottom_mm),
                (self.spin_left, m.left_mm),
                (self.spin_right, m.right_mm),
                (self.spin_header, m.header_mm),
                (self.spin_footer, m.footer_mm),
                (self.spin_gutter, m.gutter_mm),
            ):
                sp.blockSignals(True)
                sp.setValue(val)
                sp.blockSignals(False)
            self._sync_preview()

    def _sync_preview(self, *args):
        paper_key, landscape, margins = self.get_result()
        w_mm, h_mm = get_paper_dimensions_mm(paper_key, landscape)
        body_w = w_mm - (margins.left_mm + margins.gutter_mm + margins.right_mm)
        body_h = h_mm - (margins.top_mm + margins.header_mm + margins.bottom_mm + margins.footer_mm)
        if body_w >= 20.0 and body_h >= 20.0:
            self.lbl_body_dim.setStyleSheet("color: #38BDF8; font-size: 9pt; font-weight: 600;")
            self.lbl_body_dim.setText(f"본문 인쇄 영역: {body_w:.1f} × {body_h:.1f} mm")
        else:
            self.lbl_body_dim.setStyleSheet("color: #F87171; font-size: 9pt; font-weight: 600;")
            self.lbl_body_dim.setText("여백이 용지 크기보다 큽니다!")
        self.preview_widget.update_preview(paper_key, landscape, margins)

    def _validate_and_accept(self):
        paper_key, landscape, margins = self.get_result()
        w_mm, h_mm = get_paper_dimensions_mm(paper_key, landscape)
        body_w = w_mm - (margins.left_mm + margins.gutter_mm + margins.right_mm)
        body_h = h_mm - (margins.top_mm + margins.header_mm + margins.bottom_mm + margins.footer_mm)
        if body_w < 20.0 or body_h < 20.0:
            QMessageBox.warning(
                self, "여백 설정 오류",
                f"여백 합계가 너무 커서 본문 영역({body_w:.1f} × {body_h:.1f} mm)을 확보할 수 없습니다.\n"
                "본문 너비와 높이가 최소 20mm 이상 남도록 여백을 줄여 주십시오."
            )
            return
        self.accept()

    def get_result(self):
        """설정된 편집 용지 및 여백 객체 반환"""
        paper_key = self.combo_paper.currentData() or "A4"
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
