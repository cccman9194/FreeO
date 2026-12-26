# -*- coding: utf-8 -*-
"""
table_properties_dialog.py - 한컴오피스 / MS Word 표준 표/셀 속성(Table Properties) 대화상자
단축키 Ctrl+N, K 또는 P로 호출되며, 표 위치 이동(좌/중/우 정렬, 문단 위/아래 이동),
너비/높이 수치 조절, 열 너비 균등 분배, 테두리 및 배경색 설정을 완벽하게 지원합니다.
"""

from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QTabWidget, 
    QWidget, QSpinBox, QDoubleSpinBox, QComboBox, QPushButton, 
    QColorDialog, QFrame, QMessageBox, QGroupBox, QGridLayout
)
from PyQt6.QtGui import (
    QColor, QTextTable, QTextTableFormat, QTextLength, 
    QTextCursor, QFont
)
from PyQt6.QtCore import Qt, pyqtSignal

try:
    from core.hwp_spec import mm_to_px, px_to_mm
except ImportError:
    from app.core.hwp_spec import mm_to_px, px_to_mm


class TablePropertiesDialog(QDialog):
    """상용 수준의 표 및 셀 속성 설정 대화상자"""

    def __init__(self, table: QTextTable, editor, parent=None):
        super().__init__(parent)
        self.table = table
        self.editor = editor
        self.setWindowTitle("표/셀 속성 (Ctrl+N, K)")
        self.resize(520, 480)
        self.setModal(True)

        self._read_current_properties()
        self._init_ui()

    def _read_current_properties(self):
        if not self.table:
            self.current_align = Qt.AlignmentFlag.AlignCenter
            self.current_left_margin = 0.0
            self.current_padding = 6.0
            self.current_border = 1.0
            self.current_border_color = QColor("#475569")
            self.current_bg_color = QColor("#1E293B")
            self.num_rows = 1
            self.num_cols = 1
            return

        fmt = self.table.format()
        self.current_align = fmt.alignment()
        self.current_left_margin = fmt.leftMargin()
        self.current_padding = fmt.cellPadding()
        self.current_border = fmt.border()
        self.current_border_color = fmt.borderBrush().color()
        if not self.current_border_color.isValid():
            self.current_border_color = QColor("#475569")
        
        self.current_bg_color = fmt.background().color()
        if not self.current_bg_color.isValid():
            self.current_bg_color = QColor("#1E293B")

        self.num_rows = self.table.rows()
        self.num_cols = self.table.columns()

        # 열 제약 조건 확인
        constraints = fmt.columnWidthConstraints()
        self.col_widths = []
        if constraints and len(constraints) == self.num_cols:
            for c in constraints:
                self.col_widths.append(c.rawValue())
        else:
            # 계산된 너비 추정
            layout = self.editor.document().documentLayout()
            f_rect = layout.frameBoundingRect(self.table)
            w = f_rect.width() if f_rect.width() > 50 else 600
            each_w = max(40.0, w / max(1, self.num_cols))
            self.col_widths = [each_w] * self.num_cols

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(12)

        self.tabs = QTabWidget()

        # 탭 1: 기본 및 위치/정렬
        self.tabs.addTab(self._create_general_tab(), "📐 표 위치 및 크기")

        # 탭 2: 열 및 행
        self.tabs.addTab(self._create_dimensions_tab(), "📊 열 & 행 조정")

        # 탭 3: 테두리 및 배경
        self.tabs.addTab(self._create_border_fill_tab(), "🎨 테두리 & 배경")

        layout.addWidget(self.tabs)

        # 하단 버튼 바
        btn_bar = QHBoxLayout()

        self.btn_move_up = QPushButton("⬆️ 한 문단 위로 이동")
        self.btn_move_up.setToolTip("표 전체를 이전 문단 위로 이동합니다. (Alt+Shift+Up)")
        self.btn_move_up.setStyleSheet("background-color: #334155; color: #F8FAFC; padding: 6px 10px;")
        self.btn_move_up.clicked.connect(self._on_move_up)
        btn_bar.addWidget(self.btn_move_up)

        self.btn_move_down = QPushButton("⬇️ 한 문단 아래로 이동")
        self.btn_move_down.setToolTip("표 전체를 다음 문단 아래로 이동합니다. (Alt+Shift+Down)")
        self.btn_move_down.setStyleSheet("background-color: #334155; color: #F8FAFC; padding: 6px 10px;")
        self.btn_move_down.clicked.connect(self._on_move_down)
        btn_bar.addWidget(self.btn_move_down)

        btn_bar.addStretch()

        self.btn_delete_table = QPushButton("🗑️ 표 삭제")
        self.btn_delete_table.setStyleSheet("background-color: #DC2626; color: white; padding: 6px 12px; font-weight: bold;")
        self.btn_delete_table.clicked.connect(self._on_delete_table)
        btn_bar.addWidget(self.btn_delete_table)

        btn_apply = QPushButton("적용(&A)")
        btn_apply.setStyleSheet("background-color: #4338CA; color: white; padding: 6px 14px; font-weight: bold;")
        btn_apply.clicked.connect(self._apply_properties)
        btn_bar.addWidget(btn_apply)

        btn_ok = QPushButton("확인(&O)")
        btn_ok.setStyleSheet("background-color: #4F46E5; color: white; padding: 6px 16px; font-weight: bold;")
        btn_ok.clicked.connect(self._on_ok)
        btn_bar.addWidget(btn_ok)

        btn_cancel = QPushButton("취소(&C)")
        btn_cancel.setStyleSheet("background-color: #475569; color: white; padding: 6px 12px;")
        btn_cancel.clicked.connect(self.reject)
        btn_bar.addWidget(btn_cancel)

        layout.addLayout(btn_bar)

    def _create_general_tab(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setSpacing(12)

        # 1. 위치 정렬 그룹
        grp_align = QGroupBox("표 수평 정렬 (위치)")
        g_layout = QGridLayout(grp_align)

        g_layout.addWidget(QLabel("표 배치:"), 0, 0)
        self.combo_align = QComboBox()
        self.combo_align.addItems(["왼쪽 정렬 (Left)", "가운데 정렬 (Center)", "오른쪽 정렬 (Right)"])
        if bool(self.current_align & Qt.AlignmentFlag.AlignHCenter):
            self.combo_align.setCurrentIndex(1)
        elif bool(self.current_align & Qt.AlignmentFlag.AlignRight):
            self.combo_align.setCurrentIndex(2)
        else:
            self.combo_align.setCurrentIndex(0)
        g_layout.addWidget(self.combo_align, 0, 1)

        g_layout.addWidget(QLabel("왼쪽 여백(들여쓰기):"), 1, 0)
        self.spin_left_margin = QDoubleSpinBox()
        self.spin_left_margin.setRange(0.0, 150.0)
        self.spin_left_margin.setSingleStep(1.0)
        self.spin_left_margin.setSuffix(" mm")
        self.spin_left_margin.setValue(px_to_mm(self.current_left_margin))
        g_layout.addWidget(self.spin_left_margin, 1, 1)

        layout.addWidget(grp_align)

        # 2. 표 전체 너비 그룹
        grp_size = QGroupBox("표 전체 너비 및 여백")
        s_layout = QGridLayout(grp_size)

        s_layout.addWidget(QLabel("너비 모드:"), 0, 0)
        self.combo_width_mode = QComboBox()
        self.combo_width_mode.addItems(["본문 너비 자동 맞춤 (100%)", "사용자 고정 너비 (mm)", "내용에 맞춤"])
        self.combo_width_mode.currentIndexChanged.connect(self._on_width_mode_changed)
        s_layout.addWidget(self.combo_width_mode, 0, 1)

        s_layout.addWidget(QLabel("전체 너비 수치:"), 1, 0)
        self.spin_total_width = QDoubleSpinBox()
        self.spin_total_width.setRange(20.0, 300.0)
        self.spin_total_width.setSingleStep(5.0)
        self.spin_total_width.setSuffix(" mm")
        total_px = sum(self.col_widths)
        self.spin_total_width.setValue(px_to_mm(total_px))
        self.spin_total_width.setEnabled(False)
        s_layout.addWidget(self.spin_total_width, 1, 1)

        s_layout.addWidget(QLabel("셀 안쪽 여백(패딩):"), 2, 0)
        self.spin_padding = QSpinBox()
        self.spin_padding.setRange(0, 30)
        self.spin_padding.setSuffix(" px")
        self.spin_padding.setValue(int(self.current_padding))
        s_layout.addWidget(self.spin_padding, 2, 1)

        layout.addWidget(grp_size)
        layout.addStretch()
        return w

    def _create_dimensions_tab(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setSpacing(12)

        grp_info = QGroupBox("표 구성 정보")
        i_layout = QGridLayout(grp_info)
        i_layout.addWidget(QLabel(f"총 행 수: <b>{self.num_rows}</b> 행"), 0, 0)
        i_layout.addWidget(QLabel(f"총 열 수: <b>{self.num_cols}</b> 열"), 0, 1)
        layout.addWidget(grp_info)

        grp_dist = QGroupBox("열/행 균등 분할")
        d_layout = QVBoxLayout(grp_dist)
        
        btn_dist_cols = QPushButton("↔️ 모든 열 너비를 균등하게 분배")
        btn_dist_cols.setStyleSheet("background-color: #334155; color: white; padding: 6px;")
        btn_dist_cols.clicked.connect(self._distribute_columns_evenly)
        d_layout.addWidget(btn_dist_cols)

        btn_fit_page = QPushButton("↔️ 표를 인쇄 본문 너비(100%)에 맞춤")
        btn_fit_page.setStyleSheet("background-color: #334155; color: white; padding: 6px;")
        btn_fit_page.clicked.connect(self._fit_table_to_page_width)
        d_layout.addWidget(btn_fit_page)

        layout.addWidget(grp_dist)

        # 개별 열 너비 조정
        grp_cols = QGroupBox("개별 열 너비 직접 설정")
        c_layout = QGridLayout(grp_cols)
        c_layout.addWidget(QLabel("조정할 열:"), 0, 0)
        self.combo_target_col = QComboBox()
        for i in range(self.num_cols):
            self.combo_target_col.addItem(f"{i + 1} 열 (현재 {px_to_mm(self.col_widths[i]):.1f} mm)")
        self.combo_target_col.currentIndexChanged.connect(self._on_target_col_changed)
        c_layout.addWidget(self.combo_target_col, 0, 1)

        c_layout.addWidget(QLabel("선택 열 너비:"), 1, 0)
        self.spin_col_width = QDoubleSpinBox()
        self.spin_col_width.setRange(5.0, 200.0)
        self.spin_col_width.setSingleStep(2.0)
        self.spin_col_width.setSuffix(" mm")
        if self.col_widths:
            self.spin_col_width.setValue(px_to_mm(self.col_widths[0]))
        self.spin_col_width.valueChanged.connect(self._on_col_width_value_changed)
        c_layout.addWidget(self.spin_col_width, 1, 1)

        self.lbl_dim_status = QLabel("")
        self.lbl_dim_status.setStyleSheet("color: #38BDF8; font-size: 11px; font-weight: 500;")
        layout.addWidget(self.lbl_dim_status)

        layout.addWidget(grp_cols)
        layout.addStretch()
        return w

    def _create_border_fill_tab(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setSpacing(12)

        grp_border = QGroupBox("표 테두리 선")
        b_layout = QGridLayout(grp_border)

        b_layout.addWidget(QLabel("테두리 두께:"), 0, 0)
        self.spin_border_width = QDoubleSpinBox()
        self.spin_border_width.setRange(0.0, 10.0)
        self.spin_border_width.setSingleStep(0.5)
        self.spin_border_width.setSuffix(" pt")
        self.spin_border_width.setValue(self.current_border if self.current_border > 0 else 1.0)
        b_layout.addWidget(self.spin_border_width, 0, 1)

        b_layout.addWidget(QLabel("테두리 색상:"), 1, 0)
        h_color = QHBoxLayout()
        self.btn_border_color = QPushButton("색상 변경...")
        self.btn_border_color.setStyleSheet("background-color: #334155; color: white;")
        self.btn_border_color.clicked.connect(self._pick_border_color)
        h_color.addWidget(self.btn_border_color)

        self.lbl_border_color_preview = QLabel("       ")
        self.lbl_border_color_preview.setStyleSheet(f"background-color: {self.current_border_color.name()}; border: 1px solid #94A3B8; border-radius: 3px;")
        h_color.addWidget(self.lbl_border_color_preview)
        h_color.addStretch()
        b_layout.addLayout(h_color, 1, 1)

        layout.addWidget(grp_border)

        grp_bg = QGroupBox("표 배경색")
        bg_layout = QGridLayout(grp_bg)

        bg_layout.addWidget(QLabel("전체 배경색:"), 0, 0)
        h_bg = QHBoxLayout()
        self.btn_bg_color = QPushButton("색상 변경...")
        self.btn_bg_color.setStyleSheet("background-color: #334155; color: white;")
        self.btn_bg_color.clicked.connect(self._pick_bg_color)
        h_bg.addWidget(self.btn_bg_color)

        self.lbl_bg_color_preview = QLabel("       ")
        self.lbl_bg_color_preview.setStyleSheet(f"background-color: {self.current_bg_color.name()}; border: 1px solid #94A3B8; border-radius: 3px;")
        h_bg.addWidget(self.lbl_bg_color_preview)

        self.btn_clear_bg = QPushButton("배경 없음(투명)")
        self.btn_clear_bg.setStyleSheet("background-color: #475569; color: white;")
        self.btn_clear_bg.clicked.connect(self._clear_bg_color)
        h_bg.addWidget(self.btn_clear_bg)
        h_bg.addStretch()
        bg_layout.addLayout(h_bg, 0, 1)

        layout.addWidget(grp_bg)
        layout.addStretch()
        return w

    def _on_width_mode_changed(self, idx: int):
        self.spin_total_width.setEnabled(idx == 1)

    def _on_target_col_changed(self, col_idx: int):
        if 0 <= col_idx < len(self.col_widths):
            self.spin_col_width.blockSignals(True)
            self.spin_col_width.setValue(px_to_mm(self.col_widths[col_idx]))
            self.spin_col_width.blockSignals(False)

    def _on_col_width_value_changed(self, val_mm: float):
        col_idx = self.combo_target_col.currentIndex()
        if 0 <= col_idx < len(self.col_widths):
            self.col_widths[col_idx] = mm_to_px(val_mm)
            self.combo_target_col.setItemText(col_idx, f"{col_idx + 1} 열 (현재 {val_mm:.1f} mm)")
            self.spin_total_width.setValue(px_to_mm(sum(self.col_widths)))

    def _distribute_columns_evenly(self):
        total_px = sum(self.col_widths)
        if total_px <= 10:
            total_px = 650.0
        avg_px = total_px / max(1, self.num_cols)
        self.col_widths = [avg_px] * self.num_cols
        for i in range(self.num_cols):
            self.combo_target_col.setItemText(i, f"{i + 1} 열 (현재 {px_to_mm(avg_px):.1f} mm)")
        cur_idx = self.combo_target_col.currentIndex()
        if 0 <= cur_idx < len(self.col_widths):
            self.spin_col_width.setValue(px_to_mm(self.col_widths[cur_idx]))
        if hasattr(self, "lbl_dim_status"):
            self.lbl_dim_status.setText("✅ 모든 열 너비가 균등하게 분배되었습니다. [적용] 또는 [확인]을 누르면 반영됩니다.")

    def _fit_table_to_page_width(self):
        # 현재 용지 및 여백에 따른 실제 본문 가용 폭 동적 계산
        target_w = self.editor.get_body_width_px() if hasattr(self.editor, "get_body_width_px") else 650.0
        avg_px = target_w / max(1, self.num_cols)
        self.col_widths = [avg_px] * self.num_cols
        self.spin_total_width.setValue(px_to_mm(target_w))
        for i in range(self.num_cols):
            self.combo_target_col.setItemText(i, f"{i + 1} 열 (현재 {px_to_mm(avg_px):.1f} mm)")
        cur_idx = self.combo_target_col.currentIndex()
        if 0 <= cur_idx < len(self.col_widths):
            self.spin_col_width.setValue(px_to_mm(self.col_widths[cur_idx]))
        if hasattr(self, "lbl_dim_status"):
            self.lbl_dim_status.setText("✅ 표가 인쇄 본문 너비(100%)에 맞춰 재계산되었습니다. [적용] 또는 [확인]을 누르면 반영됩니다.")

    def _pick_border_color(self):
        col = QColorDialog.getColor(self.current_border_color, self, "테두리 색상 선택")
        if col.isValid():
            self.current_border_color = col
            self.lbl_border_color_preview.setStyleSheet(f"background-color: {col.name()}; border: 1px solid #94A3B8; border-radius: 3px;")

    def _pick_bg_color(self):
        col = QColorDialog.getColor(self.current_bg_color, self, "표 배경색 선택")
        if col.isValid():
            self.current_bg_color = col
            self.lbl_bg_color_preview.setStyleSheet(f"background-color: {col.name()}; border: 1px solid #94A3B8; border-radius: 3px;")

    def _clear_bg_color(self):
        self.current_bg_color = QColor("transparent")
        self.lbl_bg_color_preview.setStyleSheet("background-color: transparent; border: 1px dashed #94A3B8; border-radius: 3px;")

    def _apply_properties(self):
        if not self.table:
            return
        fmt = self.table.format()

        # 1. 정렬
        align_idx = self.combo_align.currentIndex()
        if align_idx == 1:
            fmt.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        elif align_idx == 2:
            fmt.setAlignment(Qt.AlignmentFlag.AlignRight)
        else:
            fmt.setAlignment(Qt.AlignmentFlag.AlignLeft)

        # 2. 왼쪽 여백
        fmt.setLeftMargin(mm_to_px(self.spin_left_margin.value()))

        # 3. 셀 패딩
        fmt.setCellPadding(self.spin_padding.value())

        # 4. 테두리
        border_w = self.spin_border_width.value()
        fmt.setBorder(border_w)
        fmt.setBorderBrush(self.current_border_color)
        fmt.setBorderStyle(QTextTableFormat.BorderStyle.BorderStyle_Solid if border_w > 0 else QTextTableFormat.BorderStyle.BorderStyle_None)

        # 5. 배경색
        fmt.setBackground(self.current_bg_color)

        # 6. 열 너비 제약
        constraints = [QTextLength(QTextLength.Type.FixedLength, w) for w in self.col_widths]
        fmt.setColumnWidthConstraints(constraints)

        self.table.setFormat(fmt)
        if hasattr(self.editor, "document_modified"):
            self.editor.document_modified.emit()

    def _on_ok(self):
        self._apply_properties()
        self.accept()

    def _on_move_up(self):
        if hasattr(self.editor, "move_table_up"):
            ok = self.editor.move_table_up(self.table)
            if ok:
                QMessageBox.information(self, "완료", "표가 한 문단 위로 이동되었습니다.")
                self.accept()
            else:
                QMessageBox.warning(self, "이동 불가", "표를 더 이상 위로 이동할 수 없습니다. (문서의 맨 앞입니다)")

    def _on_move_down(self):
        if hasattr(self.editor, "move_table_down"):
            ok = self.editor.move_table_down(self.table)
            if ok:
                QMessageBox.information(self, "완료", "표가 한 문단 아래로 이동되었습니다.")
                self.accept()
            else:
                QMessageBox.warning(self, "이동 불가", "표를 더 이상 아래로 이동할 수 없습니다. (문서의 맨 뒤입니다)")

    def _on_delete_table(self):
        res = QMessageBox.question(
            self, "표 삭제 확인", 
            "현재 표 전체와 표 내부의 모든 내용을 삭제하시겠습니까?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if res == QMessageBox.StandardButton.Yes:
            if hasattr(self.editor, "delete_table"):
                self.editor.delete_table(self.table)
            else:
                cur = self.editor.textCursor()
                cur.setPosition(self.table.firstPosition() - 1)
                cur.setPosition(self.table.lastPosition() + 1, QTextCursor.MoveMode.KeepAnchor)
                cur.removeSelectedText()
            self.accept()
