# -*- coding: utf-8 -*-
"""
xlsx_editor.py - MS Excel (.xlsx) 비주얼 스프레드시트 편집기
(시트 전환/추가/삭제, 셀 수식 및 데이터 편집, 행/열 삽입/삭제, 서식/정렬/셀병합, CSV 내보내기, 빠른 통계 계산)
"""

import os
import csv
from datetime import datetime
from typing import Optional, List, Any
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QTableWidget, 
    QTableWidgetItem, QPushButton, QTabBar, QLineEdit, QHeaderView,
    QMessageBox, QFileDialog, QMenu, QColorDialog, QFontDialog,
    QInputDialog, QApplication, QDialog, QCheckBox, QGridLayout
)
from PyQt6.QtGui import QFont, QColor, QBrush, QKeySequence, QAction
from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtPrintSupport import QPrinter, QPrintDialog, QPrintPreviewDialog
from openpyxl.utils import get_column_letter

try:
    from core.xlsx_engine import XLSXDocument
    from core.formula_engine import ExcelFormulaEngine, format_eval_result
    from ui.doc_stats_dialog import DocumentStatisticsDialog
except ImportError:
    from app.core.xlsx_engine import XLSXDocument
    from app.core.formula_engine import ExcelFormulaEngine, format_eval_result
    from app.ui.doc_stats_dialog import DocumentStatisticsDialog


class XLSXFindReplaceDialog(QDialog):
    """Excel 스프레드시트 전용 찾기 및 바꾸기 대화상자"""

    def __init__(self, table_widget: QTableWidget, initial_mode: str = "find", parent=None):
        super().__init__(parent)
        self.table_widget = table_widget
        self.setWindowTitle("Excel 찾기 및 바꾸기")
        self.resize(400, 200)

        layout = QVBoxLayout(self)
        grid = QGridLayout()
        grid.setSpacing(8)

        grid.addWidget(QLabel("찾을 내용:"), 0, 0)
        self.edit_find = QLineEdit()
        grid.addWidget(self.edit_find, 0, 1)

        grid.addWidget(QLabel("바꿀 내용:"), 1, 0)
        self.edit_replace = QLineEdit()
        grid.addWidget(self.edit_replace, 1, 1)

        self.chk_match_case = QCheckBox("대소문자 구분")
        grid.addWidget(self.chk_match_case, 2, 1)

        layout.addLayout(grid)

        btn_box = QHBoxLayout()
        self.btn_find_next = QPushButton("다음 찾기")
        self.btn_find_next.clicked.connect(self.find_next)
        btn_box.addWidget(self.btn_find_next)

        self.btn_replace = QPushButton("바꾸기")
        self.btn_replace.clicked.connect(self.replace_current)
        btn_box.addWidget(self.btn_replace)

        self.btn_replace_all = QPushButton("모두 바꾸기")
        self.btn_replace_all.clicked.connect(self.replace_all)
        btn_box.addWidget(self.btn_replace_all)

        self.btn_close = QPushButton("닫기")
        self.btn_close.clicked.connect(self.close)
        btn_box.addWidget(self.btn_close)

        layout.addLayout(btn_box)

        cur_item = self.table_widget.currentItem()
        if cur_item and cur_item.text():
            self.edit_find.setText(cur_item.text())

    def _get_match(self, text: str, query: str) -> bool:
        if not self.chk_match_case.isChecked():
            return query.lower() in text.lower()
        return query in text

    def find_next(self):
        query = self.edit_find.text()
        if not query:
            return

        start_r = max(0, self.table_widget.currentRow())
        start_c = max(0, self.table_widget.currentColumn() + 1)
        rows = self.table_widget.rowCount()
        cols = self.table_widget.columnCount()

        for idx in range(rows * cols):
            curr_flat = (start_r * cols + start_c + idx) % (rows * cols)
            r = curr_flat // cols
            c = curr_flat % cols
            it = self.table_widget.item(r, c)
            if it and self._get_match(it.text(), query):
                self.table_widget.setCurrentCell(r, c)
                self.table_widget.scrollToItem(it)
                return

        QMessageBox.information(self, "찾기 결과", f"'{query}' 일치 항목을 찾을 수 없습니다.")

    def replace_current(self):
        import re
        query = self.edit_find.text()
        repl = self.edit_replace.text()
        if not query:
            return

        it = self.table_widget.currentItem()
        if it and self._get_match(it.text(), query):
            if not self.chk_match_case.isChecked():
                new_val = re.sub(re.escape(query), lambda _: repl, it.text(), flags=re.IGNORECASE)
            else:
                new_val = it.text().replace(query, repl)
            it.setText(new_val)

        self.find_next()

    def replace_all(self):
        import re
        query = self.edit_find.text()
        repl = self.edit_replace.text()
        if not query:
            return

        cnt = 0
        for r in range(self.table_widget.rowCount()):
            for c in range(self.table_widget.columnCount()):
                it = self.table_widget.item(r, c)
                if it and self._get_match(it.text(), query):
                    if not self.chk_match_case.isChecked():
                        new_val = re.sub(re.escape(query), lambda _: repl, it.text(), flags=re.IGNORECASE)
                    else:
                        new_val = it.text().replace(query, repl)
                    it.setText(new_val)
                    cnt += 1

        QMessageBox.information(self, "바꾸기 완료", f"총 {cnt}개 항목이 변경되었습니다.")


class XLSXEditorWidget(QWidget):
    document_modified = pyqtSignal()

    def __init__(self, filepath: str, parent=None):
        super().__init__(parent)
        self.filepath = filepath
        self.xlsx_doc = XLSXDocument(filepath)
        self.current_sheet_name = None
        self._undo_stack = []
        self._redo_stack = []
        self._last_grid_snapshot = None
        self._is_restoring_snapshot = False
        self._show_evaluated_values = False
        self._raw_formulas = {}  # (row, col) -> raw formula string
        self._init_ui()
        self.load_data()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(6)

        # 상단 정보 및 액션 바
        top_bar = QHBoxLayout()
        self.lbl_info = QLabel("MS Excel 로드 중...")
        self.lbl_info.setStyleSheet("font-weight: 600; color: #818CF8;")
        top_bar.addWidget(self.lbl_info)

        top_bar.addStretch()

        self.btn_add_row = QPushButton("➕ 행 추가")
        self.btn_add_row.setToolTip("선택된 셀 위치 또는 마지막 데이터 아래에 새 행을 추가합니다.")
        self.btn_add_row.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_add_row.clicked.connect(self._on_add_row)
        top_bar.addWidget(self.btn_add_row)

        self.btn_del_row = QPushButton("➖ 행 삭제")
        self.btn_del_row.setToolTip("선택된 행을 삭제합니다.")
        self.btn_del_row.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_del_row.clicked.connect(self._on_del_row)
        top_bar.addWidget(self.btn_del_row)

        self.btn_add_col = QPushButton("➕ 열 추가")
        self.btn_add_col.setToolTip("선택된 열 오른쪽에 새 열을 추가합니다.")
        self.btn_add_col.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_add_col.clicked.connect(self._on_add_col)
        top_bar.addWidget(self.btn_add_col)

        self.btn_del_col = QPushButton("➖ 열 삭제")
        self.btn_del_col.setToolTip("선택된 열을 삭제합니다.")
        self.btn_del_col.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_del_col.clicked.connect(self._on_del_col)
        top_bar.addWidget(self.btn_del_col)

        self.btn_calc_sum = QPushButton("∑ 빠른 합계/평균")
        self.btn_calc_sum.setToolTip("선택된 영역의 셀 숫자 합계, 평균, 개수를 계산합니다.")
        self.btn_calc_sum.setStyleSheet("background-color: #4338CA; color: white; padding: 4px 10px; font-weight: bold;")
        self.btn_calc_sum.clicked.connect(lambda: self._calc_selection_sum(show_dialog=True))
        top_bar.addWidget(self.btn_calc_sum)

        self.btn_toggle_eval = QPushButton("🧮 계산값 보기")
        self.btn_toggle_eval.setCheckable(True)
        self.btn_toggle_eval.setToolTip("셀에 수식 원문(=SUM...) 대신 실시간 계산된 결과값을 표시합니다.")
        self.btn_toggle_eval.setStyleSheet("background-color: #0284C7; color: white; padding: 4px 8px; font-weight: bold;")
        self.btn_toggle_eval.toggled.connect(self._on_toggle_eval_display)
        top_bar.addWidget(self.btn_toggle_eval)

        self.btn_make_chart = QPushButton("📈 차트 생성")
        self.btn_make_chart.setToolTip("선택한 셀 영역 또는 현재 시트 데이터로 고해상도 차트 이미지를 생성합니다.")
        self.btn_make_chart.setStyleSheet("background-color: #059669; color: white; padding: 4px 8px; font-weight: bold;")
        self.btn_make_chart.clicked.connect(self.generate_chart_from_selection)
        top_bar.addWidget(self.btn_make_chart)

        self.btn_export_csv = QPushButton("CSV 내보내기")
        self.btn_export_csv.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_export_csv.clicked.connect(self.export_csv)
        top_bar.addWidget(self.btn_export_csv)

        self.btn_save = QPushButton("💾 Excel 저장")
        self.btn_save.setStyleSheet("background-color: #4F46E5; color: white; font-weight: bold; padding: 4px 12px;")
        self.btn_save.clicked.connect(self.save)
        top_bar.addWidget(self.btn_save)

        layout.addLayout(top_bar)

        # 수식 입력줄 (Formula bar)
        formula_bar = QHBoxLayout()
        lbl_fx = QLabel("fx :")
        lbl_fx.setStyleSheet("font-weight: bold; color: #818CF8;")
        formula_bar.addWidget(lbl_fx)
        
        self.edit_formula = QLineEdit()
        self.edit_formula.setPlaceholderText("선택된 셀의 값 또는 수식 입력... (예: =SUM(C2:C10), =C2*D2, =IF(E2>100000,\"고액\",\"일반\"))")
        self.edit_formula.returnPressed.connect(self._on_formula_submitted)
        formula_bar.addWidget(self.edit_formula)

        self.lbl_formula_eval = QLabel("")
        self.lbl_formula_eval.setStyleSheet("color: #34D399; font-weight: bold; padding: 0 8px;")
        formula_bar.addWidget(self.lbl_formula_eval)
        layout.addLayout(formula_bar)

        # 스프레드시트 그리드
        self.table_widget = QTableWidget()
        self.table_widget.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.table_widget.currentCellChanged.connect(self._on_cell_selected)
        self.table_widget.cellChanged.connect(self._on_cell_changed)
        
        # 우클릭 컨텍스트 메뉴 설정
        self.table_widget.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table_widget.customContextMenuRequested.connect(self._show_context_menu)

        layout.addWidget(self.table_widget)

        # 하단 시트 탭 바 + 시트 추가 버튼
        bottom_bar = QHBoxLayout()
        self.sheet_tab_bar = QTabBar()
        self.sheet_tab_bar.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.sheet_tab_bar.customContextMenuRequested.connect(self._show_tab_context_menu)
        self.sheet_tab_bar.currentChanged.connect(self._on_sheet_tab_changed)
        bottom_bar.addWidget(self.sheet_tab_bar)

        self.btn_new_sheet = QPushButton("➕ 새 시트")
        self.btn_new_sheet.setStyleSheet("background-color: #334155; color: white; font-size: 10pt; padding: 2px 8px;")
        self.btn_new_sheet.clicked.connect(self.add_sheet_action)
        bottom_bar.addWidget(self.btn_new_sheet)

        bottom_bar.addStretch()
        layout.addLayout(bottom_bar)

    def load_data(self):
        if not self.xlsx_doc.is_loaded:
            return

        sheets = self.xlsx_doc.get_sheet_names()
        self.sheet_tab_bar.blockSignals(True)
        while self.sheet_tab_bar.count() > 0:
            self.sheet_tab_bar.removeTab(0)
        for s in sheets:
            self.sheet_tab_bar.addTab(s)
        self.sheet_tab_bar.blockSignals(False)

        if sheets:
            self.current_sheet_name = sheets[0]
            self._load_sheet(self.current_sheet_name)

    def _load_sheet(self, sheet_name: str):
        self.current_sheet_name = sheet_name
        data = self.xlsx_doc.get_sheet_data(sheet_name)
        style_info = self.xlsx_doc.get_sheet_styles(sheet_name)
        cell_styles = style_info.get("cells", {})
        merges = style_info.get("merges", [])

        num_rows = len(data) if data else 10
        num_cols = max([len(r) for r in data]) if data else 6
        num_cols = max(num_cols, 6)

        self._raw_formulas.clear()
        self.table_widget.blockSignals(True)
        self.table_widget.clearSpans()
        self.table_widget.setRowCount(max(num_rows + 6, 15))
        self.table_widget.setColumnCount(max(num_cols + 2, 8))

        self._update_column_headers()

        for r_idx, row in enumerate(data):
            for c_idx, val in enumerate(row):
                text_val = str(val) if val is not None else ""
                item = QTableWidgetItem(text_val)
                item.setData(Qt.ItemDataRole.UserRole, text_val)
                if text_val.startswith("="):
                    self._raw_formulas[(r_idx, c_idx)] = text_val

                st = cell_styles.get((r_idx, c_idx))
                if st:
                    f = item.font()
                    if st.get("bold"): f.setBold(True)
                    if st.get("italic"): f.setItalic(True)
                    if st.get("underline"): f.setUnderline(True)
                    item.setFont(f)
                    if st.get("bg"):
                        item.setBackground(QBrush(QColor(st["bg"])))
                    al = st.get("align", "")
                    if al == "center":
                        item.setTextAlignment(int(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter))
                    elif al == "right":
                        item.setTextAlignment(int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter))
                self.table_widget.setItem(r_idx, c_idx, item)

        for (r0, c0, r_span, c_span) in merges:
            if r_span > 1 or c_span > 1:
                self.table_widget.setSpan(r0, c0, r_span, c_span)

        self.table_widget.resizeColumnsToContents()
        self.table_widget.blockSignals(False)

        self._refresh_formula_tooltips()
        self._last_grid_snapshot = self._capture_grid_snapshot()
        self.lbl_info.setText(
            f"MS Excel: 시트 '{sheet_name}' | {num_rows}행 × {num_cols}열"
        )

    def _update_column_headers(self):
        col_headers = [get_column_letter(i + 1) for i in range(self.table_widget.columnCount())]
        self.table_widget.setHorizontalHeaderLabels(col_headers)

    def _on_sheet_tab_changed(self, index: int):
        if index >= 0:
            # 기존 시트 데이터 백업/동기화
            self._sync_table_to_model()
            sheet_name = self.sheet_tab_bar.tabText(index)
            self._load_sheet(sheet_name)

    def _get_raw_cell_text(self, row: int, col: int) -> str:
        if (row, col) in self._raw_formulas:
            return self._raw_formulas[(row, col)]
        item = self.table_widget.item(row, col)
        if not item:
            return ""
        raw = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(raw, str) and raw.startswith("="):
            return raw
        return item.text()

    def evaluate_cell_value(self, row: int, col: int) -> Any:
        """지정된 셀의 수식을 실시간 계산하여 반환합니다."""
        engine = ExcelFormulaEngine(self._get_raw_cell_text)
        return engine.evaluate_cell(row, col)

    def _refresh_formula_tooltips(self):
        engine = ExcelFormulaEngine(self._get_raw_cell_text)
        self.table_widget.blockSignals(True)
        try:
            for r in range(self.table_widget.rowCount()):
                for c in range(self.table_widget.columnCount()):
                    raw = self._get_raw_cell_text(r, c)
                    if isinstance(raw, str) and raw.startswith("="):
                        val = engine.evaluate_cell(r, c)
                        fmt_val = format_eval_result(val)
                        it = self.table_widget.item(r, c)
                        if it:
                            it.setData(Qt.ItemDataRole.UserRole, raw)
                            it.setToolTip(f"수식: {raw}\n계산값: {fmt_val}")
                            if self._show_evaluated_values:
                                it.setText(fmt_val)
                            else:
                                it.setText(raw)
        finally:
            self.table_widget.blockSignals(False)

    def _on_toggle_eval_display(self, checked: bool):
        self._show_evaluated_values = checked
        self.btn_toggle_eval.setText("📝 수식 원문 보기" if checked else "🧮 계산값 보기")
        self._refresh_formula_tooltips()

    def _capture_grid_snapshot(self) -> List[List[str]]:
        rows = self.table_widget.rowCount()
        cols = self.table_widget.columnCount()
        return [[self._get_raw_cell_text(r, c) for c in range(cols)] for r in range(rows)]

    def _push_undo_snapshot(self):
        if self._is_restoring_snapshot:
            return
        snap = self._last_grid_snapshot if self._last_grid_snapshot is not None else self._capture_grid_snapshot()
        if self._undo_stack and self._undo_stack[-1] == snap:
            return
        self._undo_stack.append([list(r) for r in snap])
        if len(self._undo_stack) > 30:
            self._undo_stack.pop(0)
        self._redo_stack.clear()

    def _commit_grid_snapshot(self):
        if not self._is_restoring_snapshot:
            self._last_grid_snapshot = self._capture_grid_snapshot()

    def _restore_snapshot(self, snap: List[List[str]]):
        self._is_restoring_snapshot = True
        self._raw_formulas.clear()
        self.table_widget.blockSignals(True)
        try:
            rows = len(snap)
            cols = max((len(r) for r in snap), default=8)
            self.table_widget.setRowCount(rows)
            self.table_widget.setColumnCount(cols)
            self._update_column_headers()
            for r, row_vals in enumerate(snap):
                for c, val in enumerate(row_vals):
                    it = QTableWidgetItem(val)
                    it.setData(Qt.ItemDataRole.UserRole, val)
                    if isinstance(val, str) and val.startswith("="):
                        self._raw_formulas[(r, c)] = val
                    self.table_widget.setItem(r, c, it)
        finally:
            self.table_widget.blockSignals(False)
            self._is_restoring_snapshot = False
        self._refresh_formula_tooltips()
        self._last_grid_snapshot = self._capture_grid_snapshot()
        self._sync_table_to_model()
        self.document_modified.emit()

    def _on_cell_selected(self, currentRow: int, currentColumn: int, previousRow: int, previousColumn: int):
        raw = self._get_raw_cell_text(currentRow, currentColumn)
        self.edit_formula.setText(raw)
        if isinstance(raw, str) and raw.startswith("="):
            val = self.evaluate_cell_value(currentRow, currentColumn)
            self.lbl_formula_eval.setText(f"➔ {format_eval_result(val)}")
        else:
            self.lbl_formula_eval.setText("")

    def _on_formula_submitted(self):
        r = self.table_widget.currentRow()
        c = self.table_widget.currentColumn()
        if r >= 0 and c >= 0:
            self._push_undo_snapshot()
            val = self.edit_formula.text()
            if val.startswith("="):
                self._raw_formulas[(r, c)] = val
            else:
                self._raw_formulas.pop((r, c), None)
            item = self.table_widget.item(r, c)
            self.table_widget.blockSignals(True)
            if not item:
                item = QTableWidgetItem(val)
                self.table_widget.setItem(r, c, item)
            else:
                item.setText(val)
            item.setData(Qt.ItemDataRole.UserRole, val)
            self.table_widget.blockSignals(False)
            self.xlsx_doc.set_cell_value(self.current_sheet_name, r + 1, c + 1, val)
            self._refresh_formula_tooltips()
            self._commit_grid_snapshot()
            if val.startswith("="):
                res = self.evaluate_cell_value(r, c)
                self.lbl_formula_eval.setText(f"➔ {format_eval_result(res)}")
            else:
                self.lbl_formula_eval.setText("")
            self.document_modified.emit()

    def _on_cell_changed(self, row: int, col: int):
        if self._is_restoring_snapshot:
            return
        self._push_undo_snapshot()
        item = self.table_widget.item(row, col)
        val = item.text() if item else ""
        if item:
            item.setData(Qt.ItemDataRole.UserRole, val)
        if val.startswith("="):
            self._raw_formulas[(row, col)] = val
        else:
            self._raw_formulas.pop((row, col), None)
        self.xlsx_doc.set_cell_value(self.current_sheet_name, row + 1, col + 1, val)
        self._refresh_formula_tooltips()
        self._commit_grid_snapshot()
        self.document_modified.emit()

    # ==========================================
    # 행 / 열 정밀 삽입 및 삭제 (상용 오피스 규격)
    # ==========================================

    def _rebuild_raw_formulas_from_items(self):
        """행/열 삽입·삭제 후 QTableWidgetItem UserRole을 기준으로 _raw_formulas 좌표를 재동기화합니다."""
        self._raw_formulas.clear()
        for r in range(self.table_widget.rowCount()):
            for c in range(self.table_widget.columnCount()):
                it = self.table_widget.item(r, c)
                if it:
                    raw = it.data(Qt.ItemDataRole.UserRole)
                    if isinstance(raw, str) and raw.startswith("="):
                        self._raw_formulas[(r, c)] = raw
                    elif it.text().startswith("="):
                        self._raw_formulas[(r, c)] = it.text()
                        it.setData(Qt.ItemDataRole.UserRole, it.text())

    def insert_row_below(self):
        """선택된 셀 바로 아래 또는 데이터 마지막 행 바로 아래에 새 행 삽입"""
        self._push_undo_snapshot()
        curr_r = self.table_widget.currentRow()
        if curr_r < 0:
            last_r = -1
            for r in range(self.table_widget.rowCount()):
                for c in range(self.table_widget.columnCount()):
                    it = self.table_widget.item(r, c)
                    if it and it.text().strip():
                        last_r = max(last_r, r)
            target_r = max(0, last_r + 1)
        else:
            target_r = curr_r + 1

        self.table_widget.insertRow(target_r)
        self.xlsx_doc.insert_rows(self.current_sheet_name, target_r + 1)
        self._rebuild_raw_formulas_from_items()
        self._refresh_formula_tooltips()
        self._commit_grid_snapshot()

        curr_c = max(0, self.table_widget.currentColumn())
        self.table_widget.setCurrentCell(target_r, curr_c)
        item = self.table_widget.item(target_r, curr_c)
        if item:
            self.table_widget.scrollToItem(item)

        self.document_modified.emit()

    def insert_row_above(self):
        """선택된 셀 위치에 새 행 삽입 (기존 행 아래로 밀림)"""
        self._push_undo_snapshot()
        curr_r = self.table_widget.currentRow()
        target_r = max(0, curr_r) if curr_r >= 0 else 0

        self.table_widget.insertRow(target_r)
        self.xlsx_doc.insert_rows(self.current_sheet_name, target_r + 1)
        self._rebuild_raw_formulas_from_items()
        self._refresh_formula_tooltips()
        self._commit_grid_snapshot()

        curr_c = max(0, self.table_widget.currentColumn())
        self.table_widget.setCurrentCell(target_r, curr_c)
        item = self.table_widget.item(target_r, curr_c)
        if item:
            self.table_widget.scrollToItem(item)

        self.document_modified.emit()

    def _on_add_row(self):
        self.insert_row_below()

    def delete_row(self):
        """현재 선택된 행 삭제"""
        r = self.table_widget.currentRow()
        if r >= 0:
            self._push_undo_snapshot()
            self.table_widget.removeRow(r)
            self.xlsx_doc.delete_rows(self.current_sheet_name, r + 1)
            self._rebuild_raw_formulas_from_items()
            self._refresh_formula_tooltips()
            self._commit_grid_snapshot()
            self.document_modified.emit()

    _on_del_row = delete_row

    def insert_col_right(self):
        """선택된 열 오른쪽에 새 열 삽입"""
        self._push_undo_snapshot()
        curr_c = self.table_widget.currentColumn()
        target_c = curr_c + 1 if curr_c >= 0 else self.table_widget.columnCount()

        self.table_widget.insertColumn(target_c)
        self.xlsx_doc.insert_cols(self.current_sheet_name, target_c + 1)
        self._update_column_headers()
        self._rebuild_raw_formulas_from_items()
        self._refresh_formula_tooltips()
        self._commit_grid_snapshot()

        curr_r = max(0, self.table_widget.currentRow())
        self.table_widget.setCurrentCell(curr_r, target_c)
        self.document_modified.emit()

    def insert_col_left(self):
        """선택된 열 왼쪽에 새 열 삽입"""
        self._push_undo_snapshot()
        curr_c = self.table_widget.currentColumn()
        target_c = max(0, curr_c) if curr_c >= 0 else 0

        self.table_widget.insertColumn(target_c)
        self.xlsx_doc.insert_cols(self.current_sheet_name, target_c + 1)
        self._update_column_headers()
        self._rebuild_raw_formulas_from_items()
        self._refresh_formula_tooltips()
        self._commit_grid_snapshot()

        curr_r = max(0, self.table_widget.currentRow())
        self.table_widget.setCurrentCell(curr_r, target_c)
        self.document_modified.emit()

    def _on_add_col(self):
        self.insert_col_right()

    def delete_col(self):
        """현재 선택된 열 삭제"""
        c = self.table_widget.currentColumn()
        if c >= 0:
            self._push_undo_snapshot()
            self.table_widget.removeColumn(c)
            self.xlsx_doc.delete_cols(self.current_sheet_name, c + 1)
            self._update_column_headers()
            self._rebuild_raw_formulas_from_items()
            self._refresh_formula_tooltips()
            self._commit_grid_snapshot()
            self.document_modified.emit()

    _on_del_col = delete_col

    # ==========================================
    # 컨텍스트 메뉴 (마우스 우클릭)
    # ==========================================

    def _show_context_menu(self, pos):
        menu = QMenu(self)

        act_ins_r_below = menu.addAction("➕ 아래에 행 삽입")
        act_ins_r_below.triggered.connect(self.insert_row_below)

        act_ins_r_above = menu.addAction("➕ 위에 행 삽입")
        act_ins_r_above.triggered.connect(self.insert_row_above)

        act_del_r = menu.addAction("❌ 현재 행 삭제")
        act_del_r.triggered.connect(self.delete_row)

        menu.addSeparator()

        act_ins_c_right = menu.addAction("➕ 오른쪽에 열 삽입")
        act_ins_c_right.triggered.connect(self.insert_col_right)

        act_ins_c_left = menu.addAction("➕ 왼쪽에 열 삽입")
        act_ins_c_left.triggered.connect(self.insert_col_left)

        act_del_c = menu.addAction("❌ 현재 열 삭제")
        act_del_c.triggered.connect(self.delete_col)

        menu.addSeparator()

        act_cut = menu.addAction("✂️ 잘라내기 (Ctrl+X)")
        act_cut.triggered.connect(self.cut)

        act_copy = menu.addAction("📋 복사 (Ctrl+C)")
        act_copy.triggered.connect(self.copy)

        act_paste = menu.addAction("📥 붙여넣기 (Ctrl+V)")
        act_paste.triggered.connect(self.paste)

        menu.addSeparator()

        act_calc = menu.addAction("∑ 빠른 합계 및 통계 계산")
        act_calc.triggered.connect(lambda: self._calc_selection_sum(show_dialog=True))

        act_color = menu.addAction("🎨 셀 배경색 지정...")
        act_color.triggered.connect(self.set_cell_color)

        act_merge = menu.addAction("🔲 선택 영역 셀 병합 / 해제")
        act_merge.triggered.connect(self.merge_cells)

        act_clear = menu.addAction("🧹 셀 내용 지우기")
        act_clear.triggered.connect(self.clear_selected_cells)

        menu.exec(self.table_widget.viewport().mapToGlobal(pos))

    def _show_tab_context_menu(self, pos):
        idx = self.sheet_tab_bar.tabAt(pos)
        if idx < 0:
            return
        menu = QMenu(self)
        sheet_name = self.sheet_tab_bar.tabText(idx)

        act_rename = menu.addAction(f"✏️ '{sheet_name}' 시트 이름 변경...")
        act_rename.triggered.connect(lambda: self.rename_sheet_action(idx))

        act_del = menu.addAction(f"🗑️ '{sheet_name}' 시트 삭제")
        act_del.triggered.connect(lambda: self.delete_sheet_action(idx))

        menu.exec(self.sheet_tab_bar.mapToGlobal(pos))

    # ==========================================
    # 시트 관리 (추가, 이름 변경, 삭제)
    # ==========================================

    def add_sheet_action(self):
        new_name, ok = QInputDialog.getText(self, "새 시트 추가", "추가할 시트 이름 입력:")
        if ok and new_name.strip():
            new_name = new_name.strip()
            if new_name in self.xlsx_doc.get_sheet_names():
                QMessageBox.warning(self, "경고", "이미 동일한 이름의 시트가 존재합니다.")
                return
            self.xlsx_doc.add_sheet(new_name)
            self.sheet_tab_bar.addTab(new_name)
            self.sheet_tab_bar.setCurrentIndex(self.sheet_tab_bar.count() - 1)
            self.document_modified.emit()

    def rename_sheet_action(self, idx: int):
        old_name = self.sheet_tab_bar.tabText(idx)
        new_name, ok = QInputDialog.getText(self, "시트 이름 변경", f"'{old_name}'의 새 이름:", text=old_name)
        if ok and new_name.strip() and new_name.strip() != old_name:
            success = self.xlsx_doc.rename_sheet(old_name, new_name.strip())
            if success:
                self.sheet_tab_bar.setTabText(idx, new_name.strip())
                self.current_sheet_name = new_name.strip()
                self.document_modified.emit()

    def delete_sheet_action(self, idx: int):
        if self.sheet_tab_bar.count() <= 1:
            QMessageBox.warning(self, "삭제 불가", "워크북에 최소 1개 이상의 시트가 존재해야 합니다.")
            return
        sheet_name = self.sheet_tab_bar.tabText(idx)
        res = QMessageBox.question(self, "시트 삭제 확인", f"'{sheet_name}' 시트를 정말 삭제하시겠습니까?",
                                   QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        if res == QMessageBox.StandardButton.Yes:
            self.xlsx_doc.remove_sheet(sheet_name)
            self.sheet_tab_bar.removeTab(idx)
            self.document_modified.emit()

    # ==========================================
    # 클립보드 및 편집 작업 (Cut, Copy, Paste, Select All)
    # ==========================================

    def copy(self):
        selected_ranges = self.table_widget.selectedRanges()
        if not selected_ranges:
            return
        r_range = selected_ranges[0]
        lines = []
        for r in range(r_range.topRow(), r_range.bottomRow() + 1):
            row_items = []
            for c in range(r_range.leftColumn(), r_range.rightColumn() + 1):
                it = self.table_widget.item(r, c)
                row_items.append(it.text() if it else "")
            lines.append("\t".join(row_items))
        QApplication.clipboard().setText("\n".join(lines))

    def cut(self):
        self.copy()
        self.clear_selected_cells()

    def paste(self):
        clip_text = QApplication.clipboard().text()
        if not clip_text:
            return
        self._push_undo_snapshot()
        start_r = max(0, self.table_widget.currentRow())
        start_c = max(0, self.table_widget.currentColumn())

        rows = clip_text.split("\n")
        self.table_widget.blockSignals(True)
        try:
            for r_idx, row_str in enumerate(rows):
                target_r = start_r + r_idx
                if target_r >= self.table_widget.rowCount():
                    self.table_widget.insertRow(target_r)
                cols = row_str.split("\t")
                for c_idx, cell_val in enumerate(cols):
                    target_c = start_c + c_idx
                    if target_c >= self.table_widget.columnCount():
                        self.table_widget.insertColumn(target_c)
                        self._update_column_headers()
                    item = self.table_widget.item(target_r, target_c)
                    if not item:
                        item = QTableWidgetItem(cell_val)
                        self.table_widget.setItem(target_r, target_c, item)
                    else:
                        item.setText(cell_val)
                    item.setData(Qt.ItemDataRole.UserRole, cell_val)
                    if cell_val.startswith("="):
                        self._raw_formulas[(target_r, target_c)] = cell_val
                    else:
                        self._raw_formulas.pop((target_r, target_c), None)
        finally:
            self.table_widget.blockSignals(False)
        self._refresh_formula_tooltips()
        self._commit_grid_snapshot()
        self.document_modified.emit()

    def selectAll(self):
        self.table_widget.selectAll()

    def undo(self):
        """이전 그리드 상태로 실행 취소 (Ctrl+Z)"""
        if not self._undo_stack:
            return
        cur_snap = [
            [self._get_raw_cell_text(r, c) for c in range(self.table_widget.columnCount())]
            for r in range(self.table_widget.rowCount())
        ]
        self._redo_stack.append(cur_snap)
        prev_snap = self._undo_stack.pop()
        self._restore_snapshot(prev_snap)

    def redo(self):
        """실행 취소한 작업을 다시 실행 (Ctrl+Y)"""
        if not self._redo_stack:
            return
        cur_snap = [
            [self._get_raw_cell_text(r, c) for c in range(self.table_widget.columnCount())]
            for r in range(self.table_widget.rowCount())
        ]
        self._undo_stack.append(cur_snap)
        next_snap = self._redo_stack.pop()
        self._restore_snapshot(next_snap)

    def generate_chart_from_selection(self):
        """선택된 셀 영역(또는 현재 시트 상위 데이터)으로 고해상도 차트를 즉시 생성합니다."""
        try:
            from core.chart_generator import ChartGenerator
        except ImportError:
            from app.core.chart_generator import ChartGenerator

        engine = ExcelFormulaEngine(self._get_raw_cell_text)
        ranges = self.table_widget.selectedRanges()
        categories, values = [], []
        if ranges and ranges[0].rowCount() >= 2 and ranges[0].columnCount() >= 2:
            rg = ranges[0]
            for r in range(rg.topRow(), rg.bottomRow() + 1):
                cat = self._get_raw_cell_text(r, rg.leftColumn()).strip()
                v = engine.evaluate_cell(r, rg.rightColumn())
                try:
                    fv = float(str(v).replace(",", ""))
                    categories.append(cat or f"항목{r + 1}")
                    values.append(fv)
                except ValueError:
                    continue
        if len(categories) < 2:
            # 전체 시트에서 첫 문자 열 + 첫 숫자 열 자동 탐지
            categories, values = [], []
            for r in range(1, min(20, self.table_widget.rowCount())):
                cat = self._get_raw_cell_text(r, 1).strip() or self._get_raw_cell_text(r, 0).strip()
                for c in range(self.table_widget.columnCount() - 1, -1, -1):
                    v = engine.evaluate_cell(r, c)
                    try:
                        fv = float(str(v).replace(",", ""))
                        if cat:
                            categories.append(cat)
                            values.append(fv)
                            break
                    except ValueError:
                        continue
        if len(categories) < 2:
            QMessageBox.information(self, "차트 생성", "차트를 생성할 라벨(문자) 열과 수치(숫자) 열을 선택해 주십시오.")
            return

        img_path = ChartGenerator.render_chart(
            chart_type="bar",
            title=f"{self.current_sheet_name or '시트'} 데이터 분석 차트",
            categories=categories[:12],
            values=values[:12],
        )
        dlg = QDialog(self)
        dlg.setWindowTitle("Excel 데이터 차트 미리보기")
        dlg.resize(740, 500)
        vlay = QVBoxLayout(dlg)
        lbl_img = QLabel()
        from PyQt6.QtGui import QPixmap
        pix = QPixmap(img_path)
        lbl_img.setPixmap(pix.scaled(700, 420, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
        lbl_img.setAlignment(Qt.AlignmentFlag.AlignCenter)
        vlay.addWidget(lbl_img)
        lbl_p = QLabel(f"저장 경로: {img_path}")
        lbl_p.setStyleSheet("color: #94A3B8; font-size: 9pt;")
        vlay.addWidget(lbl_p)
        btn_ok = QPushButton("확인")
        btn_ok.clicked.connect(dlg.accept)
        vlay.addWidget(btn_ok)
        dlg.exec()

    def clear_selected_cells(self):
        self._push_undo_snapshot()
        self.table_widget.blockSignals(True)
        try:
            for it in self.table_widget.selectedItems():
                it.setText("")
                it.setData(Qt.ItemDataRole.UserRole, "")
                self._raw_formulas.pop((it.row(), it.column()), None)
        finally:
            self.table_widget.blockSignals(False)
        self._refresh_formula_tooltips()
        self._commit_grid_snapshot()
        self.document_modified.emit()

    # ==========================================
    # 서식 및 셀 스타일링 (Bold, Italic, 정렬, 색상, 병합)
    # ==========================================

    def toggle_bold(self):
        for it in self.table_widget.selectedItems():
            f = it.font()
            f.setBold(not f.bold())
            it.setFont(f)
        self.document_modified.emit()

    def toggle_italic(self):
        for it in self.table_widget.selectedItems():
            f = it.font()
            f.setItalic(not f.italic())
            it.setFont(f)
        self.document_modified.emit()

    def toggle_underline(self):
        for it in self.table_widget.selectedItems():
            f = it.font()
            f.setUnderline(not f.underline())
            it.setFont(f)
        self.document_modified.emit()

    def set_alignment(self, align: Qt.AlignmentFlag):
        for it in self.table_widget.selectedItems():
            it.setTextAlignment(int(align | Qt.AlignmentFlag.AlignVCenter))
        self.document_modified.emit()

    def open_font_dialog(self):
        cur_item = self.table_widget.currentItem()
        base_font = cur_item.font() if cur_item else self.table_widget.font()
        ok, font = QFontDialog.getFont(base_font, self, "글자 모양 및 글꼴 설정")
        if ok:
            for it in self.table_widget.selectedItems():
                it.setFont(font)
            self.document_modified.emit()

    def set_cell_color(self):
        col = QColorDialog.getColor(QColor("#334155"), self, "셀 배경색 선택")
        if col.isValid():
            for it in self.table_widget.selectedItems():
                it.setBackground(QBrush(col))
            self.document_modified.emit()

    def merge_cells(self):
        selected_ranges = self.table_widget.selectedRanges()
        if not selected_ranges:
            return
        r_range = selected_ranges[0]
        if r_range.rowCount() > 1 or r_range.columnCount() > 1:
            self.table_widget.setSpan(r_range.topRow(), r_range.leftColumn(),
                                      r_range.rowCount(), r_range.columnCount())
            self.document_modified.emit()
        else:
            # 병합 해제
            self.table_widget.setSpan(r_range.topRow(), r_range.leftColumn(), 1, 1)
            self.document_modified.emit()

    split_cells = merge_cells

    def distribute_columns_evenly(self):
        total_w = self.table_widget.viewport().width()
        cols = max(1, self.table_widget.columnCount())
        avg_w = max(60, total_w // cols)
        for c in range(cols):
            self.table_widget.setColumnWidth(c, avg_w)

    def fit_table_to_page_width(self):
        self.distribute_columns_evenly()

    def insert_date_time(self):
        r = self.table_widget.currentRow()
        c = self.table_widget.currentColumn()
        if r >= 0 and c >= 0:
            self._push_undo_snapshot()
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
            self.table_widget.blockSignals(True)
            it = self.table_widget.item(r, c)
            if not it:
                it = QTableWidgetItem(now_str)
                self.table_widget.setItem(r, c, it)
            else:
                it.setText(now_str)
            it.setData(Qt.ItemDataRole.UserRole, now_str)
            self.table_widget.blockSignals(False)
            self._commit_grid_snapshot()
            self.document_modified.emit()

    def open_find_dialog(self):
        dlg = XLSXFindReplaceDialog(self.table_widget, initial_mode="find", parent=self)
        dlg.show()

    def open_replace_dialog(self):
        dlg = XLSXFindReplaceDialog(self.table_widget, initial_mode="replace", parent=self)
        dlg.show()

    # ==========================================
    # 통계, 저장 및 내보내기
    # ==========================================

    def _calc_selection_sum(self, show_dialog: bool = False):
        selected_items = self.table_widget.selectedItems()
        if not selected_items:
            self.lbl_info.setText("계산할 셀 영역을 마우스로 드래그하여 선택해주세요.")
            if show_dialog:
                QMessageBox.information(self, "안내", "계산할 셀 영역을 먼저 마우스로 드래그하여 선택해주세요.")
            return (0, 0, 0.0, 0.0)

        engine = ExcelFormulaEngine(self._get_raw_cell_text)
        numbers = []
        for it in selected_items:
            val = engine.evaluate_cell(it.row(), it.column())
            try:
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    numbers.append(float(val))
                else:
                    txt = str(val).strip().replace(",", "")
                    if txt:
                        numbers.append(float(txt))
            except ValueError:
                pass

        total_cnt = len(selected_items)
        num_cnt = len(numbers)
        s = sum(numbers)
        avg = s / max(1, num_cnt) if num_cnt > 0 else 0.0

        stat_summary = f"선택 {total_cnt}개 셀 | 숫자 {num_cnt}개 | 합계: {s:,.2f} | 평균: {avg:,.2f}"
        self.lbl_info.setText(stat_summary)

        if show_dialog:
            msg = (
                f"📊 <b>선택 영역 빠른 통계 (Quick Calc)</b><br><br>"
                f"• 선택된 셀 개수: <b>{total_cnt}</b> 개<br>"
                f"• 유효 숫자 개수: <b>{num_cnt}</b> 개<br>"
                f"• 숫자 합계 (SUM): <b style='color:#38BDF8;'>{s:,.2f}</b><br>"
                f"• 산술 평균 (AVERAGE): <b style='color:#34D399;'>{avg:,.2f}</b>"
            )
            QMessageBox.information(self, "빠른 수식 계산", msg)
        return (total_cnt, num_cnt, s, avg)

    def export_csv(self):
        default_name = os.path.splitext(self.filepath)[0] + ".csv" if self.filepath else "export.csv"
        target, _ = QFileDialog.getSaveFileName(self, "CSV로 내보내기", default_name, "CSV 파일 (*.csv)")
        if target:
            try:
                rows = []
                for r in range(self.table_widget.rowCount()):
                    row_data = []
                    has_data = False
                    for c in range(self.table_widget.columnCount()):
                        it = self.table_widget.item(r, c)
                        txt = it.text() if it else ""
                        if txt: has_data = True
                        row_data.append(txt)
                    if has_data:
                        rows.append(row_data)

                with open(target, 'w', encoding='utf-8-sig', newline='') as f:
                    writer = csv.writer(f)
                    writer.writerows(rows)
                QMessageBox.information(self, "내보내기 완료", f"CSV 파일이 성공적으로 저장되었습니다:\n{target}")
            except Exception as e:
                QMessageBox.critical(self, "오류", f"CSV 내보내기 실패: {e}")

    def _sync_table_to_model(self):
        if not self.current_sheet_name:
            return
        grid = []
        cell_styles = {}
        merges = []
        rows = self.table_widget.rowCount()
        cols = self.table_widget.columnCount()
        for r in range(rows):
            row_vals = []
            for c in range(cols):
                row_vals.append(self._get_raw_cell_text(r, c))
                it = self.table_widget.item(r, c)
                if it:
                    st = {}
                    f = it.font()
                    if f.bold(): st["bold"] = True
                    if f.italic(): st["italic"] = True
                    if f.underline(): st["underline"] = True
                    bg_brush = it.background()
                    if bg_brush.style() != Qt.BrushStyle.NoBrush:
                        col_name = bg_brush.color().name()
                        if col_name.lower() not in ("#000000", "#1e293b", "#ffffff"):
                            st["bg"] = col_name
                    al = it.textAlignment()
                    if al & Qt.AlignmentFlag.AlignHCenter: st["align"] = "center"
                    elif al & Qt.AlignmentFlag.AlignRight: st["align"] = "right"
                    if st:
                        cell_styles[(r, c)] = st
                r_span = self.table_widget.rowSpan(r, c)
                c_span = self.table_widget.columnSpan(r, c)
                if r_span > 1 or c_span > 1:
                    merges.append((r, c, r_span, c_span))
            grid.append(row_vals)
        self.xlsx_doc.sync_from_grid(self.current_sheet_name, grid, cell_styles=cell_styles, merges=merges)

    def save(self):
        try:
            self._sync_table_to_model()
            self.xlsx_doc.save(self.filepath)
            QMessageBox.information(self, "저장 완료", f"Excel 파일이 성공적으로 저장되었습니다:\n{self.filepath}")
        except Exception as e:
            QMessageBox.critical(self, "저장 실패", f"Excel 저장 중 오류가 발생했습니다:\n{e}")

    def save_as(self, target_path: Optional[str] = None):
        if not target_path:
            target_path, _ = QFileDialog.getSaveFileName(self, "다른 이름으로 저장", self.filepath, "MS Excel (*.xlsx)")
        if target_path:
            self.filepath = target_path
            self.save()

    def _build_printable_sheet_document(self):
        """고해상도 프린터/PDF에서 깨알같이 작아지지 않도록 A4 용지 폭에 맞춘 HTML 표 문서를 생성합니다."""
        import html as _html
        from PyQt6.QtGui import QTextDocument
        engine = ExcelFormulaEngine(self._get_raw_cell_text)
        max_r, max_c = 0, 0
        for r in range(self.table_widget.rowCount()):
            for c in range(self.table_widget.columnCount()):
                if self._get_raw_cell_text(r, c).strip():
                    max_r = max(max_r, r + 1)
                    max_c = max(max_c, c + 1)
        max_r = max(1, max_r)
        max_c = max(1, max_c)

        parts = [
            f"<h2 style='font-family: 맑은 고딕; color: #0F172A;'>{_html.escape(self.current_sheet_name or 'Sheet1')}</h2>",
            "<table border='1' cellspacing='0' cellpadding='5' style='border-collapse: collapse; width: 100%; font-family: 맑은 고딕; font-size: 9pt;'>",
            "<tr style='background-color: #E2E8F0; font-weight: bold;'><th></th>",
        ]
        for c in range(max_c):
            parts.append(f"<th>{get_column_letter(c + 1)}</th>")
        parts.append("</tr>")
        for r in range(max_r):
            parts.append(f"<tr><td style='background-color: #F1F5F9; text-align: center; font-weight: bold;'>{r + 1}</td>")
            for c in range(max_c):
                raw = self._get_raw_cell_text(r, c)
                if raw.startswith("="):
                    disp = format_eval_result(engine.evaluate_cell(r, c))
                else:
                    disp = raw
                parts.append(f"<td style='border: 1px solid #94A3B8; padding: 4px 6px;'>{_html.escape(str(disp))}</td>")
            parts.append("</tr>")
        parts.append("</table>")

        doc = QTextDocument()
        doc.setHtml("".join(parts))
        return doc

    def _print_sheet_to_printer(self, printer: QPrinter):
        from PyQt6.QtGui import QPageSize, QPageLayout
        from PyQt6.QtCore import QMarginsF
        layout = QPageLayout(QPageSize(QPageSize.PageSizeId.A4), QPageLayout.Orientation.Landscape, QMarginsF(12, 12, 12, 12), QPageLayout.Unit.Millimeter)
        printer.setPageLayout(layout)
        doc = self._build_printable_sheet_document()
        doc.print(printer)

    def print_document(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintDialog(printer, self)
        if dlg.exec() == QPrintDialog.DialogCode.Accepted:
            self._print_sheet_to_printer(printer)

    def print_preview(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        preview = QPrintPreviewDialog(printer, self)
        preview.paintRequested.connect(self._print_sheet_to_printer)
        preview.exec()

    def export_pdf(self, target_path: Optional[str] = None):
        if not target_path:
            default_name = os.path.splitext(self.filepath)[0] + ".pdf" if self.filepath else "spreadsheet.pdf"
            target_path, _ = QFileDialog.getSaveFileName(self, "PDF로 내보내기", default_name, "PDF 문서 (*.pdf)")
        if target_path:
            printer = QPrinter(QPrinter.PrinterMode.HighResolution)
            printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
            printer.setOutputFileName(target_path)
            self._print_sheet_to_printer(printer)
            QMessageBox.information(self, "내보내기 완료", f"PDF 파일이 성공적으로 생성되었습니다:\n{target_path}")

    def open_doc_stats_dialog(self):
        dlg = DocumentStatisticsDialog(self, parent=self)
        dlg.exec()

    def get_content_for_ai(self) -> str:
        return self.xlsx_doc.get_full_text()

    def apply_ai_table(self, headers, rows):
        all_data = [headers] + rows
        self.xlsx_doc.set_sheet_data(self.current_sheet_name, all_data, header_style=True)
        self._load_sheet(self.current_sheet_name)

    def direct_apply_ai_content(self, new_content: str, task_type: str = "general") -> bool:
        import re
        lines = [l.strip() for l in new_content.split("\n") if l.strip().startswith("|") and l.strip().endswith("|")]
        if len(lines) >= 3:
            headers = [c.strip() for c in lines[0].split("|")[1:-1]]
            rows = []
            for r_line in lines[2:]:
                row_cells = [c.strip() for c in r_line.split("|")[1:-1]]
                if row_cells:
                    rows.append(row_cells)
            if headers and rows:
                self.apply_ai_table(headers, rows)
                self.document_modified.emit()
                return True

        table = self.table_widget
        if table:
            self._push_undo_snapshot()
            row = table.currentRow()
            col = table.currentColumn()
            if row < 0 or col < 0:
                row, col = 0, 0
            table.blockSignals(True)
            item = table.item(row, col)
            if not item:
                item = QTableWidgetItem()
                table.setItem(row, col, item)
            clean_text = re.sub(r"<[^>]+>", "", new_content).strip()
            item.setText(clean_text)
            item.setData(Qt.ItemDataRole.UserRole, clean_text)
            table.blockSignals(False)
            self._commit_grid_snapshot()
            self._sync_table_to_model()
            self.document_modified.emit()
            return True
        return False
