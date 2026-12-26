# -*- coding: utf-8 -*-
"""
page_canvas.py - 한컴 규격 A4 인쇄 용지 캔버스 및 고성능 본문 편집기
다크모드 완벽 대응 (고대비 가시성 100% 보장), 상단 눈금자,
한컴 표준 단축키(F7, Ctrl+N,T, Alt+Shift) 및 표(Table) 실시간 마우스 리사이징/위치 이동 지원
"""

from typing import Optional, List
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QScrollArea, QTextEdit, 
    QMenu, QColorDialog, QInputDialog, QMessageBox, QApplication
)
from PyQt6.QtGui import (
    QFont, QTextCursor, QTextCharFormat, QTextBlockFormat, 
    QColor, QTextTable, QTextTableCell, QTextTableFormat, QTextLength,
    QKeyEvent, QKeySequence, QMouseEvent
)
from PyQt6.QtCore import Qt, pyqtSignal, QPoint

try:
    from core.hwp_spec import (
        STANDARD_PAPERS, STANDARD_MARGINS, PageMargins, 
        mm_to_px, px_to_mm, DEFAULT_HANCOM_STYLE
    )
    from ui.ruler_widget import OfficeHorizontalRuler
    from ui.page_setup_dialog import PageSetupDialog
    from ui.table_dialog import TableCreationDialog
    from ui.table_properties_dialog import TablePropertiesDialog
except ImportError:
    from app.core.hwp_spec import (
        STANDARD_PAPERS, STANDARD_MARGINS, PageMargins, 
        mm_to_px, px_to_mm, DEFAULT_HANCOM_STYLE
    )
    from app.ui.ruler_widget import OfficeHorizontalRuler
    from app.ui.page_setup_dialog import PageSetupDialog
    from app.ui.table_dialog import TableCreationDialog
    from app.ui.table_properties_dialog import TablePropertiesDialog


class HancomTextEdit(QTextEdit):
    """한컴오피스 단축키 및 표(Table) 상용급 동작을 지원하는 리치 텍스트 에디터"""
    page_setup_requested = pyqtSignal()
    table_create_requested = pyqtSignal()
    table_properties_requested = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptRichText(True)
        self.setMouseTracking(True)
        self.viewport().setMouseTracking(True)
        self._waiting_for_n_combo = False

        # 마우스 인터랙티브 표 리사이징 상태 변수
        self._hover_mode: Optional[str] = None  # None, 'col', 'table_right'
        self._hover_table: Optional[QTextTable] = None
        self._hover_col_idx: int = -1

        self._resizing_mode: Optional[str] = None
        self._resizing_table: Optional[QTextTable] = None
        self._resizing_col_idx: int = -1
        self._drag_start_x: int = 0
        self._drag_start_widths: List[float] = []

    def keyPressEvent(self, event: QKeyEvent):
        key = event.key()
        modifiers = event.modifiers()

        # 1. F7: 편집 용지 설정 다이얼로그 호출
        if key == Qt.Key.Key_F7 and modifiers == Qt.KeyboardModifier.NoModifier:
            self.page_setup_requested.emit()
            event.accept()
            return

        # 2. Ctrl + N 시퀀스 감지 (Ctrl+N, T: 표 만들기 / Ctrl+N, K: 표 속성)
        if modifiers == Qt.KeyboardModifier.ControlModifier and key == Qt.Key.Key_N:
            self._waiting_for_n_combo = True
            super().keyPressEvent(event)
            return

        if self._waiting_for_n_combo:
            self._waiting_for_n_combo = False
            if key == Qt.Key.Key_T:
                self.table_create_requested.emit()
                event.accept()
                return
            elif key == Qt.Key.Key_K:
                self.open_table_properties_dialog()
                event.accept()
                return

        # 3. Alt + Shift 단축키 (한컴 표준 글자 모양 & 표 위/아래 이동)
        alt_shift = (modifiers == (Qt.KeyboardModifier.AltModifier | Qt.KeyboardModifier.ShiftModifier))
        if alt_shift:
            # 표 위/아래 이동
            if key == Qt.Key.Key_Up:
                if self.move_table_up():
                    event.accept()
                    return
            elif key == Qt.Key.Key_Down:
                if self.move_table_down():
                    event.accept()
                    return
            elif key == Qt.Key.Key_B:
                self.toggle_bold()
                event.accept()
                return
            elif key == Qt.Key.Key_I:
                self.toggle_italic()
                event.accept()
                return
            elif key == Qt.Key.Key_U:
                self.toggle_underline()
                event.accept()
                return
            elif key in (Qt.Key.Key_E, Qt.Key.Key_C):
                self.adjust_font_size(+1)
                event.accept()
                return
            elif key in (Qt.Key.Key_R, Qt.Key.Key_N):
                self.adjust_font_size(-1)
                event.accept()
                return

        # 4. Ctrl + Alt 단축키 (문단 정렬)
        ctrl_alt = (modifiers == (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier))
        if ctrl_alt:
            if key == Qt.Key.Key_A:
                self.setAlignment(Qt.AlignmentFlag.AlignJustify)
                event.accept()
                return
            elif key == Qt.Key.Key_C:
                self.setAlignment(Qt.AlignmentFlag.AlignCenter)
                event.accept()
                return
            elif key == Qt.Key.Key_R:
                self.setAlignment(Qt.AlignmentFlag.AlignRight)
                event.accept()
                return
            elif key == Qt.Key.Key_L:
                self.setAlignment(Qt.AlignmentFlag.AlignLeft)
                event.accept()
                return

        # 5. Tab / Shift + Tab (표 내부 셀 이동 및 자동 행 추가)
        cursor = self.textCursor()
        table = cursor.currentTable()
        if table:
            if key == Qt.Key.Key_Tab and modifiers == Qt.KeyboardModifier.NoModifier:
                self._handle_table_tab_forward(table, cursor)
                event.accept()
                return
            elif key == Qt.Key.Key_Backtab or (key == Qt.Key.Key_Tab and (modifiers & Qt.KeyboardModifier.ShiftModifier)):
                self._handle_table_tab_backward(table, cursor)
                event.accept()
                return

        super().keyPressEvent(event)

    def _handle_table_tab_forward(self, table: QTextTable, cursor: QTextCursor):
        try:
            cell = table.cellAt(cursor)
            if not cell or not cell.isValid():
                return
            row = cell.row()
            col = cell.column()
            total_rows = table.rows()
            total_cols = table.columns()

            if row == total_rows - 1 and col == total_cols - 1:
                table.appendRows(1)
                next_cell = table.cellAt(row + 1, 0)
                if next_cell and next_cell.isValid():
                    self.setTextCursor(next_cell.firstCursorPosition())
            else:
                if col < total_cols - 1:
                    next_cell = table.cellAt(row, col + 1)
                else:
                    next_cell = table.cellAt(row + 1, 0)
                if next_cell and next_cell.isValid():
                    self.setTextCursor(next_cell.firstCursorPosition())
        except Exception:
            pass

    def _handle_table_tab_backward(self, table: QTextTable, cursor: QTextCursor):
        try:
            cell = table.cellAt(cursor)
            if not cell or not cell.isValid():
                return
            row = cell.row()
            col = cell.column()
            total_cols = table.columns()

            if row == 0 and col == 0:
                return
            
            if col > 0:
                prev_cell = table.cellAt(row, col - 1)
            else:
                prev_cell = table.cellAt(row - 1, total_cols - 1)
            if prev_cell and prev_cell.isValid():
                self.setTextCursor(prev_cell.firstCursorPosition())
        except Exception:
            pass

    def toggle_bold(self):
        fmt = QTextCharFormat()
        fmt.setFontWeight(QFont.Weight.Normal if self.fontWeight() > QFont.Weight.Normal else QFont.Weight.Bold)
        self.mergeCurrentCharFormat(fmt)

    def toggle_italic(self):
        fmt = QTextCharFormat()
        fmt.setFontItalic(not self.fontItalic())
        self.mergeCurrentCharFormat(fmt)

    def toggle_underline(self):
        fmt = QTextCharFormat()
        fmt.setFontUnderline(not self.fontUnderline())
        self.mergeCurrentCharFormat(fmt)

    def adjust_font_size(self, delta: int):
        cur_size = self.fontPointSize()
        if cur_size <= 0:
            cur_size = 10.0
        new_size = max(6.0, min(72.0, cur_size + delta))
        fmt = QTextCharFormat()
        fmt.setFontPointSize(new_size)
        self.mergeCurrentCharFormat(fmt)

    # ==========================================
    # 마우스 인터랙티브 표 크기 조절 (Hover & Drag)
    # ==========================================

    def _get_table_col_widths(self, table: QTextTable) -> List[float]:
        try:
            if not table:
                return []
            num_cols = table.columns()
            if num_cols <= 0:
                return []

            fmt = table.format()
            constraints = fmt.columnWidthConstraints()
            if constraints and len(constraints) == num_cols:
                return [max(25.0, float(c.rawValue())) for c in constraints]
            
            # 기본 제약 조건이 없을 경우 계산된 실제 위치 기반 너비 추출
            layout = self.document().documentLayout()
            f_rect = layout.frameBoundingRect(table)
            avg_w = max(40.0, f_rect.width() / max(1, num_cols))
            return [avg_w] * num_cols
        except Exception:
            num_cols = table.columns() if table else 1
            return [100.0] * max(1, num_cols)

    def _check_table_hover(self, pos: QPoint):
        """마우스 커서가 표 열 구분선 또는 표 우측 끝에 위치하는지 검사 (C++ 크래시 프리 기하학 계산)"""
        try:
            cur = self.cursorForPosition(pos)
            tbl = cur.currentTable()
            if tbl is None:
                # 커서 주변 15px 이내에 표가 있는지 탐색
                for offset in (-8, 8, -15, 15):
                    c = self.cursorForPosition(pos + QPoint(offset, 0))
                    if c.currentTable():
                        tbl = c.currentTable()
                        break

            if tbl is None:
                self._hover_mode = None
                self._hover_table = None
                self._hover_col_idx = -1
                self.viewport().unsetCursor()
                return

            layout = self.document().documentLayout()
            f_rect = layout.frameBoundingRect(tbl)
            v_val = self.verticalScrollBar().value()
            h_val = self.horizontalScrollBar().value()
            tbl_top = f_rect.top() - v_val
            tbl_bottom = f_rect.bottom() - v_val
            tbl_left = f_rect.left() - h_val

            if not (tbl_top - 5 <= pos.y() <= tbl_bottom + 5):
                self._hover_mode = None
                self._hover_table = None
                self._hover_col_idx = -1
                self.viewport().unsetCursor()
                return

            cols = tbl.columns()
            if cols <= 0:
                return

            col_widths = self._get_table_col_widths(tbl)
            cur_x = tbl_left
            for c in range(cols - 1):
                cur_x += col_widths[c]
                if abs(pos.x() - cur_x) <= 6:
                    self._hover_mode = 'col'
                    self._hover_table = tbl
                    self._hover_col_idx = c
                    self.viewport().setCursor(Qt.CursorShape.SplitHCursor)
                    return

            # 표 우측 끝 (table right edge)
            tbl_right = tbl_left + sum(col_widths)
            if abs(pos.x() - tbl_right) <= 8:
                self._hover_mode = 'table_right'
                self._hover_table = tbl
                self._hover_col_idx = cols - 1
                self.viewport().setCursor(Qt.CursorShape.SplitHCursor)
                return

            self._hover_mode = None
            self._hover_table = None
            self._hover_col_idx = -1
            self.viewport().unsetCursor()
        except Exception:
            self._hover_mode = None
            self._hover_table = None
            self._hover_col_idx = -1
            self.viewport().unsetCursor()

    def mousePressEvent(self, event: QMouseEvent):
        try:
            if event.button() == Qt.MouseButton.LeftButton:
                pt_x = int(event.position().x() if hasattr(event, "position") else event.pos().x())
                if self._hover_mode == 'col' and self._hover_table:
                    self._resizing_mode = 'col'
                    self._resizing_table = self._hover_table
                    self._resizing_col_idx = self._hover_col_idx
                    self._drag_start_x = pt_x
                    self._drag_start_widths = self._get_table_col_widths(self._hover_table)
                    event.accept()
                    return
                elif self._hover_mode == 'table_right' and self._hover_table:
                    self._resizing_mode = 'table_right'
                    self._resizing_table = self._hover_table
                    self._resizing_col_idx = self._hover_col_idx
                    self._drag_start_x = pt_x
                    self._drag_start_widths = self._get_table_col_widths(self._hover_table)
                    event.accept()
                    return
        except Exception:
            pass
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent):
        try:
            pt = event.position().toPoint() if hasattr(event, "position") else event.pos()
            if self._resizing_mode == 'col' and self._resizing_table:
                dx = pt.x() - self._drag_start_x
                c = self._resizing_col_idx
                if 0 <= c < len(self._drag_start_widths):
                    new_widths = list(self._drag_start_widths)
                    new_w = max(25.0, self._drag_start_widths[c] + dx)
                    new_widths[c] = new_w
                    fmt = self._resizing_table.format()
                    fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, w) for w in new_widths])
                    self._resizing_table.setFormat(fmt)
                event.accept()
                return
            elif self._resizing_mode == 'table_right' and self._resizing_table:
                dx = pt.x() - self._drag_start_x
                c = len(self._drag_start_widths) - 1
                if c >= 0 and c < len(self._drag_start_widths):
                    new_widths = list(self._drag_start_widths)
                    new_w = max(25.0, self._drag_start_widths[c] + dx)
                    new_widths[c] = new_w
                    fmt = self._resizing_table.format()
                    fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, w) for w in new_widths])
                    self._resizing_table.setFormat(fmt)
                event.accept()
                return

            self._check_table_hover(pt)
        except Exception:
            pass
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent):
        try:
            if self._resizing_mode:
                self._resizing_mode = None
                self._resizing_table = None
                self.viewport().unsetCursor()
                self.textChanged.emit()
                event.accept()
                return
        except Exception:
            pass
        super().mouseReleaseEvent(event)

    # ==========================================
    # 표 위치 이동 및 고급 제어 메서드
    # ==========================================

    def open_table_properties_dialog(self, table: Optional[QTextTable] = None):
        """Ctrl+N, K 또는 P로 호출되는 표/셀 속성 대화상자 (커서가 표에 없으면 스마트하게 표 만들기 다이얼로그 호출)"""
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            self.table_create_requested.emit()
            return
        dlg = TablePropertiesDialog(table, self, parent=self)
        dlg.exec()

    def move_table_up(self, table: Optional[QTextTable] = None) -> bool:
        """표 전체를 이전 문단 위로 이동 (Alt+Shift+Up)"""
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return False

        start_pos = table.firstPosition() - 1
        end_pos = table.lastPosition() + 1
        cur = self.textCursor()
        cur.setPosition(start_pos)
        cur.setPosition(end_pos, QTextCursor.MoveMode.KeepAnchor)
        tbl_html = cur.selection().toHtml()

        cur.setPosition(start_pos)
        if not cur.movePosition(QTextCursor.MoveOperation.PreviousBlock):
            return False

        # 기존 표 제거
        rem_cur = self.textCursor()
        rem_cur.setPosition(start_pos)
        rem_cur.setPosition(end_pos, QTextCursor.MoveMode.KeepAnchor)
        rem_cur.removeSelectedText()

        # 이전 문단 시작 부분에 삽입
        ins_cur = self.textCursor()
        ins_cur.setPosition(rem_cur.position())
        ins_cur.movePosition(QTextCursor.MoveOperation.PreviousBlock)
        ins_cur.movePosition(QTextCursor.MoveOperation.StartOfBlock)
        ins_cur.insertHtml(tbl_html)
        ins_cur.insertHtml('<p></p>')
        self.setTextCursor(ins_cur)
        self.textChanged.emit()
        return True

    def move_table_down(self, table: Optional[QTextTable] = None) -> bool:
        """표 전체를 다음 문단 아래로 이동 (Alt+Shift+Down)"""
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return False

        start_pos = table.firstPosition() - 1
        end_pos = table.lastPosition() + 1
        cur = self.textCursor()
        cur.setPosition(start_pos)
        cur.setPosition(end_pos, QTextCursor.MoveMode.KeepAnchor)
        tbl_html = cur.selection().toHtml()

        cur.setPosition(end_pos)
        if not cur.movePosition(QTextCursor.MoveOperation.NextBlock):
            return False

        # 기존 표 제거
        rem_cur = self.textCursor()
        rem_cur.setPosition(start_pos)
        rem_cur.setPosition(end_pos, QTextCursor.MoveMode.KeepAnchor)
        rem_cur.removeSelectedText()

        # 다음 문단 끝 부분에 삽입
        ins_cur = self.textCursor()
        ins_cur.setPosition(rem_cur.position())
        if not ins_cur.atEnd():
            ins_cur.movePosition(QTextCursor.MoveOperation.NextBlock)
            ins_cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
        ins_cur.insertHtml('<p></p>')
        ins_cur.insertHtml(tbl_html)
        self.setTextCursor(ins_cur)
        self.textChanged.emit()
        return True

    def delete_table(self, table: Optional[QTextTable] = None) -> bool:
        """표 전체 삭제"""
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return False
        start_pos = table.firstPosition() - 1
        end_pos = table.lastPosition() + 1
        cur = self.textCursor()
        cur.setPosition(start_pos)
        cur.setPosition(end_pos, QTextCursor.MoveMode.KeepAnchor)
        cur.removeSelectedText()
        self.textChanged.emit()
        return True

    def set_table_alignment(self, alignment: Qt.AlignmentFlag, table: Optional[QTextTable] = None):
        """표 수평 정렬 (왼쪽/가운데/오른쪽)"""
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return
        fmt = table.format()
        fmt.setAlignment(alignment)
        table.setFormat(fmt)
        self.textChanged.emit()

    def distribute_columns_evenly(self, table: Optional[QTextTable] = None) -> bool:
        """모든 열 너비 균등 분할"""
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return False
        fmt = table.format()
        num_cols = table.columns()
        layout = self.document().documentLayout()
        f_rect = layout.frameBoundingRect(table)
        total_w = f_rect.width() if f_rect.width() > 50 else 650.0
        avg_w = total_w / max(1, num_cols)
        fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, avg_w) for _ in range(num_cols)])
        table.setFormat(fmt)
        self.textChanged.emit()
        return True

    def fit_table_to_page_width(self, table: Optional[QTextTable] = None, target_width: float = 650.0) -> bool:
        """표를 본문 너비(100%)에 맞춤"""
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return False
        fmt = table.format()
        num_cols = table.columns()
        avg_w = target_width / max(1, num_cols)
        fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, avg_w) for _ in range(num_cols)])
        table.setFormat(fmt)
        self.textChanged.emit()
        return True

    # ==========================================
    # 컨텍스트 메뉴 (우클릭 표 편집)
    # ==========================================

    def contextMenuEvent(self, event):
        menu = self.createStandardContextMenu()
        cursor = self.textCursor()
        table = cursor.currentTable()

        if table:
            menu.addSeparator()
            tbl_menu = menu.addMenu("📊 표(Table) 상용 제어")

            # 1. 표 속성
            act_props = tbl_menu.addAction("📐 표/셀 속성 (Ctrl+N, K / P)...")
            act_props.triggered.connect(lambda: self.open_table_properties_dialog(table))

            tbl_menu.addSeparator()

            # 2. 표 위치 및 정렬
            pos_menu = tbl_menu.addMenu("🧭 표 위치 및 정렬")
            act_left = pos_menu.addAction("⬅️ 왼쪽 정렬")
            act_left.triggered.connect(lambda: self.set_table_alignment(Qt.AlignmentFlag.AlignLeft, table))
            act_center = pos_menu.addAction("⏺️ 가운데 정렬")
            act_center.triggered.connect(lambda: self.set_table_alignment(Qt.AlignmentFlag.AlignHCenter, table))
            act_right = pos_menu.addAction("➡️ 오른쪽 정렬")
            act_right.triggered.connect(lambda: self.set_table_alignment(Qt.AlignmentFlag.AlignRight, table))
            pos_menu.addSeparator()
            act_move_up = pos_menu.addAction("⬆️ 한 문단 위로 이동 (Alt+Shift+Up)")
            act_move_up.triggered.connect(lambda: self.move_table_up(table))
            act_move_down = pos_menu.addAction("⬇️ 한 문단 아래로 이동 (Alt+Shift+Down)")
            act_move_down.triggered.connect(lambda: self.move_table_down(table))

            # 3. 크기 자동 맞춤
            size_menu = tbl_menu.addMenu("↔️ 크기 맞춤")
            act_dist_cols = size_menu.addAction("↔️ 모든 열 너비 균등 분배")
            act_dist_cols.triggered.connect(lambda: self.distribute_columns_evenly(table))
            act_fit_w = size_menu.addAction("↔️ 본문 너비(100%)에 맞춤")
            act_fit_w.triggered.connect(lambda: self.fit_table_to_page_width(table))

            tbl_menu.addSeparator()

            cell = table.cellAt(cursor)
            row = cell.row()
            col = cell.column()

            act_row_below = tbl_menu.addAction("➕ 아래에 행 삽입")
            act_row_below.triggered.connect(lambda: table.insertRows(row + 1, 1))

            act_row_above = tbl_menu.addAction("➕ 위에 행 삽입")
            act_row_above.triggered.connect(lambda: table.insertRows(row, 1))

            act_col_right = tbl_menu.addAction("➕ 오른쪽에 열 삽입")
            act_col_right.triggered.connect(lambda: table.insertColumns(col + 1, 1))

            act_col_left = tbl_menu.addAction("➕ 왼쪽에 열 삽입")
            act_col_left.triggered.connect(lambda: table.insertColumns(col, 1))

            tbl_menu.addSeparator()

            act_del_row = tbl_menu.addAction("❌ 현재 행 삭제")
            act_del_row.triggered.connect(lambda: table.removeRows(row, 1))

            act_del_col = tbl_menu.addAction("❌ 현재 열 삭제")
            act_del_col.triggered.connect(lambda: table.removeColumns(col, 1))

            act_del_tbl = tbl_menu.addAction("🗑️ 표 전체 삭제")
            act_del_tbl.triggered.connect(lambda: self.delete_table(table))

            tbl_menu.addSeparator()

            act_merge = tbl_menu.addAction("🔲 선택 셀 합치기 (M)")
            act_merge.triggered.connect(lambda: table.mergeCells(cursor))

            act_split = tbl_menu.addAction("✂️ 셀 분할 (S)...")
            act_split.triggered.connect(lambda: self._split_current_cell(table, row, col))

            act_cell_color = tbl_menu.addAction("🎨 셀 배경색 지정...")
            act_cell_color.triggered.connect(lambda: self._set_cell_bg_color(cell))

        menu.exec(event.globalPos())

    def _split_current_cell(self, table: QTextTable, row: int, col: int):
        num_rows, ok1 = QInputDialog.getInt(self, "셀 분할", "분할할 행(줄) 수:", 1, 1, 10)
        if not ok1:
            return
        num_cols, ok2 = QInputDialog.getInt(self, "셀 분할", "분할할 열(칸) 수:", 2, 1, 10)
        if ok2 and (num_rows > 1 or num_cols > 1):
            table.splitCell(row, col, num_rows, num_cols)

    def _set_cell_bg_color(self, cell: QTextTableCell):
        color = QColorDialog.getColor(QColor("#334155"), self, "셀 배경색 선택")
        if color.isValid():
            fmt = cell.format()
            fmt.setBackground(color)
            cell.setFormat(fmt)


class A4PageCanvasWidget(QWidget):
    """
    한컴 표준 A4 용지 캔버스 - 다크모드 완벽 지원 및 고대비 가시성 보장
    """
    text_changed = pyqtSignal()

    def __init__(self, parent=None, is_dark_mode: bool = True):
        super().__init__(parent)
        self.paper_name = "A4"
        self.is_landscape = False
        self.margins = STANDARD_MARGINS["public_default"]
        self.is_dark_mode = is_dark_mode

        self._init_ui()
        self.apply_theme_style(self.is_dark_mode)
        self._apply_margins_to_editor()

    def _init_ui(self):
        root_layout = QVBoxLayout(self)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        # 1. 상단 마우스 대화형 눈금자
        self.ruler = OfficeHorizontalRuler(self.paper_name, self)
        self.ruler.margins_changed.connect(self._on_ruler_margins_changed)
        root_layout.addWidget(self.ruler)

        # 2. 스크롤 뷰포트 (오피스 작업공간)
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)

        self.container_widget = QWidget()
        self.container_widget.setStyleSheet("background-color: transparent;")
        container_layout = QHBoxLayout(self.container_widget)
        container_layout.setContentsMargins(20, 20, 20, 20)
        container_layout.setAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop)

        # 3. 실제 A4 용지 카드 (기본: 다크모드 대응 고품질 Slate 카드)
        self.page_card = QWidget()
        self.page_card.setObjectName("PageCard")
        self.page_card.setFixedWidth(794)
        self.page_card.setMinimumHeight(1123)

        card_layout = QVBoxLayout(self.page_card)
        card_layout.setContentsMargins(0, 0, 0, 0)

        # 4. 본문 편집기 (QTextEdit)
        self.editor = HancomTextEdit(self.page_card)
        self.editor.setFont(QFont("맑은 고딕", 10))
        self.editor.textChanged.connect(self.text_changed)
        self.editor.page_setup_requested.connect(self.open_page_setup_dialog)
        self.editor.table_create_requested.connect(self.open_table_creation_dialog)
        self.editor.table_properties_requested.connect(self.open_table_properties_dialog)

        card_layout.addWidget(self.editor)
        container_layout.addWidget(self.page_card)
        self.scroll_area.setWidget(self.container_widget)
        root_layout.addWidget(self.scroll_area)

    def apply_theme_style(self, is_dark: bool):
        """다크모드/라이트모드에 맞춘 본문 캔버스 및 텍스트 고대비 스타일링"""
        self.is_dark_mode = is_dark
        if is_dark:
            self.scroll_area.setStyleSheet("QScrollArea { background-color: #0B0F19; border: none; }")
            self.page_card.setStyleSheet("""
                QWidget#PageCard {
                    background-color: #1E293B;
                    border: 1px solid #334155;
                    border-radius: 6px;
                }
            """)
            self.editor.setStyleSheet("""
                QTextEdit {
                    background-color: #1E293B;
                    color: #FFFFFF;
                    border: none;
                    font-family: '맑은 고딕', '함초롬바탕', sans-serif;
                    font-size: 10.5pt;
                    line-height: 1.6;
                    selection-background-color: #4F46E5;
                    selection-color: #FFFFFF;
                }
            """)
        else:
            self.scroll_area.setStyleSheet("QScrollArea { background-color: #CBD5E1; border: none; }")
            self.page_card.setStyleSheet("""
                QWidget#PageCard {
                    background-color: #FFFFFF;
                    border: 1px solid #94A3B8;
                    border-radius: 6px;
                }
            """)
            self.editor.setStyleSheet("""
                QTextEdit {
                    background-color: #FFFFFF;
                    color: #0F172A;
                    border: none;
                    font-family: '맑은 고딕', '함초롬바탕', sans-serif;
                    font-size: 10.5pt;
                    line-height: 1.6;
                    selection-background-color: #4F46E5;
                    selection-color: #FFFFFF;
                }
            """)

    def _apply_margins_to_editor(self):
        left_px = mm_to_px(self.margins.left_mm)
        right_px = mm_to_px(self.margins.right_mm)
        top_px = mm_to_px(self.margins.top_mm)
        bottom_px = mm_to_px(self.margins.bottom_mm)

        self.ruler.set_margins(self.margins.left_mm, self.margins.right_mm)
        self.editor.document().setDocumentMargin(left_px)
        self.editor.setViewportMargins(0, top_px, 0, bottom_px)

    def _on_ruler_margins_changed(self, left_mm: float, right_mm: float):
        self.margins.left_mm = left_mm
        self.margins.right_mm = right_mm
        self._apply_margins_to_editor()

    def open_page_setup_dialog(self):
        dlg = PageSetupDialog(
            current_paper=self.paper_name,
            current_margins=self.margins,
            is_landscape=self.is_landscape,
            parent=self
        )
        if dlg.exec() == PageSetupDialog.DialogCode.Accepted:
            paper_key, landscape, margins = dlg.get_result()
            self.paper_name = paper_key
            self.is_landscape = landscape
            self.margins = margins

            p = STANDARD_PAPERS[paper_key]
            w_mm = p.height_mm if landscape else p.width_mm
            h_mm = p.width_mm if landscape else p.height_mm
            self.page_card.setFixedWidth(mm_to_px(w_mm))
            self.page_card.setMinimumHeight(mm_to_px(h_mm))
            self.ruler.set_paper_size(paper_key)
            self._apply_margins_to_editor()

    def open_table_creation_dialog(self):
        dlg = TableCreationDialog(parent=self)
        if dlg.exec() == TableCreationDialog.DialogCode.Accepted:
            rows, cols, has_header, autofit = dlg.get_result()
            self.insert_table(rows, cols, has_header)

    def open_table_properties_dialog(self):
        self.editor.open_table_properties_dialog()

    def insert_table(self, rows: int, cols: int, has_header: bool = True):
        try:
            cursor = self.editor.textCursor()
            table_fmt = QTextTableFormat()
            table_fmt.setBorder(1)
            border_col = QColor("#64748B") if self.is_dark_mode else QColor("#475569")
            table_fmt.setBorderBrush(border_col)
            table_fmt.setBorderStyle(QTextTableFormat.BorderStyle.BorderStyle_Solid)
            table_fmt.setCellPadding(6)
            table_fmt.setCellSpacing(0)
            table_fmt.setAlignment(Qt.AlignmentFlag.AlignCenter)

            # 기본 열 너비 제약 균등 설정 (A4 가용 폭 650px 기준)
            each_col_w = max(40.0, 650.0 / max(1, cols))
            constraints = [QTextLength(QTextLength.Type.FixedLength, each_col_w) for _ in range(cols)]
            table_fmt.setColumnWidthConstraints(constraints)

            table = cursor.insertTable(rows, cols, table_fmt)
            if not table:
                return

            if has_header and rows > 0:
                hdr_bg = QColor("#334155") if self.is_dark_mode else QColor("#F1F5F9")
                for c in range(cols):
                    cell = table.cellAt(0, c)
                    if cell and cell.isValid():
                        cell_fmt = cell.format()
                        cell_fmt.setBackground(hdr_bg)
                        cell.setFormat(cell_fmt)
                        c_cursor = cell.firstCursorPosition()
                        c_fmt = QTextCharFormat()
                        c_fmt.setFontWeight(QFont.Weight.Bold)
                        c_fmt.setForeground(QColor("#FFFFFF") if self.is_dark_mode else QColor("#0F172A"))
                        c_cursor.setCharFormat(c_fmt)
                        c_cursor.insertText(f"항목 {c + 1}")

            # 커서를 표의 첫 번째 셀로 이동
            first_cell = table.cellAt(0, 0)
            if first_cell and first_cell.isValid():
                self.editor.setTextCursor(first_cell.firstCursorPosition())
            self.text_changed.emit()
        except Exception as e:
            print(f"표 삽입 오류: {e}")
