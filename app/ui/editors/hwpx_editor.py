# -*- coding: utf-8 -*-
"""
hwpx_editor.py - 한컴 HWPX 비주얼 위지윅 편집기 (A4 인쇄 용지 뷰, 상단 눈금자, HAction 단축키 및 표 제어)
"""

import os
from datetime import datetime
import xml.etree.ElementTree as ET
from typing import Optional
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, 
    QPushButton, QTabWidget, QTableWidget, QTableWidgetItem,
    QComboBox, QHeaderView, QMessageBox, QFileDialog, QMenu
)
from PyQt6.QtGui import QFont, QTextCursor
from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtPrintSupport import QPrinter, QPrintDialog, QPrintPreviewDialog

try:
    from core.hwpx_engine import HWPXDocument
    from core.hwp_spec import STANDARD_MARGINS, PageMargins
    from ui.formatting_toolbar import OfficeFormattingToolbar
    from ui.page_canvas import A4PageCanvasWidget
    from ui.doc_stats_dialog import DocumentStatisticsDialog
    from ui.find_replace_dialog import FindReplaceDialog
except ImportError:
    from app.core.hwpx_engine import HWPXDocument
    from app.core.hwp_spec import STANDARD_MARGINS, PageMargins
    from app.ui.formatting_toolbar import OfficeFormattingToolbar
    from app.ui.page_canvas import A4PageCanvasWidget
    from app.ui.doc_stats_dialog import DocumentStatisticsDialog
    from app.ui.find_replace_dialog import FindReplaceDialog


class HWPXEditorWidget(QWidget):
    document_modified = pyqtSignal()

    def __init__(self, filepath: str, parent=None, is_dark_theme: bool = True):
        super().__init__(parent)
        self.filepath = filepath
        self.source_hwp_path = None
        self.is_dark_theme = is_dark_theme

        # .hwp 바이너리 5.0 파일인 경우 자동 .bak 백업 + HWPX 변환 로드
        if filepath.lower().endswith(".hwp"):
            try:
                from core.hwp5_parser import convert_hwp5_to_hwpx
            except ImportError:
                from app.core.hwp5_parser import convert_hwp5_to_hwpx
            self.source_hwp_path = filepath
            converted_hwpx, _meta = convert_hwp5_to_hwpx(filepath, create_backup=True)
            self.filepath = converted_hwpx

        self.hwpx_doc = HWPXDocument(self.filepath)
        self._undo_stack = []
        self._tab2_modified = False
        self._init_ui()
        self.load_data()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        # 문서 상태 참조용 QLabel (본문 영역 확장을 위해 상단 버튼열은 제거하고 상태바/내부 데이터로 연동)
        self.lbl_info = QLabel("한컴 HWPX 문서 로드 중...")

        # 2. 탭 위젯 (본문 A4 캔버스 편집, 표 구조 편집기, XML 검사기)
        self.tabs = QTabWidget()

        # (1) 본문 편집 탭: 서식 툴바 + A4 캔버스(눈금자+페이지 카드)
        edit_tab_widget = QWidget()
        edit_tab_layout = QVBoxLayout(edit_tab_widget)
        edit_tab_layout.setContentsMargins(0, 0, 0, 0)
        edit_tab_layout.setSpacing(0)

        # A4 캔버스 위젯 생성
        self.canvas = A4PageCanvasWidget(edit_tab_widget, is_dark_mode=self.is_dark_theme)
        self.text_edit = self.canvas.editor
        self.text_edit.textChanged.connect(self._on_text_changed)
        self.canvas.page_setup_changed.connect(self._on_page_setup_changed)
        self.canvas.page_info_changed.connect(self._on_page_info_changed)

        # 서식 툴바
        self.toolbar = OfficeFormattingToolbar(self.text_edit, edit_tab_widget, is_dark=self.is_dark_theme)
        edit_tab_layout.addWidget(self.toolbar)
        edit_tab_layout.addWidget(self.canvas)

        self.tabs.addTab(edit_tab_widget, "📄 한컴 A4 본문 편집 (위지윅)")

        # (2) 표 편집 탭
        tbl_container = QWidget()
        tbl_layout = QVBoxLayout(tbl_container)
        tbl_top = QHBoxLayout()
        tbl_top.addWidget(QLabel("편집할 표 선택:"))
        self.combo_tables = QComboBox()
        self.combo_tables.currentIndexChanged.connect(self._on_table_selected)
        tbl_top.addWidget(self.combo_tables)

        self.btn_tbl_add_row = QPushButton("➕ 행 추가")
        self.btn_tbl_add_row.setStyleSheet("background-color: #334155; color: white; padding: 3px 8px;")
        self.btn_tbl_add_row.clicked.connect(self._on_tbl_view_add_row)
        tbl_top.addWidget(self.btn_tbl_add_row)

        self.btn_tbl_del_row = QPushButton("➖ 행 삭제")
        self.btn_tbl_del_row.setStyleSheet("background-color: #334155; color: white; padding: 3px 8px;")
        self.btn_tbl_del_row.clicked.connect(self._on_tbl_view_del_row)
        tbl_top.addWidget(self.btn_tbl_del_row)

        self.btn_tbl_add_col = QPushButton("➕ 열 추가")
        self.btn_tbl_add_col.setStyleSheet("background-color: #334155; color: white; padding: 3px 8px;")
        self.btn_tbl_add_col.clicked.connect(self._on_tbl_view_add_col)
        tbl_top.addWidget(self.btn_tbl_add_col)

        self.btn_tbl_del_col = QPushButton("➖ 열 삭제")
        self.btn_tbl_del_col.setStyleSheet("background-color: #334155; color: white; padding: 3px 8px;")
        self.btn_tbl_del_col.clicked.connect(self._on_tbl_view_del_col)
        tbl_top.addWidget(self.btn_tbl_del_col)

        tbl_top.addStretch()
        tbl_layout.addLayout(tbl_top)

        self.table_widget = QTableWidget()
        self.table_widget.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.table_widget.cellChanged.connect(self._on_cell_changed)
        self.table_widget.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table_widget.customContextMenuRequested.connect(self._show_tbl_context_menu)
        tbl_layout.addWidget(self.table_widget)
        self.tabs.addTab(tbl_container, "📊 표(Table) 구조 데이터 뷰")

        # (3) XML 검사기 탭
        from PyQt6.QtWidgets import QTextEdit as QtTextEdit
        self.xml_view = QtTextEdit()
        self.xml_view.setReadOnly(True)
        self.xml_view.setFont(QFont("Consolas", 10))
        self.xml_view.setStyleSheet("background-color: #0F172A; color: #94A3B8; padding: 10px;")
        self.tabs.addTab(self.xml_view, "🔍 OWPML XML 구조")

        self.tabs.currentChanged.connect(self._on_tab_changed)

        layout.addWidget(self.tabs)

    def _open_page_setup(self):
        self.canvas.open_page_setup_dialog()

    def _open_table_dialog(self):
        self.canvas.open_table_creation_dialog()

    def open_table_properties_dialog(self):
        self.canvas.open_table_properties_dialog()

    def move_table_up(self):
        return self.text_edit.move_table_up()

    def move_table_down(self):
        return self.text_edit.move_table_down()

    def distribute_columns_evenly(self):
        return self.text_edit.distribute_columns_evenly()

    def fit_table_to_page_width(self):
        return self.text_edit.fit_table_to_page_width()

    def set_table_alignment(self, alignment):
        self.text_edit.set_table_alignment(alignment)

    def load_data(self):
        """HWPX 엔진에서 서식, 이미지 및 표를 반영한 HTML을 읽어와 캔버스에 주입"""
        if not self.hwpx_doc.is_loaded:
            return

        # 문서에 저장된 편집 용지 규격/방향/여백 우선 반영
        paper_name, is_landscape, margins = self.hwpx_doc.get_page_setup()
        self.canvas.apply_page_setup(paper_name, is_landscape, margins, emit_signal=False)

        rich_html = self.hwpx_doc.to_html(dark_mode=self.is_dark_theme)
        self.text_edit.blockSignals(True)
        self.text_edit.setHtml(rich_html)
        self.text_edit.blockSignals(False)

        self.combo_tables.blockSignals(True)
        self.combo_tables.clear()
        for i, tbl in enumerate(self.hwpx_doc.tables):
            self.combo_tables.addItem(f"표 {i + 1} ({tbl.num_rows}행 × {tbl.num_cols}열)")
        self.combo_tables.blockSignals(False)

        if self.hwpx_doc.tables:
            self._load_table_data(0)

        sec_xml = ""
        for sname, tree in self.hwpx_doc.section_trees.items():
            sec_xml += f"<!-- {sname} -->\n"
            sec_xml += ET.tostring(tree.getroot(), encoding='utf-8').decode('utf-8')[:3000] + "\n\n..."
        self.xml_view.setPlainText(sec_xml)

        char_count = len(self.text_edit.toPlainText().replace(" ", "").replace("\n", ""))
        self.lbl_info.setText(
            f"한컴 HWPX: {len(self.hwpx_doc.paragraphs)}개 문단 | {len(self.hwpx_doc.tables)}개 표 | {char_count:,}자"
        )

    def _load_table_data(self, tbl_index: int):
        if not (0 <= tbl_index < len(self.hwpx_doc.tables)):
            self.table_widget.clear()
            return
        
        tbl = self.hwpx_doc.tables[tbl_index]
        self.table_widget.blockSignals(True)
        self.table_widget.setRowCount(tbl.num_rows)
        self.table_widget.setColumnCount(tbl.num_cols)

        for r_idx, row in enumerate(tbl.rows):
            for c_idx, val in enumerate(row):
                item = QTableWidgetItem(str(val))
                self.table_widget.setItem(r_idx, c_idx, item)

        self.table_widget.resizeColumnsToContents()
        self.table_widget.blockSignals(False)

    def _on_table_selected(self, index: int):
        if index >= 0:
            self._load_table_data(index)

    def _on_cell_changed(self, row: int, col: int):
        tbl_idx = self.combo_tables.currentIndex()
        if tbl_idx >= 0:
            item = self.table_widget.item(row, col)
            val = item.text() if item else ""
            self.hwpx_doc.update_cell_text(tbl_idx, row, col, val)
            self._tab2_modified = True
            self.document_modified.emit()

    def _on_page_setup_changed(self, paper_name: str, is_landscape: bool, margins):
        self.hwpx_doc.set_page_setup(paper_name, is_landscape, margins)
        self._notify_status_bar()
        self.document_modified.emit()

    def _on_page_info_changed(self, cur_page: int, total_pages: int):
        self._notify_status_bar()

    def _notify_status_bar(self):
        parent_win = self.window()
        if parent_win and hasattr(parent_win, "_update_status_stats"):
            parent_win._update_status_stats()

    def _on_text_changed(self):
        plain = self.text_edit.toPlainText()
        char_count = len(plain.replace(" ", "").replace("\n", ""))
        para_cnt = max(1, self.text_edit.document().blockCount())
        from PyQt6.QtGui import QTextTable
        tbl_cnt = sum(1 for f in self.text_edit.document().rootFrame().childFrames() if isinstance(f, QTextTable))
        self.lbl_info.setText(
            f"한컴 HWPX: {para_cnt}개 문단 | {tbl_cnt}개 표 | {char_count:,}자 | {self.canvas.get_page_count()}쪽"
        )
        self._notify_status_bar()
        self.document_modified.emit()

    def _on_tbl_view_add_row(self):
        tbl_idx = self.combo_tables.currentIndex()
        if tbl_idx >= 0:
            curr_r = self.table_widget.currentRow()
            target_r = curr_r + 1 if curr_r >= 0 else self.table_widget.rowCount()
            self.table_widget.insertRow(target_r)
            self.hwpx_doc.insert_table_row(tbl_idx, target_r)
            self.table_widget.setCurrentCell(target_r, max(0, self.table_widget.currentColumn()))
            self._tab2_modified = True
            self.document_modified.emit()

    def _on_tbl_view_del_row(self):
        tbl_idx = self.combo_tables.currentIndex()
        if tbl_idx >= 0:
            curr_r = self.table_widget.currentRow()
            if curr_r >= 0:
                self.table_widget.removeRow(curr_r)
                self.hwpx_doc.delete_table_row(tbl_idx, curr_r)
                self._tab2_modified = True
                self.document_modified.emit()

    def _on_tbl_view_add_col(self):
        tbl_idx = self.combo_tables.currentIndex()
        if tbl_idx >= 0:
            curr_c = self.table_widget.currentColumn()
            target_c = curr_c + 1 if curr_c >= 0 else self.table_widget.columnCount()
            self.table_widget.insertColumn(target_c)
            self.hwpx_doc.insert_table_col(tbl_idx, target_c)
            self.table_widget.setCurrentCell(max(0, self.table_widget.currentRow()), target_c)
            self._tab2_modified = True
            self.document_modified.emit()

    def _on_tbl_view_del_col(self):
        tbl_idx = self.combo_tables.currentIndex()
        if tbl_idx >= 0:
            curr_c = self.table_widget.currentColumn()
            if curr_c >= 0:
                self.table_widget.removeColumn(curr_c)
                self.hwpx_doc.delete_table_col(tbl_idx, curr_c)
                self._tab2_modified = True
                self.document_modified.emit()

    def _show_tbl_context_menu(self, pos):
        menu = QMenu(self)
        act_add_r = menu.addAction("➕ 아래에 행 삽입")
        act_add_r.triggered.connect(self._on_tbl_view_add_row)
        act_del_r = menu.addAction("➖ 현재 행 삭제")
        act_del_r.triggered.connect(self._on_tbl_view_del_row)
        menu.addSeparator()
        act_add_c = menu.addAction("➕ 오른쪽에 열 삽입")
        act_add_c.triggered.connect(self._on_tbl_view_add_col)
        act_del_c = menu.addAction("➖ 현재 열 삭제")
        act_del_c.triggered.connect(self._on_tbl_view_del_col)
        menu.exec(self.table_widget.viewport().mapToGlobal(pos))

    def _on_tab_changed(self, index: int):
        if index == 1:
            self._tab2_modified = False
            self.hwpx_doc.set_page_setup(*self.canvas.get_page_setup())
            self.hwpx_doc.sync_from_qtextdocument(self.text_edit.document())
            self.combo_tables.blockSignals(True)
            self.combo_tables.clear()
            for i, tbl in enumerate(self.hwpx_doc.tables):
                self.combo_tables.addItem(f"표 {i + 1} ({tbl.num_rows}행 × {tbl.num_cols}열)")
            self.combo_tables.blockSignals(False)
            if self.hwpx_doc.tables:
                self._load_table_data(self.combo_tables.currentIndex() if self.combo_tables.currentIndex() >= 0 else 0)
        elif index == 0 and self._tab2_modified:
            self._tab2_modified = False
            self.text_edit.blockSignals(True)
            self.text_edit.setHtml(self.hwpx_doc.to_html(dark_mode=self.is_dark_theme))
            self.text_edit.blockSignals(False)

    def insert_page_break(self):
        self.canvas.insert_page_break()
        self.document_modified.emit()

    def insert_date_time(self):
        now_str = datetime.now().strftime("%Y년 %m월 %d일 %H:%M")
        cur = self.text_edit.textCursor()
        cur.insertText(now_str)
        self.document_modified.emit()

    def save(self):
        """수정 사항(편집 용지·여백 포함)을 원래 HWPX 파일에 안전하게 저장합니다."""
        try:
            self.hwpx_doc.set_page_setup(*self.canvas.get_page_setup())
            self.hwpx_doc.sync_from_qtextdocument(self.text_edit.document())
            self.hwpx_doc.save(self.filepath)
            QMessageBox.information(self, "저장 완료", f"한컴 HWPX 문서가 성공적으로 저장되었습니다:\n{self.filepath}")
        except Exception as e:
            QMessageBox.critical(self, "저장 실패", f"HWPX 저장 중 오류가 발생했습니다:\n{e}")

    def save_as(self, target_path: Optional[str] = None):
        """다른 이름으로 저장"""
        if not target_path:
            target_path, _ = QFileDialog.getSaveFileName(self, "다른 이름으로 저장", self.filepath, "한컴 HWPX (*.hwpx)")
        if target_path:
            self.filepath = target_path
            self.save()

    def print_document(self):
        """Windows 프린터 스풀러로 편집 용지 규격·여백을 반영해 직접 인쇄 (Ctrl+P)"""
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        self.canvas.configure_printer(printer)
        dlg = QPrintDialog(printer, self)
        if dlg.exec() == QPrintDialog.DialogCode.Accepted:
            self.canvas.print_to_printer(printer)

    def print_preview(self):
        """편집 용지 규격·여백이 반영된 인쇄 미리보기 창 호출"""
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        self.canvas.configure_printer(printer)
        preview = QPrintPreviewDialog(printer, self)
        preview.paintRequested.connect(self.canvas.print_to_printer)
        preview.exec()

    def export_pdf(self, target_path: Optional[str] = None):
        """편집 용지 규격·여백을 그대로 반영한 원클릭 PDF 내보내기"""
        if not target_path:
            default_name = os.path.splitext(self.filepath)[0] + ".pdf" if self.filepath else "document.pdf"
            target_path, _ = QFileDialog.getSaveFileName(self, "PDF로 내보내기", default_name, "PDF 문서 (*.pdf)")
        if target_path:
            printer = QPrinter(QPrinter.PrinterMode.HighResolution)
            printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
            printer.setOutputFileName(target_path)
            self.canvas.print_to_printer(printer)
            QMessageBox.information(self, "내보내기 완료", f"PDF 파일이 성공적으로 생성되었습니다:\n{target_path}")

    def insert_image(self):
        """그림/이미지 삽입"""
        img_path, _ = QFileDialog.getOpenFileName(self, "그림 삽입", "", "이미지 파일 (*.png *.jpg *.jpeg *.bmp *.gif)")
        if img_path:
            norm_path = img_path.replace("\\", "/")
            cursor = self.text_edit.textCursor()
            cursor.insertHtml(f'<p><img src="{norm_path}" style="max-width: 100%; height: auto;"/></p>')

    def open_find_dialog(self):
        dlg = FindReplaceDialog(self.text_edit, initial_mode="find", parent=self)
        dlg.show()

    def open_replace_dialog(self):
        dlg = FindReplaceDialog(self.text_edit, initial_mode="replace", parent=self)
        dlg.show()

    def open_doc_stats_dialog(self):
        dlg = DocumentStatisticsDialog(self, parent=self)
        dlg.exec()

    def get_content_for_ai(self) -> str:
        cursor = self.text_edit.textCursor()
        if cursor.hasSelection():
            return cursor.selectedText()
        return self.text_edit.toPlainText()

    def direct_apply_ai_content(self, new_content: str, task_type: str = "general") -> bool:
        self._undo_stack.append(self.text_edit.toHtml())
        cursor = self.text_edit.textCursor()
        is_html = any(tag in new_content for tag in ("<table", "<img", "<p", "<div", "<span", "<h1", "<h2", "<h3", "<br"))
        if cursor.hasSelection():
            if is_html:
                cursor.insertHtml(new_content)
            else:
                cursor.insertText(new_content)
        elif task_type in ("table", "chart") or is_html:
            cursor.insertHtml(new_content)
        elif task_type in ("polish", "draft") and not is_html:
            self.text_edit.setPlainText(new_content)
        else:
            if is_html:
                cursor.insertHtml(new_content)
            else:
                cursor.insertText(new_content)
        self._on_text_changed()
        self.tabs.setCurrentIndex(0)
        return True

    def undo_last_ai_action(self) -> bool:
        if self._undo_stack:
            prev_html = self._undo_stack.pop()
            self.text_edit.setHtml(prev_html)
            self._on_text_changed()
            return True
        return False

    def insert_at_cursor(self, text_or_html: str):
        self._undo_stack.append(self.text_edit.toHtml())
        cursor = self.text_edit.textCursor()
        if any(tag in text_or_html for tag in ("<table", "<img", "<p", "<div", "<span", "<h1", "<h2", "<br")):
            cursor.insertHtml(text_or_html)
        else:
            cursor.insertText(text_or_html)
        self._on_text_changed()

    def replace_selection(self, new_text: str):
        self._undo_stack.append(self.text_edit.toHtml())
        cursor = self.text_edit.textCursor()
        cursor.insertText(new_text)
        self._on_text_changed()

    def apply_ai_table(self, headers, rows):
        """AI가 생성한 헤더와 행 데이터를 본문 A4 표 셀에 실제 텍스트까지 완전 주입합니다."""
        self._undo_stack.append(self.text_edit.toHtml())
        all_rows = ([headers] if headers else []) + list(rows or [])
        num_rows = len(all_rows)
        num_cols = max((len(r) for r in all_rows), default=0)
        if num_rows == 0 or num_cols == 0:
            return
        self.canvas.insert_table(num_rows, num_cols, has_header=bool(headers))
        tbl = self.text_edit.textCursor().currentTable()
        if tbl:
            for r_idx, row_vals in enumerate(all_rows):
                for c_idx, val in enumerate(row_vals):
                    if c_idx < tbl.columns():
                        cell = tbl.cellAt(r_idx, c_idx)
                        if cell.isValid():
                            cur = cell.firstCursorPosition()
                            cur.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
                            cur.insertText(str(val))
        self._on_text_changed()
        self.tabs.setCurrentIndex(0)

    def apply_theme(self, is_dark: bool):
        """다크/라이트 테마 전환 시 문서 원본 색상을 훼손하지 않고 재렌더링합니다."""
        self.is_dark_theme = is_dark
        self.toolbar.apply_theme(is_dark)
        self.canvas.apply_theme_style(is_dark)
        try:
            self.hwpx_doc.set_page_setup(*self.canvas.get_page_setup())
            self.hwpx_doc.sync_from_qtextdocument(self.text_edit.document())
            self.text_edit.blockSignals(True)
            self.text_edit.setHtml(self.hwpx_doc.to_html(dark_mode=is_dark))
            self.text_edit.blockSignals(False)
        except Exception:
            pass
