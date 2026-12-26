# -*- coding: utf-8 -*-
"""
docx_editor.py - MS Word (.docx) 비주얼 위지윅 문서 편집기 (A4 인쇄 용지 뷰, 상단 눈금자, HAction 단축키 및 표 제어)
"""

import os
from datetime import datetime
from typing import Optional
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, 
    QPushButton, QTabWidget, QTextEdit, QMessageBox, QFileDialog
)
from PyQt6.QtGui import QFont, QTextCursor, QTextTable
from PyQt6.QtCore import pyqtSignal
from PyQt6.QtPrintSupport import QPrinter, QPrintDialog, QPrintPreviewDialog

try:
    from core.docx_engine import DOCXDocument
    from ui.formatting_toolbar import OfficeFormattingToolbar
    from ui.page_canvas import A4PageCanvasWidget
    from ui.doc_stats_dialog import DocumentStatisticsDialog
    from ui.find_replace_dialog import FindReplaceDialog
except ImportError:
    from app.core.docx_engine import DOCXDocument
    from app.ui.formatting_toolbar import OfficeFormattingToolbar
    from app.ui.page_canvas import A4PageCanvasWidget
    from app.ui.doc_stats_dialog import DocumentStatisticsDialog
    from app.ui.find_replace_dialog import FindReplaceDialog


class DOCXEditorWidget(QWidget):
    document_modified = pyqtSignal()

    def __init__(self, filepath: str, parent=None, is_dark_theme: bool = True):
        super().__init__(parent)
        self.filepath = filepath
        self.is_dark_theme = is_dark_theme
        self.docx_doc = DOCXDocument(filepath)
        self._undo_stack = []
        self._init_ui()
        self.load_data()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        # 문서 상태 참조용 QLabel (본문 표시 영역 극대화를 위해 상단 버튼열 제거)
        self.lbl_info = QLabel("MS Word 문서 로드 중...")

        # 탭 위젯 (위지윅 본문 A4 편집, 표 구조 뷰)
        self.tabs = QTabWidget()

        # 1. 위지윅 본문 편집 탭 (서식 툴바 + A4 캔버스)
        edit_tab_widget = QWidget()
        edit_tab_layout = QVBoxLayout(edit_tab_widget)
        edit_tab_layout.setContentsMargins(0, 0, 0, 0)
        edit_tab_layout.setSpacing(0)

        self.canvas = A4PageCanvasWidget(edit_tab_widget, is_dark_mode=self.is_dark_theme)
        self.text_edit = self.canvas.editor
        self.text_edit.textChanged.connect(self._on_text_changed)
        self.canvas.page_setup_changed.connect(self._on_page_setup_changed)
        self.canvas.page_info_changed.connect(self._on_page_info_changed)

        self.toolbar = OfficeFormattingToolbar(self.text_edit, edit_tab_widget, is_dark=self.is_dark_theme)
        edit_tab_layout.addWidget(self.toolbar)
        edit_tab_layout.addWidget(self.canvas)

        self.tabs.addTab(edit_tab_widget, "📄 Word A4 본문 편집 (위지윅)")

        # 2. 표 미리보기 탭
        self.tbl_preview = QTextEdit()
        self.tbl_preview.setReadOnly(True)
        self.tbl_preview.setFont(QFont("Consolas", 10))
        self.tbl_preview.setStyleSheet("background-color: #0F172A; color: #94A3B8; padding: 10px;")
        self.tabs.addTab(self.tbl_preview, "📊 포함된 표 구조")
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
        if not self.docx_doc.is_loaded:
            return

        # 문서에 저장된 편집 용지 규격/방향/여백 반영
        paper_name, is_landscape, margins = self.docx_doc.get_page_setup()
        self.canvas.apply_page_setup(paper_name, is_landscape, margins, emit_signal=False)

        rich_html = self.docx_doc.to_html(dark_mode=self.is_dark_theme)
        self.text_edit.blockSignals(True)
        self.text_edit.setHtml(rich_html)
        self.text_edit.blockSignals(False)

        tbl_summary = ""
        for i, tbl in enumerate(self.docx_doc.tables):
            tbl_summary += f"=== [표 {i + 1}] ({len(tbl.rows)}행 × {len(tbl.columns)}열) ===\n"
            for r in tbl.rows:
                tbl_summary += " | ".join(c.text.strip().replace("\n", " ") for c in r.cells) + "\n"
            tbl_summary += "\n"
        self.tbl_preview.setPlainText(tbl_summary if tbl_summary else "문서에 포함된 표가 없습니다.")

        char_count = len(self.text_edit.toPlainText().replace(" ", "").replace("\n", ""))
        self.lbl_info.setText(
            f"MS Word: {len(self.docx_doc.paragraphs)}개 문단 | {len(self.docx_doc.tables)}개 표 | {char_count:,}자"
        )

    def _on_page_setup_changed(self, paper_name: str, is_landscape: bool, margins):
        parent_win = self.window()
        if parent_win and hasattr(parent_win, "_update_status_stats"):
            parent_win._update_status_stats()
        self.document_modified.emit()

    def _on_page_info_changed(self, cur_page: int, total_pages: int):
        parent_win = self.window()
        if parent_win and hasattr(parent_win, "_update_status_stats"):
            parent_win._update_status_stats()

    def _on_text_changed(self):
        char_count = len(self.text_edit.toPlainText().replace(" ", "").replace("\n", ""))
        para_cnt = max(1, self.text_edit.document().blockCount())
        tbl_cnt = sum(1 for f in self.text_edit.document().rootFrame().childFrames() if isinstance(f, QTextTable))
        self.lbl_info.setText(
            f"MS Word: {para_cnt}개 문단 | {tbl_cnt}개 표 | {char_count:,}자 | {self.canvas.get_page_count()}쪽"
        )
        parent_win = self.window()
        if parent_win and hasattr(parent_win, "_update_status_stats"):
            parent_win._update_status_stats()
        self.document_modified.emit()

    def _on_tab_changed(self, index: int):
        if index == 1:
            self._update_table_preview()

    def _update_table_preview(self):
        root = self.text_edit.document().rootFrame()
        tables = [f for f in root.childFrames() if isinstance(f, QTextTable)]
        if not tables:
            self.tbl_preview.setPlainText("문서에 포함된 표가 없습니다.")
            return
        tbl_summary = ""
        for i, tbl in enumerate(tables):
            tbl_summary += f"=== [표 {i + 1}] ({tbl.rows()}행 × {tbl.columns()}열) ===\n"
            for r in range(tbl.rows()):
                row_vals = [tbl.cellAt(r, c).firstCursorPosition().block().text().strip() for c in range(tbl.columns())]
                tbl_summary += " | ".join(row_vals) + "\n"
            tbl_summary += "\n"
        self.tbl_preview.setPlainText(tbl_summary)

    def insert_page_break(self):
        self.canvas.insert_page_break()
        self.document_modified.emit()

    def insert_date_time(self):
        now_str = datetime.now().strftime("%Y년 %m월 %d일 %H:%M")
        cur = self.text_edit.textCursor()
        cur.insertText(now_str)
        self.document_modified.emit()

    def save(self):
        try:
            self.docx_doc.save_from_qtextdocument(
                self.text_edit.document(),
                self.filepath,
                page_setup=self.canvas.get_page_setup(),
            )
            QMessageBox.information(self, "저장 완료", f"MS Word 문서가 성공적으로 저장되었습니다:\n{self.filepath}")
        except Exception as e:
            QMessageBox.critical(self, "저장 실패", f"Word 저장 중 오류가 발생했습니다:\n{e}")

    def save_as(self, target_path: Optional[str] = None):
        if not target_path:
            target_path, _ = QFileDialog.getSaveFileName(self, "다른 이름으로 저장", self.filepath, "MS Word (*.docx)")
        if target_path:
            self.filepath = target_path
            self.save()

    def print_document(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        self.canvas.configure_printer(printer)
        dlg = QPrintDialog(printer, self)
        if dlg.exec() == QPrintDialog.DialogCode.Accepted:
            self.canvas.print_to_printer(printer)

    def print_preview(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        self.canvas.configure_printer(printer)
        preview = QPrintPreviewDialog(printer, self)
        preview.paintRequested.connect(self.canvas.print_to_printer)
        preview.exec()

    def export_pdf(self, target_path: Optional[str] = None):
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
        """AI가 생성한 헤더와 행 데이터를 Word A4 표 셀에 실제 값까지 완전 주입합니다."""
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
        self.is_dark_theme = is_dark
        self.toolbar.apply_theme(is_dark)
        self.canvas.apply_theme_style(is_dark)
        # 테마 전환 시 다크/라이트 텍스트 대비 색상 자동 재조정
        from PyQt6.QtGui import QTextCharFormat, QColor
        light_set = {"#ffffff", "#f8fafc", "#e2e8f0", "#cbd5e1", "#f1f5f9"}
        dark_set = {"#000000", "#0f172a", "#111827", "#1e293b", "#1e1b4b"}
        doc = self.text_edit.document()
        cur = QTextCursor(doc)
        prev_block = self.text_edit.signalsBlocked()
        self.text_edit.blockSignals(True)
        try:
            blk = doc.begin()
            while blk.isValid():
                b_it = blk.begin()
                while not b_it.atEnd():
                    frag = b_it.fragment()
                    if frag.isValid() and not frag.charFormat().isImageFormat():
                        cf = frag.charFormat()
                        fg = cf.foreground().color()
                        if fg.isValid():
                            cname = fg.name().lower()
                            if not is_dark and cname in light_set:
                                cur.setPosition(frag.position())
                                cur.setPosition(frag.position() + frag.length(), QTextCursor.MoveMode.KeepAnchor)
                                ncf = QTextCharFormat()
                                ncf.setForeground(QColor("#0F172A"))
                                cur.mergeCharFormat(ncf)
                            elif is_dark and cname in dark_set:
                                cur.setPosition(frag.position())
                                cur.setPosition(frag.position() + frag.length(), QTextCursor.MoveMode.KeepAnchor)
                                ncf = QTextCharFormat()
                                ncf.setForeground(QColor("#F8FAFC"))
                                cur.mergeCharFormat(ncf)
                    b_it += 1
                blk = blk.next()
        finally:
            self.text_edit.blockSignals(prev_block)
