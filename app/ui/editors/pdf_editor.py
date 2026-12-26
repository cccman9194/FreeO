# -*- coding: utf-8 -*-
"""
pdf_editor.py - Acrobat 수준의 PDF 고화질 렌더링 뷰어, 페이지 회전, 텍스트 검색, 인쇄 및 변환기
"""

import os
from typing import Optional
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, 
    QScrollArea, QTabWidget, QTextEdit, QFileDialog, QMessageBox,
    QComboBox, QInputDialog, QSplitter, QListWidget, QListWidgetItem
)
from PyQt6.QtGui import QFont, QPixmap, QImage, QPainter, QIcon
from PyQt6.QtCore import Qt, pyqtSignal, QSize
from PyQt6.QtPrintSupport import QPrinter, QPrintDialog

try:
    from core.pdf_engine import PDFDocument
    from core.converter import DocumentConverter
    from ui.find_replace_dialog import FindReplaceDialog
    from ui.doc_stats_dialog import DocumentStatisticsDialog
except ImportError:
    from app.core.pdf_engine import PDFDocument
    from app.core.converter import DocumentConverter
    from app.ui.find_replace_dialog import FindReplaceDialog
    from app.ui.doc_stats_dialog import DocumentStatisticsDialog


class PDFEditorWidget(QWidget):
    document_modified = pyqtSignal()

    def __init__(self, filepath: str, parent=None):
        super().__init__(parent)
        self.filepath = filepath
        self.pdf_doc = PDFDocument(filepath)
        self.current_page = 0
        self.zoom = 1.3
        self._search_highlights = {}  # page_idx -> List[fitz.Rect]
        self._init_ui()
        self.load_data()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        # 상단 네비게이션 및 툴바
        top_bar = QHBoxLayout()
        top_bar.setSpacing(5)

        self.btn_first = QPushButton("⏮ 처음")
        self.btn_first.setProperty("secondary", "true")
        self.btn_first.clicked.connect(self._go_first)
        top_bar.addWidget(self.btn_first)

        self.btn_prev = QPushButton("◀ 이전")
        self.btn_prev.setProperty("secondary", "true")
        self.btn_prev.clicked.connect(self._go_prev)
        top_bar.addWidget(self.btn_prev)

        self.lbl_page = QLabel("1 / 1")
        self.lbl_page.setStyleSheet("font-weight: bold; color: #818CF8; min-width: 65px;")
        self.lbl_page.setAlignment(Qt.AlignmentFlag.AlignCenter)
        top_bar.addWidget(self.lbl_page)

        self.btn_next = QPushButton("다음 ▶")
        self.btn_next.setProperty("secondary", "true")
        self.btn_next.clicked.connect(self._go_next)
        top_bar.addWidget(self.btn_next)

        self.btn_last = QPushButton("끝 ⏭")
        self.btn_last.setProperty("secondary", "true")
        self.btn_last.clicked.connect(self._go_last)
        top_bar.addWidget(self.btn_last)

        top_bar.addSpacing(10)

        # 줌 제어
        self.btn_zoom_out = QPushButton("🔍 -")
        self.btn_zoom_out.setProperty("secondary", "true")
        self.btn_zoom_out.clicked.connect(self._zoom_out)
        top_bar.addWidget(self.btn_zoom_out)

        self.combo_zoom = QComboBox()
        self.combo_zoom.addItems(["50%", "75%", "100%", "125%", "130%", "150%", "200%", "너비 맞춤", "전체 맞춤"])
        self.combo_zoom.setCurrentText("130%")
        self.combo_zoom.currentTextChanged.connect(self._on_zoom_combo_changed)
        top_bar.addWidget(self.combo_zoom)

        self.btn_zoom_in = QPushButton("🔍 +")
        self.btn_zoom_in.setProperty("secondary", "true")
        self.btn_zoom_in.clicked.connect(self._zoom_in)
        top_bar.addWidget(self.btn_zoom_in)

        top_bar.addSpacing(10)

        # 페이지 회전 (Acrobat 표준 기능)
        self.btn_rot_left = QPushButton("↺ 90°")
        self.btn_rot_left.setToolTip("현재 페이지를 반시계 방향으로 90도 회전합니다.")
        self.btn_rot_left.setStyleSheet("background-color: #334155; color: white;")
        self.btn_rot_left.clicked.connect(lambda: self._rotate_page(270))
        top_bar.addWidget(self.btn_rot_left)

        self.btn_rot_right = QPushButton("↻ 90°")
        self.btn_rot_right.setToolTip("현재 페이지를 시계 방향으로 90도 회전합니다.")
        self.btn_rot_right.setStyleSheet("background-color: #334155; color: white;")
        self.btn_rot_right.clicked.connect(lambda: self._rotate_page(90))
        top_bar.addWidget(self.btn_rot_right)

        self.btn_del_page = QPushButton("🗑️ 쪽 삭제")
        self.btn_del_page.setToolTip("현재 페이지를 삭제합니다.")
        self.btn_del_page.setStyleSheet("background-color: #334155; color: white;")
        self.btn_del_page.clicked.connect(self.delete_current_page)
        top_bar.addWidget(self.btn_del_page)

        # 인쇄 버튼
        self.btn_print = QPushButton("🖨️ 인쇄 (Ctrl+P)")
        self.btn_print.setStyleSheet("background-color: #334155; color: white;")
        self.btn_print.clicked.connect(self.print_document)
        top_bar.addWidget(self.btn_print)

        # 검색 버튼
        self.btn_search = QPushButton("🔍 찾기")
        self.btn_search.setStyleSheet("background-color: #334155; color: white;")
        self.btn_search.clicked.connect(self.open_find_dialog)
        top_bar.addWidget(self.btn_search)

        # Acrobat 프로 주석 · 병합 · 분할 도구
        self.btn_annot = QPushButton("📝 주석")
        self.btn_annot.setToolTip("현재 페이지에 메모 주석을 추가합니다.")
        self.btn_annot.setStyleSheet("background-color: #334155; color: white;")
        self.btn_annot.clicked.connect(self.add_note_annotation)
        top_bar.addWidget(self.btn_annot)

        self.btn_highlight = QPushButton("🖍️ 형광펜")
        self.btn_highlight.setToolTip("지정한 문구에 영구 형광펜 주석을 적용합니다.")
        self.btn_highlight.setStyleSheet("background-color: #334155; color: white;")
        self.btn_highlight.clicked.connect(self.highlight_text_dialog)
        top_bar.addWidget(self.btn_highlight)

        self.btn_merge = QPushButton("📑 병합")
        self.btn_merge.setToolTip("다른 PDF 파일을 현재 문서 뒤에 병합합니다.")
        self.btn_merge.setStyleSheet("background-color: #0284C7; color: white; font-weight: bold;")
        self.btn_merge.clicked.connect(self.merge_pdfs_dialog)
        top_bar.addWidget(self.btn_merge)

        self.btn_split = QPushButton("✂️ 분할")
        self.btn_split.setToolTip("지정한 페이지 범위를 별도 PDF 파일로 분할 저장합니다.")
        self.btn_split.setStyleSheet("background-color: #0284C7; color: white; font-weight: bold;")
        self.btn_split.clicked.connect(self.split_pdf_dialog)
        top_bar.addWidget(self.btn_split)

        top_bar.addStretch()

        # 변환 내보내기 버튼들
        self.btn_to_word = QPushButton("DOCX 변환")
        self.btn_to_word.setStyleSheet("background-color: #2563EB; color: white; font-weight: bold;")
        self.btn_to_word.clicked.connect(self._convert_to_word)
        top_bar.addWidget(self.btn_to_word)

        self.btn_to_hwpx = QPushButton("HWPX 변환")
        self.btn_to_hwpx.setStyleSheet("background-color: #4F46E5; color: white; font-weight: bold;")
        self.btn_to_hwpx.clicked.connect(self._convert_to_hwpx)
        top_bar.addWidget(self.btn_to_hwpx)

        layout.addLayout(top_bar)

        # 메인 탭 (렌더링 뷰어, 추출된 텍스트)
        self.tabs = QTabWidget()

        # 1. 렌더링 뷰 탭 (좌측 페이지 썸네일 사이드바 + 우측 고화질 뷰어)
        viewer_splitter = QSplitter(Qt.Orientation.Horizontal)

        self.thumb_list = QListWidget()
        self.thumb_list.setMaximumWidth(155)
        self.thumb_list.setIconSize(QSize(110, 145))
        self.thumb_list.setSpacing(6)
        self.thumb_list.setStyleSheet("background-color: #0F172A; color: #CBD5E1; border-right: 1px solid #334155;")
        self.thumb_list.currentRowChanged.connect(self._on_thumb_selected)
        viewer_splitter.addWidget(self.thumb_list)

        self.scroll_area = QScrollArea()
        self.scroll_area.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.scroll_area.setStyleSheet("background-color: #0B1120;")

        self.lbl_canvas = QLabel()
        self.lbl_canvas.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.scroll_area.setWidget(self.lbl_canvas)
        self.scroll_area.setWidgetResizable(True)
        viewer_splitter.addWidget(self.scroll_area)
        viewer_splitter.setSizes([140, 820])

        self.tabs.addTab(viewer_splitter, "🖼️ PDF 고화질 뷰어 (Acrobat 규격)")

        # 2. 텍스트 뷰 탭
        self.text_view = QTextEdit()
        self.text_view.setFont(QFont("맑은 고딕", 11))
        self.tabs.addTab(self.text_view, "📝 추출된 텍스트 (OCR & Copy)")

        layout.addWidget(self.tabs)

    def load_data(self):
        if not self.pdf_doc.is_loaded:
            return

        self.current_page = 0
        self._search_highlights.clear()
        self._rebuild_thumbnails()
        self._render_current_page()
        self.text_view.setPlainText(self.pdf_doc.get_full_text())

    def _rebuild_thumbnails(self):
        self.thumb_list.blockSignals(True)
        self.thumb_list.clear()
        total = self.pdf_doc.get_page_count()
        for i in range(min(total, 60)):
            pix = self.pdf_doc.render_page_to_qpixmap(i, zoom=0.22)
            item = QListWidgetItem(f"{i + 1} 쪽")
            if pix:
                item.setIcon(QIcon(pix))
            self.thumb_list.addItem(item)
        if total > 60:
            for i in range(60, total):
                self.thumb_list.addItem(QListWidgetItem(f"{i + 1} 쪽"))
        if total > 0:
            self.thumb_list.setCurrentRow(min(self.current_page, total - 1))
        self.thumb_list.blockSignals(False)

    def _on_thumb_selected(self, row: int):
        if 0 <= row < self.pdf_doc.get_page_count() and row != self.current_page:
            self.current_page = row
            self._render_current_page()

    def _render_current_page(self):
        total = self.pdf_doc.get_page_count()
        if total == 0:
            return

        self.lbl_page.setText(f"{self.current_page + 1} / {total}")
        self.combo_zoom.blockSignals(True)
        self.combo_zoom.setCurrentText(f"{int(self.zoom * 100)}%")
        self.combo_zoom.blockSignals(False)

        if self.thumb_list.count() == total and self.thumb_list.currentRow() != self.current_page:
            self.thumb_list.blockSignals(True)
            self.thumb_list.setCurrentRow(self.current_page)
            self.thumb_list.blockSignals(False)

        hl_rects = self._search_highlights.get(self.current_page)
        pixmap = self.pdf_doc.render_page_to_qpixmap(self.current_page, zoom=self.zoom, highlight_rects=hl_rects)
        if pixmap:
            self.lbl_canvas.setPixmap(pixmap)
            self.lbl_canvas.resize(pixmap.size())

    def _rotate_page(self, angle: int):
        self.pdf_doc.rotate_page(self.current_page, angle)
        self._rebuild_thumbnails()
        self._render_current_page()
        self.document_modified.emit()

    rotate_page = _rotate_page

    def _on_zoom_combo_changed(self, text: str):
        if text.endswith("%"):
            try:
                val = float(text.replace("%", "")) / 100.0
                if 0.3 <= val <= 4.0:
                    self.zoom = val
                    self._render_current_page()
            except ValueError:
                pass
        elif text == "너비 맞춤":
            avail_w = self.scroll_area.viewport().width() - 40
            if avail_w > 100 and self.pdf_doc.doc and self.pdf_doc.get_page_count() > 0:
                page_w = max(100.0, float(self.pdf_doc.doc[self.current_page].rect.width))
                self.zoom = max(0.3, min(4.0, avail_w / page_w))
                self._render_current_page()
        elif text == "전체 맞춤":
            avail_w = self.scroll_area.viewport().width() - 40
            avail_h = self.scroll_area.viewport().height() - 40
            if avail_h > 100 and self.pdf_doc.doc and self.pdf_doc.get_page_count() > 0:
                rect = self.pdf_doc.doc[self.current_page].rect
                self.zoom = max(0.3, min(4.0, min(avail_w / max(100.0, rect.width), avail_h / max(100.0, rect.height))))
                self._render_current_page()

    def _go_first(self):
        self.current_page = 0
        self._render_current_page()

    def _go_prev(self):
        if self.current_page > 0:
            self.current_page -= 1
            self._render_current_page()

    def _go_next(self):
        if self.current_page < self.pdf_doc.get_page_count() - 1:
            self.current_page += 1
            self._render_current_page()

    def _go_last(self):
        self.current_page = max(0, self.pdf_doc.get_page_count() - 1)
        self._render_current_page()

    def _zoom_in(self):
        if self.zoom < 3.5:
            self.zoom += 0.2
            self._render_current_page()

    def _zoom_out(self):
        if self.zoom > 0.4:
            self.zoom -= 0.2
            self._render_current_page()

    def delete_current_page(self):
        total = self.pdf_doc.get_page_count()
        if total <= 1:
            QMessageBox.warning(self, "삭제 불가", "PDF에 최소 1페이지 이상 존재해야 합니다.")
            return
        res = QMessageBox.question(self, "페이지 삭제 확인", f"제 {self.current_page + 1} 쪽을 정말 삭제하시겠습니까?",
                                   QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        if res == QMessageBox.StandardButton.Yes:
            if self.pdf_doc.delete_page(self.current_page):
                self.current_page = min(self.current_page, self.pdf_doc.get_page_count() - 1)
                self._rebuild_thumbnails()
                self._render_current_page()
                self.text_view.setPlainText(self.pdf_doc.get_full_text())
                self.document_modified.emit()

    def print_document(self):
        """Acrobat 스타일 Windows 인쇄 스풀러 직접 출력"""
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintDialog(printer, self)
        if dlg.exec() == QPrintDialog.DialogCode.Accepted:
            self._render_pdf_to_printer(printer)
            QMessageBox.information(self, "인쇄 완료", "PDF 문서 인쇄가 성공적으로 완료되었습니다.")

    def print_preview(self):
        from PyQt6.QtPrintSupport import QPrintPreviewDialog
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        preview = QPrintPreviewDialog(printer, self)
        preview.paintRequested.connect(self._render_pdf_to_printer)
        preview.exec()

    def _render_pdf_to_printer(self, printer: QPrinter):
        painter = QPainter(printer)
        total = self.pdf_doc.get_page_count()
        for p_idx in range(total):
            if p_idx > 0:
                printer.newPage()
            page = self.pdf_doc.doc.load_page(p_idx)
            pix = page.get_pixmap(dpi=200)
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888)
            rect = printer.pageRect(QPrinter.Unit.DevicePixel)
            scaled = img.scaled(int(rect.width()), int(rect.height()), Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            painter.drawImage(0, 0, scaled)
        painter.end()

    def open_find_dialog(self):
        query, ok = QInputDialog.getText(self, "PDF 텍스트 검색", "검색할 단어 또는 문장 입력:")
        if ok and query:
            results = self.pdf_doc.search_text(query)
            self._search_highlights.clear()
            if results:
                for p_idx, rects in results:
                    self._search_highlights[p_idx] = rects
                pages_found = [str(p + 1) for p, _ in results]
                self.current_page = results[0][0]
                self._render_current_page()
                QMessageBox.information(
                    self, "검색 결과",
                    f"'{query}' 단어가 총 {len(results)}개 페이지에서 발견되어 하이라이트 표시되었습니다.\n해당 페이지: {', '.join(pages_found)} 쪽"
                )
            else:
                self._render_current_page()
                QMessageBox.information(self, "검색 결과", f"'{query}' 일치 항목을 찾을 수 없습니다.")

    def add_note_annotation(self):
        note, ok = QInputDialog.getText(self, "PDF 메모 주석 추가", f"제 {self.current_page + 1} 쪽에 추가할 메모 내용:")
        if ok and note.strip():
            if self.pdf_doc.add_text_annotation(self.current_page, note.strip()):
                self._render_current_page()
                self.document_modified.emit()
                QMessageBox.information(self, "주석 추가 완료", f"제 {self.current_page + 1} 쪽에 메모 주석이 추가되었습니다.\n저장(Ctrl+S)하면 PDF에 영구 기록됩니다.")

    def highlight_text_dialog(self):
        query, ok = QInputDialog.getText(self, "PDF 영구 형광펜", f"제 {self.current_page + 1} 쪽에서 형광펜 처리할 문구:")
        if ok and query.strip():
            cnt = self.pdf_doc.add_highlight_for_text(self.current_page, query.strip())
            if cnt > 0:
                self._render_current_page()
                self.document_modified.emit()
                QMessageBox.information(self, "형광펜 적용", f"총 {cnt}곳에 형광펜 주석이 적용되었습니다.")
            else:
                QMessageBox.information(self, "안내", f"현재 페이지에서 '{query}' 문구를 찾을 수 없습니다.")

    def merge_pdfs_dialog(self):
        files, _ = QFileDialog.getOpenFileNames(self, "병합할 PDF 파일 선택", "", "PDF 문서 (*.pdf)")
        if files:
            added = self.pdf_doc.merge_pdfs(files)
            self._rebuild_thumbnails()
            self._render_current_page()
            self.text_view.setPlainText(self.pdf_doc.get_full_text())
            self.document_modified.emit()
            QMessageBox.information(self, "PDF 병합 완료", f"총 {added}페이지가 문서 끝에 병합되었습니다. (현재 총 {self.pdf_doc.get_page_count()}쪽)")

    def split_pdf_dialog(self):
        total = self.pdf_doc.get_page_count()
        rng_text, ok = QInputDialog.getText(self, "PDF 페이지 분할", f"추출할 페이지 범위 입력 (예: 1-{total} 또는 1-2):", text=f"1-{total}")
        if not ok or not rng_text.strip():
            return
        try:
            parts = [p.strip() for p in rng_text.replace("~", "-").split("-")]
            s_p = int(parts[0])
            e_p = int(parts[1]) if len(parts) > 1 else s_p
        except ValueError:
            QMessageBox.warning(self, "입력 오류", "올바른 페이지 범위 형식(예: 1-3)으로 입력해 주십시오.")
            return
        default_out = os.path.splitext(self.filepath)[0] + f"_p{s_p}-{e_p}.pdf"
        out_path, _ = QFileDialog.getSaveFileName(self, "분할 PDF 저장", default_out, "PDF 문서 (*.pdf)")
        if out_path:
            self.pdf_doc.split_pages_to_file(s_p, e_p, out_path)
            QMessageBox.information(self, "PDF 분할 완료", f"제 {s_p}~{e_p} 쪽이 성공적으로 분할 저장되었습니다:\n{out_path}")

    def save(self):
        try:
            self.pdf_doc.save(self.filepath)
            QMessageBox.information(self, "저장 완료", f"PDF 파일이 성공적으로 저장되었습니다:\n{self.filepath}")
        except Exception as e:
            QMessageBox.critical(self, "저장 실패", f"PDF 저장 중 오류: {e}")

    def save_as(self, target_path: Optional[str] = None):
        if not target_path:
            target_path, _ = QFileDialog.getSaveFileName(self, "다른 이름으로 저장", self.filepath, "PDF (*.pdf)")
        if target_path:
            self.filepath = target_path
            self.save()

    def open_doc_stats_dialog(self):
        dlg = DocumentStatisticsDialog(self, parent=self)
        dlg.exec()

    def _convert_to_word(self):
        default_path = os.path.splitext(self.filepath)[0] + ".docx"
        target, _ = QFileDialog.getSaveFileName(self, "Word 문서로 저장", default_path, "Word 문서 (*.docx)")
        if target:
            try:
                DocumentConverter.pdf_to_docx(self.filepath, target)
                QMessageBox.information(self, "변환 완료", f"성공적으로 Word 문서로 변환되었습니다:\n{target}")
            except Exception as e:
                QMessageBox.critical(self, "변환 오류", f"Word 변환 실패: {e}")

    def _convert_to_hwpx(self):
        default_path = os.path.splitext(self.filepath)[0] + ".hwpx"
        target, _ = QFileDialog.getSaveFileName(self, "한컴 HWPX로 저장", default_path, "한컴 문서 (*.hwpx)")
        if target:
            try:
                DocumentConverter.pdf_to_hwpx(self.filepath, target)
                QMessageBox.information(self, "변환 완료", f"성공적으로 HWPX 문서로 변환되었습니다:\n{target}")
            except Exception as e:
                QMessageBox.critical(self, "변환 오류", f"HWPX 변환 실패: {e}")

    def get_content_for_ai(self) -> str:
        return self.pdf_doc.get_full_text()

    def apply_ai_text(self, text: str):
        self.text_view.setPlainText(text)
        self.tabs.setCurrentIndex(1)
