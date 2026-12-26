# -*- coding: utf-8 -*-
"""
pptx_editor.py - MS PowerPoint (.pptx) 슬라이드 편집기, 유인물 고화질 인쇄/PDF 내보내기, F5 전체화면 슬라이드쇼, 순서 변경 및 검색
"""

import os
from datetime import datetime
from typing import Optional, List, Dict, Any
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QListWidget, 
    QListWidgetItem, QLineEdit, QTextEdit, QPushButton, QSplitter,
    QMessageBox, QFileDialog, QDialog, QGridLayout, QCheckBox, QComboBox
)
from PyQt6.QtGui import QFont, QKeySequence, QShortcut, QPainter, QColor, QPen, QPixmap
from PyQt6.QtCore import Qt, pyqtSignal, QRectF
from PyQt6.QtPrintSupport import QPrinter, QPrintDialog, QPrintPreviewDialog

SLIDE_THEMES = {
    "모던 다크 네이비": {"bg": "#0F172A", "card": "#1E293B", "accent": "#818CF8", "title": "#FFFFFF", "body": "#E2E8F0", "border": "#334155"},
    "학술 클래식 화이트": {"bg": "#F8FAFC", "card": "#FFFFFF", "accent": "#1D4ED8", "title": "#0F172A", "body": "#334155", "border": "#CBD5E1"},
    "공공기관 보고서 블루": {"bg": "#EFF6FF", "card": "#FFFFFF", "accent": "#1E40AF", "title": "#1E3A8A", "body": "#1E293B", "border": "#93C5FD"},
    "에메랄드 비즈니스": {"bg": "#064E3B", "card": "#065F46", "accent": "#34D399", "title": "#FFFFFF", "body": "#D1FAE5", "border": "#10B981"},
}


class SlideCanvasPreview(QWidget):
    """16:9 와이드스크린 실시간 비주얼 슬라이드 캔버스 렌더러"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumHeight(230)
        self.slide_num = 1
        self.slide_total = 1
        self.slide_title = ""
        self.slide_content = ""
        self.theme_name = "모던 다크 네이비"
        self.extra_image_path = ""

    def update_slide(self, num: int, total: int, title: str, content: str, theme_name: str = "모던 다크 네이비", image_path: str = ""):
        self.slide_num = num
        self.slide_total = total
        self.slide_title = title
        self.slide_content = content
        self.theme_name = theme_name if theme_name in SLIDE_THEMES else "모던 다크 네이비"
        self.extra_image_path = image_path
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        t = SLIDE_THEMES[self.theme_name]

        # 16:9 영역 중앙 배치
        w = self.width() - 16
        h = self.height() - 12
        aspect = 16.0 / 9.0
        if w / max(1, h) > aspect:
            slide_h = h
            slide_w = int(slide_h * aspect)
        else:
            slide_w = w
            slide_h = int(slide_w / aspect)
        sx = (self.width() - slide_w) // 2
        sy = (self.height() - slide_h) // 2
        rect = QRectF(sx, sy, slide_w, slide_h)

        # 카드 배경 및 상단 강조 바
        painter.setPen(QPen(QColor(t["border"]), 1.5))
        painter.setBrush(QColor(t["card"]))
        painter.drawRoundedRect(rect, 10, 10)

        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(t["accent"]))
        painter.drawRoundedRect(QRectF(sx, sy, slide_w, 6), 3, 3)

        # 슬라이드 번호
        painter.setPen(QColor(t["accent"]))
        painter.setFont(QFont("맑은 고딕", max(7, int(slide_h * 0.04)), QFont.Weight.Bold))
        painter.drawText(QRectF(sx + 18, sy + 14, slide_w - 36, 22), Qt.AlignmentFlag.AlignLeft, f"SLIDE {self.slide_num} / {self.slide_total}")

        # 제목
        painter.setPen(QColor(t["title"]))
        painter.setFont(QFont("맑은 고딕", max(10, int(slide_h * 0.075)), QFont.Weight.Bold))
        title_h = int(slide_h * 0.22)
        painter.drawText(
            QRectF(sx + 18, sy + 36, slide_w - 36, title_h),
            int(Qt.AlignmentFlag.AlignLeft | Qt.TextFlag.TextWordWrap),
            self.slide_title or f"슬라이드 {self.slide_num}",
        )

        # 구분선
        div_y = sy + 36 + title_h + 4
        painter.setPen(QPen(QColor(t["border"]), 1))
        painter.drawLine(int(sx + 18), int(div_y), int(sx + slide_w - 18), int(div_y))

        # 본문 (이미지가 있으면 좌측 58%, 우측 38% 분할)
        has_img = bool(self.extra_image_path and os.path.isfile(self.extra_image_path))
        body_w = int((slide_w - 44) * (0.56 if has_img else 1.0))
        painter.setPen(QColor(t["body"]))
        painter.setFont(QFont("맑은 고딕", max(8, int(slide_h * 0.052))))
        painter.drawText(
            QRectF(sx + 18, div_y + 10, body_w, slide_h - (div_y - sy) - 22),
            int(Qt.AlignmentFlag.AlignLeft | Qt.TextFlag.TextWordWrap),
            self.slide_content or "",
        )

        if has_img:
            pix = QPixmap(self.extra_image_path)
            if not pix.isNull():
                img_rect = QRectF(sx + 24 + body_w, div_y + 10, slide_w - body_w - 42, slide_h - (div_y - sy) - 24)
                scaled = pix.scaled(int(img_rect.width()), int(img_rect.height()), Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
                painter.drawPixmap(int(img_rect.left()), int(img_rect.top()), scaled)

        painter.end()

try:
    from core.pptx_engine import PPTXDocument
    from ui.doc_stats_dialog import DocumentStatisticsDialog
except ImportError:
    from app.core.pptx_engine import PPTXDocument
    from app.ui.doc_stats_dialog import DocumentStatisticsDialog


class SlideShowDialog(QDialog):
    """F5 전체화면 슬라이드 쇼 프레젠테이션 창 (선택 테마 + 임베드 이미지 지원)"""

    def __init__(self, slides_data, start_index=0, theme_name="모던 다크 네이비", slide_images=None, parent=None):
        super().__init__(parent)
        self.slides = slides_data
        self.slide_images = slide_images or {}
        self.idx = start_index
        t = SLIDE_THEMES.get(theme_name, SLIDE_THEMES["모던 다크 네이비"])
        self.setWindowTitle("Free Office 슬라이드 쇼")
        self.showFullScreen()
        self.setStyleSheet(f"background-color: {t['bg']}; color: {t['title']};")

        layout = QVBoxLayout(self)
        layout.setContentsMargins(60, 60, 60, 60)
        layout.setSpacing(24)

        self.lbl_num = QLabel()
        self.lbl_num.setStyleSheet(f"color: {t['accent']}; font-size: 14pt; font-weight: bold;")
        layout.addWidget(self.lbl_num)

        self.lbl_title = QLabel()
        self.lbl_title.setWordWrap(True)
        self.lbl_title.setStyleSheet(f"font-size: 32pt; font-weight: bold; color: {t['title']};")
        layout.addWidget(self.lbl_title)

        body_row = QHBoxLayout()
        self.lbl_content = QLabel()
        self.lbl_content.setWordWrap(True)
        self.lbl_content.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.lbl_content.setStyleSheet(f"font-size: 20pt; line-height: 1.6; color: {t['body']};")
        body_row.addWidget(self.lbl_content, 3)

        self.lbl_image = QLabel()
        self.lbl_image.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_image.hide()
        body_row.addWidget(self.lbl_image, 2)
        layout.addLayout(body_row, 1)

        lbl_hint = QLabel("[Space / ➔]: 다음 슬라이드 | [Backspace / ⬅️]: 이전 슬라이드 | [ESC]: 슬라이드 쇼 종료")
        lbl_hint.setStyleSheet("color: #64748B; font-size: 11pt;")
        layout.addWidget(lbl_hint)

        self._update_slide()

    def _update_slide(self):
        if not (0 <= self.idx < len(self.slides)):
            return
        s = self.slides[self.idx]
        self.lbl_num.setText(f"SLIDE {self.idx + 1} / {len(self.slides)}")
        self.lbl_title.setText(s.get("title", ""))
        self.lbl_content.setText(s.get("content", ""))
        img_p = self.slide_images.get(self.idx, "")
        if img_p and os.path.isfile(img_p):
            pix = QPixmap(img_p)
            if not pix.isNull():
                self.lbl_image.setPixmap(pix.scaled(520, 420, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
                self.lbl_image.show()
                return
        self.lbl_image.hide()

    def keyPressEvent(self, event):
        k = event.key()
        if k in (Qt.Key.Key_Right, Qt.Key.Key_Space, Qt.Key.Key_PageDown, Qt.Key.Key_Down):
            if self.idx < len(self.slides) - 1:
                self.idx += 1
                self._update_slide()
            else:
                self.close()
        elif k in (Qt.Key.Key_Left, Qt.Key.Key_Backspace, Qt.Key.Key_PageUp, Qt.Key.Key_Up):
            if self.idx > 0:
                self.idx -= 1
                self._update_slide()
        elif k == Qt.Key.Key_Escape:
            self.close()
        else:
            super().keyPressEvent(event)


class PPTXFindReplaceDialog(QDialog):
    """PowerPoint 전체 슬라이드 텍스트 검색 및 바꾸기 대화상자"""

    def __init__(self, editor: "PPTXEditorWidget", initial_mode: str = "find", parent=None):
        super().__init__(parent)
        self.editor = editor
        self.setWindowTitle("슬라이드 찾기 및 바꾸기")
        self.resize(380, 180)

        layout = QVBoxLayout(self)
        grid = QGridLayout()

        grid.addWidget(QLabel("찾을 내용:"), 0, 0)
        self.edit_find = QLineEdit()
        grid.addWidget(self.edit_find, 0, 1)

        grid.addWidget(QLabel("바꿀 내용:"), 1, 0)
        self.edit_replace = QLineEdit()
        grid.addWidget(self.edit_replace, 1, 1)

        layout.addLayout(grid)

        btn_box = QHBoxLayout()
        self.btn_find_next = QPushButton("다음 찾기")
        self.btn_find_next.clicked.connect(self.find_next)
        btn_box.addWidget(self.btn_find_next)

        self.btn_replace = QPushButton("바꾸기")
        self.btn_replace.clicked.connect(self.replace_current)
        btn_box.addWidget(self.btn_replace)

        self.btn_close = QPushButton("닫기")
        self.btn_close.clicked.connect(self.close)
        btn_box.addWidget(self.btn_close)

        layout.addLayout(btn_box)

    def find_next(self):
        query = self.edit_find.text()
        if not query:
            return

        slides = self.editor.pptx_doc.get_slides_info()
        start_idx = (self.editor.current_slide_idx + 1) % max(1, len(slides))

        for offset in range(len(slides)):
            curr_i = (start_idx + offset) % len(slides)
            s = slides[curr_i]
            if query.lower() in s["title"].lower() or query.lower() in s["content"].lower():
                self.editor.list_slides.setCurrentRow(curr_i)
                return

        QMessageBox.information(self, "찾기 결과", f"'{query}' 일치 항목을 찾을 수 없습니다.")

    def replace_current(self):
        query = self.edit_find.text()
        repl = self.edit_replace.text()
        if not query:
            return

        t = self.editor.edit_title.text()
        c = self.editor.edit_content.toPlainText()
        if query in t:
            self.editor.edit_title.setText(t.replace(query, repl))
        if query in c:
            self.editor.edit_content.setPlainText(c.replace(query, repl))

        self.find_next()


class PPTXEditorWidget(QWidget):
    document_modified = pyqtSignal()

    def __init__(self, filepath: str, parent=None):
        super().__init__(parent)
        self.filepath = filepath
        self.pptx_doc = PPTXDocument(filepath)
        self.current_slide_idx = 0
        self.current_theme_name = "모던 다크 네이비"
        self._slide_images = {}  # slide_idx -> img_path
        self._init_ui()
        self.load_data()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        # 상단 정보 및 액션 바
        top_bar = QHBoxLayout()
        self.lbl_info = QLabel("MS PowerPoint 로드 중...")
        self.lbl_info.setStyleSheet("font-weight: 600; color: #818CF8;")
        top_bar.addWidget(self.lbl_info)

        top_bar.addStretch()

        self.btn_slideshow = QPushButton("▶ 슬라이드 쇼 (F5)")
        self.btn_slideshow.setToolTip("전체화면 프레젠테이션 모드를 시작합니다.")
        self.btn_slideshow.setStyleSheet("background-color: #059669; color: white; font-weight: bold; padding: 4px 12px;")
        self.btn_slideshow.clicked.connect(self.start_slideshow)
        top_bar.addWidget(self.btn_slideshow)

        self.combo_theme = QComboBox()
        self.combo_theme.addItems(list(SLIDE_THEMES.keys()))
        self.combo_theme.setToolTip("슬라이드 디자인 테마 프리셋을 선택합니다.")
        self.combo_theme.currentTextChanged.connect(self._on_theme_changed)
        top_bar.addWidget(self.combo_theme)

        self.btn_insert_img = QPushButton("🖼️ 그림 삽입")
        self.btn_insert_img.setToolTip("현재 슬라이드에 이미지 또는 차트를 삽입합니다.")
        self.btn_insert_img.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_insert_img.clicked.connect(self.insert_image)
        top_bar.addWidget(self.btn_insert_img)

        self.btn_add_slide = QPushButton("➕ 슬라이드 추가")
        self.btn_add_slide.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_add_slide.clicked.connect(self._on_add_slide)
        top_bar.addWidget(self.btn_add_slide)

        self.btn_dup_slide = QPushButton("📄 복제")
        self.btn_dup_slide.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_dup_slide.clicked.connect(self._on_duplicate_slide)
        top_bar.addWidget(self.btn_dup_slide)

        self.btn_move_up = QPushButton("▲ 위로")
        self.btn_move_up.setToolTip("선택된 슬라이드를 위로 이동합니다.")
        self.btn_move_up.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_move_up.clicked.connect(self._on_move_slide_up)
        top_bar.addWidget(self.btn_move_up)

        self.btn_move_down = QPushButton("▼ 아래로")
        self.btn_move_down.setToolTip("선택된 슬라이드를 아래로 이동합니다.")
        self.btn_move_down.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_move_down.clicked.connect(self._on_move_slide_down)
        top_bar.addWidget(self.btn_move_down)

        self.btn_del_slide = QPushButton("➖ 삭제")
        self.btn_del_slide.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_del_slide.clicked.connect(self._on_del_slide)
        top_bar.addWidget(self.btn_del_slide)

        self.btn_print = QPushButton("🖨️ 인쇄")
        self.btn_print.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_print.clicked.connect(self.print_document)
        top_bar.addWidget(self.btn_print)

        self.btn_export_pdf = QPushButton("📕 PDF")
        self.btn_export_pdf.setStyleSheet("background-color: #334155; color: white; padding: 4px 8px;")
        self.btn_export_pdf.clicked.connect(self.export_pdf)
        top_bar.addWidget(self.btn_export_pdf)

        self.btn_save = QPushButton("💾 PPTX 저장")
        self.btn_save.setStyleSheet("background-color: #4F46E5; color: white; font-weight: bold; padding: 4px 12px;")
        self.btn_save.clicked.connect(self.save)
        top_bar.addWidget(self.btn_save)

        layout.addLayout(top_bar)

        # 스플리터 (좌: 슬라이드 목록, 우: 슬라이드 편집 캔버스)
        splitter = QSplitter(Qt.Orientation.Horizontal)

        # 좌측 슬라이드 리스트
        self.list_slides = QListWidget()
        self.list_slides.setMaximumWidth(220)
        self.list_slides.currentRowChanged.connect(self._on_slide_selected)
        splitter.addWidget(self.list_slides)

        # 우측 슬라이드 16:9 비주얼 캔버스 + 텍스트 편집 스플리터
        right_container = QWidget()
        right_layout = QVBoxLayout(right_container)
        right_layout.setContentsMargins(8, 0, 8, 0)
        right_layout.setSpacing(8)

        self.slide_preview = SlideCanvasPreview(right_container)
        right_layout.addWidget(self.slide_preview, 3)

        right_layout.addWidget(QLabel("슬라이드 제목:"))
        self.edit_title = QLineEdit()
        self.edit_title.setFont(QFont("맑은 고딕", 13, QFont.Weight.Bold))
        self.edit_title.textChanged.connect(self._on_title_changed)
        right_layout.addWidget(self.edit_title)

        right_layout.addWidget(QLabel("슬라이드 본문 및 개조식 내용:"))
        self.edit_content = QTextEdit()
        self.edit_content.setFont(QFont("맑은 고딕", 11))
        self.edit_content.textChanged.connect(self._on_content_changed)
        right_layout.addWidget(self.edit_content, 2)

        splitter.addWidget(right_container)
        splitter.setSizes([180, 600])

        layout.addWidget(splitter)

        # 단축키 F5 등록
        self.shortcut_f5 = QShortcut(QKeySequence("F5"), self)
        self.shortcut_f5.activated.connect(self.start_slideshow)

    def load_data(self):
        if not self.pptx_doc.is_loaded:
            return

        # PPTX 내부에 이미 포함된 이미지 추출하여 미리보기/슬라이드쇼 연동
        self._extract_existing_slide_images()

        slides = self.pptx_doc.get_slides_info()
        self.list_slides.blockSignals(True)
        self.list_slides.clear()

        for s in slides:
            item_text = f"[{s['index'] + 1}] {s['title'][:16]}"
            self.list_slides.addItem(item_text)

        self.list_slides.blockSignals(False)

        if slides:
            curr = min(self.current_slide_idx, len(slides) - 1)
            self.list_slides.setCurrentRow(curr)
            self._load_slide_detail(curr)

        self.lbl_info.setText(f"MS PowerPoint: 총 {len(slides)}장 슬라이드")

    def _extract_existing_slide_images(self):
        """열린 PPTX 파일의 각 슬라이드에 내장된 첫 번째 이미지를 캐시 폴더에 복원합니다."""
        if not self.pptx_doc.prs:
            return
        import hashlib, tempfile
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        cache_dir = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "FreeOffice", "media_cache")
        os.makedirs(cache_dir, exist_ok=True)
        for idx, slide in enumerate(self.pptx_doc.prs.slides):
            if idx in self._slide_images and os.path.isfile(self._slide_images[idx]):
                continue
            for shape in slide.shapes:
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    try:
                        blob = shape.image.blob
                        ext = "." + (shape.image.ext or "png").lstrip(".")
                        h = hashlib.sha1(blob).hexdigest()[:12]
                        out_p = os.path.join(cache_dir, f"pptx_{h}{ext}")
                        if not os.path.exists(out_p):
                            with open(out_p, "wb") as f:
                                f.write(blob)
                        self._slide_images[idx] = out_p
                        break
                    except Exception:
                        pass

    def _refresh_slide_preview(self):
        total = max(1, self.pptx_doc.get_slide_count())
        self.slide_preview.update_slide(
            num=self.current_slide_idx + 1,
            total=total,
            title=self.edit_title.text(),
            content=self.edit_content.toPlainText(),
            theme_name=self.current_theme_name,
            image_path=self._slide_images.get(self.current_slide_idx, ""),
        )

    def _on_theme_changed(self, theme_name: str):
        self.current_theme_name = theme_name
        self._refresh_slide_preview()

    def insert_image(self, img_path: Optional[str] = None):
        if not img_path:
            img_path, _ = QFileDialog.getOpenFileName(self, "슬라이드에 그림 삽입", "", "이미지 파일 (*.png *.jpg *.jpeg *.bmp)")
        if img_path and os.path.isfile(img_path):
            if self.pptx_doc.add_image_to_slide(self.current_slide_idx, img_path):
                self._slide_images[self.current_slide_idx] = img_path
                self._refresh_slide_preview()
                self.document_modified.emit()

    def _load_slide_detail(self, index: int):
        self.current_slide_idx = index
        slides = self.pptx_doc.get_slides_info()
        if 0 <= index < len(slides):
            s = slides[index]
            self.edit_title.blockSignals(True)
            self.edit_content.blockSignals(True)
            self.edit_title.setText(s["title"])
            self.edit_content.setPlainText(s["content"])
            self.edit_title.blockSignals(False)
            self.edit_content.blockSignals(False)
            self._refresh_slide_preview()

    def _on_slide_selected(self, row: int):
        if row >= 0:
            self._load_slide_detail(row)

    def _on_title_changed(self, text: str):
        self.pptx_doc.set_slide_title(self.current_slide_idx, text)
        item = self.list_slides.item(self.current_slide_idx)
        if item:
            item.setText(f"[{self.current_slide_idx + 1}] {text[:16]}")
        self._refresh_slide_preview()
        self.document_modified.emit()

    def _on_content_changed(self):
        text = self.edit_content.toPlainText()
        self.pptx_doc.set_slide_content(self.current_slide_idx, text)
        self._refresh_slide_preview()
        self.document_modified.emit()

    def _on_add_slide(self):
        self.pptx_doc.add_slide(title="새 슬라이드 제목", content="내용을 입력하세요.")
        self.load_data()
        new_row = self.list_slides.count() - 1
        if new_row >= 0:
            self.list_slides.setCurrentRow(new_row)
        self.document_modified.emit()

    def _on_duplicate_slide(self):
        cur_title = self.edit_title.text()
        cur_content = self.edit_content.toPlainText()
        self.pptx_doc.add_slide(title=f"{cur_title} (복제)", content=cur_content)
        self.load_data()
        new_row = self.list_slides.count() - 1
        if new_row >= 0:
            self.list_slides.setCurrentRow(new_row)
        self.document_modified.emit()

    duplicate_current_slide = _on_duplicate_slide

    def _on_move_slide_up(self):
        idx = self.current_slide_idx
        if idx > 0:
            if self.pptx_doc.move_slide(idx, idx - 1):
                img_a = self._slide_images.pop(idx, None)
                img_b = self._slide_images.pop(idx - 1, None)
                if img_a: self._slide_images[idx - 1] = img_a
                if img_b: self._slide_images[idx] = img_b
                self.current_slide_idx = idx - 1
                self.load_data()
                self.list_slides.setCurrentRow(self.current_slide_idx)
                self.document_modified.emit()

    def _on_move_slide_down(self):
        idx = self.current_slide_idx
        total = self.pptx_doc.get_slide_count()
        if 0 <= idx < total - 1:
            if self.pptx_doc.move_slide(idx, idx + 1):
                img_a = self._slide_images.pop(idx, None)
                img_b = self._slide_images.pop(idx + 1, None)
                if img_a: self._slide_images[idx + 1] = img_a
                if img_b: self._slide_images[idx] = img_b
                self.current_slide_idx = idx + 1
                self.load_data()
                self.list_slides.setCurrentRow(self.current_slide_idx)
                self.document_modified.emit()

    def _on_del_slide(self):
        total = self.pptx_doc.get_slide_count()
        if total <= 1:
            QMessageBox.warning(self, "삭제 불가", "슬라이드가 최소 1장 이상 있어야 합니다.")
            return

        del_idx = self.current_slide_idx
        ok = self.pptx_doc.remove_slide(del_idx)
        if ok:
            # 삭제된 인덱스 이후의 이미지 매핑 재정렬
            new_imgs = {}
            for k, v in self._slide_images.items():
                if k < del_idx:
                    new_imgs[k] = v
                elif k > del_idx:
                    new_imgs[k - 1] = v
            self._slide_images = new_imgs
            new_idx = min(del_idx, self.pptx_doc.get_slide_count() - 1)
            self.current_slide_idx = new_idx
            self.load_data()
            self.list_slides.setCurrentRow(new_idx)
            self.document_modified.emit()

    def start_slideshow(self):
        slides = self.pptx_doc.get_slides_info()
        if not slides:
            QMessageBox.information(self, "안내", "표시할 슬라이드가 없습니다.")
            return
        dlg = SlideShowDialog(
            slides,
            start_index=self.current_slide_idx,
            theme_name=self.current_theme_name,
            slide_images=self._slide_images,
            parent=self,
        )
        dlg.exec()

    # ==========================================
    # 인쇄 및 PDF 내보내기 (슬라이드 유인물 렌더링)
    # ==========================================

    def print_document(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintDialog(printer, self)
        if dlg.exec() == QPrintDialog.DialogCode.Accepted:
            self._render_slides_to_printer(printer)

    def print_preview(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        preview = QPrintPreviewDialog(printer, self)
        preview.paintRequested.connect(self._render_slides_to_printer)
        preview.exec()

    def export_pdf(self, target_path: Optional[str] = None):
        if not target_path:
            default_name = os.path.splitext(self.filepath)[0] + ".pdf" if self.filepath else "presentation.pdf"
            target_path, _ = QFileDialog.getSaveFileName(self, "PDF로 내보내기", default_name, "PDF 문서 (*.pdf)")
        if target_path:
            printer = QPrinter(QPrinter.PrinterMode.HighResolution)
            printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
            printer.setOutputFileName(target_path)
            self._render_slides_to_printer(printer)
            QMessageBox.information(self, "내보내기 완료", f"PDF 파일이 성공적으로 생성되었습니다:\n{target_path}")

    def _render_slides_to_printer(self, printer: QPrinter):
        from PyQt6.QtGui import QPageSize, QPageLayout
        from PyQt6.QtCore import QMarginsF
        printer.setPageLayout(QPageLayout(QPageSize(QPageSize.PageSizeId.A4), QPageLayout.Orientation.Landscape, QMarginsF(10, 10, 10, 10), QPageLayout.Unit.Millimeter))
        painter = QPainter(printer)
        slides = self.pptx_doc.get_slides_info()
        rect = printer.pageRect(QPrinter.Unit.DevicePixel)
        t = SLIDE_THEMES.get(self.current_theme_name, SLIDE_THEMES["모던 다크 네이비"])

        rw, rh = rect.width(), rect.height()
        pad = int(min(rw, rh) * 0.04)

        for idx, s in enumerate(slides):
            if idx > 0:
                printer.newPage()

            card_rect = rect.adjusted(pad, pad, -pad, -pad)
            cw, ch = card_rect.width(), card_rect.height()
            cx, cy = card_rect.left(), card_rect.top()

            painter.setPen(QPen(QColor(t["border"]), max(2, int(ch * 0.004))))
            painter.setBrush(QColor(t["card"]))
            painter.drawRoundedRect(card_rect, ch * 0.02, ch * 0.02)

            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(t["accent"]))
            painter.drawRect(QRectF(cx, cy, cw, ch * 0.015))

            inner_pad = cw * 0.05
            painter.setPen(QColor(t["accent"]))
            painter.setFont(QFont("맑은 고딕", 11, QFont.Weight.Bold))
            painter.drawText(QRectF(cx + inner_pad, cy + ch * 0.05, cw - inner_pad * 2, ch * 0.06), Qt.AlignmentFlag.AlignLeft, f"SLIDE {idx + 1} / {len(slides)}")

            painter.setPen(QColor(t["title"]))
            painter.setFont(QFont("맑은 고딕", 22, QFont.Weight.Bold))
            title_text = s.get("title", f"슬라이드 {idx + 1}")
            painter.drawText(QRectF(cx + inner_pad, cy + ch * 0.12, cw - inner_pad * 2, ch * 0.16), int(Qt.AlignmentFlag.AlignLeft | Qt.TextFlag.TextWordWrap), title_text)

            div_y = cy + ch * 0.30
            painter.setPen(QPen(QColor(t["border"]), max(1, int(ch * 0.002))))
            painter.drawLine(int(cx + inner_pad), int(div_y), int(cx + cw - inner_pad), int(div_y))

            img_path = self._slide_images.get(idx, "")
            has_img = bool(img_path and os.path.isfile(img_path))
            body_w = (cw - inner_pad * 2) * (0.55 if has_img else 1.0)

            painter.setPen(QColor(t["body"]))
            painter.setFont(QFont("맑은 고딕", 13))
            painter.drawText(
                QRectF(cx + inner_pad, div_y + ch * 0.04, body_w, ch * 0.60),
                int(Qt.AlignmentFlag.AlignLeft | Qt.TextFlag.TextWordWrap),
                s.get("content", ""),
            )

            if has_img:
                pix = QPixmap(img_path)
                if not pix.isNull():
                    img_box = QRectF(cx + inner_pad + body_w + cw * 0.03, div_y + ch * 0.04, (cw - inner_pad * 2) * 0.40, ch * 0.58)
                    scaled = pix.scaled(int(img_box.width()), int(img_box.height()), Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
                    painter.drawPixmap(int(img_box.left()), int(img_box.top()), scaled)

        painter.end()

    # ==========================================
    # 편집, 서식 및 찾기/바꾸기
    # ==========================================

    def cut(self):
        fw = self.focusWidget()
        if fw in (self.edit_title, self.edit_content):
            fw.cut()

    def copy(self):
        fw = self.focusWidget()
        if fw in (self.edit_title, self.edit_content):
            fw.copy()

    def paste(self):
        fw = self.focusWidget()
        if fw in (self.edit_title, self.edit_content):
            fw.paste()

    def selectAll(self):
        fw = self.focusWidget()
        if fw in (self.edit_title, self.edit_content):
            fw.selectAll()
        else:
            self.edit_content.selectAll()

    def undo(self):
        fw = self.focusWidget()
        if fw in (self.edit_title, self.edit_content):
            fw.undo()

    def redo(self):
        fw = self.focusWidget()
        if fw in (self.edit_title, self.edit_content):
            fw.redo()

    def toggle_bold(self):
        cur = self.edit_content.textCursor()
        if cur.hasSelection():
            f = cur.charFormat()
            f.setFontWeight(QFont.Weight.Normal if f.fontWeight() > 600 else QFont.Weight.Bold)
            cur.mergeCharFormat(f)

    def toggle_italic(self):
        cur = self.edit_content.textCursor()
        if cur.hasSelection():
            f = cur.charFormat()
            f.setFontItalic(not f.fontItalic())
            cur.mergeCharFormat(f)

    def set_alignment(self, align: Qt.AlignmentFlag):
        self.edit_content.setAlignment(align)

    def insert_date_time(self):
        now_str = datetime.now().strftime("%Y년 %m월 %d일")
        fw = self.focusWidget()
        if fw == self.edit_title:
            self.edit_title.insert(now_str)
        else:
            self.edit_content.insertPlainText(now_str)
        self.document_modified.emit()

    def open_find_dialog(self):
        dlg = PPTXFindReplaceDialog(self, initial_mode="find", parent=self)
        dlg.show()

    def open_replace_dialog(self):
        dlg = PPTXFindReplaceDialog(self, initial_mode="replace", parent=self)
        dlg.show()

    def save(self):
        try:
            self.pptx_doc.save(self.filepath)
            QMessageBox.information(self, "저장 완료", f"PowerPoint 프레젠테이션이 성공적으로 저장되었습니다:\n{self.filepath}")
        except Exception as e:
            QMessageBox.critical(self, "저장 실패", f"PPTX 저장 중 오류가 발생했습니다:\n{e}")

    def save_as(self, target_path: Optional[str] = None):
        if not target_path:
            target_path, _ = QFileDialog.getSaveFileName(self, "다른 이름으로 저장", self.filepath, "MS PowerPoint (*.pptx)")
        if target_path:
            self.filepath = target_path
            self.save()

    def open_doc_stats_dialog(self):
        dlg = DocumentStatisticsDialog(self, parent=self)
        dlg.exec()

    def get_content_for_ai(self) -> str:
        return self.pptx_doc.get_full_text()

    def apply_ai_text(self, text: str):
        self.edit_content.setPlainText(text)

    def direct_apply_ai_content(self, new_content: str, task_type: str = "general") -> bool:
        import re
        clean_text = re.sub(r"<[^>]+>", "", new_content).strip()
        self.apply_ai_text(clean_text)
        self.document_modified.emit()
        return True
