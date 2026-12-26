# -*- coding: utf-8 -*-
"""
doc_stats_dialog.py - 한컴오피스 / MS Word 표준 문서 정보 및 통계(Document Statistics) 대화상자
단축키 Ctrl+Q, I 지원: 글자 수(공백 포함/제외), 낱말 수, 문단 수, 표 개수, 200자 원고지 매수 산출
"""

import os
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, 
    QPushButton, QGroupBox, QGridLayout, QFrame
)
from PyQt6.QtGui import QFont
from PyQt6.QtCore import Qt


class DocumentStatisticsDialog(QDialog):
    """상용 수준의 문서 정보 및 통계 대화상자"""

    def __init__(self, editor_widget, parent=None):
        super().__init__(parent)
        self.editor = editor_widget
        self.setWindowTitle("문서 정보 및 분량 통계 (Ctrl+Q, I)")
        self.resize(480, 420)
        self.setModal(True)

        self._calc_statistics()
        self._init_ui()

    def _calc_statistics(self):
        self.filepath = getattr(self.editor, "filepath", "새 문서")
        self.filename = os.path.basename(self.filepath) if self.filepath else "새 문서"
        
        self.filesize_str = "-"
        if self.filepath and os.path.exists(self.filepath):
            sz = os.path.getsize(self.filepath)
            if sz < 1024:
                self.filesize_str = f"{sz} bytes"
            elif sz < 1024 * 1024:
                self.filesize_str = f"{sz / 1024:.1f} KB"
            else:
                self.filesize_str = f"{sz / (1024 * 1024):.2f} MB"

        # 텍스트 추출
        text = ""
        table_count = 0
        if hasattr(self.editor, "text_edit"):
            text = self.editor.text_edit.toPlainText()
            doc = self.editor.text_edit.document()
            # 표 개수 카운트
            cur = self.editor.text_edit.textCursor()
            cur.setPosition(0)
            seen_tables = set()
            while not cur.atEnd():
                t = cur.currentTable()
                if t and id(t) not in seen_tables:
                    seen_tables.add(id(t))
                cur.movePosition(cur.MoveOperation.NextCharacter)
            table_count = len(seen_tables)
        elif hasattr(self.editor, "toPlainText"):
            text = self.editor.toPlainText()
        elif hasattr(self.editor, "get_content_for_ai"):
            text = self.editor.get_content_for_ai()

        self.char_with_spaces = len(text)
        self.char_without_spaces = len(text.replace(" ", "").replace("\t", "").replace("\n", "").replace("\r", ""))
        words = [w for w in text.split() if w.strip()]
        self.word_count = len(words)
        paragraphs = [p for p in text.split("\n") if p.strip()]
        self.para_count = len(paragraphs)
        self.line_count = len(text.split("\n"))
        self.table_count = table_count

        # 200자 원고지 환산 매수 (공백 포함 글자수 / 200)
        self.wongoji_pages = round(self.char_with_spaces / 200.0, 1)

        # 실제 페이지 수 산출 (편집 용지 캔버스 / PDF / PPTX 실측치 우선 사용)
        if hasattr(self.editor, "canvas") and hasattr(self.editor.canvas, "get_page_count"):
            self.a4_pages = self.editor.canvas.get_page_count()
        elif hasattr(self.editor, "pdf_doc"):
            self.a4_pages = self.editor.pdf_doc.get_page_count()
        elif hasattr(self.editor, "pptx_doc"):
            self.a4_pages = self.editor.pptx_doc.get_slide_count()
        else:
            self.a4_pages = max(1, round(self.char_with_spaces / 1400.0, 1))

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(14)

        # 1. 파일 정보 그룹
        grp_file = QGroupBox("문서 파일 정보")
        f_layout = QGridLayout(grp_file)
        f_layout.setSpacing(8)

        f_layout.addWidget(QLabel("파일명:"), 0, 0)
        lbl_fname = QLabel(f"<b>{self.filename}</b>")
        lbl_fname.setStyleSheet("color: #818CF8;")
        f_layout.addWidget(lbl_fname, 0, 1)

        f_layout.addWidget(QLabel("파일 크기:"), 1, 0)
        f_layout.addWidget(QLabel(self.filesize_str), 1, 1)

        f_layout.addWidget(QLabel("저장 경로:"), 2, 0)
        lbl_path = QLabel(self.filepath if len(self.filepath) < 50 else "..." + self.filepath[-47:])
        lbl_path.setToolTip(self.filepath)
        f_layout.addWidget(lbl_path, 2, 1)

        layout.addWidget(grp_file)

        # 2. 문서 분량 통계 그룹 (한컴/MS Word 표준)
        grp_stats = QGroupBox("문서 분량 통계")
        s_layout = QGridLayout(grp_stats)
        s_layout.setSpacing(8)

        s_layout.addWidget(QLabel("글자 수 (공백 포함):"), 0, 0)
        lbl_c1 = QLabel(f"<b>{self.char_with_spaces:,}</b> 자")
        lbl_c1.setStyleSheet("color: #38BDF8; font-size: 13px;")
        s_layout.addWidget(lbl_c1, 0, 1)

        s_layout.addWidget(QLabel("글자 수 (공백 제외):"), 1, 0)
        lbl_c2 = QLabel(f"<b>{self.char_without_spaces:,}</b> 자")
        s_layout.addWidget(lbl_c2, 1, 1)

        s_layout.addWidget(QLabel("낱말 (단어) 수:"), 2, 0)
        s_layout.addWidget(QLabel(f"<b>{self.word_count:,}</b> 개"), 2, 1)

        s_layout.addWidget(QLabel("문단 수:"), 3, 0)
        s_layout.addWidget(QLabel(f"<b>{self.para_count:,}</b> 문단"), 3, 1)

        s_layout.addWidget(QLabel("줄 수:"), 4, 0)
        s_layout.addWidget(QLabel(f"<b>{self.line_count:,}</b> 줄"), 4, 1)

        s_layout.addWidget(QLabel("포함된 표:"), 5, 0)
        s_layout.addWidget(QLabel(f"<b>{self.table_count:,}</b> 개"), 5, 1)

        s_layout.addWidget(QLabel("200자 원고지 환산:"), 6, 0)
        lbl_w = QLabel(f"<b>약 {self.wongoji_pages}</b> 장")
        lbl_w.setStyleSheet("color: #FCD34D;")
        s_layout.addWidget(lbl_w, 6, 1)

        s_layout.addWidget(QLabel("예상 A4 인쇄 분량:"), 7, 0)
        lbl_p = QLabel(f"<b>약 {self.a4_pages}</b> 쪽")
        lbl_p.setStyleSheet("color: #34D399;")
        s_layout.addWidget(lbl_p, 7, 1)

        layout.addWidget(grp_stats)

        # 하단 닫기 버튼
        btn_bar = QHBoxLayout()
        btn_bar.addStretch()
        btn_close = QPushButton("확인(&O)")
        btn_close.setStyleSheet("background-color: #4F46E5; color: white; padding: 6px 20px; font-weight: bold;")
        btn_close.clicked.connect(self.accept)
        btn_bar.addWidget(btn_close)

        layout.addLayout(btn_bar)
