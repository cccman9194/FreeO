# -*- coding: utf-8 -*-
"""
new_doc_dialog.py - 신규 오피스 문서 생성 다이얼로그 (한컴 HWPX, MS Word, Excel, PPTX, PDF)
"""

import os
import sys
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QRadioButton, 
    QButtonGroup, QLineEdit, QPushButton, QFileDialog, QComboBox,
    QMessageBox
)
from PyQt6.QtCore import Qt

try:
    from core.hwpx_engine import HWPXDocument
    from core.docx_engine import DOCXDocument
    from core.xlsx_engine import XLSXDocument
    from core.pptx_engine import PPTXDocument
    from core.pdf_engine import PDFDocument
except ImportError:
    from app.core.hwpx_engine import HWPXDocument
    from app.core.docx_engine import DOCXDocument
    from app.core.xlsx_engine import XLSXDocument
    from app.core.pptx_engine import PPTXDocument
    from app.core.pdf_engine import PDFDocument


def get_dialog_default_dir() -> str:
    """Returns a valid samples or documents directory without hardcoded drive letters."""
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

    cand1 = os.path.join(base_dir, "samples")
    if os.path.exists(cand1):
        return cand1
    cand2 = os.path.join(base_dir, "_internal", "samples")
    if os.path.exists(cand2):
        return cand2

    user_docs = os.path.join(os.path.expanduser("~"), "Documents", "Free Office", "samples")
    try:
        os.makedirs(user_docs, exist_ok=True)
        return user_docs
    except Exception:
        pass
    return base_dir


class NewDocumentDialog(QDialog):
    def __init__(self, default_dir: str = "", parent=None):
        super().__init__(parent)
        self.default_dir = default_dir if default_dir else get_dialog_default_dir()
        self.created_filepath = None
        self._init_ui()

    def _init_ui(self):
        self.setWindowTitle("새 오피스 문서 생성")
        self.setFixedSize(500, 420)
        
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(14)

        # 1. 문서 형식 선택
        layout.addWidget(QLabel("1. 생성할 문서 형식을 선택하십시오:"))
        
        self.btn_group = QButtonGroup(self)
        self.rb_hwpx = QRadioButton("한컴 한글 문서 (.hwpx)")
        self.rb_docx = QRadioButton("MS Word 문서 (.docx)")
        self.rb_xlsx = QRadioButton("MS Excel 스프레드시트 (.xlsx)")
        self.rb_pptx = QRadioButton("MS PowerPoint 프레젠테이션 (.pptx)")
        self.rb_pdf = QRadioButton("PDF 공식 보고서 (.pdf)")
        
        self.rb_hwpx.setChecked(True)

        for i, rb in enumerate([self.rb_hwpx, self.rb_docx, self.rb_xlsx, self.rb_pptx, self.rb_pdf]):
            self.btn_group.addButton(rb, i)
            layout.addWidget(rb)

        # 2. 문서 제목 입력
        layout.addWidget(QLabel("2. 문서 제목:"))
        self.edit_title = QLineEdit("새 문서")
        layout.addWidget(self.edit_title)

        # 3. 템플릿 선택
        layout.addWidget(QLabel("3. 시작 템플릿:"))
        self.combo_template = QComboBox()
        self.combo_template.addItem("기본 빈 문서 (Blank Template)")
        self.combo_template.addItem("표준 공문서 / 기획서 (Official Report)")
        self.combo_template.addItem("행사 / 북페어 안내 및 신청서 (Notice & Form)")
        layout.addWidget(self.combo_template)

        # 4. 저장 위치 지정
        layout.addWidget(QLabel("4. 저장할 폴더 및 파일명:"))
        file_box = QHBoxLayout()
        self.edit_path = QLineEdit(os.path.join(self.default_dir, "새_한글_문서.hwpx"))
        file_box.addWidget(self.edit_path)

        btn_browse = QPushButton("찾아보기...")
        btn_browse.setProperty("secondary", "true")
        btn_browse.clicked.connect(self._browse_location)
        file_box.addWidget(btn_browse)
        layout.addLayout(file_box)

        # 라디오 버튼 변경 시 기본 파일명 확장자 연동
        self.btn_group.idClicked.connect(self._on_format_changed)

        layout.addStretch()

        # 하단 확인/취소 버튼
        bottom_bar = QHBoxLayout()
        bottom_bar.addStretch()
        
        btn_cancel = QPushButton("취소")
        btn_cancel.setProperty("secondary", "true")
        btn_cancel.clicked.connect(self.reject)
        bottom_bar.addWidget(btn_cancel)

        btn_create = QPushButton("문서 생성")
        btn_create.setStyleSheet("font-weight: bold;")
        btn_create.clicked.connect(self._create_document)
        bottom_bar.addWidget(btn_create)

        layout.addLayout(bottom_bar)

    def _on_format_changed(self, button_id: int):
        ext_map = {
            0: (".hwpx", "새_한글_문서.hwpx"),
            1: (".docx", "새_Word_문서.docx"),
            2: (".xlsx", "새_Excel_문서.xlsx"),
            3: (".pptx", "새_PPT_프레젠테이션.pptx"),
            4: (".pdf", "새_PDF_문서.pdf")
        }
        _, default_name = ext_map.get(button_id, (".hwpx", "새_문서.hwpx"))
        self.edit_path.setText(os.path.join(self.default_dir, default_name))

    def _browse_location(self):
        curr_path = self.edit_path.text()
        filter_str = "모든 지원 파일 (*.hwpx *.docx *.xlsx *.pptx *.pdf)"
        selected, _ = QFileDialog.getSaveFileName(self, "저장 위치 선택", curr_path, filter_str)
        if selected:
            self.edit_path.setText(selected)

    def _create_document(self):
        path = self.edit_path.text().strip()
        title = self.edit_title.text().strip() or "새 문서"
        fmt_id = self.btn_group.checkedId()
        tpl_idx = self.combo_template.currentIndex()

        if not path:
            QMessageBox.warning(self, "경고", "저장할 경로를 지정하십시오.")
            return

        tpl_paras = []
        tpl_table = None
        if tpl_idx == 1:  # 표준 공문서 / 기획서
            tpl_paras = [
                "1. 추진 배경 및 목적",
                "가. 본 기획안의 추진 배경과 핵심 목표를 기술합니다.",
                "2. 세부 추진 계획",
                "가. 단계별 일정 및 담당 부서별 실행 방안을 정리합니다.",
                "3. 기대 효과 및 향후 일정",
            ]
            tpl_table = (["구분", "주요 내용", "담당", "일정"], [["1단계", "기초 조사 및 설계", "기획팀", "1주차"], ["2단계", "본격 추진 및 점검", "운영팀", "2~3주차"]])
        elif tpl_idx == 2:  # 행사 / 북페어 안내 및 신청서
            tpl_paras = [
                "1. 행사 개요",
                "일시: 2026년 월 일(요일) 10:00 ~ 17:00",
                "장소: 본관 대강당",
                "2. 참가 신청서",
            ]
            tpl_table = (["항목", "기재 내용"], [["성명 / 소속", ""], ["연락처 / 이메일", ""], ["참가 부문", ""]])

        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)

            if fmt_id == 0:  # HWPX
                doc = HWPXDocument.create_blank(path, title=title)
                if tpl_paras:
                    for line in tpl_paras:
                        doc.add_paragraph(line, is_heading=line.startswith(("1.", "2.", "3.")), heading_level=2 if line.startswith(("1.", "2.", "3.")) else 0)
                    if tpl_table:
                        doc.add_table(tpl_table[0], tpl_table[1])
                    doc.save(path)
            elif fmt_id == 1:  # DOCX
                doc = DOCXDocument.create_blank(path, title=title)
                if tpl_paras:
                    for line in tpl_paras:
                        if line.startswith(("1.", "2.", "3.")):
                            doc.add_heading(line, level=2)
                        else:
                            doc.add_paragraph(line)
                    if tpl_table:
                        doc.add_table(tpl_table[0], tpl_table[1])
                    doc.save(path)
            elif fmt_id == 2:  # XLSX
                XLSXDocument.create_blank(path, sheet_name="기본시트")
            elif fmt_id == 3:  # PPTX
                PPTXDocument.create_blank(path, title=title)
            elif fmt_id == 4:  # PDF
                tbl_arg = [[tpl_table[0]] + tpl_table[1]] if tpl_table else None
                PDFDocument.create_blank(path, title=title, content_paras=tpl_paras or None, tables=tbl_arg)

            self.created_filepath = path
            self.accept()
        except Exception as e:
            QMessageBox.critical(self, "생성 실패", f"문서 생성 중 오류가 발생했습니다:\n{e}")
