# -*- coding: utf-8 -*-
"""
pdf_engine.py - PDF 렌더링, 텍스트 추출, 검색 및 ReportLab 기반 신규 생성 엔진
"""

import os
from typing import List, Dict, Optional, Tuple, Any
import fitz  # PyMuPDF
from PyQt6.QtGui import QImage, QPixmap

# ReportLab 임포트
from reportlab.lib.pagesizes import A4
from reportlab.lib.colors import HexColor, white
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT, TA_JUSTIFY


# 폰트 등록 (Windows 기본 맑은 고딕)
FONT_NAME = "MalgunGothic"
FONT_BOLD = "MalgunGothicBold"

try:
    font_path = "C:/Windows/Fonts/malgun.ttf"
    font_bold_path = "C:/Windows/Fonts/malgunbd.ttf"
    if os.path.exists(font_path):
        pdfmetrics.registerFont(TTFont(FONT_NAME, font_path))
    if os.path.exists(font_bold_path):
        pdfmetrics.registerFont(TTFont(FONT_BOLD, font_bold_path))
except Exception:
    pass


class PDFDocument:
    def __init__(self, filepath: Optional[str] = None):
        self.filepath = filepath
        self.doc: Optional[fitz.Document] = None
        self.is_loaded = False
        
        if filepath and os.path.exists(filepath):
            self.load(filepath)

    def load(self, filepath: str):
        """PDF 문서를 fitz로 로드합니다."""
        self.close()
        self.filepath = filepath
        self.doc = fitz.open(filepath)
        self.is_loaded = True

    def close(self):
        """문서 리소스를 해제합니다."""
        if self.doc:
            try:
                self.doc.close()
            except Exception:
                pass
            self.doc = None
            self.is_loaded = False

    def get_page_count(self) -> int:
        """총 페이지 수를 반환합니다."""
        if not self.doc:
            return 0
        return len(self.doc)

    def get_page_text(self, page_idx: int) -> str:
        """특정 페이지의 텍스트를 추출합니다."""
        if not self.doc or not (0 <= page_idx < len(self.doc)):
            return ""
        return self.doc[page_idx].get_text("text")

    def get_full_text(self) -> str:
        """전체 페이지의 텍스트를 추출하여 반환합니다."""
        if not self.doc:
            return ""
        texts = []
        for i, page in enumerate(self.doc):
            texts.append(f"--- [쪽 {i + 1}] ---")
            ptext = page.get_text("text").strip()
            if ptext:
                texts.append(ptext)
        return "\n".join(texts)

    def render_page_to_qpixmap(self, page_idx: int, zoom: float = 1.5, highlight_rects: Optional[List[Any]] = None) -> Optional[QPixmap]:
        """지정된 페이지를 고화질 QPixmap으로 렌더링합니다 (검색 결과 노란색 형광 하이라이트 지원)."""
        if not self.doc or not (0 <= page_idx < len(self.doc)):
            return None

        page = self.doc[page_idx]
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat, alpha=False)

        img_format = QImage.Format.Format_RGB888
        qimg = QImage(pix.samples, pix.width, pix.height, pix.stride, img_format).copy()
        pixmap = QPixmap.fromImage(qimg)

        if highlight_rects:
            from PyQt6.QtGui import QPainter, QColor
            from PyQt6.QtCore import QRectF
            painter = QPainter(pixmap)
            painter.setPen(QColor(217, 119, 6, 200))
            painter.setBrush(QColor(250, 204, 21, 110))
            for r in highlight_rects:
                scaled_r = QRectF(r.x0 * zoom, r.y0 * zoom, (r.x1 - r.x0) * zoom, (r.y1 - r.y0) * zoom)
                painter.drawRect(scaled_r)
            painter.end()

        return pixmap

    def add_text_annotation(self, page_idx: int, note_text: str, x: float = 72.0, y: float = 72.0) -> bool:
        """지정된 페이지에 메모 주석(Sticky Note)을 영구 추가합니다."""
        if not self.doc or not (0 <= page_idx < len(self.doc)) or not note_text.strip():
            return False
        page = self.doc[page_idx]
        page.add_text_annot(fitz.Point(x, y), note_text.strip())
        return True

    def add_highlight_for_text(self, page_idx: int, query: str) -> int:
        """지정된 페이지에서 일치하는 문구 전체에 영구 형광펜 주석을 추가합니다."""
        if not self.doc or not (0 <= page_idx < len(self.doc)) or not query.strip():
            return 0
        page = self.doc[page_idx]
        rects = page.search_for(query.strip())
        for r in rects:
            page.add_highlight_annot(r)
        return len(rects)

    def insert_image_stamp(self, page_idx: int, img_path: str, x: float = 400.0, y: float = 680.0, w: float = 120.0, h: float = 120.0) -> bool:
        """지정된 페이지에 전자서명/도장 이미지를 삽입합니다."""
        if not self.doc or not (0 <= page_idx < len(self.doc)) or not os.path.isfile(img_path):
            return False
        page = self.doc[page_idx]
        page.insert_image(fitz.Rect(x, y, x + w, y + h), filename=img_path)
        return True

    def merge_pdfs(self, other_pdf_paths: List[str]) -> int:
        """현재 PDF 문서 끝에 다른 PDF 파일들의 모든 페이지를 병합합니다."""
        if not self.doc:
            self.doc = fitz.open()
            self.is_loaded = True
        added_pages = 0
        for p in other_pdf_paths:
            if os.path.isfile(p):
                src = fitz.open(p)
                added_pages += len(src)
                self.doc.insert_pdf(src)
                src.close()
        return added_pages

    def split_pages_to_file(self, start_page_1based: int, end_page_1based: int, output_path: str) -> str:
        """지정된 페이지 범위(1-based 포함)를 별도 PDF 파일로 분할 저장합니다."""
        if not self.doc:
            raise ValueError("열린 PDF 문서가 없습니다.")
        total = len(self.doc)
        s = max(1, min(start_page_1based, total)) - 1
        e = max(s + 1, min(end_page_1based, total)) - 1
        out_doc = fitz.open()
        out_doc.insert_pdf(self.doc, from_page=s, to_page=e)
        parent_dir = os.path.dirname(os.path.abspath(output_path))
        if parent_dir:
            os.makedirs(parent_dir, exist_ok=True)
        out_doc.save(output_path, garbage=3, deflate=True)
        out_doc.close()
        return output_path

    def search_text(self, query: str) -> List[Tuple[int, List[fitz.Rect]]]:
        """문서 내에서 텍스트를 검색하여 (페이지번호, 사각형영역목록)을 반환합니다."""
        if not self.doc or not query:
            return []
        results = []
        for i, page in enumerate(self.doc):
            rects = page.search_for(query)
            if rects:
                results.append((i, rects))
        return results

    def rotate_page(self, page_idx: int, angle: int = 90):
        """지정된 페이지를 90도 회전합니다."""
        if self.doc and 0 <= page_idx < len(self.doc):
            p = self.doc[page_idx]
            p.set_rotation((p.rotation + angle) % 360)

    def delete_page(self, page_idx: int) -> bool:
        """지정된 페이지를 삭제합니다 (최소 1페이지 유지)."""
        if self.doc and self.get_page_count() > 1 and 0 <= page_idx < self.get_page_count():
            self.doc.delete_page(page_idx)
            return True
        return False

    def save(self, target_path: Optional[str] = None):
        """수정 사항(회전, 페이지 삭제 등)을 저장합니다."""
        if not self.doc:
            return
        target = target_path or self.filepath
        if not target:
            raise ValueError("저장할 파일 경로가 없습니다.")

        # 원래 경로와 동일한 경우 증분 저장 시도
        is_same_file = False
        try:
            if self.filepath and os.path.exists(self.filepath) and os.path.exists(target):
                is_same_file = os.path.samefile(self.filepath, target)
            elif self.filepath:
                is_same_file = os.path.abspath(self.filepath) == os.path.abspath(target)
        except Exception:
            pass

        if is_same_file:
            try:
                self.doc.save(target, incremental=True, encryption=fitz.PDF_ENCRYPT_KEEP)
                return
            except Exception:
                # 페이지 삭제/병합 등으로 incremental 저장 불가 시 안전하게 임시 파일 저장 후 원자적 교체
                import shutil
                tmp_path = target + ".tmp_save.pdf"
                self.doc.save(tmp_path, garbage=3, deflate=True)
                self.doc.close()
                shutil.move(tmp_path, target)
                self.doc = fitz.open(target)
                self.is_loaded = True
                self.filepath = target
                return

        # 다른 이름으로 저장 시 전체 압축 저장
        self.doc.save(target, garbage=3, deflate=True)
        self.filepath = target

    @classmethod
    def create_blank(cls, output_path: str, title: str = "새 PDF 문서",
                     content_paras: Optional[List[str]] = None,
                     tables: Optional[List[List[List[str]]]] = None) -> "PDFDocument":
        """
        ReportLab을 사용하여 한글이 완벽하게 지원되는 고품질 PDF 문서를 생성합니다.
        """
        doc_template = SimpleDocTemplate(
            output_path,
            pagesize=A4,
            leftMargin=20 * mm,
            rightMargin=20 * mm,
            topMargin=20 * mm,
            bottomMargin=20 * mm
        )

        font_to_use = FONT_NAME if FONT_NAME in pdfmetrics.getRegisteredFontNames() else "Helvetica"
        font_bold_to_use = FONT_BOLD if FONT_BOLD in pdfmetrics.getRegisteredFontNames() else "Helvetica-Bold"

        styles = getSampleStyleSheet()
        
        title_style = ParagraphStyle(
            'CustomTitle',
            parent=styles['Heading1'],
            fontName=font_bold_to_use,
            fontSize=22,
            leading=28,
            textColor=HexColor('#1E1B4B'),
            alignment=TA_CENTER,
            spaceAfter=15
        )

        body_style = ParagraphStyle(
            'CustomBody',
            parent=styles['Normal'],
            fontName=font_to_use,
            fontSize=11,
            leading=18,
            textColor=HexColor('#2D3748'),
            alignment=TA_JUSTIFY,
            spaceAfter=10
        )

        h2_style = ParagraphStyle(
            'CustomH2',
            parent=styles['Heading2'],
            fontName=font_bold_to_use,
            fontSize=14,
            leading=20,
            textColor=HexColor('#4338CA'),
            spaceBefore=12,
            spaceAfter=6
        )

        story = []
        # 제목
        story.append(Paragraph(title, title_style))
        story.append(Spacer(1, 10))

        # 본문 문단들
        if not content_paras:
            content_paras = [
                "이 문서는 AI 자유 오피스(Free Office)에서 생성된 고품질 한글 PDF 문서입니다.",
                "한국어 폰트와 표, 서식이 표준 규격에 맞추어 렌더링되며, 즉시 인쇄 및 공유가 가능합니다."
            ]

        for para_text in content_paras:
            if para_text.startswith(('1.', '2.', '3.', '4.', '5.', '제')):
                story.append(Paragraph(para_text, h2_style))
            else:
                story.append(Paragraph(para_text, body_style))

        # 표 삽입
        if tables:
            for tbl_data in tables:
                story.append(Spacer(1, 10))
                # ReportLab Table 객체
                t = Table(tbl_data)
                t.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), HexColor('#E4E2FA')),
                    ('TEXTCOLOR', (0, 0), (-1, 0), HexColor('#1E1B4B')),
                    ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                    ('FONTNAME', (0, 0), (-1, -1), font_to_use),
                    ('FONTSIZE', (0, 0), (-1, 0), 10),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                    ('TOPPADDING', (0, 0), (-1, -1), 6),
                    ('GRID', (0, 0), (-1, -1), 0.5, HexColor('#D9D7F1')),
                ]))
                story.append(t)
                story.append(Spacer(1, 10))

        doc_template.build(story)
        
        inst = cls(output_path)
        return inst
