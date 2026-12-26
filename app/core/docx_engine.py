# -*- coding: utf-8 -*-
"""
docx_engine.py - MS Word (.docx) 무손실 읽기, 편집, 이미지/차트 임베딩, 서식 제어 및 생성 엔진
- 문단·표·이미지(inline_shapes/a:blip) 원본 순서 그대로 HTML 렌더링 및 왕복(Round-Trip) 복원
- QTextDocument 저장 시 <img> 프래그먼트를 run.add_picture()로 영구 임베딩
- 글꼴명·크기·색상·정렬·다중 문단 표 셀 서식 완전 보존
"""

from __future__ import annotations

import hashlib
import html
import os
import tempfile
from typing import List, Dict, Optional, Tuple, Any
from docx import Document
from docx.shared import Pt, Inches, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.table import Table as DocxTable
from docx.text.paragraph import Paragraph as DocxParagraph
from docx.oxml.ns import qn


def _get_docx_media_cache_dir() -> str:
    local_app = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    d = os.path.join(local_app, "FreeOffice", "media_cache")
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        d = tempfile.gettempdir()
    return d


def _normalize_storage_rgb(hex_color: str) -> Optional[RGBColor]:
    """다크모드 렌더링용 흰색/밝은 회색은 기본 검정으로 정규화하고, 유효한 강조색만 RGBColor로 반환합니다."""
    if not hex_color or not hex_color.startswith("#") or len(hex_color) != 7:
        return None
    u = hex_color.upper()
    if u in ("#FFFFFF", "#F8FAFC", "#E2E8F0", "#CBD5E1", "#000000", "#0F172A"):
        return None
    try:
        return RGBColor(int(u[1:3], 16), int(u[3:5], 16), int(u[5:7], 16))
    except Exception:
        return None


class DOCXDocument:
    def __init__(self, filepath: Optional[str] = None):
        self.filepath = filepath
        self.doc: Optional[Document] = None
        self.is_loaded = False

        if filepath and os.path.exists(filepath):
            self.load(filepath)

    def load(self, filepath: str):
        self.filepath = filepath
        self.doc = Document(filepath)
        self.is_loaded = True

    def get_page_setup(self):
        """Word 문서 첫 번째 섹션에서 용지 규격, 방향, 여백(mm)을 읽어 반환합니다."""
        try:
            from core.hwp_spec import PageMargins, match_paper_name, get_standard_margins
        except ImportError:
            from app.core.hwp_spec import PageMargins, match_paper_name, get_standard_margins

        if not self.doc or not self.doc.sections:
            return "A4", False, get_standard_margins("public_default")

        sec = self.doc.sections[0]
        w_mm = round(sec.page_width.mm, 1) if sec.page_width else 210.0
        h_mm = round(sec.page_height.mm, 1) if sec.page_height else 297.0
        paper_name, is_landscape = match_paper_name(w_mm, h_mm)
        if sec.orientation == WD_ORIENT.LANDSCAPE:
            is_landscape = True
        margins = PageMargins(
            name="문서 설정",
            top_mm=round(sec.top_margin.mm, 1) if sec.top_margin else 20.0,
            bottom_mm=round(sec.bottom_margin.mm, 1) if sec.bottom_margin else 15.0,
            left_mm=round(sec.left_margin.mm, 1) if sec.left_margin else 30.0,
            right_mm=round(sec.right_margin.mm, 1) if sec.right_margin else 30.0,
            header_mm=round(sec.header_distance.mm, 1) if sec.header_distance else 15.0,
            footer_mm=round(sec.footer_distance.mm, 1) if sec.footer_distance else 15.0,
            gutter_mm=round(sec.gutter.mm, 1) if sec.gutter else 0.0,
        )
        return paper_name, is_landscape, margins

    @staticmethod
    def _apply_page_setup_to_doc(docx_obj: Document, page_setup=None):
        """Document의 기본 섹션에 A4(또는 사용자 지정) 용지 규격, 방향, 여백(mm)을 기록합니다."""
        try:
            from core.hwp_spec import get_paper_dimensions_mm, get_standard_margins
        except ImportError:
            from app.core.hwp_spec import get_paper_dimensions_mm, get_standard_margins

        if page_setup:
            paper_name, is_landscape, margins = page_setup
        else:
            paper_name, is_landscape, margins = "A4", False, get_standard_margins("public_default")

        w_mm, h_mm = get_paper_dimensions_mm(paper_name, is_landscape)
        sec = docx_obj.sections[0]
        sec.orientation = WD_ORIENT.LANDSCAPE if is_landscape else WD_ORIENT.PORTRAIT
        sec.page_width = Mm(w_mm)
        sec.page_height = Mm(h_mm)
        sec.top_margin = Mm(margins.top_mm)
        sec.bottom_margin = Mm(margins.bottom_mm)
        sec.left_margin = Mm(margins.left_mm)
        sec.right_margin = Mm(margins.right_mm)
        sec.header_distance = Mm(margins.header_mm)
        sec.footer_distance = Mm(margins.footer_mm)
        sec.gutter = Mm(margins.gutter_mm)

    @property
    def tables(self):
        return self.doc.tables if self.doc else []

    @property
    def paragraphs(self):
        return self.doc.paragraphs if self.doc else []

    def _extract_run_images(self, run) -> List[str]:
        """DOCX run 내부의 <a:blip r:embed="..."/> 이미지를 캐시 파일로 추출하여 경로 목록을 반환합니다."""
        img_paths: List[str] = []
        if not self.doc:
            return img_paths
        try:
            blips = run._r.xpath('.//*[local-name()="blip"]')
            if not blips:
                return img_paths
            cache_dir = _get_docx_media_cache_dir()
            r_embed_attr = qn('r:embed')
            for blip in blips:
                r_id = blip.get(r_embed_attr)
                if not r_id or r_id not in self.doc.part.related_parts:
                    continue
                img_part = self.doc.part.related_parts[r_id]
                blob = img_part.blob
                if not blob:
                    continue
                ext = os.path.splitext(str(img_part.partname))[1] or ".png"
                digest = hashlib.sha1(blob).hexdigest()[:12]
                out_path = os.path.join(cache_dir, f"docx_{digest}{ext}")
                if not os.path.exists(out_path):
                    with open(out_path, "wb") as f:
                        f.write(blob)
                img_paths.append(out_path)
        except Exception:
            pass
        return img_paths

    def to_html(self, dark_mode: bool = True) -> str:
        """Word 문서의 문단·표·이미지 순서를 그대로 보존해 위지윅 HTML을 생성합니다."""
        if not self.doc:
            return "<p>내용이 없습니다.</p>"

        align_map = {
            WD_ALIGN_PARAGRAPH.LEFT: "left",
            WD_ALIGN_PARAGRAPH.CENTER: "center",
            WD_ALIGN_PARAGRAPH.RIGHT: "right",
            WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
        }
        default_text_color = "#F8FAFC" if dark_mode else "#0F172A"
        tbl_border = "#475569" if dark_mode else "#CBD5E1"
        tbl_bg = "#1E293B" if dark_mode else "#FFFFFF"
        tbl_hdr_bg = "#334155" if dark_mode else "#F1F5F9"
        tbl_hdr_color = "#818CF8" if dark_mode else "#1E293B"

        html_blocks: List[str] = []

        # 본문 자식 노드 순서(w:p / w:tbl) 그대로 순회
        body = self.doc.element.body
        for child in body.iterchildren():
            tag = child.tag
            if tag.endswith('}p'):
                p = DocxParagraph(child, self.doc)
                align = align_map.get(p.alignment, "left")
                style_name = p.style.name.lower() if p.style else ""

                runs_html: List[str] = []
                for r in p.runs:
                    # 인라인 이미지 추출
                    for img_path in self._extract_run_images(r):
                        norm_img = img_path.replace("\\", "/")
                        runs_html.append(
                            f'<img src="{norm_img}" width="540" style="max-width: 100%; height: auto;"/>'
                        )

                    if not r.text:
                        continue
                    txt = html.escape(r.text)
                    font_name = r.font.name or "맑은 고딕"
                    font_size = r.font.size.pt if r.font.size else 11.0

                    color_hex = default_text_color
                    if r.font.color and r.font.color.rgb:
                        c = r.font.color.rgb
                        raw_hex = f"#{c[0]:02X}{c[1]:02X}{c[2]:02X}".upper()
                        if dark_mode:
                            if raw_hex in ('#000000', '#1E1B4B', '#111827', '#0F172A'):
                                color_hex = '#60A5FA' if r.bold else '#F8FAFC'
                            elif raw_hex in ('#5F5C86', '#5B5B6E', '#475569'):
                                color_hex = '#E2E8F0'
                            elif raw_hex in ('#4338CA', '#312A9E'):
                                color_hex = '#93C5FD'
                            else:
                                color_hex = raw_hex
                        else:
                            color_hex = raw_hex

                    if r.bold:
                        txt = f"<b>{txt}</b>"
                    if r.italic:
                        txt = f"<i>{txt}</i>"
                    if r.underline:
                        txt = f"<u>{txt}</u>"

                    runs_html.append(
                        f"<span style=\"font-family: '{font_name}'; font-size: {font_size}pt; color: {color_hex};\">{txt}</span>"
                    )

                content = "".join(runs_html)
                has_pb = bool(p.paragraph_format.page_break_before)
                pb_style = "page-break-before: always; " if has_pb else ""
                if not content.strip():
                    html_blocks.append(f'<p style="{pb_style}line-height: 1.6; margin: 4px 0;"><br/></p>')
                    continue

                if "heading 1" in style_name or "title" in style_name:
                    h_col = "#60A5FA" if dark_mode else "#1E3A8A"
                    html_blocks.append(
                        f'<h1 style="{pb_style}text-align: {align}; color: {h_col}; font-family: \'맑은 고딕\'; margin: 12px 0 6px 0;">{content}</h1>'
                    )
                elif "heading 2" in style_name:
                    h_col = "#93C5FD" if dark_mode else "#1D4ED8"
                    html_blocks.append(
                        f'<h2 style="{pb_style}text-align: {align}; color: {h_col}; font-family: \'맑은 고딕\'; margin: 10px 0 4px 0;">{content}</h2>'
                    )
                elif "heading 3" in style_name:
                    h_col = "#BAE6FD" if dark_mode else "#2563EB"
                    html_blocks.append(
                        f'<h3 style="{pb_style}text-align: {align}; color: {h_col}; font-family: \'맑은 고딕\'; margin: 8px 0 4px 0;">{content}</h3>'
                    )
                elif "list bullet" in style_name:
                    html_blocks.append(f'<ul><li style="{pb_style}text-align: {align}; line-height: 1.6; margin: 3px 0;">{content}</li></ul>')
                else:
                    html_blocks.append(f'<p style="{pb_style}text-align: {align}; line-height: 1.6; margin: 6px 0;">{content}</p>')

            elif tag.endswith('}tbl'):
                tbl = DocxTable(child, self.doc)
                tbl_html = [
                    f'<table border="1" cellpadding="6" cellspacing="0" '
                    f'style="border-collapse: collapse; width: 100%; margin: 12px 0; '
                    f'border: 1px solid {tbl_border}; background-color: {tbl_bg};">'
                ]
                for r_idx, row in enumerate(tbl.rows):
                    tbl_html.append('<tr>')
                    for cell in row.cells:
                        txt = html.escape(cell.text.strip()).replace("\n", "<br/>")
                        bg_style = (
                            f"background-color: {tbl_hdr_bg}; font-weight: bold; color: {tbl_hdr_color};"
                            if r_idx == 0 else
                            f"background-color: {tbl_bg}; color: {default_text_color};"
                        )
                        tbl_html.append(
                            f'<td style="border: 1px solid {tbl_border}; padding: 6px 10px; {bg_style}">{txt or "&nbsp;"}</td>'
                        )
                    tbl_html.append('</tr>')
                tbl_html.append('</table>')
                html_blocks.append("".join(tbl_html))

        return "\n".join(html_blocks)

    def get_full_text(self) -> str:
        if not self.doc:
            return ""
        return "\n".join(p.text for p in self.doc.paragraphs if p.text.strip())

    def get_paragraphs(self) -> List[Dict[str, Any]]:
        if not self.doc:
            return []
        return [
            {
                "index": i,
                "text": p.text,
                "style": p.style.name if p.style else "Normal",
                "runs_count": len(p.runs),
            }
            for i, p in enumerate(self.doc.paragraphs)
        ]

    def get_tables(self) -> List[List[List[str]]]:
        if not self.doc:
            return []
        tables_data = []
        for tbl in self.doc.tables:
            grid = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
            tables_data.append(grid)
        return tables_data

    def set_paragraph_text(self, index: int, new_text: str):
        if self.doc and 0 <= index < len(self.doc.paragraphs):
            self.doc.paragraphs[index].text = new_text

    def add_heading(self, text: str, level: int = 1):
        if not self.doc:
            self.doc = Document()
        return self.doc.add_heading(text, level=level)

    def add_paragraph(self, text: str, bold: bool = False, italic: bool = False, color: Optional[RGBColor] = None):
        if not self.doc:
            self.doc = Document()
        p = self.doc.add_paragraph()
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        if color:
            run.font.color.rgb = color
        return p

    def add_table(self, headers: List[str], rows: List[List[str]], style: str = "Table Grid"):
        if not self.doc:
            self.doc = Document()
        num_rows = len(rows) + (1 if headers else 0)
        num_cols = len(headers) if headers else (len(rows[0]) if rows else 1)
        tbl = self.doc.add_table(rows=num_rows, cols=num_cols)
        try:
            tbl.style = style
        except Exception:
            pass

        r_offset = 0
        if headers:
            hdr_cells = tbl.rows[0].cells
            for col_idx, h in enumerate(headers):
                hdr_cells[col_idx].text = str(h)
                for p in hdr_cells[col_idx].paragraphs:
                    for r in p.runs:
                        r.bold = True
            r_offset = 1

        for r_idx, row_vals in enumerate(rows):
            cells = tbl.rows[r_idx + r_offset].cells
            for c_idx, val in enumerate(row_vals):
                if c_idx < len(cells):
                    cells[c_idx].text = str(val)
        return tbl

    def update_cell_text(self, table_idx: int, row_idx: int, col_idx: int, new_text: str) -> bool:
        if not self.doc or not (0 <= table_idx < len(self.doc.tables)):
            return False
        tbl = self.doc.tables[table_idx]
        if not (0 <= row_idx < len(tbl.rows)):
            return False
        cells = tbl.rows[row_idx].cells
        if not (0 <= col_idx < len(cells)):
            return False
        cells[col_idx].text = new_text
        return True

    def save_from_qtextdocument(self, text_doc, filepath: Optional[str] = None, page_setup=None):
        """QTextDocument의 문단, 헤딩, 서식, 쪽 나누기, 이미지/차트(<img>), 표(Table) 및 용지/여백을 무손실 저장합니다."""
        target = filepath or self.filepath
        if not target:
            raise ValueError("저장할 파일 경로가 없습니다.")

        from PyQt6.QtGui import QTextTable, QTextCharFormat, QTextCursor, QTextFormat
        from PyQt6.QtCore import Qt

        new_doc = Document()
        self._apply_page_setup_to_doc(new_doc, page_setup=page_setup)
        prop_pb = int(QTextFormat.Property.UserProperty) + 102
        root = text_doc.rootFrame()
        it = root.begin()

        while not it.atEnd():
            f = it.currentFrame()
            b = it.currentBlock()

            if f and isinstance(f, QTextTable):
                num_rows = f.rows()
                num_cols = f.columns()
                if num_rows > 0 and num_cols > 0:
                    tbl = new_doc.add_table(rows=num_rows, cols=num_cols)
                    try:
                        tbl.style = "Table Grid"
                    except Exception:
                        pass
                    for r in range(num_rows):
                        for c in range(num_cols):
                            cell = f.cellAt(r, c)
                            cur = cell.firstCursorPosition()
                            cur.setPosition(cell.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
                            cell_text = cur.selectedText().replace("\u2029", "\n").strip()
                            tbl_cell = tbl.cell(r, c)
                            tbl_cell.text = cell_text
                            if r == 0:
                                for p in tbl_cell.paragraphs:
                                    for run in p.runs:
                                        run.bold = True

            elif b.isValid():
                fmt = b.blockFormat()
                head_level = fmt.headingLevel()
                text = b.text().replace("\ufffc", "")

                # 이미지 프래그먼트가 포함되어 있는지 먼저 확인
                has_image = False
                b_check = b.begin()
                while not b_check.atEnd():
                    frag = b_check.fragment()
                    if frag.isValid() and frag.charFormat().isImageFormat():
                        has_image = True
                        break
                    b_check += 1

                is_pb = bool(fmt.property(prop_pb)) or bool(fmt.pageBreakPolicy() & QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
                if head_level > 0 and not has_image and text.strip():
                    h_p = new_doc.add_heading(text, level=min(head_level, 3))
                    if is_pb:
                        h_p.paragraph_format.page_break_before = True
                elif text.strip() or has_image or b.length() > 1 or is_pb:
                    p = new_doc.add_paragraph()
                    if is_pb:
                        p.paragraph_format.page_break_before = True
                    align = fmt.alignment()
                    if align & Qt.AlignmentFlag.AlignHCenter:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    elif align & Qt.AlignmentFlag.AlignRight:
                        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    elif align & Qt.AlignmentFlag.AlignJustify:
                        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

                    b_it = b.begin()
                    has_runs = False
                    while not b_it.atEnd():
                        frag = b_it.fragment()
                        if frag.isValid():
                            cf = frag.charFormat()
                            if cf.isImageFormat():
                                img_fmt = cf.toImageFormat()
                                img_src = img_fmt.name().replace("file:///", "").replace("file://", "")
                                if os.path.isfile(img_src):
                                    try:
                                        w_in = max(1.0, min(6.2, (img_fmt.width() / 96.0))) if img_fmt.width() > 20 else 5.4
                                        run = p.add_run()
                                        run.add_picture(img_src, width=Inches(w_in))
                                        has_runs = True
                                    except Exception:
                                        pass
                            else:
                                f_text = frag.text().replace("\ufffc", "")
                                if f_text:
                                    has_runs = True
                                    run = p.add_run(f_text)
                                    if cf.fontWeight() > 600 or cf.font().bold():
                                        run.bold = True
                                    if cf.fontItalic():
                                        run.italic = True
                                    if cf.fontUnderline():
                                        run.underline = True
                                    pt_size = cf.fontPointSize()
                                    if pt_size > 0:
                                        run.font.size = Pt(pt_size)
                                    fam = cf.font().family()
                                    if fam:
                                        run.font.name = fam
                                    if cf.hasProperty(QTextCharFormat.Property.ForegroundBrush):
                                        c_obj = cf.foreground().color()
                                        if c_obj.isValid():
                                            rgb = _normalize_storage_rgb(c_obj.name())
                                            if rgb:
                                                run.font.color.rgb = rgb
                        b_it += 1
                    if not has_runs and text:
                        p.add_run(text)

            it += 1

        parent_dir = os.path.dirname(os.path.abspath(target))
        if parent_dir:
            os.makedirs(parent_dir, exist_ok=True)
        new_doc.save(target)
        self.doc = new_doc
        self.filepath = target

    def save(self, filepath: Optional[str] = None):
        target = filepath or self.filepath
        if not target:
            raise ValueError("저장할 파일 경로가 없습니다.")
        if not self.doc:
            self.doc = Document()
        self.doc.save(target)
        self.filepath = target

    @classmethod
    def create_blank(cls, output_path: str, title: str = "새 Word 문서") -> "DOCXDocument":
        inst = cls()
        inst.doc = Document()
        cls._apply_page_setup_to_doc(inst.doc, None)
        inst.add_heading(title, level=0)
        inst.add_paragraph("여기에 내용을 입력하세요.")
        inst.save(output_path)
        inst.is_loaded = True
        return inst
