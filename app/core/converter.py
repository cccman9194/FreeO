# -*- coding: utf-8 -*-
"""
converter.py - 문서 상호 변환 엔진 (HWPX, DOCX, PDF, XLSX, PPTX, Markdown)
"""

import os
from typing import Optional, List

try:
    from core.hwpx_engine import HWPXDocument
    from core.docx_engine import DOCXDocument
    from core.xlsx_engine import XLSXDocument
    from core.pptx_engine import PPTXDocument
    from core.pdf_engine import PDFDocument
except ImportError:
    from .hwpx_engine import HWPXDocument
    from .docx_engine import DOCXDocument
    from .xlsx_engine import XLSXDocument
    from .pptx_engine import PPTXDocument
    from .pdf_engine import PDFDocument


class DocumentConverter:
    @staticmethod
    def hwpx_to_docx(hwpx_path: str, docx_path: str):
        """HWPX 문서를 Word DOCX 문서로 변환합니다."""
        hdoc = HWPXDocument(hwpx_path)
        wdoc = DOCXDocument()
        
        # 문단 및 제목 변환
        for p in hdoc.paragraphs:
            if not p.text.strip():
                continue
            if p.is_heading:
                wdoc.add_heading(p.text, level=min(p.heading_level, 3) or 1)
            else:
                wdoc.add_paragraph(p.text)
        
        # 표 변환
        for tbl in hdoc.tables:
            if tbl.rows:
                headers = tbl.rows[0]
                rows = tbl.rows[1:] if len(tbl.rows) > 1 else []
                wdoc.add_table(headers, rows)

        wdoc.save(docx_path)
        return docx_path

    @staticmethod
    def hwpx_to_pdf(hwpx_path: str, pdf_path: str):
        """HWPX 문서를 ReportLab 기반 고품질 PDF로 변환합니다."""
        hdoc = HWPXDocument(hwpx_path)
        
        title = "변환된 한글 문서"
        paras = []
        for i, p in enumerate(hdoc.paragraphs):
            if i == 0 and p.text.strip():
                title = p.text.strip()
            elif p.text.strip():
                paras.append(p.text.strip())

        tables_data = [tbl.rows for tbl in hdoc.tables if tbl.rows]
        PDFDocument.create_blank(pdf_path, title=title, content_paras=paras, tables=tables_data)
        return pdf_path

    @staticmethod
    def docx_to_hwpx(docx_path: str, hwpx_path: str):
        """DOCX 문서를 HWPX 문서로 변환합니다."""
        wdoc = DOCXDocument(docx_path)
        
        title = "변환된 Word 문서"
        hdoc = HWPXDocument.create_blank(hwpx_path, title=title)
        
        for p_info in wdoc.get_paragraphs():
            txt = p_info["text"].strip()
            if not txt:
                continue
            style_name = p_info.get("style", "").lower()
            is_heading = "heading" in style_name or "title" in style_name
            hdoc.add_paragraph(txt, is_heading=is_heading, heading_level=1 if is_heading else 0)

        for tbl_data in wdoc.get_tables():
            if tbl_data:
                headers = tbl_data[0]
                rows = tbl_data[1:] if len(tbl_data) > 1 else []
                hdoc.add_table(headers, rows)

        hdoc.save(hwpx_path)
        return hwpx_path

    @staticmethod
    def docx_to_pdf(docx_path: str, pdf_path: str):
        """DOCX 문서를 PDF로 변환합니다."""
        wdoc = DOCXDocument(docx_path)
        paras = [p["text"].strip() for p in wdoc.get_paragraphs() if p["text"].strip()]
        title = paras[0] if paras else "Word 문서"
        body = paras[1:] if len(paras) > 1 else []
        tables_data = wdoc.get_tables()
        PDFDocument.create_blank(pdf_path, title=title, content_paras=body, tables=tables_data)
        return pdf_path

    @staticmethod
    def pdf_to_docx(pdf_path: str, docx_path: str):
        """PDF에서 텍스트를 추출하여 Word DOCX로 구조화합니다."""
        pdoc = PDFDocument(pdf_path)
        wdoc = DOCXDocument()
        
        wdoc.add_heading("PDF 추출 문서", level=0)
        for i in range(pdoc.get_page_count()):
            ptext = pdoc.get_page_text(i).strip()
            if ptext:
                wdoc.add_heading(f"제 {i + 1} 쪽", level=2)
                for line in ptext.split("\n"):
                    if line.strip():
                        wdoc.add_paragraph(line.strip())
        
        wdoc.save(docx_path)
        pdoc.close()
        return docx_path

    @staticmethod
    def pdf_to_hwpx(pdf_path: str, hwpx_path: str):
        """PDF에서 텍스트를 추출하여 HWPX로 구조화합니다."""
        pdoc = PDFDocument(pdf_path)
        hdoc = HWPXDocument.create_blank(hwpx_path, title="PDF 추출 한글 문서")
        
        for i in range(pdoc.get_page_count()):
            ptext = pdoc.get_page_text(i).strip()
            if ptext:
                hdoc.add_paragraph(f"■ [제 {i + 1} 쪽]", is_heading=True, heading_level=2)
                for line in ptext.split("\n"):
                    if line.strip():
                        hdoc.add_paragraph(line.strip())

        hdoc.save(hwpx_path)
        pdoc.close()
        return hwpx_path

    @staticmethod
    def _split_paragraphs_into_slides(paras: List[str], fallback_title: str) -> tuple:
        """문단 리스트를 (덱 제목, [{'title': ..., 'content': ...}]) 슬라이드 섹션으로 지능형 분할합니다."""
        clean = [p.strip() for p in paras if p and p.strip()]
        if not clean:
            return fallback_title, [{"title": "개요", "content": "문서 내용이 비어 있습니다."}]

        deck_title = clean[0][:60]
        body = clean[1:] if len(clean) > 1 else clean
        sections = []
        cur_title = "핵심 요약"
        cur_lines: List[str] = []

        import re
        heading_re = re.compile(r"^(?:제\s*\d+\s*[장조절부]|\d+\.\s+|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|[■●◆▶]|#+\s+)")
        for line in body:
            if heading_re.match(line) and len(line) <= 70:
                if cur_lines:
                    sections.append({"title": cur_title, "content": "\n".join(cur_lines)})
                cur_title = line.lstrip("# ").strip()
                cur_lines = []
            else:
                cur_lines.append(f"• {line}")
                if len(cur_lines) >= 5:
                    sections.append({"title": cur_title, "content": "\n".join(cur_lines)})
                    cur_title = f"{cur_title} (계속)"
                    cur_lines = []
        if cur_lines:
            sections.append({"title": cur_title, "content": "\n".join(cur_lines)})
        if not sections:
            sections.append({"title": "주요 내용", "content": "\n".join(f"• {l}" for l in body[:6])})
        return deck_title, sections

    @staticmethod
    def hwpx_to_pptx(hwpx_path: str, pptx_path: str) -> str:
        """한컴 HWPX 문서를 16:9 발표용 PowerPoint 프레젠테이션(.pptx)으로 자동 변환합니다."""
        hdoc = HWPXDocument(hwpx_path)
        paras = [p.text for p in hdoc.paragraphs if p.text.strip()]
        deck_title, sections = DocumentConverter._split_paragraphs_into_slides(
            paras, os.path.splitext(os.path.basename(hwpx_path))[0]
        )
        # 표가 있으면 마지막 슬라이드에 요약 추가
        for t_idx, tbl in enumerate(hdoc.tables[:3]):
            if tbl.rows:
                summary_lines = [" | ".join(r) for r in tbl.rows[:6]]
                sections.append({"title": f"참고 데이터 표 {t_idx + 1}", "content": "\n".join(summary_lines)})
        PPTXDocument.create_deck_from_sections(pptx_path, deck_title, sections)
        return pptx_path

    @staticmethod
    def docx_to_pptx(docx_path: str, pptx_path: str) -> str:
        """MS Word(.docx) 문서를 16:9 발표용 PowerPoint(.pptx)으로 자동 변환합니다."""
        wdoc = DOCXDocument(docx_path)
        paras = [p["text"] for p in wdoc.get_paragraphs() if p["text"].strip()]
        deck_title, sections = DocumentConverter._split_paragraphs_into_slides(
            paras, os.path.splitext(os.path.basename(docx_path))[0]
        )
        for t_idx, tbl in enumerate(wdoc.get_tables()[:3]):
            if tbl:
                summary_lines = [" | ".join(r) for r in tbl[:6]]
                sections.append({"title": f"참고 데이터 표 {t_idx + 1}", "content": "\n".join(summary_lines)})
        PPTXDocument.create_deck_from_sections(pptx_path, deck_title, sections)
        return pptx_path

    @staticmethod
    def xlsx_to_hwpx_report(xlsx_path: str, hwpx_path: str) -> str:
        """MS Excel 시트 데이터와 자동 분석 차트를 포함한 한컴 HWPX 보고서를 원클릭 생성합니다."""
        xdoc = XLSXDocument(xlsx_path)
        sheet_names = xdoc.get_sheet_names()
        title = f"{os.path.splitext(os.path.basename(xlsx_path))[0]} 데이터 분석 보고서"
        hdoc = HWPXDocument.create_blank(hwpx_path, title=title)

        for sname in sheet_names[:3]:
            raw = xdoc.get_sheet_data(sname)
            if not raw:
                continue
            hdoc.add_paragraph(f"1. 시트 [{sname}] 주요 데이터 현황", is_heading=True, heading_level=2)
            str_rows = [[str(c) if c is not None else "" for c in r] for r in raw if any(v is not None for v in r)]
            if str_rows:
                headers = str_rows[0]
                body_rows = str_rows[1:25]
                hdoc.add_table(headers, body_rows)

                # 숫자 열 자동 감지 후 차트 생성 및 HWPX BinData 임베딩
                try:
                    try:
                        from core.chart_generator import ChartGenerator
                        from core.formula_engine import ExcelFormulaEngine
                    except ImportError:
                        from app.core.chart_generator import ChartGenerator
                        from app.core.formula_engine import ExcelFormulaEngine

                    def _getter(r, c):
                        return raw[r][c] if 0 <= r < len(raw) and 0 <= c < len(raw[r]) else None
                    f_eng = ExcelFormulaEngine(_getter)

                    cats, vals = [], []
                    for r_i in range(1, min(len(raw), 15)):
                        cat = str(raw[r_i][1] or raw[r_i][0] or f"항목{r_i}") if len(raw[r_i]) > 1 else f"항목{r_i}"
                        for c_i in range(len(raw[r_i]) - 1, -1, -1):
                            ev = f_eng.evaluate_cell(r_i, c_i)
                            try:
                                fv = float(str(ev).replace(",", ""))
                                cats.append(cat)
                                vals.append(fv)
                                break
                            except ValueError:
                                continue
                    if len(cats) >= 2:
                        chart_path = ChartGenerator.render_chart(
                            chart_type="bar",
                            title=f"{sname} 주요 지표 시각화",
                            categories=cats,
                            values=vals,
                        )
                        item_id = hdoc.embed_image(chart_path)
                        if item_id:
                            sec_root = list(hdoc.section_trees.values())[0].getroot()
                            import xml.etree.ElementTree as ET
                            from core.hwpx_engine import NS
                            p_el = ET.SubElement(sec_root, f'{{{NS["hp"]}}}p')
                            p_el.attrib['id'] = str(len(hdoc.paragraphs) + 1)
                            p_el.attrib['paraPrIDRef'] = '20'
                            run_el = ET.SubElement(p_el, f'{{{NS["hp"]}}}run')
                            run_el.attrib['charPrIDRef'] = '0'
                            run_el.append(hdoc._build_pic_element(item_id, 540, 340))
                except Exception:
                    pass

        hdoc.save(hwpx_path)
        return hwpx_path
