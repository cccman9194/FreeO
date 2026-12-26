# -*- coding: utf-8 -*-
"""
hwpx_engine.py - 한컴 HWPX (KS X 6101 OWPML) 무손실 읽기, 편집, 이미지/차트 임베딩, 서식 보존 및 저장 엔진
- BinData 이미지/차트 완전 양방향(Round-Trip) 저장 및 복원 (content.hpf manifest + <hp:pic>)
- 문단 정렬, 글자 굵게/기울임/밑줄/크기/색상(header.xml charPr/paraPr) 동적 보존
- 삭제된 문단 및 표 구조 동기화 + 한컴 호환 표 속성(<hp:sz>, <hp:cellAddr>, <hp:cellSpan>, <hp:cellSz>)
- 다크모드/라이트모드 렌더링 분리 (원본 문서 색상 훼손 원천 차단)
"""

from __future__ import annotations

import hashlib
import html
import os
import re
import shutil
import tempfile
import uuid
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import List, Dict, Optional, Tuple, Any

# HWPX OWPML 표준 네임스페이스 정의
NS = {
    'hs': 'http://www.hancom.co.kr/hwpml/2011/section',
    'hp': 'http://www.hancom.co.kr/hwpml/2011/paragraph',
    'hp10': 'http://www.hancom.co.kr/hwpml/2016/paragraph',
    'hh': 'http://www.hancom.co.kr/hwpml/2011/head',
    'hc': 'http://www.hancom.co.kr/hwpml/2011/core',
    'ha': 'http://www.hancom.co.kr/hwpml/2011/app',
    'hpf': 'http://www.hancom.co.kr/schema/2011/hpf',
    'opf': 'http://www.idpf.org/2007/opf/',
    'ocf': 'urn:oasis:names:tc:opendocument:xmlns:container',
    'hv': 'http://www.hancom.co.kr/hwpml/2011/version',
}

for prefix, uri in NS.items():
    ET.register_namespace(prefix, uri)


def get_media_cache_dir() -> str:
    """HWPX BinData 이미지를 임시 렌더링용으로 풀어둘 동적 캐시 폴더 (다중 PC 안전)."""
    local_app = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    cache_dir = os.path.join(local_app, "FreeOffice", "media_cache")
    try:
        os.makedirs(cache_dir, exist_ok=True)
    except Exception:
        cache_dir = tempfile.gettempdir()
    return cache_dir


def adapt_color_for_dark_mode(color: str, is_bold: bool = False, is_heading: bool = False) -> str:
    """다크모드 화면 표시 전용 고대비 색상 변환 (원본 XML 저장 색상은 별도 유지)."""
    if not color or color.lower() in ('none', '#000000', 'black', '#111827', '#0f172a', '#1e1b4b'):
        if is_heading:
            return '#60A5FA'
        return '#FFFFFF' if is_bold else '#F8FAFC'
    c_lower = color.lower()
    if c_lower in ('#5f5c86', '#475569', '#64748b', '#5b5b6e', '#71717a'):
        return '#E2E8F0'
    if c_lower in ('#4338ca', '#312a9e', '#3730a3', '#1e1b4b'):
        return '#93C5FD'
    return color


def normalize_color_for_storage(color_hex: str) -> str:
    """다크모드 렌더링용 보정 색상을 인쇄/저장에 적합한 원본 색상(#000000 등)으로 정규화합니다."""
    if not color_hex:
        return "#000000"
    u = color_hex.strip().upper()
    if u in ("#FFFFFF", "#F8FAFC", "#E2E8F0", "#CBD5E1"):
        return "#000000"
    return u


@dataclass
class HWPXParagraph:
    index: int
    text: str
    element: ET.Element
    para_id: str = "0"
    is_heading: bool = False
    heading_level: int = 0


@dataclass
class HWPXTable:
    index: int
    element: ET.Element
    rows: List[List[str]] = field(default_factory=list)
    num_rows: int = 0
    num_cols: int = 0


class HWPXDocument:
    def __init__(self, filepath: Optional[str] = None):
        self.filepath = filepath
        self.archive_files: Dict[str, bytes] = {}
        self.section_trees: Dict[str, ET.ElementTree] = {}
        self.header_tree: Optional[ET.ElementTree] = None
        self.paragraphs: List[HWPXParagraph] = []
        self.tables: List[HWPXTable] = []
        self.images: List[str] = []  # archive 내 BinData 경로 목록
        self._extracted_media: Dict[str, str] = {}  # binaryItemIDRef -> 로컬 캐시 파일 경로
        self.page_paper_name: str = "A4"
        self.page_is_landscape: bool = False
        self.page_margins = None
        self.is_loaded = False

        if filepath and os.path.exists(filepath):
            self.load(filepath)

    def load(self, filepath: str):
        """HWPX 파일을 로드하여 XML 구조와 BinData 미디어를 파싱합니다."""
        self.filepath = filepath
        self.archive_files.clear()
        self.section_trees.clear()
        self.paragraphs.clear()
        self.tables.clear()
        self.images.clear()
        self._extracted_media.clear()

        with zipfile.ZipFile(filepath, 'r') as z:
            for info in z.infolist():
                self.archive_files[info.filename] = z.read(info.filename)

        # BinData 이미지 추출 및 캐시 매핑
        self._extract_bindata_media()

        # Header XML 파싱
        if 'Contents/header.xml' in self.archive_files:
            self.header_tree = ET.ElementTree(
                ET.fromstring(self.archive_files['Contents/header.xml'])
            )

        # Section XML들 파싱
        sec_names = sorted(
            [k for k in self.archive_files.keys() if k.startswith('Contents/section') and k.endswith('.xml')]
        )
        if not sec_names and 'Contents/section0.xml' in self.archive_files:
            sec_names = ['Contents/section0.xml']

        for sec_name in sec_names:
            root = ET.fromstring(self.archive_files[sec_name])
            tree = ET.ElementTree(root)
            self.section_trees[sec_name] = tree

        self._parse_structure()
        self._parse_page_setup()
        self.is_loaded = True

    def _parse_page_setup(self):
        """section0.xml의 <hp:secPr><hp:pagePr>에서 용지 규격, 방향, 여백(HWPUNIT -> mm)을 복원합니다."""
        try:
            try:
                from core.hwp_spec import PageMargins, hwpunit_to_mm, match_paper_name, get_standard_margins
            except ImportError:
                from app.core.hwp_spec import PageMargins, hwpunit_to_mm, match_paper_name, get_standard_margins

            self.page_paper_name = "A4"
            self.page_is_landscape = False
            self.page_margins = get_standard_margins("public_default")

            if not self.section_trees:
                return
            sec_root = list(self.section_trees.values())[0].getroot()
            page_pr = sec_root.find(f'.//{{{NS["hp"]}}}pagePr')
            if page_pr is None:
                return

            w_hu = int(page_pr.attrib.get('width', '59528'))
            h_hu = int(page_pr.attrib.get('height', '84186'))
            landscape_attr = page_pr.attrib.get('landscape', 'WIDELY').upper()
            w_mm = hwpunit_to_mm(w_hu)
            h_mm = hwpunit_to_mm(h_hu)
            paper_name, is_land = match_paper_name(w_mm, h_mm)
            if landscape_attr in ('NARROWLY', 'LANDSCAPE'):
                is_land = True
            self.page_paper_name = paper_name
            self.page_is_landscape = is_land

            m_el = page_pr.find(f'{{{NS["hp"]}}}margin')
            if m_el is not None:
                self.page_margins = PageMargins(
                    name="문서 설정",
                    top_mm=hwpunit_to_mm(int(m_el.attrib.get('top', '5669'))),
                    bottom_mm=hwpunit_to_mm(int(m_el.attrib.get('bottom', '4252'))),
                    left_mm=hwpunit_to_mm(int(m_el.attrib.get('left', '8504'))),
                    right_mm=hwpunit_to_mm(int(m_el.attrib.get('right', '8504'))),
                    header_mm=hwpunit_to_mm(int(m_el.attrib.get('header', '4252'))),
                    footer_mm=hwpunit_to_mm(int(m_el.attrib.get('footer', '4252'))),
                    gutter_mm=hwpunit_to_mm(int(m_el.attrib.get('gutter', '0'))),
                )
        except Exception:
            pass

    def get_page_setup(self):
        try:
            from core.hwp_spec import get_standard_margins
        except ImportError:
            from app.core.hwp_spec import get_standard_margins
        m = self.page_margins.clone() if self.page_margins is not None else get_standard_margins("public_default")
        return self.page_paper_name, self.page_is_landscape, m

    def set_page_setup(self, paper_name: str, is_landscape: bool, margins) -> None:
        self.page_paper_name = paper_name
        self.page_is_landscape = bool(is_landscape)
        self.page_margins = margins.clone() if hasattr(margins, "clone") else margins
        self._apply_page_setup_to_section()

    def _build_sec_pr_element(self) -> ET.Element:
        try:
            from core.hwp_spec import get_paper_dimensions_mm, mm_to_hwpunit, get_standard_margins
        except ImportError:
            from app.core.hwp_spec import get_paper_dimensions_mm, mm_to_hwpunit, get_standard_margins
        m = self.page_margins or get_standard_margins("public_default")
        w_mm, h_mm = get_paper_dimensions_mm(self.page_paper_name, self.page_is_landscape)
        sec_pr = ET.Element(f'{{{NS["hp"]}}}secPr')
        sec_pr.attrib['id'] = ''
        sec_pr.attrib['textDirection'] = 'HORIZONTAL'
        page_pr = ET.SubElement(sec_pr, f'{{{NS["hp"]}}}pagePr')
        page_pr.attrib['landscape'] = 'NARROWLY' if self.page_is_landscape else 'WIDELY'
        page_pr.attrib['width'] = str(mm_to_hwpunit(w_mm))
        page_pr.attrib['height'] = str(mm_to_hwpunit(h_mm))
        page_pr.attrib['gutterType'] = 'LEFT_ONLY'
        m_el = ET.SubElement(page_pr, f'{{{NS["hp"]}}}margin')
        m_el.attrib['header'] = str(mm_to_hwpunit(m.header_mm))
        m_el.attrib['footer'] = str(mm_to_hwpunit(m.footer_mm))
        m_el.attrib['gutter'] = str(mm_to_hwpunit(m.gutter_mm))
        m_el.attrib['left'] = str(mm_to_hwpunit(m.left_mm))
        m_el.attrib['right'] = str(mm_to_hwpunit(m.right_mm))
        m_el.attrib['top'] = str(mm_to_hwpunit(m.top_mm))
        m_el.attrib['bottom'] = str(mm_to_hwpunit(m.bottom_mm))
        return sec_pr

    def _apply_page_setup_to_section(self):
        """현재 self.page_* 설정을 section0.xml의 첫 번째 secPr/pagePr에 기록합니다."""
        if not self.section_trees:
            return
        try:
            from core.hwp_spec import get_paper_dimensions_mm, mm_to_hwpunit, get_standard_margins
        except ImportError:
            from app.core.hwp_spec import get_paper_dimensions_mm, mm_to_hwpunit, get_standard_margins
        m = self.page_margins or get_standard_margins("public_default")
        w_mm, h_mm = get_paper_dimensions_mm(self.page_paper_name, self.page_is_landscape)

        sec_root = list(self.section_trees.values())[0].getroot()
        sec_pr = sec_root.find(f'.//{{{NS["hp"]}}}secPr')
        if sec_pr is None:
            first_p = sec_root.find(f'{{{NS["hp"]}}}p')
            if first_p is not None:
                first_run = first_p.find(f'{{{NS["hp"]}}}run')
                if first_run is None:
                    first_run = ET.SubElement(first_p, f'{{{NS["hp"]}}}run')
                    first_run.attrib['charPrIDRef'] = '0'
                first_run.insert(0, self._build_sec_pr_element())
            return

        page_pr = sec_pr.find(f'{{{NS["hp"]}}}pagePr')
        if page_pr is None:
            page_pr = ET.SubElement(sec_pr, f'{{{NS["hp"]}}}pagePr')
        page_pr.attrib['landscape'] = 'NARROWLY' if self.page_is_landscape else 'WIDELY'
        page_pr.attrib['width'] = str(mm_to_hwpunit(w_mm))
        page_pr.attrib['height'] = str(mm_to_hwpunit(h_mm))
        m_el = page_pr.find(f'{{{NS["hp"]}}}margin')
        if m_el is None:
            m_el = ET.SubElement(page_pr, f'{{{NS["hp"]}}}margin')
        m_el.attrib['header'] = str(mm_to_hwpunit(m.header_mm))
        m_el.attrib['footer'] = str(mm_to_hwpunit(m.footer_mm))
        m_el.attrib['gutter'] = str(mm_to_hwpunit(m.gutter_mm))
        m_el.attrib['left'] = str(mm_to_hwpunit(m.left_mm))
        m_el.attrib['right'] = str(mm_to_hwpunit(m.right_mm))
        m_el.attrib['top'] = str(mm_to_hwpunit(m.top_mm))
        m_el.attrib['bottom'] = str(mm_to_hwpunit(m.bottom_mm))

    def _extract_bindata_media(self):
        """ZIP 아카이브의 BinData/* 이미지를 로컬 캐시 폴더에 복원하여 ID별로 매핑합니다."""
        cache_dir = get_media_cache_dir()
        for fname, fbytes in self.archive_files.items():
            norm = fname.replace("\\", "/")
            if norm.lower().startswith("bindata/") and fbytes:
                self.images.append(norm)
                base = os.path.basename(norm)
                item_id = os.path.splitext(base)[0]
                ext = os.path.splitext(base)[1] or ".png"
                digest = hashlib.sha1(fbytes).hexdigest()[:12]
                out_path = os.path.join(cache_dir, f"hwpx_{item_id}_{digest}{ext}")
                if not os.path.exists(out_path):
                    try:
                        with open(out_path, "wb") as mf:
                            mf.write(fbytes)
                    except Exception:
                        continue
                self._extracted_media[item_id] = out_path
                self._extracted_media[norm] = out_path
                self._extracted_media[base] = out_path

    def _parse_structure(self):
        """섹션 트리에서 문단(Paragraph)과 표(Table) 구조를 추출합니다."""
        self.paragraphs.clear()
        self.tables.clear()

        p_idx = 0
        tbl_idx = 0

        for sec_name, tree in self.section_trees.items():
            root = tree.getroot()
            section_paragraphs = [el for el in root if el.tag == f'{{{NS["hp"]}}}p' or el.tag.endswith('}p')]
            for p in section_paragraphs:
                texts = []
                for t in p.findall(f'.//{{{NS["hp"]}}}t'):
                    if t.text:
                        texts.append(t.text)
                full_text = "".join(texts)
                para_id = p.attrib.get('id', str(p_idx))

                is_heading = False
                heading_level = 0
                stripped = full_text.strip()
                if stripped.startswith(('1.', '2.', '3.', '4.', '5.', '제1조', '제2조', '[', '■', '●', '◆')):
                    is_heading = True
                    heading_level = 2
                elif 0 < len(stripped) < 30 and p_idx < 4:
                    is_heading = True
                    heading_level = 1

                self.paragraphs.append(HWPXParagraph(
                    index=p_idx,
                    text=full_text,
                    element=p,
                    para_id=para_id,
                    is_heading=is_heading,
                    heading_level=heading_level,
                ))
                p_idx += 1

            for tbl in root.findall(f'.//{{{NS["hp"]}}}tbl'):
                tbl_rows: List[List[str]] = []
                for tr in tbl.findall(f'.//{{{NS["hp"]}}}tr'):
                    row_cells = []
                    for tc in tr.findall(f'.//{{{NS["hp"]}}}tc'):
                        cell_texts = []
                        for t in tc.findall(f'.//{{{NS["hp"]}}}t'):
                            if t.text:
                                cell_texts.append(t.text)
                        row_cells.append(" ".join(cell_texts).strip())
                    tbl_rows.append(row_cells)

                n_rows = len(tbl_rows)
                n_cols = max([len(r) for r in tbl_rows]) if tbl_rows else 0
                self.tables.append(HWPXTable(
                    index=tbl_idx,
                    element=tbl,
                    rows=tbl_rows,
                    num_rows=n_rows,
                    num_cols=n_cols,
                ))
                tbl_idx += 1

    def to_html(self, dark_mode: bool = True) -> str:
        """HWPX의 문단 서식, 글꼴, 색상, 크기, 표, 그리고 임베드된 BinData 이미지를 반영한 위지윅 HTML을 생성합니다."""
        if not self.is_loaded or not self.section_trees:
            return "<p>내용이 없습니다.</p>"

        font_map: Dict[str, str] = {}
        char_map: Dict[str, Dict[str, Any]] = {}
        para_map: Dict[str, Dict[str, str]] = {}

        if self.header_tree:
            hroot = self.header_tree.getroot()
            for ff in hroot.findall(f'.//{{{NS["hh"]}}}fontface'):
                for f in ff.findall(f'{{{NS["hh"]}}}font'):
                    font_map[f.attrib.get('id', '0')] = f.attrib.get('face', '맑은 고딕')

            for cp in hroot.findall(f'.//{{{NS["hh"]}}}charProperties/{{{NS["hh"]}}}charPr'):
                cid = cp.attrib.get('id', '0')
                height = int(cp.attrib.get('height', '1000')) / 100.0
                raw_color = cp.attrib.get('textColor', '#000000')
                if raw_color == 'none':
                    raw_color = '#000000'
                bold = cp.find(f'{{{NS["hh"]}}}bold') is not None
                italic = cp.find(f'{{{NS["hh"]}}}italic') is not None
                ul_el = cp.find(f'{{{NS["hh"]}}}underline')
                underline = ul_el is not None and ul_el.attrib.get('type', 'BOTTOM') != 'NONE'

                font_ref = cp.find(f'{{{NS["hh"]}}}fontRef')
                font_name = '맑은 고딕'
                if font_ref is not None:
                    fid = font_ref.attrib.get('hangul', '0')
                    font_name = font_map.get(fid, '맑은 고딕')

                display_color = (
                    adapt_color_for_dark_mode(raw_color, is_bold=bold, is_heading=(height >= 14))
                    if dark_mode else raw_color
                )
                char_map[cid] = {
                    'font': font_name,
                    'size': height,
                    'color': display_color,
                    'orig_color': raw_color,
                    'bold': bold,
                    'italic': italic,
                    'underline': underline,
                }

            for pp in hroot.findall(f'.//{{{NS["hh"]}}}paraProperties/{{{NS["hh"]}}}paraPr'):
                pid = pp.attrib.get('id', '0')
                align = 'left'
                al_el = pp.find(f'{{{NS["hh"]}}}align')
                h_align = al_el.attrib.get('horizontal', '') if al_el is not None else pp.attrib.get('align', 'LEFT')
                h_align = h_align.upper()
                if h_align == 'CENTER':
                    align = 'center'
                elif h_align == 'RIGHT':
                    align = 'right'
                elif h_align == 'JUSTIFY':
                    align = 'justify'
                para_map[pid] = {'align': align}

        tbl_border = "#475569" if dark_mode else "#CBD5E1"
        tbl_bg = "#1E293B" if dark_mode else "#FFFFFF"
        tbl_hdr_bg = "#334155" if dark_mode else "#F1F5F9"
        default_text_color = "#F8FAFC" if dark_mode else "#0F172A"

        html_blocks: List[str] = []
        for sec_name, tree in self.section_trees.items():
            root = tree.getroot()
            section_paragraphs = [el for el in root if el.tag == f'{{{NS["hp"]}}}p' or el.tag.endswith('}p')]
            for p in section_paragraphs:
                # 1) 표 렌더링
                tbl = p.find(f'.//{{{NS["hp"]}}}tbl')
                if tbl is not None:
                    tbl_html = [
                        f'<table border="1" cellpadding="6" cellspacing="0" '
                        f'style="border-collapse: collapse; width: 100%; margin: 12px 0; '
                        f'border: 1px solid {tbl_border}; background-color: {tbl_bg};">'
                    ]
                    for r_idx, tr in enumerate(tbl.findall(f'.//{{{NS["hp"]}}}tr')):
                        tbl_html.append('<tr>')
                        for c_idx, tc in enumerate(tr.findall(f'.//{{{NS["hp"]}}}tc')):
                            cell_runs = []
                            for c_p in tc.findall(f'.//{{{NS["hp"]}}}p'):
                                for run in c_p.findall(f'.//{{{NS["hp"]}}}run'):
                                    c_cid = run.attrib.get('charPrIDRef', '0')
                                    c_st = char_map.get(c_cid, {
                                        'font': '맑은 고딕', 'size': 10, 'color': default_text_color,
                                        'bold': False, 'italic': False, 'underline': False,
                                    })
                                    for t in run.findall(f'.//{{{NS["hp"]}}}t'):
                                        if t.text:
                                            txt = html.escape(t.text)
                                            if c_st['bold']:
                                                txt = f"<b>{txt}</b>"
                                            if c_st['italic']:
                                                txt = f"<i>{txt}</i>"
                                            if c_st['underline']:
                                                txt = f"<u>{txt}</u>"
                                            cell_runs.append(
                                                f"<span style=\"font-family: '{c_st['font']}'; "
                                                f"font-size: {c_st['size']}pt; color: {c_st['color']};\">{txt}</span>"
                                            )
                            bg_style = f"background-color: {tbl_hdr_bg};" if r_idx == 0 else f"background-color: {tbl_bg};"
                            cell_content = " ".join(cell_runs) if cell_runs else "&nbsp;"
                            tbl_html.append(
                                f'<td style="border: 1px solid {tbl_border}; padding: 6px 10px; {bg_style}">{cell_content}</td>'
                            )
                        tbl_html.append('</tr>')
                    tbl_html.append('</table>')
                    html_blocks.append("".join(tbl_html))
                    continue

                # 2) 임베드 그림(<hp:pic>) 복원 렌더링
                pic_els = p.findall(f'.//{{{NS["hp"]}}}pic')
                if pic_els:
                    for pic in pic_els:
                        img_el = pic.find(f'.//{{{NS["hc"]}}}img')
                        bin_ref = ""
                        if img_el is not None:
                            bin_ref = img_el.attrib.get("binaryItemIDRef", "")
                        if not bin_ref:
                            bin_ref = pic.attrib.get("binaryItemIDRef", "")
                        local_img = self._extracted_media.get(bin_ref)
                        if local_img and os.path.exists(local_img):
                            norm_img = local_img.replace("\\", "/")
                            w_px = pic.attrib.get("displayWidth", "540")
                            html_blocks.append(
                                f'<p align="center" style="margin: 12px 0;">'
                                f'<img src="{norm_img}" width="{w_px}" style="max-width: 100%; height: auto;"/>'
                                f'</p>'
                            )

                # 3) 일반 텍스트 문단 렌더링
                para_pr_id = p.attrib.get('paraPrIDRef', '21')
                p_style = para_map.get(para_pr_id, {'align': 'left'})
                align = p_style['align']

                runs_html = []
                for run in p.findall(f'.//{{{NS["hp"]}}}run'):
                    char_pr_id = run.attrib.get('charPrIDRef', '0')
                    c_style = char_map.get(char_pr_id, {
                        'font': '맑은 고딕', 'size': 10.5, 'color': default_text_color,
                        'bold': False, 'italic': False, 'underline': False,
                    })
                    for t in run.findall(f'.//{{{NS["hp"]}}}t'):
                        if t.text:
                            txt = html.escape(t.text)
                            if c_style['bold']:
                                txt = f"<b>{txt}</b>"
                            if c_style['italic']:
                                txt = f"<i>{txt}</i>"
                            if c_style['underline']:
                                txt = f"<u>{txt}</u>"
                            span = (
                                f"<span style=\"font-family: '{c_style['font']}'; "
                                f"font-size: {c_style['size']}pt; color: {c_style['color']};\">{txt}</span>"
                            )
                            runs_html.append(span)

                pb_style = "page-break-before: always; " if p.attrib.get('pageBreak') == '1' else ""
                if runs_html:
                    html_blocks.append(
                        f'<p style="{pb_style}text-align: {align}; line-height: 1.6; margin: 6px 0;">{"".join(runs_html)}</p>'
                    )
                elif not pic_els:
                    html_blocks.append(f'<p style="{pb_style}line-height: 1.6; margin: 4px 0;"><br/></p>')

        return "\n".join(html_blocks)

    def get_full_text(self) -> str:
        lines = [p.text for p in self.paragraphs if p.text.strip()]
        return "\n".join(lines)

    # =====================================================================
    # Header XML 동적 charPr / paraPr / content.hpf BinData 등록 헬퍼
    # =====================================================================

    def _ensure_header_tree(self) -> ET.Element:
        if self.header_tree is None:
            header_xml = (
                b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                b'<hh:head xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
                b'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
                b'xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" '
                b'xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" version="1.5" secCnt="1">\n'
                b'  <hh:refList>\n'
                b'    <hh:fontfaces itemCnt="1"><hh:fontface lang="HANGUL" fontCnt="1">'
                b'<hh:font id="0" face="\xeb\xa7\x91\xec\x9d\x80 \xea\xb3\xa0\xeb\x94\x95" type="TTF" isEmbedded="0"/>'
                b'</hh:fontface></hh:fontfaces>\n'
                b'    <hh:charProperties itemCnt="1"><hh:charPr id="0" height="1000" textColor="#000000"/></hh:charProperties>\n'
                b'    <hh:paraProperties itemCnt="4">'
                b'<hh:paraPr id="19"><hh:align horizontal="LEFT"/></hh:paraPr>'
                b'<hh:paraPr id="20"><hh:align horizontal="CENTER"/></hh:paraPr>'
                b'<hh:paraPr id="21"><hh:align horizontal="JUSTIFY"/></hh:paraPr>'
                b'<hh:paraPr id="22"><hh:align horizontal="RIGHT"/></hh:paraPr>'
                b'</hh:paraProperties>\n'
                b'  </hh:refList>\n</hh:head>'
            )
            self.header_tree = ET.ElementTree(ET.fromstring(header_xml))
            self.archive_files['Contents/header.xml'] = header_xml
        return self.header_tree.getroot()

    def _get_or_create_para_pr_id(self, align_key: str) -> str:
        """정렬(LEFT/CENTER/RIGHT/JUSTIFY)에 해당하는 paraPr ID를 header.xml에서 조회하거나 생성합니다."""
        hroot = self._ensure_header_tree()
        align_upper = align_key.upper()
        ref_list = hroot.find(f'{{{NS["hh"]}}}refList')
        if ref_list is None:
            ref_list = ET.SubElement(hroot, f'{{{NS["hh"]}}}refList')
        para_props = ref_list.find(f'{{{NS["hh"]}}}paraProperties')
        if para_props is None:
            para_props = ET.SubElement(ref_list, f'{{{NS["hh"]}}}paraProperties')

        max_id = 25
        for pp in para_props.findall(f'{{{NS["hh"]}}}paraPr'):
            pid_str = pp.attrib.get('id', '0')
            if pid_str.isdigit():
                max_id = max(max_id, int(pid_str))
            al = pp.find(f'{{{NS["hh"]}}}align')
            h_al = (al.attrib.get('horizontal', '') if al is not None else pp.attrib.get('align', '')).upper()
            if h_al == align_upper:
                return pid_str

        new_id = str(max_id + 1)
        new_pp = ET.SubElement(para_props, f'{{{NS["hh"]}}}paraPr')
        new_pp.attrib['id'] = new_id
        al_el = ET.SubElement(new_pp, f'{{{NS["hh"]}}}align')
        al_el.attrib['horizontal'] = align_upper
        al_el.attrib['vertical'] = 'BASELINE'
        para_props.attrib['itemCnt'] = str(len(para_props.findall(f'{{{NS["hh"]}}}paraPr')))
        return new_id

    def _get_or_create_char_pr_id(
        self,
        size_pt: float = 10.5,
        bold: bool = False,
        italic: bool = False,
        underline: bool = False,
        color_hex: str = "#000000",
    ) -> str:
        """글자 서식 조합에 대응하는 charPr ID를 header.xml에서 조회하거나 신규 등록합니다."""
        hroot = self._ensure_header_tree()
        ref_list = hroot.find(f'{{{NS["hh"]}}}refList')
        if ref_list is None:
            ref_list = ET.SubElement(hroot, f'{{{NS["hh"]}}}refList')
        char_props = ref_list.find(f'{{{NS["hh"]}}}charProperties')
        if char_props is None:
            char_props = ET.SubElement(ref_list, f'{{{NS["hh"]}}}charProperties')

        target_height = str(int(round(max(6.0, min(72.0, size_pt)) * 100)))
        target_color = normalize_color_for_storage(color_hex)

        max_id = 0
        for cp in char_props.findall(f'{{{NS["hh"]}}}charPr'):
            cid_str = cp.attrib.get('id', '0')
            if cid_str.isdigit():
                max_id = max(max_id, int(cid_str))
            c_h = cp.attrib.get('height', '1000')
            c_col = normalize_color_for_storage(cp.attrib.get('textColor', '#000000'))
            c_b = cp.find(f'{{{NS["hh"]}}}bold') is not None
            c_i = cp.find(f'{{{NS["hh"]}}}italic') is not None
            ul = cp.find(f'{{{NS["hh"]}}}underline')
            c_u = ul is not None and ul.attrib.get('type', 'BOTTOM') != 'NONE'
            if (c_h == target_height and c_col == target_color and c_b == bold and c_i == italic and c_u == underline):
                return cid_str

        new_id = str(max_id + 1)
        cp = ET.SubElement(char_props, f'{{{NS["hh"]}}}charPr')
        cp.attrib['id'] = new_id
        cp.attrib['height'] = target_height
        cp.attrib['textColor'] = target_color
        cp.attrib['shadeColor'] = 'none'
        font_ref = ET.SubElement(cp, f'{{{NS["hh"]}}}fontRef')
        font_ref.attrib['hangul'] = '0'
        font_ref.attrib['latin'] = '0'
        if bold:
            ET.SubElement(cp, f'{{{NS["hh"]}}}bold')
        if italic:
            ET.SubElement(cp, f'{{{NS["hh"]}}}italic')
        if underline:
            u_el = ET.SubElement(cp, f'{{{NS["hh"]}}}underline')
            u_el.attrib['type'] = 'BOTTOM'
            u_el.attrib['shape'] = 'SOLID'
            u_el.attrib['color'] = target_color
        char_props.attrib['itemCnt'] = str(len(char_props.findall(f'{{{NS["hh"]}}}charPr')))
        return new_id

    def embed_image(self, image_path: str) -> Optional[str]:
        """로컬 이미지(차트/그림)를 BinData/에 저장하고 content.hpf manifest에 등록한 뒤 binaryItemIDRef를 반환합니다."""
        if not image_path:
            return None
        clean_path = image_path.replace("file:///", "").replace("file://", "")
        if not os.path.isfile(clean_path):
            return None

        with open(clean_path, "rb") as f:
            img_bytes = f.read()
        if not img_bytes:
            return None

        ext = os.path.splitext(clean_path)[1].lower() or ".png"
        media_map = {
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".gif": "image/gif",
            ".bmp": "image/bmp",
        }
        media_type = media_map.get(ext, "image/png")

        # 중복 이미지 재사용 (SHA1 해시 기반 ID)
        digest = hashlib.sha1(img_bytes).hexdigest()[:10]
        item_id = f"img_{digest}"
        archive_rel = f"BinData/{item_id}{ext}"

        self.archive_files[archive_rel] = img_bytes
        if archive_rel not in self.images:
            self.images.append(archive_rel)
        self._extracted_media[item_id] = clean_path
        self._extracted_media[archive_rel] = clean_path

        # Contents/content.hpf manifest에 항목 등록
        if 'Contents/content.hpf' in self.archive_files:
            try:
                hpf_root = ET.fromstring(self.archive_files['Contents/content.hpf'])
                manifest = None
                for el in hpf_root:
                    if el.tag.endswith('manifest'):
                        manifest = el
                        break
                if manifest is not None:
                    exists = any(it.attrib.get('id') == item_id for it in manifest)
                    if not exists:
                        tag_ns = manifest.tag.split('}')[0] + '}' if '}' in manifest.tag else ''
                        item_el = ET.SubElement(manifest, f'{tag_ns}item')
                        item_el.attrib['id'] = item_id
                        item_el.attrib['href'] = archive_rel
                        item_el.attrib['media-type'] = media_type
                        item_el.attrib['isEmbeded'] = '1'
                        self.archive_files['Contents/content.hpf'] = ET.tostring(
                            hpf_root, encoding='utf-8', xml_declaration=True
                        )
            except Exception:
                pass

        return item_id

    def _build_pic_element(self, item_id: str, width_px: int = 540, height_px: int = 340) -> ET.Element:
        """KS X 6101 호환 <hp:pic> XML 노드를 생성합니다."""
        w_hwp = int(width_px * 75)   # 1px ≈ 75 hwpunit (96dpi 기준)
        h_hwp = int(height_px * 75)
        pic = ET.Element(f'{{{NS["hp"]}}}pic')
        pic.attrib['id'] = str(uuid.uuid4().int % 100000000)
        pic.attrib['zOrder'] = '0'
        pic.attrib['numberingType'] = 'PICTURE'
        pic.attrib['textWrap'] = 'TOP_AND_BOTTOM'
        pic.attrib['displayWidth'] = str(width_px)

        sz = ET.SubElement(pic, f'{{{NS["hp"]}}}sz')
        sz.attrib['width'] = str(w_hwp)
        sz.attrib['widthRelTo'] = 'ABSOLUTE'
        sz.attrib['height'] = str(h_hwp)
        sz.attrib['heightRelTo'] = 'ABSOLUTE'

        pos = ET.SubElement(pic, f'{{{NS["hp"]}}}pos')
        pos.attrib['treatAsChar'] = '1'
        pos.attrib['flowWithText'] = '1'

        img = ET.SubElement(pic, f'{{{NS["hc"]}}}img')
        img.attrib['binaryItemIDRef'] = item_id
        img.attrib['bright'] = '0'
        img.attrib['contrast'] = '0'
        img.attrib['effect'] = 'REAL_PIC'
        return pic

    def _build_table_element(self, rows_data: List[List[str]], tbl_id: str) -> ET.Element:
        """한컴오피스 호환 속성(sz, cellAddr, cellSpan, cellSz)을 갖춘 <hp:tbl> 노드를 생성합니다."""
        num_rows = len(rows_data)
        num_cols = max((len(r) for r in rows_data), default=1)
        total_w = 42520  # A4 본문 폭 (~150mm in hwpunit)
        col_w = max(2000, total_w // max(1, num_cols))
        row_h = 2800

        tbl = ET.Element(f'{{{NS["hp"]}}}tbl')
        tbl.attrib['id'] = tbl_id
        tbl.attrib['rowCnt'] = str(num_rows)
        tbl.attrib['colCnt'] = str(num_cols)
        tbl.attrib['cellSpacing'] = '0'
        tbl.attrib['borderFillIDRef'] = '1'

        sz = ET.SubElement(tbl, f'{{{NS["hp"]}}}sz')
        sz.attrib['width'] = str(total_w)
        sz.attrib['widthRelTo'] = 'ABSOLUTE'
        sz.attrib['height'] = str(row_h * max(1, num_rows))
        sz.attrib['heightRelTo'] = 'ABSOLUTE'

        pos = ET.SubElement(tbl, f'{{{NS["hp"]}}}pos')
        pos.attrib['treatAsChar'] = '1'
        pos.attrib['flowWithText'] = '1'

        for r_idx, row_vals in enumerate(rows_data):
            tr = ET.SubElement(tbl, f'{{{NS["hp"]}}}tr')
            for c_idx in range(num_cols):
                val = str(row_vals[c_idx]) if c_idx < len(row_vals) else ""
                tc = ET.SubElement(tr, f'{{{NS["hp"]}}}tc')
                tc.attrib['borderFillIDRef'] = '1'

                c_addr = ET.SubElement(tc, f'{{{NS["hp"]}}}cellAddr')
                c_addr.attrib['colAddr'] = str(c_idx)
                c_addr.attrib['rowAddr'] = str(r_idx)

                c_span = ET.SubElement(tc, f'{{{NS["hp"]}}}cellSpan')
                c_span.attrib['colSpan'] = '1'
                c_span.attrib['rowSpan'] = '1'

                c_sz = ET.SubElement(tc, f'{{{NS["hp"]}}}cellSz')
                c_sz.attrib['width'] = str(col_w)
                c_sz.attrib['height'] = str(row_h)

                sub_list = ET.SubElement(tc, f'{{{NS["hp"]}}}subList')
                sub_list.attrib['id'] = f"sub_{r_idx}_{c_idx}"
                cell_p = ET.SubElement(sub_list, f'{{{NS["hp"]}}}p')
                cell_p.attrib['id'] = f"{r_idx}_{c_idx}"
                cell_p.attrib['paraPrIDRef'] = '20' if r_idx == 0 else '21'
                cell_run = ET.SubElement(cell_p, f'{{{NS["hp"]}}}run')
                cell_run.attrib['charPrIDRef'] = (
                    self._get_or_create_char_pr_id(size_pt=10.0, bold=True) if r_idx == 0 else '0'
                )
                cell_t = ET.SubElement(cell_run, f'{{{NS["hp"]}}}t')
                cell_t.text = val
        return tbl

    # =====================================================================
    # 문단/표 개별 조작 API (기존 인터페이스 100% 호환)
    # =====================================================================

    def set_paragraph_text(self, index: int, new_text: str):
        if 0 <= index < len(self.paragraphs):
            p = self.paragraphs[index]
            p.text = new_text
            t_elements = p.element.findall(f'.//{{{NS["hp"]}}}t')
            if t_elements:
                t_elements[0].text = new_text
                for extra_t in t_elements[1:]:
                    extra_t.text = ""
            else:
                run = p.element.find(f'.//{{{NS["hp"]}}}run')
                if run is None:
                    run = ET.SubElement(p.element, f'{{{NS["hp"]}}}run')
                    run.attrib['charPrIDRef'] = '0'
                t = ET.SubElement(run, f'{{{NS["hp"]}}}t')
                t.text = new_text

    def update_cell_text(self, table_idx: int, row_idx: int, col_idx: int, new_text: str):
        if not (0 <= table_idx < len(self.tables)):
            return False
        tbl = self.tables[table_idx]
        tr_list = tbl.element.findall(f'.//{{{NS["hp"]}}}tr')
        if not (0 <= row_idx < len(tr_list)):
            return False
        tc_list = tr_list[row_idx].findall(f'.//{{{NS["hp"]}}}tc')
        if not (0 <= col_idx < len(tc_list)):
            return False

        tc = tc_list[col_idx]
        t_elements = tc.findall(f'.//{{{NS["hp"]}}}t')
        if t_elements:
            t_elements[0].text = new_text
            for extra_t in t_elements[1:]:
                extra_t.text = ""
        else:
            p = tc.find(f'.//{{{NS["hp"]}}}p')
            if p is None:
                p = ET.SubElement(tc, f'{{{NS["hp"]}}}p')
            run = p.find(f'.//{{{NS["hp"]}}}run')
            if run is None:
                run = ET.SubElement(p, f'{{{NS["hp"]}}}run')
            t = ET.SubElement(run, f'{{{NS["hp"]}}}t')
            t.text = new_text

        if row_idx < len(tbl.rows) and col_idx < len(tbl.rows[row_idx]):
            tbl.rows[row_idx][col_idx] = new_text
        return True

    def insert_table_row(self, table_idx: int, row_idx: int) -> bool:
        if not (0 <= table_idx < len(self.tables)):
            return False
        tbl = self.tables[table_idx]
        tr_list = tbl.element.findall(f'.//{{{NS["hp"]}}}tr')
        target_idx = min(row_idx, len(tr_list)) if row_idx >= 0 else len(tr_list)

        new_tr = ET.Element(f'{{{NS["hp"]}}}tr')
        for c in range(tbl.num_cols):
            tc = ET.SubElement(new_tr, f'{{{NS["hp"]}}}tc')
            p = ET.SubElement(tc, f'{{{NS["hp"]}}}p')
            r = ET.SubElement(p, f'{{{NS["hp"]}}}run')
            r.attrib['charPrIDRef'] = '0'
            t = ET.SubElement(r, f'{{{NS["hp"]}}}t')
            t.text = ""

        if target_idx < len(tr_list):
            parent_idx = list(tbl.element).index(tr_list[target_idx])
            tbl.element.insert(parent_idx, new_tr)
        else:
            tbl.element.append(new_tr)

        tbl.rows.insert(target_idx, [""] * tbl.num_cols)
        tbl.num_rows += 1
        tbl.element.attrib['rowCnt'] = str(tbl.num_rows)
        return True

    def delete_table_row(self, table_idx: int, row_idx: int) -> bool:
        if not (0 <= table_idx < len(self.tables)):
            return False
        tbl = self.tables[table_idx]
        if tbl.num_rows <= 1:
            return False
        tr_list = tbl.element.findall(f'.//{{{NS["hp"]}}}tr')
        if not (0 <= row_idx < len(tr_list)):
            return False

        tbl.element.remove(tr_list[row_idx])
        if row_idx < len(tbl.rows):
            tbl.rows.pop(row_idx)
        tbl.num_rows -= 1
        tbl.element.attrib['rowCnt'] = str(tbl.num_rows)
        return True

    def insert_table_col(self, table_idx: int, col_idx: int) -> bool:
        if not (0 <= table_idx < len(self.tables)):
            return False
        tbl = self.tables[table_idx]
        tr_list = tbl.element.findall(f'.//{{{NS["hp"]}}}tr')
        target_c = min(col_idx, tbl.num_cols) if col_idx >= 0 else tbl.num_cols

        for tr in tr_list:
            tc_list = tr.findall(f'.//{{{NS["hp"]}}}tc')
            new_tc = ET.Element(f'{{{NS["hp"]}}}tc')
            p = ET.SubElement(new_tc, f'{{{NS["hp"]}}}p')
            r = ET.SubElement(p, f'{{{NS["hp"]}}}run')
            r.attrib['charPrIDRef'] = '0'
            t = ET.SubElement(r, f'{{{NS["hp"]}}}t')
            t.text = ""
            if target_c < len(tc_list):
                idx = list(tr).index(tc_list[target_c])
                tr.insert(idx, new_tc)
            else:
                tr.append(new_tc)

        for r_data in tbl.rows:
            r_data.insert(target_c, "")
        tbl.num_cols += 1
        tbl.element.attrib['colCnt'] = str(tbl.num_cols)
        return True

    def delete_table_col(self, table_idx: int, col_idx: int) -> bool:
        if not (0 <= table_idx < len(self.tables)):
            return False
        tbl = self.tables[table_idx]
        if tbl.num_cols <= 1:
            return False
        tr_list = tbl.element.findall(f'.//{{{NS["hp"]}}}tr')

        for tr in tr_list:
            tc_list = tr.findall(f'.//{{{NS["hp"]}}}tc')
            if 0 <= col_idx < len(tc_list):
                tr.remove(tc_list[col_idx])

        for r_data in tbl.rows:
            if 0 <= col_idx < len(r_data):
                r_data.pop(col_idx)
        tbl.num_cols -= 1
        tbl.element.attrib['colCnt'] = str(tbl.num_cols)
        return True

    def sync_from_qtextdocument(self, text_doc):
        """
        QTextDocument의 문단, 글자 서식(굵기/기울임/밑줄/크기/색상), 정렬, 표(Table),
        그리고 삽입된 이미지/차트(<img>)를 순서 그대로 무손실로 HWPX XML 및 BinData에 동기화합니다.
        """
        from PyQt6.QtGui import QTextTable, QTextCharFormat, QTextCursor
        from PyQt6.QtCore import Qt

        if not self.section_trees:
            return

        sec_name = list(self.section_trees.keys())[0]
        sec_root = self.section_trees[sec_name].getroot()

        # 기존 섹션 직계 문단 중 secPr(용지 설정) 보존 또는 신규 생성
        preserved_sec_pr = None
        for p in list(sec_root):
            if p.tag == f'{{{NS["hp"]}}}p' or p.tag.endswith('}p'):
                sp = p.find(f'.//{{{NS["hp"]}}}secPr')
                if sp is not None and preserved_sec_pr is None:
                    preserved_sec_pr = sp
                sec_root.remove(p)
        if preserved_sec_pr is None:
            preserved_sec_pr = self._build_sec_pr_element()

        root_frame = text_doc.rootFrame()
        it = root_frame.begin()
        p_counter = 0
        tbl_counter = 0
        first_para_done = False

        while not it.atEnd():
            f = it.currentFrame()
            b = it.currentBlock()

            if f and isinstance(f, QTextTable):
                rows_data: List[List[str]] = []
                for r in range(f.rows()):
                    row_vals = []
                    for c in range(f.columns()):
                        cell = f.cellAt(r, c)
                        # 셀 내부 다중 문단 텍스트 모두 수집
                        cur = cell.firstCursorPosition()
                        cur.setPosition(cell.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
                        row_vals.append(cur.selectedText().replace("\u2029", "\n").strip())
                    rows_data.append(row_vals)

                p_el = ET.SubElement(sec_root, f'{{{NS["hp"]}}}p')
                p_el.attrib['id'] = str(p_counter)
                p_el.attrib['paraPrIDRef'] = self._get_or_create_para_pr_id('LEFT')
                run_el = ET.SubElement(p_el, f'{{{NS["hp"]}}}run')
                run_el.attrib['charPrIDRef'] = '0'
                if preserved_sec_pr is not None and not first_para_done:
                    run_el.append(preserved_sec_pr)
                    first_para_done = True
                tbl_el = self._build_table_element(rows_data, str(tbl_counter))
                run_el.append(tbl_el)
                p_counter += 1
                tbl_counter += 1

            elif b.isValid():
                bfmt = b.blockFormat()
                align_flags = bfmt.alignment()
                if align_flags & Qt.AlignmentFlag.AlignHCenter:
                    align_key = 'CENTER'
                elif align_flags & Qt.AlignmentFlag.AlignRight:
                    align_key = 'RIGHT'
                elif align_flags & Qt.AlignmentFlag.AlignJustify:
                    align_key = 'JUSTIFY'
                else:
                    align_key = 'LEFT'

                p_el = ET.SubElement(sec_root, f'{{{NS["hp"]}}}p')
                p_el.attrib['id'] = str(p_counter)
                p_el.attrib['paraPrIDRef'] = self._get_or_create_para_pr_id(align_key)
                p_el.attrib['styleIDRef'] = '0'
                try:
                    from PyQt6.QtGui import QTextFormat
                    prop_pb = int(QTextFormat.Property.UserProperty) + 102
                    if bool(bfmt.property(prop_pb)) or bool(bfmt.pageBreakPolicy() & QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore):
                        p_el.attrib['pageBreak'] = '1'
                except Exception:
                    pass

                sec_pr_attached = False
                has_content = False

                b_it = b.begin()
                while not b_it.atEnd():
                    frag = b_it.fragment()
                    if frag.isValid():
                        cf = frag.charFormat()
                        if cf.isImageFormat():
                            img_fmt = cf.toImageFormat()
                            img_src = img_fmt.name()
                            item_id = self.embed_image(img_src)
                            if item_id:
                                run_el = ET.SubElement(p_el, f'{{{NS["hp"]}}}run')
                                run_el.attrib['charPrIDRef'] = '0'
                                if preserved_sec_pr is not None and not first_para_done:
                                    run_el.append(preserved_sec_pr)
                                    first_para_done = True
                                    sec_pr_attached = True
                                w_px = int(img_fmt.width()) if img_fmt.width() > 20 else 540
                                h_px = int(img_fmt.height()) if img_fmt.height() > 20 else int(w_px * 0.62)
                                run_el.append(self._build_pic_element(item_id, w_px, h_px))
                                has_content = True
                        else:
                            ftext = frag.text().replace("\ufffc", "")
                            if ftext:
                                sz = cf.fontPointSize()
                                if sz <= 0:
                                    sz = cf.font().pointSizeF()
                                if sz <= 0:
                                    sz = 10.5
                                is_bold = cf.fontWeight() > 600 or cf.font().bold()
                                is_italic = cf.fontItalic()
                                is_ul = cf.fontUnderline()
                                fg_col = "#000000"
                                if cf.hasProperty(QTextCharFormat.Property.ForegroundBrush):
                                    c_obj = cf.foreground().color()
                                    if c_obj.isValid():
                                        fg_col = c_obj.name()

                                cid = self._get_or_create_char_pr_id(
                                    size_pt=sz, bold=is_bold, italic=is_italic, underline=is_ul, color_hex=fg_col
                                )
                                run_el = ET.SubElement(p_el, f'{{{NS["hp"]}}}run')
                                run_el.attrib['charPrIDRef'] = cid
                                if preserved_sec_pr is not None and not first_para_done:
                                    run_el.append(preserved_sec_pr)
                                    first_para_done = True
                                    sec_pr_attached = True
                                t_el = ET.SubElement(run_el, f'{{{NS["hp"]}}}t')
                                t_el.text = ftext
                                has_content = True
                    b_it += 1

                if not has_content:
                    run_el = ET.SubElement(p_el, f'{{{NS["hp"]}}}run')
                    run_el.attrib['charPrIDRef'] = '0'
                    if preserved_sec_pr is not None and not first_para_done and not sec_pr_attached:
                        run_el.append(preserved_sec_pr)
                        first_para_done = True
                    t_el = ET.SubElement(run_el, f'{{{NS["hp"]}}}t')
                    t_el.text = ""

                p_counter += 1
            it += 1

        self._parse_structure()
        self._apply_page_setup_to_section()

    def add_paragraph(self, text: str, is_heading: bool = False, heading_level: int = 0):
        if not self.section_trees:
            return
        sec_name = list(self.section_trees.keys())[0]
        root = self.section_trees[sec_name].getroot()

        new_p_id = str(len(self.paragraphs))
        p = ET.SubElement(root, f'{{{NS["hp"]}}}p')
        p.attrib['id'] = new_p_id
        p.attrib['paraPrIDRef'] = '20' if is_heading and heading_level == 1 else '21'
        p.attrib['styleIDRef'] = '0'
        p.attrib['pageBreak'] = '0'
        p.attrib['columnBreak'] = '0'
        p.attrib['merged'] = '0'

        run = ET.SubElement(p, f'{{{NS["hp"]}}}run')
        run.attrib['charPrIDRef'] = (
            self._get_or_create_char_pr_id(size_pt=14.0 if heading_level == 1 else 12.0, bold=True)
            if is_heading else '0'
        )
        t = ET.SubElement(run, f'{{{NS["hp"]}}}t')
        t.text = text

        self.paragraphs.append(HWPXParagraph(
            index=len(self.paragraphs),
            text=text,
            element=p,
            para_id=new_p_id,
            is_heading=is_heading,
            heading_level=heading_level,
        ))

    def add_table(self, headers: List[str], rows: List[List[str]]):
        if not self.section_trees:
            return
        sec_name = list(self.section_trees.keys())[0]
        root = self.section_trees[sec_name].getroot()

        all_rows_data: List[List[str]] = []
        if headers:
            all_rows_data.append([str(h) for h in headers])
        for r in rows:
            all_rows_data.append([str(c) for c in r])

        p = ET.SubElement(root, f'{{{NS["hp"]}}}p')
        p.attrib['id'] = str(len(self.paragraphs))
        p.attrib['paraPrIDRef'] = '21'
        run = ET.SubElement(p, f'{{{NS["hp"]}}}run')
        run.attrib['charPrIDRef'] = '0'

        tbl = self._build_table_element(all_rows_data, str(len(self.tables)))
        run.append(tbl)

        self.tables.append(HWPXTable(
            index=len(self.tables),
            element=tbl,
            rows=all_rows_data,
            num_rows=len(all_rows_data),
            num_cols=len(headers) if headers else (len(rows[0]) if rows else 0),
        ))

    def save(self, output_path: Optional[str] = None):
        """
        KS X 6101 표준에 맞춰 HWPX ZIP 패키지를 저장합니다.
        핵심: mimetype은 ZIP_STORED(비압축) 첫 번째 항목으로 기록됩니다.
        """
        target = output_path or self.filepath
        if not target:
            raise ValueError("저장할 파일 경로가 지정되지 않았습니다.")

        for sec_name, tree in self.section_trees.items():
            xml_data = ET.tostring(tree.getroot(), encoding='utf-8', xml_declaration=True)
            self.archive_files[sec_name] = xml_data

        if self.header_tree and 'Contents/header.xml' in self.archive_files:
            xml_data = ET.tostring(self.header_tree.getroot(), encoding='utf-8', xml_declaration=True)
            self.archive_files['Contents/header.xml'] = xml_data

        parent_dir = os.path.dirname(os.path.abspath(target))
        if parent_dir:
            os.makedirs(parent_dir, exist_ok=True)

        temp_target = target + ".tmp"
        with zipfile.ZipFile(temp_target, 'w') as zout:
            mimetype_bytes = self.archive_files.get('mimetype', b'application/hwp+zip')
            zout.writestr('mimetype', mimetype_bytes, compress_type=zipfile.ZIP_STORED)

            for fname, fbytes in self.archive_files.items():
                if fname == 'mimetype':
                    continue
                zout.writestr(fname, fbytes, compress_type=zipfile.ZIP_DEFLATED)

        if os.path.exists(target):
            try:
                os.remove(target)
            except Exception:
                pass
        shutil.move(temp_target, target)
        self.filepath = target

    @classmethod
    def create_blank(cls, output_path: str, title: str = "새 한글 문서") -> "HWPXDocument":
        doc = cls()
        doc.filepath = output_path
        safe_title = html.escape(title)

        doc.archive_files['mimetype'] = b'application/hwp+zip'

        doc.archive_files['version.xml'] = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>\n'
            b'<hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" '
            b'tagetApplication="WORDPROCESSOR" major="5" minor="1" micro="0" buildNumber="1" '
            b'os="1" xmlVersion="1.5" application="Hancom Office Hangul"/>'
        )

        doc.archive_files['META-INF/container.xml'] = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>\n'
            b'<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container">\n'
            b'  <ocf:rootfiles>\n'
            b'    <ocf:rootfile full-path="Contents/content.hpf" media-type="application/hwpml-package+xml"/>\n'
            b'  </ocf:rootfiles>\n'
            b'</ocf:container>'
        )

        doc.archive_files['Contents/content.hpf'] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<opf:package xmlns:opf="http://www.idpf.org/2007/opf/" unique-identifier="BookId" version="3.0">\n'
            '  <opf:metadata xmlns:dc="http://purl.org/dc/elements/1.1/">\n'
            f'    <dc:title>{safe_title}</dc:title>\n'
            '    <dc:language>ko</dc:language>\n'
            '  </opf:metadata>\n'
            '  <opf:manifest>\n'
            '    <opf:item id="header" href="header.xml" media-type="application/xml"/>\n'
            '    <opf:item id="section0" href="section0.xml" media-type="application/xml"/>\n'
            '  </opf:manifest>\n'
            '  <opf:spine>\n'
            '    <opf:itemref idref="section0"/>\n'
            '  </opf:spine>\n'
            '</opf:package>'
        ).encode('utf-8')

        header_xml = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            b'<hh:head xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
            b'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
            b'xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" '
            b'xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" version="1.5" secCnt="1">\n'
            b'  <hh:beginNum page="1" footnote="1" endnote="1" pic="1" tbl="1" equation="1"/>\n'
            b'  <hh:refList>\n'
            b'    <hh:fontfaces itemCnt="1">\n'
            b'      <hh:fontface lang="HANGUL" fontCnt="1">\n'
            b'        <hh:font id="0" face="\xeb\xa7\x91\xec\x9d\x80 \xea\xb3\xa0\xeb\x94\x95" type="TTF" isEmbedded="0"/>\n'
            b'      </hh:fontface>\n'
            b'    </hh:fontfaces>\n'
            b'    <hh:charProperties itemCnt="1">\n'
            b'      <hh:charPr id="0" height="1050" textColor="#000000">\n'
            b'        <hh:fontRef hangul="0" latin="0"/>\n'
            b'      </hh:charPr>\n'
            b'    </hh:charProperties>\n'
            b'    <hh:paraProperties itemCnt="4">\n'
            b'      <hh:paraPr id="19"><hh:align horizontal="LEFT" vertical="BASELINE"/></hh:paraPr>\n'
            b'      <hh:paraPr id="20"><hh:align horizontal="CENTER" vertical="BASELINE"/></hh:paraPr>\n'
            b'      <hh:paraPr id="21"><hh:align horizontal="JUSTIFY" vertical="BASELINE"/></hh:paraPr>\n'
            b'      <hh:paraPr id="22"><hh:align horizontal="RIGHT" vertical="BASELINE"/></hh:paraPr>\n'
            b'    </hh:paraProperties>\n'
            b'  </hh:refList>\n'
            b'</hh:head>'
        )
        doc.archive_files['Contents/header.xml'] = header_xml
        doc.header_tree = ET.ElementTree(ET.fromstring(header_xml))

        section_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>\n'
            '<hs:sec xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
            'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
            'xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section">\n'
            '  <hp:p id="0" paraPrIDRef="20">\n'
            '    <hp:run charPrIDRef="0">\n'
            f'      <hp:t>{safe_title}</hp:t>\n'
            '    </hp:run>\n'
            '  </hp:p>\n'
            '  <hp:p id="1" paraPrIDRef="21">\n'
            '    <hp:run charPrIDRef="0">\n'
            '      <hp:t>여기에 내용을 입력하세요.</hp:t>\n'
            '    </hp:run>\n'
            '  </hp:p>\n'
            '</hs:sec>'
        ).encode('utf-8')
        doc.archive_files['Contents/section0.xml'] = section_xml
        sec_root = ET.fromstring(section_xml)
        doc.section_trees['Contents/section0.xml'] = ET.ElementTree(sec_root)

        doc._parse_structure()
        doc._apply_page_setup_to_section()
        doc.is_loaded = True
        doc.save(output_path)
        return doc
