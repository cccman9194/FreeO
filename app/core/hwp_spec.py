# -*- coding: utf-8 -*-
r"""
hwp_spec.py - 한컴오피스 2024 REA(Reverse Engineer Anything) 역설계 표준 규격 모듈
C:\Program Files (x86)\Hnc\Office 2024\HOffice130\Bin\HwpAutomation.tlb 및
Shared\HwpTemplate 표준 템플릿(OWPML KS X 6101) 분석 데이터 통합
"""

from dataclasses import dataclass, replace
from typing import Dict, Tuple, List, Optional


# ==============================================================================
# 1. 한컴 단위 변환 규격 (HWPUNIT <-> PT <-> MM <-> PX)
# 1 pt = 100 HWPUNIT (예: 10pt = 1000 HWPUNIT)
# 72 pt = 1 inch = 7200 HWPUNIT
# 1 mm = 72 / 25.4 pt = 2.83464567 pt = 283.464567 HWPUNIT
# ==============================================================================

HWPUNIT_PER_PT = 100.0
HWPUNIT_PER_INCH = 7200.0
HWPUNIT_PER_MM = 7200.0 / 25.4  # 약 283.464567
PT_PER_MM = 72.0 / 25.4         # 약 2.83464567
DPI_DEFAULT = 96.0              # 표준 스크린 DPI
PX_PER_MM = DPI_DEFAULT / 25.4  # 약 3.7795 px/mm


def mm_to_hwpunit(mm: float) -> int:
    """밀리미터(mm)를 한컴 HWPUNIT 단위로 정밀 변환"""
    return int(round(mm * HWPUNIT_PER_MM))


def hwpunit_to_mm(hwpunit: int) -> float:
    """HWPUNIT을 밀리미터(mm)로 변환"""
    return round(hwpunit / HWPUNIT_PER_MM, 2)


def mm_to_pt(mm: float) -> float:
    """밀리미터(mm)를 포인트(pt)로 변환"""
    return round(mm * PT_PER_MM, 2)


def pt_to_mm(pt: float) -> float:
    """포인트(pt)를 밀리미터(mm)로 변환"""
    return round(pt / PT_PER_MM, 2)


def mm_to_px(mm: float, dpi: float = DPI_DEFAULT) -> int:
    """밀리미터(mm)를 화면 픽셀(px)로 변환 (용지 캔버스 렌더링용)"""
    return int(round(mm * (dpi / 25.4)))


def px_to_mm(px: int, dpi: float = DPI_DEFAULT) -> float:
    """화면 픽셀(px)을 밀리미터(mm)로 변환"""
    return round(px * (25.4 / dpi), 2)


# ==============================================================================
# 2. 한컴 표준 용지 규격 (ISO 216 & KS X 6101)
# ==============================================================================

@dataclass
class PaperSize:
    name: str
    width_mm: float
    height_mm: float
    width_hwpunit: int
    height_hwpunit: int


STANDARD_PAPERS: Dict[str, PaperSize] = {
    "A4": PaperSize(
        name="A4",
        width_mm=210.0,
        height_mm=297.0,
        width_hwpunit=59528,  # Report.hwtx 역설계 실측치
        height_hwpunit=84186  # Report.hwtx 역설계 실측치
    ),
    "A3": PaperSize(
        name="A3",
        width_mm=297.0,
        height_mm=420.0,
        width_hwpunit=84186,
        height_hwpunit=119055
    ),
    "B5": PaperSize(
        name="B5",
        width_mm=182.0,
        height_mm=257.0,
        width_hwpunit=51590,
        height_hwpunit=72850
    ),
    "Letter": PaperSize(
        name="Letter",
        width_mm=215.9,
        height_mm=279.4,
        width_hwpunit=61200,
        height_hwpunit=79200
    )
}


# ==============================================================================
# 3. 한컴 표준 여백 규격 (HPageDef / HwpTemplate REA 추출)
# ==============================================================================

@dataclass
class PageMargins:
    name: str
    top_mm: float
    bottom_mm: float
    left_mm: float
    right_mm: float
    header_mm: float
    footer_mm: float
    gutter_mm: float = 0.0

    @property
    def top_hwpunit(self) -> int:
        return mm_to_hwpunit(self.top_mm)

    @property
    def bottom_hwpunit(self) -> int:
        return mm_to_hwpunit(self.bottom_mm)

    @property
    def left_hwpunit(self) -> int:
        return mm_to_hwpunit(self.left_mm)

    @property
    def right_hwpunit(self) -> int:
        return mm_to_hwpunit(self.right_mm)

    @property
    def header_hwpunit(self) -> int:
        return mm_to_hwpunit(self.header_mm)

    @property
    def footer_hwpunit(self) -> int:
        return mm_to_hwpunit(self.footer_mm)

    @property
    def gutter_hwpunit(self) -> int:
        return mm_to_hwpunit(self.gutter_mm)

    def clone(self) -> "PageMargins":
        return replace(self)


def get_paper_dimensions_mm(paper_name: str, is_landscape: bool = False) -> Tuple[float, float]:
    """지정된 용지 규격과 방향에 따른 실제 (너비_mm, 높이_mm)를 반환합니다."""
    p = STANDARD_PAPERS.get(paper_name, STANDARD_PAPERS["A4"])
    if is_landscape:
        return p.height_mm, p.width_mm
    return p.width_mm, p.height_mm


def match_paper_name(width_mm: float, height_mm: float, tolerance_mm: float = 4.0) -> Tuple[str, bool]:
    """밀리미터 치수에서 가장 일치하는 표준 용지명과 가로(landscape) 여부를 판별합니다."""
    for key, p in STANDARD_PAPERS.items():
        if abs(width_mm - p.width_mm) <= tolerance_mm and abs(height_mm - p.height_mm) <= tolerance_mm:
            return key, False
        if abs(width_mm - p.height_mm) <= tolerance_mm and abs(height_mm - p.width_mm) <= tolerance_mm:
            return key, True
    return "A4", (width_mm > height_mm)


def get_standard_margins(key: str = "public_default") -> PageMargins:
    """전역 프리셋 오염을 방지하기 위해 PageMargins 복사본을 반환합니다."""
    base = STANDARD_MARGINS.get(key, STANDARD_MARGINS["public_default"])
    return base.clone()


STANDARD_MARGINS: Dict[str, PageMargins] = {
    "public_default": PageMargins(
        name="공공기관 표준 (기본)",
        top_mm=20.0,
        bottom_mm=15.0,
        left_mm=30.0,
        right_mm=30.0,
        header_mm=15.0,
        footer_mm=15.0,
        gutter_mm=0.0
    ),
    "narrow": PageMargins(
        name="좁은 여백",
        top_mm=15.0,
        bottom_mm=15.0,
        left_mm=15.0,
        right_mm=15.0,
        header_mm=10.0,
        footer_mm=10.0,
        gutter_mm=0.0
    ),
    "wide": PageMargins(
        name="넓은 여백",
        top_mm=25.0,
        bottom_mm=20.0,
        left_mm=35.0,
        right_mm=35.0,
        header_mm=15.0,
        footer_mm=15.0,
        gutter_mm=0.0
    ),
    "compact_report": PageMargins(
        name="비즈니스 리포트 (Report.hwtx 규격)",
        top_mm=15.0,
        bottom_mm=15.0,
        left_mm=15.0,
        right_mm=15.0,
        header_mm=0.0,
        footer_mm=0.0,
        gutter_mm=0.0
    )
}


# ==============================================================================
# 4. HwpAutomation.tlb 역설계 Action ID 및 단축키 매핑 테이블
# ==============================================================================

@dataclass
class HwpActionDef:
    action_id: str
    description: str
    shortcut: str
    parameter_set: Optional[str] = None


HWP_ACTIONS: Dict[str, HwpActionDef] = {
    # 편집 용지 및 페이지
    "PageSetup": HwpActionDef("PageSetup", "편집 용지 설정 다이얼로그 호출", "F7", "HPageDef"),
    
    # 표(Table) 제어
    "TableCreate": HwpActionDef("TableCreate", "표 만들기 다이얼로그 호출", "Ctrl+N, T", "HTableCreation"),
    "TableCellBlock": HwpActionDef("TableCellBlock", "표 셀 블록 선택 모드", "F5", None),
    "TableMergeCell": HwpActionDef("TableMergeCell", "선택 셀 합치기", "M", None),
    "TableSplitCell": HwpActionDef("TableSplitCell", "선택 셀 나누기", "S", "HTableSplitCell"),
    "TableColWidth": HwpActionDef("TableColWidth", "선택 열 너비를 같게", "W", None),
    "TableRowHeight": HwpActionDef("TableRowHeight", "선택 행 높이를 같게", "H", None),
    "TableInsertRow": HwpActionDef("TableInsertRow", "행 추가", "Alt+Insert", "HTableInsertLine"),
    "TableDeleteRow": HwpActionDef("TableDeleteRow", "행 삭제", "Alt+Delete", "HTableDeleteLine"),
    
    # 글자 모양 (HCharShape)
    "CharShape": HwpActionDef("CharShape", "글자 모양 설정", "Alt+L", "HCharShape"),
    "CharShapeBold": HwpActionDef("CharShapeBold", "굵게 토글", "Alt+Shift+B", None),
    "CharShapeItalic": HwpActionDef("CharShapeItalic", "기울임 토글", "Alt+Shift+I", None),
    "CharShapeUnderline": HwpActionDef("CharShapeUnderline", "밑줄 토글", "Alt+Shift+U", None),
    "CharShapeSizeUp": HwpActionDef("CharShapeSizeUp", "글자 크기 1pt 확대", "Alt+Shift+E", None),
    "CharShapeSizeDown": HwpActionDef("CharShapeSizeDown", "글자 크기 1pt 축소", "Alt+Shift+R", None),
    
    # 문단 모양 (HParaShape)
    "ParaShape": HwpActionDef("ParaShape", "문단 모양 설정", "Alt+T", "HParaShape"),
    "ParaShapeAlignJustify": HwpActionDef("ParaShapeAlignJustify", "양쪽 맞춤", "Ctrl+Alt+A", None),
    "ParaShapeAlignCenter": HwpActionDef("ParaShapeAlignCenter", "가운데 정렬", "Ctrl+Alt+C", None),
    "ParaShapeAlignRight": HwpActionDef("ParaShapeAlignRight", "오른쪽 정렬", "Ctrl+Alt+R", None),
    "ParaShapeAlignLeft": HwpActionDef("ParaShapeAlignLeft", "왼쪽 정렬", "Ctrl+Alt+L", None),
    "ParaShapeLineSpacing160": HwpActionDef("ParaShapeLineSpacing160", "표준 줄간격 160% 설정", "Ctrl+Alt+1", None),
    
    # 문서 탐색 및 파일
    "FileSave": HwpActionDef("FileSave", "문서 저장", "Ctrl+S", None),
    "FileOpen": HwpActionDef("FileOpen", "문서 열기", "Ctrl+O", None),
    "FileNew": HwpActionDef("FileNew", "새 문서", "Ctrl+N", None),
}


# ==============================================================================
# 5. 한컴오피스 표준 폰트 및 스타일 규격
# ==============================================================================

HANCOM_FONTS = [
    "맑은 고딕",
    "함초롬바탕",
    "함초롬돋움",
    "KoPub돋움",
    "KoPub바탕",
    "나눔고딕",
    "나눔명조",
    "Aptos",
    "Calibri",
    "바탕",
    "돋움",
    "굴림"
]

DEFAULT_HANCOM_STYLE = {
    "font_family": "맑은 고딕",
    "font_size_pt": 10.0,
    "line_spacing_percent": 160,
    "letter_spacing_percent": -5,   # 한글 조판 권장 자간 -5%
    "scale_percent": 100,           # 장평 100%
    "text_color": "#000000",
    "align": "justify"              # 양쪽 맞춤
}
