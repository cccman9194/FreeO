# -*- coding: utf-8 -*-
"""
xlsx_engine.py - MS Excel (.xlsx) 스프레드시트 읽기, 편집, 수식 및 데이터 제어 엔진
"""

import os
from typing import List, Dict, Optional, Any, Union
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


class XLSXDocument:
    def __init__(self, filepath: Optional[str] = None):
        self.filepath = filepath
        self.wb: Optional[openpyxl.Workbook] = None
        self.is_loaded = False
        
        if filepath and os.path.exists(filepath):
            self.load(filepath)

    def load(self, filepath: str):
        """Excel 통합 문서를 로드합니다."""
        self.filepath = filepath
        self.wb = openpyxl.load_workbook(filepath, data_only=False)
        self.is_loaded = True

    def get_sheet_names(self) -> List[str]:
        """시트 이름 목록을 반환합니다."""
        if not self.wb:
            return []
        return self.wb.sheetnames

    def get_sheet_data(self, sheet_name: Optional[str] = None) -> List[List[Any]]:
        """시트의 모든 행과 열 데이터를 2D 리스트로 반환합니다 (1-based 인덱스 대응)."""
        if not self.wb:
            return []
        
        ws = self.wb[sheet_name] if sheet_name and sheet_name in self.wb.sheetnames else self.wb.active
        data = []
        for row in ws.iter_rows(values_only=True):
            data.append(list(row))
        return data

    def get_full_text(self) -> str:
        """AI 컨텍스트 전달을 위한 텍스트 표현을 생성합니다."""
        if not self.wb:
            return ""
        lines = []
        for sname in self.wb.sheetnames:
            lines.append(f"=== 시트: {sname} ===")
            ws = self.wb[sname]
            for row in ws.iter_rows(values_only=True):
                # None이 아닌 값들만 탭으로 구분
                row_str = "\t".join([str(v) if v is not None else "" for v in row])
                if row_str.strip():
                    lines.append(row_str)
        return "\n".join(lines)

    def set_cell_value(self, sheet_name: Optional[str], row: int, col: int, value: Any):
        """특정 셀의 값을 갱신합니다 (row, col: 1-based 인덱스)."""
        if not self.wb:
            return
        ws = self.wb[sheet_name] if sheet_name and sheet_name in self.wb.sheetnames else self.wb.active
        ws.cell(row=row, column=col, value=value)

    def set_sheet_data(self, sheet_name: Optional[str], data: List[List[Any]], header_style: bool = True):
        """시트 데이터를 전체 덮어쓰기하고 필요시 헤더 스타일을 적용합니다."""
        if not self.wb:
            self.wb = openpyxl.Workbook()
        
        if sheet_name and sheet_name in self.wb.sheetnames:
            ws = self.wb[sheet_name]
            ws.delete_rows(1, ws.max_row or 1)
        else:
            ws = self.wb.active if not sheet_name else self.wb.create_sheet(title=sheet_name)

        header_fill = PatternFill(start_color="E4E2FA", end_color="E4E2FA", fill_type="solid")
        header_font = Font(name="맑은 고딕", size=11, bold=True, color="1E1B4B")
        cell_font = Font(name="맑은 고딕", size=10)
        thin_border = Border(
            left=Side(style='thin', color='D9D7F1'),
            right=Side(style='thin', color='D9D7F1'),
            top=Side(style='thin', color='D9D7F1'),
            bottom=Side(style='thin', color='D9D7F1')
        )

        for r_idx, row_vals in enumerate(data, start=1):
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.border = thin_border
                if r_idx == 1 and header_style:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.font = cell_font
                    if isinstance(val, (int, float)):
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="center")

        # 자동 열 너비 계산
        for col in ws.columns:
            max_len = max([len(str(cell.value or '')) for cell in col] or [5])
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 3, 10)

    def insert_rows(self, sheet_name: Optional[str], idx: int, amount: int = 1):
        """특정 위치에 행을 삽입합니다 (1-based 인덱스)."""
        if not self.wb:
            return
        ws = self.wb[sheet_name] if sheet_name and sheet_name in self.wb.sheetnames else self.wb.active
        ws.insert_rows(idx, amount)

    def delete_rows(self, sheet_name: Optional[str], idx: int, amount: int = 1):
        """특정 위치의 행을 삭제합니다 (1-based 인덱스)."""
        if not self.wb:
            return
        ws = self.wb[sheet_name] if sheet_name and sheet_name in self.wb.sheetnames else self.wb.active
        ws.delete_rows(idx, amount)

    def insert_cols(self, sheet_name: Optional[str], idx: int, amount: int = 1):
        """특정 위치에 열을 삽입합니다 (1-based 인덱스)."""
        if not self.wb:
            return
        ws = self.wb[sheet_name] if sheet_name and sheet_name in self.wb.sheetnames else self.wb.active
        ws.insert_cols(idx, amount)

    def delete_cols(self, sheet_name: Optional[str], idx: int, amount: int = 1):
        """특정 위치의 열을 삭제합니다 (1-based 인덱스)."""
        if not self.wb:
            return
        ws = self.wb[sheet_name] if sheet_name and sheet_name in self.wb.sheetnames else self.wb.active
        ws.delete_cols(idx, amount)

    def get_sheet_styles(self, sheet_name: Optional[str] = None) -> Dict[str, Any]:
        """시트의 셀 서식(굵게/기울임/밑줄/배경색/정렬) 및 병합 범위를 추출합니다."""
        if not self.wb:
            return {"cells": {}, "merges": []}
        ws = self.wb[sheet_name] if sheet_name and sheet_name in self.wb.sheetnames else self.wb.active
        cell_styles: Dict[tuple, Dict[str, Any]] = {}
        for row in ws.iter_rows():
            for cell in row:
                st: Dict[str, Any] = {}
                if cell.font:
                    if cell.font.bold: st["bold"] = True
                    if cell.font.italic: st["italic"] = True
                    if cell.font.underline: st["underline"] = True
                if cell.fill and cell.fill.fill_type == "solid" and cell.fill.start_color and cell.fill.start_color.rgb:
                    rgb = str(cell.fill.start_color.rgb)
                    if len(rgb) == 8:
                        rgb = rgb[2:]
                    if len(rgb) == 6 and rgb.upper() not in ("000000", "FFFFFF"):
                        st["bg"] = f"#{rgb}"
                if cell.alignment and cell.alignment.horizontal:
                    st["align"] = cell.alignment.horizontal
                if st:
                    cell_styles[(cell.row - 1, cell.column - 1)] = st

        merges = []
        for rng in ws.merged_cells.ranges:
            merges.append((rng.min_row - 1, rng.min_col - 1, rng.max_row - rng.min_row + 1, rng.max_col - rng.min_col + 1))
        return {"cells": cell_styles, "merges": merges}

    def sync_from_grid(self, sheet_name: Optional[str], grid: List[List[Any]], cell_styles: Optional[Dict[tuple, Dict[str, Any]]] = None, merges: Optional[List[tuple]] = None):
        """그리드 2D 리스트 데이터와 셀 서식·병합 범위를 워크시트와 정밀 동기화합니다."""
        if not self.wb:
            self.wb = openpyxl.Workbook()
        ws = self.wb[sheet_name] if sheet_name and sheet_name in self.wb.sheetnames else self.wb.active

        for r_idx, row in enumerate(grid, start=1):
            for c_idx, val in enumerate(row, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                if val is None or val == "":
                    cell.value = None
                elif isinstance(val, str) and val.startswith("="):
                    cell.value = val  # 수식 유지
                else:
                    try:
                        if isinstance(val, str) and "." in val:
                            cell.value = float(val)
                        elif isinstance(val, str) and (val.isdigit() or (val.startswith("-") and val[1:].isdigit())):
                            cell.value = int(val)
                        else:
                            cell.value = val
                    except (ValueError, TypeError):
                        cell.value = val

                # 셀 서식 반영
                if cell_styles and (r_idx - 1, c_idx - 1) in cell_styles:
                    st = cell_styles[(r_idx - 1, c_idx - 1)]
                    base_font = cell.font or Font(name="맑은 고딕", size=10)
                    cell.font = Font(
                        name=st.get("font_name", base_font.name or "맑은 고딕"),
                        size=st.get("font_size", base_font.size or 10),
                        bold=bool(st.get("bold", False)),
                        italic=bool(st.get("italic", False)),
                        underline="single" if st.get("underline", False) else None,
                        color=base_font.color,
                    )
                    if st.get("bg"):
                        hex_bg = st["bg"].lstrip("#")
                        if len(hex_bg) == 6:
                            cell.fill = PatternFill(start_color=hex_bg, end_color=hex_bg, fill_type="solid")
                    if st.get("align"):
                        cell.alignment = Alignment(horizontal=st["align"], vertical="center")

        # 병합 범위 재구성
        if merges is not None:
            for old_rng in list(ws.merged_cells.ranges):
                try:
                    ws.unmerge_cells(str(old_rng))
                except Exception:
                    pass
            for (r0, c0, r_span, c_span) in merges:
                if r_span > 1 or c_span > 1:
                    try:
                        ws.merge_cells(
                            start_row=r0 + 1,
                            start_column=c0 + 1,
                            end_row=r0 + r_span,
                            end_column=c0 + c_span,
                        )
                    except Exception:
                        pass

    def remove_sheet(self, sheet_name: str) -> bool:
        """시트를 삭제합니다 (최소 1개 시트 유지)."""
        if not self.wb or len(self.wb.sheetnames) <= 1:
            return False
        if sheet_name in self.wb.sheetnames:
            del self.wb[sheet_name]
            return True
        return False

    def rename_sheet(self, old_name: str, new_name: str) -> bool:
        """시트 이름을 변경합니다."""
        if not self.wb or old_name not in self.wb.sheetnames or not new_name.strip():
            return False
        self.wb[old_name].title = new_name.strip()
        return True

    def add_sheet(self, sheet_name: str):
        """새 시트를 추가합니다."""
        if not self.wb:
            self.wb = openpyxl.Workbook()
        return self.wb.create_sheet(title=sheet_name)

    def save(self, filepath: Optional[str] = None):
        """워크북을 저장합니다."""
        target = filepath or self.filepath
        if not target:
            raise ValueError("저장할 파일 경로가 없습니다.")
        if not self.wb:
            self.wb = openpyxl.Workbook()
        self.wb.save(target)
        self.filepath = target

    @classmethod
    def create_blank(cls, output_path: str, sheet_name: str = "Sheet1") -> "XLSXDocument":
        """빈 엑셀 문서를 생성합니다."""
        inst = cls()
        inst.wb = openpyxl.Workbook()
        ws = inst.wb.active
        ws.title = sheet_name
        
        # 기본 안내 헤더
        headers = ["구분", "항목", "수량", "단가(원)", "금액(원)", "비고"]
        sample_rows = [
            ["사무용품", "A4 복사용지", 10, 25000, "=C2*D2", "기본 비품"],
            ["소모품", "토너 카트리지", 2, 85000, "=C3*D3", "흑백 프린터용"],
            ["비품", "무선 마우스", 5, 18000, "=C4*D4", "부서 지급용"]
        ]
        inst.set_sheet_data(sheet_name, [headers] + sample_rows, header_style=True)
        inst.save(output_path)
        inst.is_loaded = True
        return inst
