# -*- coding: utf-8 -*-
"""
semantic_ast.py - 한컴 HWPX 및 오피스 문서 구조 인식형 Semantic AST 분석기
단락 계층(H1, H2, H3), 활성 커서 위치, 주변 문맥, 활성 표(Table) 매트릭스를 계층적 구조로 추출
"""

import re
from dataclasses import dataclass, field
from typing import List, Dict, Any, Optional
from PyQt6.QtWidgets import QTextEdit
from PyQt6.QtGui import QTextCursor, QTextTable, QTextBlock


@dataclass
class HeadingItem:
    level: int
    text: str
    block_number: int


@dataclass
class TableMatrixContext:
    rows: int
    cols: int
    current_cell_row: int
    current_cell_col: int
    headers: List[str] = field(default_factory=list)
    sample_data: List[List[str]] = field(default_factory=list)


@dataclass
class DocumentSemanticContext:
    total_chars: int
    total_words: int
    total_blocks: int
    has_selection: bool
    selected_text: str
    cursor_paragraph: str
    prev_paragraph: str
    next_paragraph: str
    headings_outline: List[HeadingItem] = field(default_factory=list)
    active_table: Optional[TableMatrixContext] = None

    def to_prompt_markdown(self) -> str:
        """AI 프롬프트 주입용 정밀 마크다운 구조체로 변환"""
        lines = []
        lines.append("### [문서 구조 인식 Semantic AST 정보]")
        lines.append(f"- 총 글자수: {self.total_chars:,}자 | 총 단락 수: {self.total_blocks:,}개")
        
        # 1. 문서 개요/아웃라인
        if self.headings_outline:
            lines.append("- 문서 제목/목차 구조:")
            for h in self.headings_outline[:8]:
                indent = "  " * (h.level - 1)
                lines.append(f"  {indent}* [H{h.level}] {h.text}")

        # 2. 커서 위치 문맥
        lines.append("- 현재 작업 위치 문맥:")
        if self.prev_paragraph:
            lines.append(f"  * 이전 문단: \"{self.prev_paragraph[:120]}...\"")
        lines.append(f"  * 현재 문단: \"{self.cursor_paragraph}\"")
        if self.next_paragraph:
            lines.append(f"  * 다음 문단: \"{self.next_paragraph[:120]}...\"")

        # 3. 선택 영역
        if self.has_selection:
            lines.append(f"- 사용자가 마우스로 블록 지정한 선택 영역:\n```text\n{self.selected_text}\n```")

        # 4. 활성 표(Table) 문맥
        if self.active_table:
            t = self.active_table
            lines.append(f"- 현재 커서가 위치한 표: {t.rows}행 × {t.cols}열 (현재 셀: {t.current_cell_row + 1}행 {t.current_cell_col + 1}열)")
            if t.headers:
                lines.append(f"  * 표 헤더: {', '.join(t.headers)}")
            if t.sample_data:
                lines.append("  * 표 데이터 미리보기:")
                for r in t.sample_data[:5]:
                    lines.append(f"    | {' | '.join(r)} |")

        return "\n".join(lines)


class SemanticASTExtractor:
    """QTextEdit 리치 텍스트 모델을 심층 분석하여 구조화된 시맨틱 AST 컨텍스트를 생성"""

    @classmethod
    def extract_from_editor(cls, editor: QTextEdit) -> DocumentSemanticContext:
        doc = editor.document()
        cursor = editor.textCursor()

        full_text = doc.toPlainText()
        total_chars = len(full_text.replace(" ", "").replace("\n", ""))
        total_words = len(full_text.split())
        total_blocks = doc.blockCount()

        has_selection = cursor.hasSelection()
        selected_text = cursor.selectedText().replace("\u2029", "\n") if has_selection else ""

        # 현재 커서가 속한 블록
        cur_block = cursor.block()
        cur_para = cur_block.text().strip()

        # 이전 / 다음 블록 텍스트
        prev_block = cur_block.previous()
        prev_para = prev_block.text().strip() if prev_block.isValid() else ""
        
        next_block = cur_block.next()
        next_para = next_block.text().strip() if next_block.isValid() else ""

        # 아웃라인(제목) 추출
        headings: List[HeadingItem] = []
        b = doc.firstBlock()
        b_idx = 0
        while b.isValid():
            txt = b.text().strip()
            # 한글 공문서 번호 체계 또는 마크다운 스타일 헤딩 매칭
            # 예: "제1장 ...", "1. ...", "가. ...", "# ..."
            if txt:
                level = 0
                if txt.startswith("# "):
                    level = 1
                elif txt.startswith("## "):
                    level = 2
                elif txt.startswith("### "):
                    level = 3
                elif re.match(r"^제\s*\d+\s*[장조편]", txt):
                    level = 1
                elif re.match(r"^\d+\.\s+", txt):
                    level = 2
                elif re.match(r"^[가-하]\.\s+", txt):
                    level = 3
                
                if level > 0 and len(txt) <= 80:
                    headings.append(HeadingItem(level=level, text=txt, block_number=b_idx))
            b = b.next()
            b_idx += 1

        # 활성 표(Table) 분석
        table_ctx: Optional[TableMatrixContext] = None
        table = cursor.currentTable()
        if table:
            cell = table.cellAt(cursor)
            cur_row = cell.row()
            cur_col = cell.column()
            t_rows = table.rows()
            t_cols = table.columns()

            headers = []
            for c in range(t_cols):
                h_cell = table.cellAt(0, c)
                if h_cell and h_cell.isValid():
                    try:
                        headers.append(h_cell.firstCursorPosition().block().text().strip())
                    except Exception:
                        headers.append("")
                else:
                    headers.append("")

            sample_data = []
            for r in range(min(5, t_rows)):
                row_items = []
                for c in range(t_cols):
                    cell_item = table.cellAt(r, c)
                    if cell_item and cell_item.isValid():
                        try:
                            item_txt = cell_item.firstCursorPosition().block().text().strip()
                        except Exception:
                            item_txt = ""
                    else:
                        item_txt = ""
                    row_items.append(item_txt)
                sample_data.append(row_items)

            table_ctx = TableMatrixContext(
                rows=t_rows,
                cols=t_cols,
                current_cell_row=cur_row,
                current_cell_col=cur_col,
                headers=headers,
                sample_data=sample_data
            )

        return DocumentSemanticContext(
            total_chars=total_chars,
            total_words=total_words,
            total_blocks=total_blocks,
            has_selection=has_selection,
            selected_text=selected_text,
            cursor_paragraph=cur_para,
            prev_paragraph=prev_para,
            next_paragraph=next_para,
            headings_outline=headings,
            active_table=table_ctx
        )
