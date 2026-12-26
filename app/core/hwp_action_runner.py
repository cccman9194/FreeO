# -*- coding: utf-8 -*-
"""
hwp_action_runner.py - 자연어 및 AI Action 명령을 Free Office 본문 캔버스에 직접 실행하는 엔진
HPageDef, HTableCreation, HCharShape, HParaShape 역설계 규격 연동
"""

import os
import json
import re
from typing import Dict, Any, List, Optional, Tuple
from PyQt6.QtWidgets import QTextEdit
from PyQt6.QtGui import QTextCursor, QTextCharFormat, QTextBlockFormat, QFont
from PyQt6.QtCore import Qt

try:
    from core.hwp_spec import STANDARD_MARGINS, STANDARD_PAPERS, PageMargins, get_standard_margins
except ImportError:
    from app.core.hwp_spec import STANDARD_MARGINS, STANDARD_PAPERS, PageMargins, get_standard_margins


class HwpActionRunner:
    """AI가 방출한 Action JSON 또는 키워드를 해석하여 에디터 위젯을 직접 조작"""

    @classmethod
    def parse_and_execute(cls, editor_widget: Any, ai_response_text: str) -> Tuple[bool, str]:
        """
        AI 응답 텍스트 내의 Action 블록(```action ... ``` 또는 JSON)을 감지하여 실행
        반환: (성공여부, 실행 결과 메시지)
        """
        # 1. ```action ... ``` 블록 탐색
        action_match = re.search(r"```(?:action|json)\s*([\s\S]*?)```", ai_response_text)
        if not action_match:
            # 자연어 키워드 기반 빠른 폴백 실행 탐색
            return cls._fallback_natural_language_execute(editor_widget, ai_response_text)

        raw_json = action_match.group(1).strip()
        try:
            data = json.loads(raw_json)
        except Exception:
            return False, "Action JSON 파싱 실패"

        actions = data.get("actions", [])
        if not actions and isinstance(data, list):
            actions = data
        elif not actions and "action" in data:
            actions = [data]

        executed_count = 0
        messages = []

        for act in actions:
            action_name = act.get("action", "")
            success, msg = cls._dispatch_single_action(editor_widget, action_name, act)
            if success:
                executed_count += 1
                messages.append(msg)

        if executed_count > 0:
            return True, f"✅ {executed_count}개의 HAction 자동 실행 완료: " + ", ".join(messages)
        return False, "실행할 유효한 Action이 없습니다."

    @classmethod
    def _dispatch_single_action(cls, editor_widget: Any, action_name: str, params: Dict[str, Any]) -> Tuple[bool, str]:
        canvas = getattr(editor_widget, "canvas", None)
        text_edit: QTextEdit = getattr(editor_widget, "text_edit", None)
        if not text_edit:
            return False, "에디터 위젯이 유효하지 않습니다."

        # 1. 편집 용지 및 여백 변경 (HPageDef::Margins / Paper / Orientation)
        if action_name in ("SetMargins", "SetPageMargins", "PageSetup"):
            if canvas:
                paper_name = params.get("paper", canvas.paper_name)
                if paper_name not in STANDARD_PAPERS:
                    paper_name = canvas.paper_name
                is_landscape = bool(params.get("landscape", canvas.is_landscape))
                if str(params.get("orientation", "")).lower() in ("landscape", "가로"):
                    is_landscape = True
                elif str(params.get("orientation", "")).lower() in ("portrait", "세로"):
                    is_landscape = False

                m_type = params.get("preset", "")
                if m_type == "narrow" or params.get("narrow"):
                    new_margins = get_standard_margins("narrow")
                elif m_type == "wide" or params.get("wide"):
                    new_margins = get_standard_margins("wide")
                elif m_type in STANDARD_MARGINS:
                    new_margins = get_standard_margins(m_type)
                else:
                    cur_m = canvas.margins
                    new_margins = PageMargins(
                        "사용자 지정",
                        float(params.get("top", cur_m.top_mm)),
                        float(params.get("bottom", cur_m.bottom_mm)),
                        float(params.get("left", cur_m.left_mm)),
                        float(params.get("right", cur_m.right_mm)),
                        float(params.get("header", cur_m.header_mm)),
                        float(params.get("footer", cur_m.footer_mm)),
                        float(params.get("gutter", cur_m.gutter_mm)),
                    )
                canvas.apply_page_setup(paper_name, is_landscape, new_margins, emit_signal=True)
                return True, (
                    f"편집 용지 설정 ({paper_name} {'가로' if is_landscape else '세로'}, "
                    f"상:{new_margins.top_mm} 하:{new_margins.bottom_mm} 좌:{new_margins.left_mm} 우:{new_margins.right_mm}mm)"
                )

        # 2. 표 삽입 (HTableCreation)
        elif action_name in ("InsertTable", "TableCreate"):
            rows = int(params.get("rows", 3))
            cols = int(params.get("cols", 3))
            has_header = bool(params.get("has_header", True))
            if canvas:
                canvas.insert_table(rows, cols, has_header)
            return True, f"표 생성 ({rows}행 × {cols}열)"

        # 3. 글자 모양 (HCharShape)
        elif action_name in ("FormatChar", "SetFontSize", "SetFont"):
            cursor = text_edit.textCursor()
            fmt = QTextCharFormat()
            if "size" in params:
                fmt.setFontPointSize(float(params["size"]))
            if "font" in params or "font_family" in params:
                fmt.setFontFamilies([params.get("font") or params.get("font_family")])
            if "bold" in params:
                fmt.setFontWeight(QFont.Weight.Bold if params["bold"] else QFont.Weight.Normal)
            text_edit.mergeCurrentCharFormat(fmt)
            return True, "글자 서식 적용"

        # 4. 문단 모양 (HParaShape)
        elif action_name in ("FormatPara", "SetAlign"):
            align_str = params.get("align", "").lower()
            if "center" in align_str:
                text_edit.setAlignment(Qt.AlignmentFlag.AlignCenter)
            elif "right" in align_str:
                text_edit.setAlignment(Qt.AlignmentFlag.AlignRight)
            elif "justify" in align_str or "both" in align_str:
                text_edit.setAlignment(Qt.AlignmentFlag.AlignJustify)
            elif "left" in align_str:
                text_edit.setAlignment(Qt.AlignmentFlag.AlignLeft)
            return True, f"문단 정렬 ({align_str}) 적용"

        # 5. 차트 / 그래프 생성 및 본문 삽입 (HChartCreation)
        elif action_name in ("InsertChart", "InsertGraph", "ChartCreate", "CreateChart"):
            try:
                from core.chart_generator import ChartGenerator
            except ImportError:
                from app.core.chart_generator import ChartGenerator
            c_type = params.get("chart_type", "bar")
            title = params.get("title", "데이터 분석 그래프")
            categories = params.get("categories", ["1분기", "2분기", "3분기", "4분기"])
            values = params.get("values", [120, 240, 180, 310])
            xlabel = params.get("xlabel", "")
            ylabel = params.get("ylabel", "")
            img_path = ChartGenerator.render_chart(
                chart_type=c_type,
                title=title,
                categories=categories,
                values=values,
                xlabel=xlabel,
                ylabel=ylabel,
            )
            norm_path = img_path.replace("\\", "/")
            cursor = text_edit.textCursor()
            cursor.insertHtml(f'<p align="center" style="margin: 12px 0;"><img src="{norm_path}" width="540" style="max-width: 100%; border: 1px solid #CBD5E1; border-radius: 6px;"/></p>')
            return True, f"차트 삽입 ('{title}') 완료"

        # 6. 이미지 삽입 (HImageInsertion)
        elif action_name in ("InsertImage", "ImageInsert"):
            img_path = params.get("path", "")
            if img_path and os.path.exists(img_path):
                norm_path = img_path.replace("\\", "/")
                cursor = text_edit.textCursor()
                cursor.insertHtml(f'<p align="center" style="margin: 12px 0;"><img src="{norm_path}" width="540" style="max-width: 100%; border: 1px solid #CBD5E1; border-radius: 6px;"/></p>')
                return True, "이미지 본문 삽입 완료"

        return False, f"알 수 없는 액션: {action_name}"

    @classmethod
    def _fallback_natural_language_execute(cls, editor_widget: Any, text: str) -> Tuple[bool, str]:
        """자연어 질의에서 단순 표 만들기나 여백 변경 명령을 자동 추출"""
        canvas = getattr(editor_widget, "canvas", None)
        text_lower = text.lower()

        # 표 생성 패턴: "3행 4열 표", "5줄 3칸 표"
        tbl_match = re.search(r"(\d+)\s*(?:행|줄)\s*(\d+)\s*(?:열|칸)", text)
        if tbl_match and ("표" in text or "table" in text_lower):
            rows = int(tbl_match.group(1))
            cols = int(tbl_match.group(2))
            if canvas:
                canvas.insert_table(rows, cols, has_header=True)
                return True, f"✅ 자연어 명령 인식: {rows}행 × {cols}열 표 자동 생성"

        # 여백 좁게 패턴
        if "여백" in text and ("좁게" in text or "15mm" in text):
            if canvas:
                canvas.apply_page_setup(canvas.paper_name, canvas.is_landscape, get_standard_margins("narrow"), emit_signal=True)
                return True, "✅ 자연어 명령 인식: 좁은 여백(15mm) 자동 적용"

        # 차트/그래프 생성 패턴 감지
        if any(k in text for k in ("그래프", "차트", "플롯", "도표", "chart", "graph")):
            try:
                from core.chart_generator import ChartGenerator
            except ImportError:
                from app.core.chart_generator import ChartGenerator
            img_path, _ = ChartGenerator.render_from_ai_response(text, text)
            text_edit = getattr(editor_widget, "text_edit", None)
            if img_path and os.path.isfile(img_path) and text_edit:
                norm_path = img_path.replace("\\", "/")
                cursor = text_edit.textCursor()
                cursor.insertHtml(f'<p align="center" style="margin: 12px 0;"><img src="{norm_path}" width="540" style="max-width: 100%; border: 1px solid #CBD5E1; border-radius: 6px;"/></p>')
                return True, "✅ 자연어 명령 인식: 데이터 분석 차트 자동 생성 및 본문 삽입 완료"

        return False, ""
