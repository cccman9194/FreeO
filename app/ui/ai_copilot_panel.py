# -*- coding: utf-8 -*-
"""
ai_copilot_panel.py - 한컴 OWPML 표준 Semantic AST 기반 Dual-AI Copilot 패널
로컬 GGUF 오프라인 보안 엔진 + 클라우드 특권 OAuth(Gemini Pro) 하이브리드 라우터,
공공기관 기안문(PUBLIC), 학술 논문 교정, 스마트 표 생성 및 자연어 HAction 자동 실행 지원
"""

import os
import re
from pathlib import Path
from typing import Optional, List, Dict, Any, Callable
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QTextEdit, 
    QPushButton, QComboBox, QScrollArea, QFrame, QApplication,
    QProgressBar, QMessageBox, QFileDialog, QRadioButton, QButtonGroup, QCheckBox
)
from PyQt6.QtGui import QFont
from PyQt6.QtCore import Qt, pyqtSignal

try:
    from core.gguf_engine import GGUFWorkerThread, GGUFConfigManager, scan_gguf_models
    from core.ai_client import AIOfficeAssistant, AIWorkerThread, MODEL_PRIORITY_LIST
    from core.semantic_ast import SemanticASTExtractor
    from core.hwp_action_runner import HwpActionRunner
except ImportError:
    from app.core.gguf_engine import GGUFWorkerThread, GGUFConfigManager, scan_gguf_models
    from app.core.ai_client import AIOfficeAssistant, AIWorkerThread, MODEL_PRIORITY_LIST
    from app.core.semantic_ast import SemanticASTExtractor
    from app.core.hwp_action_runner import HwpActionRunner


class AICopilotPanel(QWidget):
    direct_apply_requested = pyqtSignal(str, str)  # (content, task_type)
    undo_requested = pyqtSignal()
    insert_at_cursor_requested = pyqtSignal(str)
    replace_selection_requested = pyqtSignal(str)
    action_executed_signal = pyqtSignal(str)
    model_changed = pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.worker = None
        self.last_ai_response = ""
        self.current_task_type = "general"
        self.get_active_doc_text_func = None
        self.get_active_editor_widget_func = None
        self.get_all_docs_context_func = None

        # 설정 로드
        self.config = GGUFConfigManager.load_config()
        self.current_folder = self.config.get("gguf_folder", "")
        self.models_list = []
        self.is_cloud_mode = True  # 기본: 특권 OAuth 클라우드 엔진 (빠르고 정확)

        self._init_ui()
        self._refresh_model_list()

    def set_doc_context_provider(self, text_func: Callable, editor_func: Optional[Callable] = None, all_docs_func: Optional[Callable] = None):
        """현재 활성화된 에디터 및 전체 열린 탭 문서 컨텍스트 콜백 등록"""
        self.get_active_doc_text_func = text_func
        self.get_active_editor_widget_func = editor_func
        self.get_all_docs_context_func = all_docs_func

    def clear_chat_history(self):
        """AI 대화창 내역 초기화"""
        self._set_welcome_message()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(6)

        # 1. 헤더: 듀얼 엔진 모드 선택 (클라우드 특권 OAuth vs 로컬 GGUF 보안)
        header_box = QVBoxLayout()
        top_row = QHBoxLayout()
        lbl_title = QLabel("⚡ Free Office AI Copilot")
        lbl_title.setStyleSheet("font-size: 13px; font-weight: bold; color: #818CF8;")
        top_row.addWidget(lbl_title)
        top_row.addStretch()

        self.btn_folder = QPushButton("📁 GGUF 폴더")
        self.btn_folder.setToolTip("로컬 오프라인 GGUF 모델 폴더를 변경합니다.")
        self.btn_folder.setStyleSheet("font-size: 10px; padding: 2px 6px;")
        self.btn_folder.clicked.connect(self._on_choose_folder)
        top_row.addWidget(self.btn_folder)
        header_box.addLayout(top_row)

        # 엔진 선택 라디오 바
        engine_row = QHBoxLayout()
        self.rb_cloud = QRadioButton("🚀 클라우드 (특권 OAuth)")
        self.rb_local = QRadioButton("🛡️ 로컬 보안 (GGUF)")
        self.rb_cloud.setChecked(True)

        engine_group = QButtonGroup(self)
        engine_group.addButton(self.rb_cloud)
        engine_group.addButton(self.rb_local)
        self.rb_cloud.toggled.connect(self._on_engine_toggled)

        engine_row.addWidget(self.rb_cloud)
        engine_row.addWidget(self.rb_local)
        header_box.addLayout(engine_row)

        # 모델 콤보박스
        self.combo_model = QComboBox()
        self.combo_model.setStyleSheet("""
            QComboBox {
                background-color: #0F172A;
                color: #F8FAFC;
                border: 1px solid #475569;
                border-radius: 4px;
                padding: 3px 8px;
                font-size: 11px;
            }
        """)
        self.combo_model.currentIndexChanged.connect(self._on_model_selection_changed)
        header_box.addWidget(self.combo_model)
        layout.addLayout(header_box)

        # 2. 한컴 역설계 특화 프리셋 버튼 바 (PUBLIC, 학술 교정, 표, 자연어 조작)
        preset_grid = QVBoxLayout()
        preset_grid.setSpacing(4)

        row1 = QHBoxLayout()
        row1.setSpacing(4)
        btn_public = QPushButton("🏛️ 공문서 기안 (PUBLIC)")
        btn_public.setToolTip("대한민국 정부·공공기관 표준(두문-본문-결문 및 1. 가. (1))으로 기안문을 작성합니다.")
        btn_public.setStyleSheet("background-color: #4338CA; color: white; font-weight: bold; font-size: 10.5px; padding: 5px;")
        btn_public.clicked.connect(lambda: self._trigger_preset("public_draft"))
        row1.addWidget(btn_public)

        btn_academic = QPushButton("🎓 학술 논문/보고서 교정")
        btn_academic.setToolTip("연구 논문, 학술 보고서에 맞춘 최고 수준의 학술적 어조와 인용 규격으로 교정합니다.")
        btn_academic.setStyleSheet("background-color: #4F46E5; color: white; font-weight: bold; font-size: 10.5px; padding: 5px;")
        btn_academic.clicked.connect(lambda: self._trigger_preset("academic_polish"))
        row1.addWidget(btn_academic)
        preset_grid.addLayout(row1)

        row2 = QHBoxLayout()
        row2.setSpacing(4)
        btn_table = QPushButton("📊 스마트 표 생성")
        btn_table.setToolTip("입력한 데이터나 주제를 한컴 OWPML 호환 2D 표로 생성합니다.")
        btn_table.setStyleSheet("font-size: 10.5px; padding: 4px;")
        btn_table.clicked.connect(lambda: self._trigger_preset("table"))
        row2.addWidget(btn_table)

        btn_action = QPushButton("⚡ 자연어 오피스 조작")
        btn_action.setToolTip("자연어로 문서 여백, 표 생성, 문단 정렬을 직접 조작합니다.")
        btn_action.setStyleSheet("font-size: 10.5px; padding: 4px;")
        btn_action.clicked.connect(lambda: self._trigger_preset("action_command"))
        row2.addWidget(btn_action)

        btn_sum = QPushButton("📋 요약")
        btn_sum.setStyleSheet("font-size: 10.5px; padding: 4px;")
        btn_sum.clicked.connect(lambda: self._trigger_preset("summarize"))
        row2.addWidget(btn_sum)
        preset_grid.addLayout(row2)

        layout.addLayout(preset_grid)

        # 3. 대화 및 응답 표시창
        self.chat_history = QTextEdit()
        self.chat_history.setReadOnly(True)
        self.chat_history.setFont(QFont("맑은 고딕", 10))
        self.chat_history.setStyleSheet("""
            QTextEdit {
                background-color: #0B1120;
                color: #F8FAFC;
                border: 1px solid #1E293B;
                border-radius: 6px;
                padding: 10px;
                line-height: 1.5;
            }
        """)
        self._set_welcome_message()
        layout.addWidget(self.chat_history)

        # 4. 진행 상태 바
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 0)
        self.progress_bar.setFixedHeight(3)
        self.progress_bar.setTextVisible(False)
        self.progress_bar.hide()
        layout.addWidget(self.progress_bar)

        # 5. 본문 직접 반영 알림 및 원클릭 액션 바
        action_bar = QHBoxLayout()
        action_bar.setSpacing(4)

        self.btn_insert_cursor = QPushButton("📥 커서에 삽입")
        self.btn_insert_cursor.setStyleSheet("background-color: #334155; color: white; font-size: 10.5px; padding: 5px;")
        self.btn_insert_cursor.setEnabled(False)
        self.btn_insert_cursor.clicked.connect(self._on_insert_cursor_clicked)
        action_bar.addWidget(self.btn_insert_cursor)

        self.btn_replace_selection = QPushButton("🔄 선택 영역 대체")
        self.btn_replace_selection.setStyleSheet("background-color: #334155; color: white; font-size: 10.5px; padding: 5px;")
        self.btn_replace_selection.setEnabled(False)
        self.btn_replace_selection.clicked.connect(self._on_replace_selection_clicked)
        action_bar.addWidget(self.btn_replace_selection)

        self.btn_copy = QPushButton("📋 복사")
        self.btn_copy.setStyleSheet("font-size: 10.5px; padding: 5px;")
        self.btn_copy.setEnabled(False)
        self.btn_copy.clicked.connect(self._on_copy_clicked)
        action_bar.addWidget(self.btn_copy)

        self.btn_undo = QPushButton("↩️ 실행 취소")
        self.btn_undo.setStyleSheet("background-color: #E11D48; color: white; font-weight: bold; font-size: 10.5px; padding: 5px;")
        self.btn_undo.setEnabled(False)
        self.btn_undo.clicked.connect(self._on_undo_clicked)
        action_bar.addWidget(self.btn_undo)

        layout.addLayout(action_bar)

        # 6. 사용자 입력창
        self.input_edit = QTextEdit()
        self.input_edit.setFont(QFont("맑은 고딕", 10))
        self.input_edit.setMaximumHeight(75)
        self.input_edit.setPlaceholderText("명령을 입력하세요... (예: '여백을 좁게 해줘', '3행 4열 표 생성', '선택 문단 학술 교정')")
        self.input_edit.setStyleSheet("""
            QTextEdit {
                background-color: #0F172A;
                color: #F8FAFC;
                border: 1px solid #334155;
                border-radius: 6px;
                padding: 6px;
            }
        """)
        layout.addWidget(self.input_edit)

        # 6.5 반영 방식 옵션 (즉시 자동 반영 vs 미리보기 확인 후 수동 반영)
        mode_bar = QHBoxLayout()
        self.chk_auto_apply = QCheckBox("⚡ 응답 완료 시 본문 즉시 반영 (해제 시 미리보기 후 수동 적용)")
        self.chk_auto_apply.setChecked(True)
        self.chk_auto_apply.setStyleSheet("color: #94A3B8; font-size: 9.5pt;")
        mode_bar.addWidget(self.chk_auto_apply)
        layout.addLayout(mode_bar)

        # 7. 전송 및 취소 버튼
        bottom_bar = QHBoxLayout()
        self.btn_send = QPushButton("🚀 AI 실행 및 본문 반영")
        self.btn_send.setStyleSheet("background-color: #4F46E5; color: white; font-weight: bold; padding: 7px 14px; font-size: 11px;")
        self.btn_send.clicked.connect(self._on_send_clicked)
        bottom_bar.addWidget(self.btn_send)

        self.btn_cancel = QPushButton("중지")
        self.btn_cancel.setEnabled(False)
        self.btn_cancel.setStyleSheet("font-size: 11px; padding: 7px 10px;")
        self.btn_cancel.clicked.connect(self._on_cancel_clicked)
        bottom_bar.addWidget(self.btn_cancel)
        layout.addLayout(bottom_bar)

    def _set_welcome_message(self):
        self.chat_history.clear()
        html = (
            "<div style='color: #818CF8; font-size: 11pt; font-weight: 600; line-height: 1.5; margin: 2px 0;'>"
            "자유로운 AI 오피스에 오신 것을 환영합니다.<br>"
            "<span style='color: #94A3B8; font-size: 9.5pt; font-weight: normal;'>"
            "• 한컴 OWPML 표준 Semantic AST 분석 엔진 가동 중<br>"
            "• 상단 프리셋 또는 자연어로 문서 편집 및 기안을 명령하십시오."
            "</span>"
            "</div><hr style='border: 1px solid #1E293B;'><br>"
        )
        self.chat_history.setHtml(html)

    def _on_engine_toggled(self, checked: bool):
        self.is_cloud_mode = self.rb_cloud.isChecked()
        self._refresh_model_list()

    def _on_choose_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "GGUF 모델 폴더 선택", self.current_folder)
        if folder:
            self.current_folder = folder
            self.config["gguf_folder"] = folder
            GGUFConfigManager.save_config(self.config)
            self._refresh_model_list()

    def _refresh_model_list(self):
        self.combo_model.blockSignals(True)
        self.combo_model.clear()

        if self.is_cloud_mode:
            self.btn_folder.setEnabled(False)
            for m in MODEL_PRIORITY_LIST:
                self.combo_model.addItem(f"Cloud: {m}", m)
            self.combo_model.setCurrentIndex(0)
            self.model_changed.emit("Cloud: " + MODEL_PRIORITY_LIST[0])
        else:
            self.btn_folder.setEnabled(True)
            self.models_list = scan_gguf_models(self.current_folder)
            if not self.models_list:
                self.combo_model.addItem("GGUF 파일 없음 (폴더 선택)", "")
                self.combo_model.setEnabled(False)
            else:
                self.combo_model.setEnabled(True)
                for m in self.models_list:
                    self.combo_model.addItem(m["label"], m["path"])
                self.combo_model.setCurrentIndex(0)
                self.model_changed.emit(self.models_list[0]["filename"])

        self.combo_model.blockSignals(False)

    def _on_model_selection_changed(self, index: int):
        if self.is_cloud_mode:
            m_name = self.combo_model.currentData() or "Cloud Model"
            self.model_changed.emit("Cloud: " + str(m_name))
        else:
            if 0 <= index < len(self.models_list):
                selected = self.models_list[index]
                self.config["selected_model"] = selected["filename"]
                GGUFConfigManager.save_config(self.config)
                self.model_changed.emit(selected["filename"])

    def get_selected_model_name(self) -> str:
        if self.is_cloud_mode:
            return "Gemini (특권 OAuth)"
        idx = self.combo_model.currentIndex()
        if 0 <= idx < len(self.models_list):
            return self.models_list[idx]["filename"]
        return "GGUF 모델 없음"

    def _append_system_msg(self, text: str):
        msg_html = f"<div style='color: #818CF8; margin: 4px 0;'><b>[AI 시스템]</b><br>{text.replace(chr(10), '<br>')}</div><br>"
        self.chat_history.append(msg_html)

    def _append_user_msg(self, text: str):
        msg_html = f"<div style='color: #38BDF8; margin: 4px 0;'><b>[사용자 명령]</b><br>{text.replace(chr(10), '<br>')}</div><br>"
        self.chat_history.append(msg_html)

    def _append_ai_msg(self, text: str):
        msg_html = f"<div style='color: #F8FAFC; margin: 4px 0;'><b>[AI 수행 보고]</b><br>{text.replace(chr(10), '<br>')}</div><hr style='border: 1px solid #1E293B;'><br>"
        self.chat_history.append(msg_html)

    def _get_semantic_context(self) -> str:
        """활성 에디터의 Semantic AST 마크다운 컨텍스트 획득"""
        if self.get_active_editor_widget_func:
            editor_widget = self.get_active_editor_widget_func()
            text_edit = getattr(editor_widget, "text_edit", None)
            if text_edit:
                ast_ctx = SemanticASTExtractor.extract_from_editor(text_edit)
                return ast_ctx.to_prompt_markdown()
        return ""

    def _trigger_preset(self, task_type: str):
        self.current_task_type = task_type
        user_input = self.input_edit.toPlainText().strip()
        doc_text = self.get_active_doc_text_func() if self.get_active_doc_text_func else ""
        semantic_md = self._get_semantic_context()

        prompt = AIOfficeAssistant.build_prompt_with_context(
            task_type=task_type,
            user_request=user_input or "현재 문서 기반 작성",
            document_text=doc_text,
            semantic_context_md=semantic_md
        )

        display_label = {
            "public_draft": f"🏛️ 공문서 기안문 작성 ({user_input or '표준 양식'})",
            "academic_polish": f"🎓 학술 논문/보고서 정밀 교정",
            "table": f"📊 스마트 표 생성 및 본문 삽입 ({user_input or '문서 기반'})",
            "action_command": f"⚡ 자연어 오피스 조작: \"{user_input}\"",
            "summarize": "📋 문서 핵심 요약 보고서 작성",
            "translate": "🌐 전문 번역 명령"
        }.get(task_type, task_type)

        self._append_user_msg(display_label)
        self._start_ai_worker(prompt)

    def _build_multi_tab_context(self, user_input: str) -> str:
        """사용자 명령에 '@파일명' 또는 '@전체문서'가 포함된 경우 열린 다른 탭의 문서 내용을 근거 컨텍스트로 결합합니다."""
        if not self.get_all_docs_context_func or "@" not in user_input:
            return ""
        try:
            all_docs = self.get_all_docs_context_func() or {}
            sections = []
            include_all = "@전체" in user_input or "@all" in user_input.lower()
            for fname, text in all_docs.items():
                stem = os.path.splitext(fname)[0]
                if include_all or f"@{fname}" in user_input or f"@{stem}" in user_input:
                    if text and text.strip():
                        sections.append(f"#### [참조 문서: {fname}]\n{text.strip()[:3500]}")
            if sections:
                return "\n### [다중 탭 교차 참조 컨텍스트]\n" + "\n\n".join(sections)
        except Exception:
            pass
        return ""

    def _on_send_clicked(self):
        user_input = self.input_edit.toPlainText().strip()
        if not user_input:
            return

        self.current_user_request = user_input
        doc_text = self.get_active_doc_text_func() if self.get_active_doc_text_func else ""
        semantic_md = self._get_semantic_context()
        cross_ref_md = self._build_multi_tab_context(user_input)
        if cross_ref_md:
            semantic_md = (semantic_md + "\n" + cross_ref_md).strip()

        # 태스크 유형 지능형 판별 (그래프, 표, 기안, 교정, 일반 작성)
        if any(k in user_input for k in ("그래프", "차트", "플롯", "도표", "chart", "graph", "plot")):
            self.current_task_type = "chart"
        elif any(k in user_input for k in ("표 생성", "표 만들어", "표 삽입", "표 작성", "테이블", "table")):
            self.current_task_type = "table"
        elif any(k in user_input for k in ("여백", "정렬", "글자 크기", "폰트")):
            self.current_task_type = "action_command"
        elif any(k in user_input for k in ("기안", "공문서")):
            self.current_task_type = "public_draft"
        elif any(k in user_input for k in ("교정", "학술", "다듬어", "윤문")):
            self.current_task_type = "academic_polish"
        elif any(k in user_input for k in ("요약", "정리")):
            self.current_task_type = "summarize"
        else:
            self.current_task_type = "direct_apply"

        prompt = AIOfficeAssistant.build_prompt_with_context(
            task_type=self.current_task_type,
            user_request=user_input,
            document_text=doc_text,
            semantic_context_md=semantic_md
        )

        self._append_user_msg(user_input)
        self.input_edit.clear()
        self._start_ai_worker(prompt)

    def _start_ai_worker(self, prompt: str):
        self.btn_send.setEnabled(False)
        self.btn_cancel.setEnabled(True)
        self.btn_undo.setEnabled(False)
        self.btn_insert_cursor.setEnabled(False)
        self.btn_replace_selection.setEnabled(False)
        self.btn_copy.setEnabled(False)
        self.progress_bar.show()

        if self.is_cloud_mode:
            # 클라우드 특권 OAuth 엔진
            model_name = self.combo_model.currentData() or "Gemini 3.8 Flash (High)"
            self.worker = AIWorkerThread(prompt=prompt, model_name=model_name)
            self.worker.finished_signal.connect(self._on_worker_finished)
            self.worker.error_signal.connect(self._on_worker_error)
            self.worker.start()
        else:
            # 로컬 GGUF 오프라인 엔진
            idx = self.combo_model.currentIndex()
            if not (0 <= idx < len(self.models_list)):
                self._on_worker_error("유효한 GGUF 모델이 없습니다.")
                return
            model_path = self.models_list[idx]["path"]
            system_instruction = (
                "당신은 최고 수준의 대한민국 AI 오피스 어시스턴트입니다.\n"
                "사용자는 '조대훈 교수님'이며, 항상 정중하고 품격 있는 어조로 문서 편집/작성 요청을 즉시 완벽하게 수행합니다."
            )
            self.worker = GGUFWorkerThread(
                model_path=model_path,
                user_prompt=prompt,
                system_prompt=system_instruction
            )
            self.worker.finished_signal.connect(self._on_worker_finished)
            self.worker.error_signal.connect(self._on_worker_error)
            self.worker.start()

    def _on_worker_finished(self, response_text: str):
        self.last_ai_response = response_text
        self.progress_bar.hide()
        self.btn_send.setEnabled(True)
        self.btn_cancel.setEnabled(False)
        self.btn_copy.setEnabled(True)
        self.btn_insert_cursor.setEnabled(True)
        self.btn_replace_selection.setEnabled(True)

        # 1. HAction 자연어 조작 명령 감지 및 즉시 실행
        action_executed = False
        if self.get_active_editor_widget_func:
            editor_widget = self.get_active_editor_widget_func()
            if editor_widget:
                action_executed, act_msg = HwpActionRunner.parse_and_execute(editor_widget, response_text)
                if action_executed:
                    self._append_system_msg(act_msg)
                    self.action_executed_signal.emit(act_msg)

        # 2. 차트/그래프 감지 및 렌더링
        chart_img_path = None
        clean_text = response_text
        try:
            from core.chart_generator import ChartGenerator
        except ImportError:
            from app.core.chart_generator import ChartGenerator

        req_prompt = getattr(self, "current_user_request", "")
        if self.current_task_type == "chart" or ChartGenerator.has_chart_spec(response_text) or any(k in req_prompt for k in ("그래프", "차트", "플롯", "도표", "chart", "graph")):
            chart_img_path, clean_text = ChartGenerator.render_from_ai_response(response_text, req_prompt)

        # 3. 본문 삽입용 최종 페이로드 포맷팅
        if chart_img_path and os.path.isfile(chart_img_path):
            norm_path = chart_img_path.replace("\\", "/")
            exp_html = f"<p style='margin-top: 8px; line-height: 1.6;'>{clean_text.replace(chr(10), '<br>')}</p>" if clean_text else ""
            payload = (
                f'<p align="center" style="margin: 14px 0;">'
                f'<img src="{norm_path}" width="540" style="max-width: 100%; height: auto; border: 1px solid #CBD5E1; border-radius: 6px;"/>'
                f'</p>{exp_html}'
            )
            # 코파일럿 채팅창에 차트 썸네일 미리보기 표시
            self._append_ai_msg(
                f"<div align='center' style='margin: 8px 0;'>"
                f"<img src='{norm_path}' width='260' style='border-radius: 4px; border: 1px solid #334155;'/>"
                f"</div><br>{clean_text}"
            )
        else:
            payload = self._get_formatted_insert_payload()
            self._append_ai_msg(response_text)

        # 4. 반영 모드 확인: 즉시 반영 체크 시 본문 자동 반영, 해제 시 미리보기 후 수동 버튼으로 반영
        if not hasattr(self, "chk_auto_apply") or self.chk_auto_apply.isChecked():
            self.direct_apply_requested.emit(payload, self.current_task_type)
            self._append_system_msg(
                f"✅ <b>AI 결과(텍스트/표/그래프)가 본문 편집창에 직접 반영(편집)되었습니다.</b><br>"
                f"되돌리시려면 아래 [↩️ 실행 취소]를 누르십시오."
            )
            self.btn_undo.setEnabled(True)
        else:
            self._append_system_msg(
                f"👁️ <b>미리보기 모드:</b> 위 결과를 검토하신 뒤 [📥 커서에 삽입] 또는 [🔄 선택 영역 대체] 버튼으로 반영하십시오."
            )

    def _on_worker_error(self, err_msg: str):
        self._append_system_msg(f"오류가 발생했습니다: {err_msg}")
        self.progress_bar.hide()
        self.btn_send.setEnabled(True)
        self.btn_cancel.setEnabled(False)

    def _on_cancel_clicked(self):
        if self.worker:
            self.worker.cancel()
            self.worker.terminate()
        self.progress_bar.hide()
        self.btn_send.setEnabled(True)
        self.btn_cancel.setEnabled(False)
        self._append_system_msg("작업이 취소되었습니다.")

    def _on_copy_clicked(self):
        if self.last_ai_response:
            QApplication.clipboard().setText(self.last_ai_response)
            QMessageBox.information(self, "복사 완료", "AI 결과가 클립보드에 복사되었습니다.")

    def _on_undo_clicked(self):
        self.undo_requested.emit()
        self.btn_undo.setEnabled(False)
        self._append_system_msg("↩️ 본문 내용이 이전 상태로 안전하게 복원되었습니다.")

    def _on_insert_cursor_clicked(self):
        if self.last_ai_response:
            payload = self._get_formatted_insert_payload()
            self.insert_at_cursor_requested.emit(payload)

    def _on_replace_selection_clicked(self):
        if self.last_ai_response:
            self.replace_selection_requested.emit(self.last_ai_response)

    def _get_formatted_insert_payload(self) -> str:
        """마크다운 표(|---|) 및 서식을 감지하여 HTML table 및 서식 코드로 지능형 변환"""
        text = self.last_ai_response.strip()
        lines = text.split("\n")
        table_lines_idx = [i for i, l in enumerate(lines) if l.strip().startswith("|") and l.strip().endswith("|")]

        if len(table_lines_idx) >= 3:
            pre_lines = lines[:table_lines_idx[0]]
            tbl_lines = [lines[idx].strip() for idx in table_lines_idx]
            post_lines = lines[table_lines_idx[-1] + 1:]

            headers = [c.strip() for c in tbl_lines[0].split("|")[1:-1]]
            rows = []
            for r_line in tbl_lines[2:]:
                row_cells = [c.strip() for c in r_line.split("|")[1:-1]]
                if row_cells:
                    rows.append(row_cells)

            if headers and rows:
                tbl_html = [
                    '<table border="1" cellpadding="6" cellspacing="0" '
                    'style="border-collapse: collapse; width: 100%; margin: 12px 0; border: 1px solid #475569; background-color: #FFFFFF;">'
                ]
                tbl_html.append('<tr>')
                for h in headers:
                    tbl_html.append(f'<th style="border: 1px solid #CBD5E1; padding: 6px; background-color: #F1F5F9; color: #1E293B; font-weight: bold;">{h}</th>')
                tbl_html.append('</tr>')
                for r in rows:
                    tbl_html.append('<tr>')
                    for cell in r:
                        tbl_html.append(f'<td style="border: 1px solid #CBD5E1; padding: 6px; color: #0F172A;">{cell}</td>')
                    tbl_html.append('</tr>')
                tbl_html.append('</table>')

                parts = []
                if pre_lines and "".join(pre_lines).strip():
                    parts.append("<p>" + "<br>".join(pre_lines).strip() + "</p>")
                parts.append("".join(tbl_html))
                if post_lines and "".join(post_lines).strip():
                    parts.append("<p>" + "<br>".join(post_lines).strip() + "</p>")
                return "\n".join(parts)

        # 복수 문단 마크다운인 경우 HTML <p>로 정리
        paragraphs = text.split("\n\n")
        if len(paragraphs) > 1:
            return "".join(f"<p style='line-height: 1.6; margin: 6px 0;'>{p.replace(chr(10), '<br>')}</p>" for p in paragraphs if p.strip())

        return text
