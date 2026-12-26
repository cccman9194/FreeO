# -*- coding: utf-8 -*-
"""
main_window.py - Free Office (자유 AI 오피스) 상용 수준 통합 메인 윈도우
한컴 HWPX · MS Office (Word, Excel, PPTX) · Adobe Acrobat PDF 표준 벤치마크 메뉴 및 도구 체계 완비
"""

import os
import sys
import json
from datetime import datetime
from pathlib import Path
from typing import Optional

from PyQt6.QtWidgets import (
    QMainWindow, QTabWidget, QSplitter, QFileDialog, QMessageBox, 
    QStatusBar, QLabel, QMenuBar, QMenu, QToolBar, QApplication,
    QFontDialog
)
from PyQt6.QtGui import QAction, QIcon, QKeySequence, QTextCursor, QTextTable
from PyQt6.QtCore import Qt, QTimer

try:
    from ui.theme import DARK_THEME_QSS, LIGHT_THEME_QSS
    from ui.editors.hwpx_editor import HWPXEditorWidget
    from ui.editors.docx_editor import DOCXEditorWidget
    from ui.editors.xlsx_editor import XLSXEditorWidget
    from ui.editors.pptx_editor import PPTXEditorWidget
    from ui.editors.pdf_editor import PDFEditorWidget
    from ui.ai_copilot_panel import AICopilotPanel
    from ui.new_doc_dialog import NewDocumentDialog
    from ui.find_replace_dialog import FindReplaceDialog
    from ui.doc_stats_dialog import DocumentStatisticsDialog
    from ui.shortcuts_dialog import ShortcutsGuideDialog
    from core.converter import DocumentConverter
except ImportError:
    from .theme import DARK_THEME_QSS, LIGHT_THEME_QSS
    from .editors.hwpx_editor import HWPXEditorWidget
    from .editors.docx_editor import DOCXEditorWidget
    from .editors.xlsx_editor import XLSXEditorWidget
    from .editors.pptx_editor import PPTXEditorWidget
    from .editors.pdf_editor import PDFEditorWidget
    from .ai_copilot_panel import AICopilotPanel
    from .new_doc_dialog import NewDocumentDialog
    from .find_replace_dialog import FindReplaceDialog
    from .doc_stats_dialog import DocumentStatisticsDialog
    from .shortcuts_dialog import ShortcutsGuideDialog
    from ..core.converter import DocumentConverter


def get_app_base_dir() -> str:
    """Returns the root directory of the application in both frozen and script modes."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def get_app_samples_dir() -> str:
    """
    Returns a valid, writable samples directory on ANY computer.
    Guarantees zero-crash operation on other PCs without drive D:\\.
    """
    base_dir = get_app_base_dir()

    # 1. Next to executable or project root
    cand1 = os.path.join(base_dir, "samples")
    if os.path.exists(cand1):
        return cand1

    # 2. Inside _internal (PyInstaller onedir distribution)
    cand2 = os.path.join(base_dir, "_internal", "samples")
    if os.path.exists(cand2):
        return cand2

    # 3. PyInstaller onefile temp folder
    if hasattr(sys, '_MEIPASS'):
        cand3 = os.path.join(sys._MEIPASS, "samples")
        if os.path.exists(cand3):
            return cand3

    # 4. Fallback: User Documents (always exists and writable on any Windows machine)
    user_docs = os.path.join(os.path.expanduser("~"), "Documents", "Free Office", "samples")
    try:
        os.makedirs(user_docs, exist_ok=True)
        return user_docs
    except Exception:
        pass

    # 5. Fallback: LocalAppData
    local_app = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "Free Office", "samples")
    try:
        os.makedirs(local_app, exist_ok=True)
        return local_app
    except Exception:
        pass

    return base_dir


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Free Office 3.1 - 상용 AI 오피스 스위트 (한컴 HWP/HWPX · MS Word · Excel · PPT · PDF)")
        self.resize(1420, 920)
        self.is_dark_theme = True
        self._dirty_editors = set()
        self._recent_files = self._load_recent_files()
        self.setAcceptDrops(True)

        self._init_ui()
        self._setup_menus()
        self._setup_statusbar()
        self._apply_theme()

        # 2분 간격 자동 저장 타이머 (비정상 종료 데이터 보호)
        self._autosave_timer = QTimer(self)
        self._autosave_timer.timeout.connect(self._run_autosave_backup)
        self._autosave_timer.start(120_000)

        # 시작 시 기본 문서 자동 오픈 (새_한글_문서.hwpx)
        sample_dir = get_app_samples_dir()
        try:
            os.makedirs(sample_dir, exist_ok=True)
        except Exception:
            pass

        default_hwpx = os.path.join(sample_dir, "새_한글_문서.hwpx")
        if not os.path.exists(default_hwpx):
            # Also check _internal/samples/새_한글_문서.hwpx if sample_dir was redirected
            internal_hwpx = os.path.join(get_app_base_dir(), "_internal", "samples", "새_한글_문서.hwpx")
            if os.path.exists(internal_hwpx):
                try:
                    import shutil
                    shutil.copy2(internal_hwpx, default_hwpx)
                except Exception:
                    default_hwpx = internal_hwpx
            else:
                try:
                    from core.hwpx_engine import HWPXDocument
                    doc = HWPXDocument.create_blank(default_hwpx, "새 한글 문서")
                    doc.save(default_hwpx)
                except Exception:
                    try:
                        from app.core.hwpx_engine import HWPXDocument
                        doc = HWPXDocument.create_blank(default_hwpx, "새 한글 문서")
                        doc.save(default_hwpx)
                    except Exception:
                        pass
        if os.path.exists(default_hwpx):
            self.open_file(default_hwpx)

    def _init_ui(self):
        # 메인 스플리터 (좌: 문서 탭 작업공간, 우: AI Copilot 패널)
        self.splitter = QSplitter(Qt.Orientation.Horizontal)

        # 문서 탭 위젯
        self.doc_tabs = QTabWidget()
        self.doc_tabs.setTabsClosable(True)
        self.doc_tabs.tabCloseRequested.connect(self._on_tab_close_requested)
        self.doc_tabs.currentChanged.connect(self._on_active_tab_changed)
        self.splitter.addWidget(self.doc_tabs)

        # AI Copilot 패널
        self.ai_panel = AICopilotPanel()
        self.ai_panel.set_doc_context_provider(
            self._get_active_doc_text,
            self._get_active_editor,
            self._get_all_open_docs_context,
        )
        self.ai_panel.insert_at_cursor_requested.connect(self._insert_ai_at_cursor)
        self.ai_panel.replace_selection_requested.connect(self._replace_ai_selection)
        self.ai_panel.direct_apply_requested.connect(self._on_ai_direct_apply)
        self.ai_panel.undo_requested.connect(self._on_ai_undo)
        self.ai_panel.model_changed.connect(self._on_ai_model_changed)
        self.splitter.addWidget(self.ai_panel)

        # 화면 분할 비율 설정 (문서: 74%, AI: 26%)
        self.splitter.setSizes([1020, 360])
        self.setCentralWidget(self.splitter)

    # ==========================================
    # 상용 오피스급 표준 메뉴 바 구성
    # ==========================================

    def _setup_menus(self):
        menubar = self.menuBar()
        menubar.clear()

        # ----------------------------------------------------
        # 1. 파일 메뉴 (File)
        # ----------------------------------------------------
        file_menu = menubar.addMenu("파일(&F)")

        act_new = QAction("새로 만들기(&N)...", self)
        act_new.setShortcut(QKeySequence("Ctrl+N"))
        act_new.triggered.connect(self._show_new_doc_dialog)
        file_menu.addAction(act_new)

        act_open = QAction("열기(&O)...", self)
        act_open.setShortcut(QKeySequence("Ctrl+O"))
        act_open.triggered.connect(self._open_file_dialog)
        file_menu.addAction(act_open)

        self.recent_menu = file_menu.addMenu("🕒 최근 열린 문서(&R)")
        self._refresh_recent_menu()

        act_save = QAction("저장(&S)", self)
        act_save.setShortcut(QKeySequence("Ctrl+S"))
        act_save.triggered.connect(self._save_active_doc)
        file_menu.addAction(act_save)

        act_save_as = QAction("다른 이름으로 저장(&A)...", self)
        act_save_as.setShortcut(QKeySequence("Ctrl+Shift+S"))
        act_save_as.triggered.connect(self._save_as_active_doc)
        file_menu.addAction(act_save_as)

        file_menu.addSeparator()

        act_print = QAction("🖨️ 인쇄(&P)...", self)
        act_print.setShortcut(QKeySequence("Ctrl+P"))
        act_print.triggered.connect(self._print_active_doc)
        file_menu.addAction(act_print)

        act_preview = QAction("인쇄 미리보기(&V)...", self)
        act_preview.triggered.connect(self._print_preview_active_doc)
        file_menu.addAction(act_preview)

        act_export_pdf = QAction("📕 PDF로 내보내기(&E)...", self)
        act_export_pdf.triggered.connect(self._export_pdf_active_doc)
        file_menu.addAction(act_export_pdf)

        file_menu.addSeparator()

        act_stats = QAction("📊 문서 정보 및 통계 (Ctrl+Q, I)...", self)
        act_stats.setShortcut(QKeySequence("Ctrl+Q, I"))
        act_stats.triggered.connect(self._open_doc_stats_dialog)
        file_menu.addAction(act_stats)

        file_menu.addSeparator()

        act_close_tab = QAction("현재 탭 닫기(&W)", self)
        act_close_tab.setShortcut(QKeySequence("Ctrl+W"))
        act_close_tab.triggered.connect(lambda: self._on_tab_close_requested(self.doc_tabs.currentIndex()))
        file_menu.addAction(act_close_tab)

        act_close_all = QAction("모든 탭 닫기", self)
        act_close_all.triggered.connect(self._close_all_tabs)
        file_menu.addAction(act_close_all)

        file_menu.addSeparator()

        act_exit = QAction("종료(&X)", self)
        act_exit.setShortcut(QKeySequence("Alt+F4"))
        act_exit.triggered.connect(self.close)
        file_menu.addAction(act_exit)

        # ----------------------------------------------------
        # 2. 편집 메뉴 (Edit)
        # ----------------------------------------------------
        edit_menu = menubar.addMenu("편집(&E)")

        act_undo = QAction("실행 취소(&U)", self)
        act_undo.setShortcut(QKeySequence("Ctrl+Z"))
        act_undo.triggered.connect(self._undo_active_doc)
        edit_menu.addAction(act_undo)

        act_redo = QAction("다시 실행(&R)", self)
        act_redo.setShortcut(QKeySequence("Ctrl+Y"))
        act_redo.triggered.connect(self._redo_active_doc)
        edit_menu.addAction(act_redo)

        edit_menu.addSeparator()

        act_cut = QAction("잘라내기(&T)", self)
        act_cut.setShortcut(QKeySequence("Ctrl+X"))
        act_cut.triggered.connect(self._cut_active_doc)
        edit_menu.addAction(act_cut)

        act_copy = QAction("복사(&C)", self)
        act_copy.setShortcut(QKeySequence("Ctrl+C"))
        act_copy.triggered.connect(self._copy_active_doc)
        edit_menu.addAction(act_copy)

        act_paste = QAction("붙여넣기(&P)", self)
        act_paste.setShortcut(QKeySequence("Ctrl+V"))
        act_paste.triggered.connect(self._paste_active_doc)
        edit_menu.addAction(act_paste)

        act_select_all = QAction("모두 선택(&A)", self)
        act_select_all.setShortcut(QKeySequence("Ctrl+A"))
        act_select_all.triggered.connect(self._select_all_active_doc)
        edit_menu.addAction(act_select_all)

        edit_menu.addSeparator()

        act_find = QAction("🔍 찾기(&F)...", self)
        act_find.setShortcut(QKeySequence("Ctrl+F"))
        act_find.triggered.connect(self._find_active_doc)
        edit_menu.addAction(act_find)

        act_replace = QAction("🔄 바꾸기(&H)...", self)
        act_replace.setShortcut(QKeySequence("Ctrl+H"))
        act_replace.triggered.connect(self._replace_active_doc)
        edit_menu.addAction(act_replace)

        # ----------------------------------------------------
        # 3. 보기 메뉴 (View)
        # ----------------------------------------------------
        view_menu = menubar.addMenu("보기(&V)")

        act_toggle_ai = QAction("⚡ AI 코파일럿 패널 토글", self)
        act_toggle_ai.setShortcut(QKeySequence("Ctrl+Space"))
        act_toggle_ai.triggered.connect(self._toggle_ai_panel)
        view_menu.addAction(act_toggle_ai)

        act_theme = QAction("🌓 테마 전환 (다크 / 라이트 모드)", self)
        act_theme.setShortcut(QKeySequence("Ctrl+T"))
        act_theme.triggered.connect(self._toggle_theme)
        view_menu.addAction(act_theme)

        # ----------------------------------------------------
        # 4. 서식 메뉴 (Format - 한컴/MS Word 표준)
        # ----------------------------------------------------
        format_menu = menubar.addMenu("서식(&J)")

        act_font_dlg = QAction("글자 모양(글꼴 설정)(&F)...", self)
        act_font_dlg.setShortcut(QKeySequence("Alt+L"))
        act_font_dlg.triggered.connect(self._open_font_dialog)
        format_menu.addAction(act_font_dlg)

        format_menu.addSeparator()

        act_bold = QAction("굵게(&B)", self)
        act_bold.setShortcut(QKeySequence("Ctrl+B"))
        act_bold.triggered.connect(self._toggle_bold)
        format_menu.addAction(act_bold)

        act_italic = QAction("기울임(&I)", self)
        act_italic.setShortcut(QKeySequence("Ctrl+I"))
        act_italic.triggered.connect(self._toggle_italic)
        format_menu.addAction(act_italic)

        act_underline = QAction("밑줄(&U)", self)
        act_underline.setShortcut(QKeySequence("Ctrl+U"))
        act_underline.triggered.connect(self._toggle_underline)
        format_menu.addAction(act_underline)

        format_menu.addSeparator()

        act_align_left = QAction("왼쪽 정렬", self)
        act_align_left.setShortcut(QKeySequence("Ctrl+L"))
        act_align_left.triggered.connect(self._align_left)
        format_menu.addAction(act_align_left)

        act_align_center = QAction("가운데 정렬", self)
        act_align_center.setShortcut(QKeySequence("Ctrl+E"))
        act_align_center.triggered.connect(self._align_center)
        format_menu.addAction(act_align_center)

        act_align_right = QAction("오른쪽 정렬", self)
        act_align_right.setShortcut(QKeySequence("Ctrl+R"))
        act_align_right.triggered.connect(self._align_right)
        format_menu.addAction(act_align_right)

        act_align_justify = QAction("양쪽 정렬", self)
        act_align_justify.setShortcut(QKeySequence("Ctrl+J"))
        act_align_justify.triggered.connect(self._align_justify)
        format_menu.addAction(act_align_justify)

        format_menu.addSeparator()

        act_clear_fmt = QAction("🧹 서식 지우기 / 초기화", self)
        act_clear_fmt.triggered.connect(self._clear_formatting)
        format_menu.addAction(act_clear_fmt)

        # ----------------------------------------------------
        # 5. 삽입 메뉴 (Insert)
        # ----------------------------------------------------
        insert_menu = menubar.addMenu("삽입(&I)")

        act_ins_tbl = QAction("📊 표 만들기 (Ctrl+N, T)...", self)
        act_ins_tbl.triggered.connect(self._trigger_table_dialog)
        insert_menu.addAction(act_ins_tbl)

        act_ins_img = QAction("🖼️ 그림/이미지 삽입...", self)
        act_ins_img.triggered.connect(self._insert_image)
        insert_menu.addAction(act_ins_img)

        act_ins_date = QAction("📅 현재 날짜 및 시간 삽입", self)
        act_ins_date.triggered.connect(self._insert_date_time)
        insert_menu.addAction(act_ins_date)

        # ----------------------------------------------------
        # 6. 쪽/레이아웃 메뉴 (Page / Layout)
        # ----------------------------------------------------
        page_menu = menubar.addMenu("쪽(&P)")

        act_page_setup = QAction("📐 편집 용지 설정 (F7)...", self)
        act_page_setup.setShortcut(QKeySequence("F7"))
        act_page_setup.triggered.connect(self._trigger_page_setup)
        page_menu.addAction(act_page_setup)

        act_page_break = QAction("📄 쪽 나누기 삽입 (Ctrl+Enter)", self)
        act_page_break.triggered.connect(self._insert_page_break)
        page_menu.addAction(act_page_break)

        # ----------------------------------------------------
        # 7. 표 메뉴 (Table - 한컴/Word 완벽 대응 전용 메뉴)
        # ----------------------------------------------------
        table_menu = menubar.addMenu("표(&T)")

        act_tbl_create = QAction("표 만들기 (Ctrl+N, T)...", self)
        act_tbl_create.triggered.connect(self._trigger_table_dialog)
        table_menu.addAction(act_tbl_create)

        act_tbl_props = QAction("📐 표/셀 속성 (Ctrl+N, K / P)...", self)
        act_tbl_props.setShortcut(QKeySequence("Ctrl+N, K"))
        act_tbl_props.triggered.connect(self._open_table_properties)
        table_menu.addAction(act_tbl_props)

        table_menu.addSeparator()

        act_tbl_dist = QAction("↔️ 모든 열 너비 균등 분배", self)
        act_tbl_dist.triggered.connect(self._distribute_table_columns)
        table_menu.addAction(act_tbl_dist)

        act_tbl_fit = QAction("↔️ 본문 너비(100%)에 맞춤", self)
        act_tbl_fit.triggered.connect(self._fit_table_to_width)
        table_menu.addAction(act_tbl_fit)

        table_menu.addSeparator()

        pos_sub = table_menu.addMenu("🧭 표 위치 및 정렬")
        act_t_left = pos_sub.addAction("⬅️ 왼쪽 정렬")
        act_t_left.triggered.connect(self._table_align_left)
        act_t_center = pos_sub.addAction("⏺️ 가운데 정렬")
        act_t_center.triggered.connect(self._table_align_center)
        act_t_right = pos_sub.addAction("➡️ 오른쪽 정렬")
        act_t_right.triggered.connect(self._table_align_right)
        pos_sub.addSeparator()
        act_t_up = pos_sub.addAction("⬆️ 한 문단 위로 이동 (Alt+Shift+Up)")
        act_t_up.triggered.connect(self._move_table_up)
        act_t_down = pos_sub.addAction("⬇️ 한 문단 아래로 이동 (Alt+Shift+Down)")
        act_t_down.triggered.connect(self._move_table_down)

        table_menu.addSeparator()

        act_ins_row_b = table_menu.addAction("➕ 아래에 행 삽입")
        act_ins_row_b.triggered.connect(self._table_insert_row_below)

        act_ins_row_a = table_menu.addAction("➕ 위에 행 삽입")
        act_ins_row_a.triggered.connect(self._table_insert_row_above)

        act_ins_col_r = table_menu.addAction("➕ 오른쪽에 열 삽입")
        act_ins_col_r.triggered.connect(self._table_insert_col_right)

        act_ins_col_l = table_menu.addAction("➕ 왼쪽에 열 삽입")
        act_ins_col_l.triggered.connect(self._table_insert_col_left)

        table_menu.addSeparator()

        act_del_r = table_menu.addAction("❌ 현재 행 삭제")
        act_del_r.triggered.connect(self._table_delete_row)

        act_del_c = table_menu.addAction("❌ 현재 열 삭제")
        act_del_c.triggered.connect(self._table_delete_col)

        act_del_t = table_menu.addAction("🗑️ 표 전체 삭제")
        act_del_t.triggered.connect(self._table_delete_entire)

        table_menu.addSeparator()

        act_merge = table_menu.addAction("🔲 선택 셀 합치기 (M)")
        act_merge.triggered.connect(self._table_merge_cells)

        act_split = table_menu.addAction("✂️ 셀 분할 (S)...")
        act_split.triggered.connect(self._table_split_cell)

        act_cell_color = table_menu.addAction("🎨 셀 배경색 지정...")
        act_cell_color.triggered.connect(self._table_cell_color)

        # ----------------------------------------------------
        # 8. 도구 메뉴 (Tools)
        # ----------------------------------------------------
        tools_menu = menubar.addMenu("도구(&K)")

        act_doc_info = QAction("📊 문서 분량 통계 (Ctrl+Q, I)...", self)
        act_doc_info.triggered.connect(self._open_doc_stats_dialog)
        tools_menu.addAction(act_doc_info)

        act_calc_w = QAction("📝 실시간 글자수 확인", self)
        act_calc_w.triggered.connect(self._show_quick_word_count)
        tools_menu.addAction(act_calc_w)

        # ----------------------------------------------------
        # 9. 문서 상호 변환 메뉴 (Convert)
        # ----------------------------------------------------
        conv_menu = menubar.addMenu("변환(&C)")

        act_hwpx_docx = QAction("한컴 HWPX ➔ MS Word (.docx) 변환", self)
        act_hwpx_docx.triggered.connect(self._conv_hwpx_to_docx)
        conv_menu.addAction(act_hwpx_docx)

        act_hwpx_pdf = QAction("한컴 HWPX ➔ PDF (.pdf) 변환", self)
        act_hwpx_pdf.triggered.connect(self._conv_hwpx_to_pdf)
        conv_menu.addAction(act_hwpx_pdf)

        conv_menu.addSeparator()

        act_docx_hwpx = QAction("MS Word (.docx) ➔ 한컴 HWPX 변환", self)
        act_docx_hwpx.triggered.connect(self._conv_docx_to_hwpx)
        conv_menu.addAction(act_docx_hwpx)

        act_docx_pdf = QAction("MS Word (.docx) ➔ PDF (.pdf) 변환", self)
        act_docx_pdf.triggered.connect(self._conv_docx_to_pdf)
        conv_menu.addAction(act_docx_pdf)

        conv_menu.addSeparator()

        act_pdf_docx = QAction("PDF (.pdf) ➔ MS Word (.docx) 변환", self)
        act_pdf_docx.triggered.connect(self._conv_pdf_to_docx)
        conv_menu.addAction(act_pdf_docx)

        act_pdf_hwpx = QAction("PDF (.pdf) ➔ 한컴 HWPX 변환", self)
        act_pdf_hwpx.triggered.connect(self._conv_pdf_to_hwpx)
        conv_menu.addAction(act_pdf_hwpx)

        conv_menu.addSeparator()

        act_hwpx_pptx = QAction("🎯 한컴 HWPX ➔ PowerPoint (.pptx) 발표자료 자동 생성", self)
        act_hwpx_pptx.triggered.connect(self._conv_hwpx_to_pptx)
        conv_menu.addAction(act_hwpx_pptx)

        act_docx_pptx = QAction("🎯 MS Word (.docx) ➔ PowerPoint (.pptx) 발표자료 자동 생성", self)
        act_docx_pptx.triggered.connect(self._conv_docx_to_pptx)
        conv_menu.addAction(act_docx_pptx)

        act_xlsx_hwpx = QAction("📊 MS Excel (.xlsx) ➔ 한컴 HWPX 분석 보고서(+차트) 자동 생성", self)
        act_xlsx_hwpx.triggered.connect(self._conv_xlsx_to_hwpx_report)
        conv_menu.addAction(act_xlsx_hwpx)

        # ----------------------------------------------------
        # 10. AI 코파일럿 메뉴 (AI Copilot - 중복 프리셋 제거 및 정돈)
        # ----------------------------------------------------
        ai_menu = menubar.addMenu("AI 코파일럿(&A)")
        
        act_toggle_ai2 = QAction("⚡ AI 패널 표시/숨김 토글 (Ctrl+Space)", self)
        act_toggle_ai2.triggered.connect(self._toggle_ai_panel)
        ai_menu.addAction(act_toggle_ai2)

        act_change_folder = QAction("📁 GGUF 모델 폴더 설정...", self)
        act_change_folder.triggered.connect(self.ai_panel._on_choose_folder)
        ai_menu.addAction(act_change_folder)

        ai_menu.addSeparator()

        act_ai_undo = QAction("↩️ 최근 AI 생성 내용 본문 실행 취소", self)
        act_ai_undo.triggered.connect(self._on_ai_undo)
        ai_menu.addAction(act_ai_undo)

        act_clear_ai_chat = QAction("🧹 AI 대화창 내역 지우기", self)
        act_clear_ai_chat.triggered.connect(self._clear_ai_chat)
        ai_menu.addAction(act_clear_ai_chat)

        # ----------------------------------------------------
        # 11. 도움말 메뉴 (Help)
        # ----------------------------------------------------
        help_menu = menubar.addMenu("도움말(&H)")

        act_shortcuts = QAction("⌨️ 단축키 안내 (한컴/Word 호환) (F1)...", self)
        act_shortcuts.setShortcut(QKeySequence("F1"))
        act_shortcuts.triggered.connect(self._show_shortcuts_guide)
        help_menu.addAction(act_shortcuts)

        help_menu.addSeparator()

        act_about = QAction("ℹ️ Free Office (FreeO) 정보...", self)
        act_about.triggered.connect(self._show_about_dialog)
        help_menu.addAction(act_about)

    # ==========================================
    # 상태표시줄 설정
    # ==========================================

    def _setup_statusbar(self):
        status = QStatusBar()
        self.setStatusBar(status)

        self.lbl_status_file = QLabel("문서 없음")
        status.addWidget(self.lbl_status_file)

        status.addPermanentWidget(QLabel("|"))

        self.lbl_status_page = QLabel("쪽: 1 / 1")
        status.addPermanentWidget(self.lbl_status_page)

        status.addPermanentWidget(QLabel("|"))

        self.lbl_status_stats = QLabel("글자수: 0자")
        status.addPermanentWidget(self.lbl_status_stats)

        status.addPermanentWidget(QLabel("|"))

        selected_m = self.ai_panel.get_selected_model_name()
        self.lbl_status_ai = QLabel(f"⚡ AI 엔진: {selected_m}")
        status.addPermanentWidget(self.lbl_status_ai)
        self._apply_statusbar_theme()

    def _apply_statusbar_theme(self):
        if not hasattr(self, "lbl_status_file"):
            return
        if self.is_dark_theme:
            self.lbl_status_file.setStyleSheet("color: #E2E8F0; font-weight: 500;")
            self.lbl_status_page.setStyleSheet("color: #A5B4FC; font-weight: 600; margin-right: 8px;")
            self.lbl_status_stats.setStyleSheet("color: #94A3B8; margin-right: 8px;")
            self.lbl_status_ai.setStyleSheet("color: #38BDF8; font-weight: bold; margin-right: 12px;")
        else:
            self.lbl_status_file.setStyleSheet("color: #0F172A; font-weight: 600;")
            self.lbl_status_page.setStyleSheet("color: #4338CA; font-weight: 700; margin-right: 8px;")
            self.lbl_status_stats.setStyleSheet("color: #334155; font-weight: 500; margin-right: 8px;")
            self.lbl_status_ai.setStyleSheet("color: #0284C7; font-weight: bold; margin-right: 12px;")

    def _on_ai_model_changed(self, model_name: str):
        if hasattr(self, "lbl_status_ai"):
            self.lbl_status_ai.setText(f"⚡ AI 엔진: {model_name}")

    def _apply_theme(self):
        if self.is_dark_theme:
            self.setStyleSheet(DARK_THEME_QSS)
        else:
            self.setStyleSheet(LIGHT_THEME_QSS)
        self._apply_statusbar_theme()

    def _toggle_theme(self):
        self.is_dark_theme = not self.is_dark_theme
        self._apply_theme()
        for i in range(self.doc_tabs.count()):
            editor = self.doc_tabs.widget(i)
            if hasattr(editor, "apply_theme"):
                editor.apply_theme(self.is_dark_theme)
            elif hasattr(editor, "canvas") and hasattr(editor.canvas, "apply_theme_style"):
                editor.canvas.apply_theme_style(self.is_dark_theme)
        self._update_status_stats()

    toggle_theme = _toggle_theme

    def _toggle_ai_panel(self):
        self.ai_panel.setVisible(not self.ai_panel.isVisible())

    # ==========================================
    # 문서 열기, 저장 및 탭 관리
    # ==========================================

    def open_file(self, filepath: str):
        """파일 경로와 확장자에 따라 적절한 에디터 위젯을 탭에 추가합니다."""
        if not os.path.exists(filepath):
            QMessageBox.warning(self, "파일 오류", f"파일을 찾을 수 없습니다:\n{filepath}")
            return

        for i in range(self.doc_tabs.count()):
            editor = self.doc_tabs.widget(i)
            if hasattr(editor, "filepath") and editor.filepath == filepath:
                self.doc_tabs.setCurrentIndex(i)
                return

        ext = os.path.splitext(filepath)[1].lower()
        filename = os.path.basename(filepath)

        try:
            editor = None
            if ext in (".hwpx", ".hwp"):
                editor = HWPXEditorWidget(filepath, self, is_dark_theme=self.is_dark_theme)
            elif ext == ".docx":
                editor = DOCXEditorWidget(filepath, self, is_dark_theme=self.is_dark_theme)
            elif ext == ".xlsx":
                editor = XLSXEditorWidget(filepath, self)
            elif ext == ".pptx":
                editor = PPTXEditorWidget(filepath, self)
            elif ext == ".pdf":
                editor = PDFEditorWidget(filepath, self)
            else:
                QMessageBox.warning(
                    self, "지원하지 않는 형식",
                    f"'{ext}' 형식은 현재 지원되지 않습니다.\n지원 형식: .hwp, .hwpx, .docx, .xlsx, .pptx, .pdf"
                )
                return

            tab_label = os.path.basename(getattr(editor, "filepath", filepath))
            tab_idx = self.doc_tabs.addTab(editor, tab_label)
            if hasattr(editor, "document_modified"):
                editor.document_modified.connect(lambda ed=editor: self._mark_editor_dirty(ed))
            self.doc_tabs.setCurrentIndex(tab_idx)
            self.lbl_status_file.setText(f"열린 문서: {getattr(editor, 'filepath', filepath)}")
            self._add_recent_file(filepath)
            self._update_status_stats()
        except Exception as e:
            QMessageBox.critical(self, "열기 오류", f"문서를 여는 중 오류가 발생했습니다:\n{e}")

    def _show_new_doc_dialog(self):
        dlg = NewDocumentDialog(parent=self)
        if dlg.exec() == NewDocumentDialog.DialogCode.Accepted:
            if dlg.created_filepath:
                self.open_file(dlg.created_filepath)

    def _open_file_dialog(self):
        filter_str = (
            "모든 오피스 문서 (*.hwp *.hwpx *.docx *.xlsx *.pptx *.pdf);;"
            "한컴 한글 (*.hwp *.hwpx);;"
            "MS Word (*.docx);;"
            "MS Excel (*.xlsx);;"
            "MS PowerPoint (*.pptx);;"
            "PDF 문서 (*.pdf);;"
            "모든 파일 (*.*)"
        )
        sample_dir = get_app_samples_dir()
        init_dir = sample_dir if os.path.exists(sample_dir) else ""
        filepath, _ = QFileDialog.getOpenFileName(self, "문서 열기", init_dir, filter_str)
        if filepath:
            self.open_file(filepath)

    def _save_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "save"):
            editor.save()
            self._clear_editor_dirty(editor)

    def _save_as_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "save_as"):
            editor.save_as()
            self._clear_editor_dirty(editor)
            if hasattr(editor, "filepath"):
                self.lbl_status_file.setText(f"현재 문서: {editor.filepath}")
        elif editor and hasattr(editor, "save"):
            editor.save()
            self._clear_editor_dirty(editor)

    def _print_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "print_document"):
            editor.print_document()
        elif editor and hasattr(editor, "text_edit"):
            from PyQt6.QtPrintSupport import QPrinter, QPrintDialog
            printer = QPrinter(QPrinter.PrinterMode.HighResolution)
            dlg = QPrintDialog(printer, self)
            if dlg.exec() == QPrintDialog.DialogCode.Accepted:
                editor.text_edit.print(printer)
        else:
            QMessageBox.information(self, "안내", "현재 열린 문서는 직접 인쇄를 지원하지 않습니다.")

    def _print_preview_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "print_preview"):
            editor.print_preview()
        elif editor and hasattr(editor, "text_edit"):
            from PyQt6.QtPrintSupport import QPrinter, QPrintPreviewDialog
            printer = QPrinter(QPrinter.PrinterMode.HighResolution)
            preview = QPrintPreviewDialog(printer, self)
            preview.paintRequested.connect(editor.text_edit.print)
            preview.exec()
        else:
            QMessageBox.information(self, "안내", "현재 열린 문서는 인쇄 미리보기를 지원하지 않습니다.")

    def _export_pdf_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "export_pdf"):
            editor.export_pdf()
        elif editor and hasattr(editor, "filepath") and editor.filepath.endswith(".pdf"):
            QMessageBox.information(self, "안내", "현재 이미 PDF 문서입니다.")
        else:
            QMessageBox.information(self, "안내", "현재 열린 문서는 PDF 내보내기를 지원하지 않습니다.")

    def _on_tab_close_requested(self, index: int):
        if index >= 0:
            editor = self.doc_tabs.widget(index)
            if editor in self._dirty_editors:
                fname = os.path.basename(getattr(editor, "filepath", "문서"))
                ans = QMessageBox.question(
                    self, "저장 확인",
                    f"'{fname}' 문서에 저장되지 않은 변경 사항이 있습니다.\n저장 후 닫으시겠습니까?",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No | QMessageBox.StandardButton.Cancel,
                )
                if ans == QMessageBox.StandardButton.Cancel:
                    return
                if ans == QMessageBox.StandardButton.Yes and hasattr(editor, "save"):
                    editor.save()
                self._dirty_editors.discard(editor)
            self.doc_tabs.removeTab(index)
            if self.doc_tabs.count() == 0:
                self.lbl_status_file.setText("문서 없음")
                self.lbl_status_stats.setText("글자수: 0자")

    def _mark_editor_dirty(self, editor):
        self._dirty_editors.add(editor)
        idx = self.doc_tabs.indexOf(editor)
        if idx >= 0:
            base = os.path.basename(getattr(editor, "filepath", "문서"))
            if not self.doc_tabs.tabText(idx).startswith("* "):
                self.doc_tabs.setTabText(idx, f"* {base}")

    def _clear_editor_dirty(self, editor):
        self._dirty_editors.discard(editor)
        idx = self.doc_tabs.indexOf(editor)
        if idx >= 0:
            base = os.path.basename(getattr(editor, "filepath", "문서"))
            self.doc_tabs.setTabText(idx, base)

    @staticmethod
    def _recent_files_path() -> Path:
        base = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "FreeOffice"
        base.mkdir(parents=True, exist_ok=True)
        return base / "recent_files.json"

    def _load_recent_files(self) -> list:
        try:
            p = self._recent_files_path()
            if p.exists():
                data = json.loads(p.read_text(encoding="utf-8"))
                if isinstance(data, list):
                    return [x for x in data if isinstance(x, str) and os.path.isfile(x)][:10]
        except Exception:
            pass
        return []

    def _add_recent_file(self, filepath: str):
        norm = os.path.abspath(filepath)
        if norm in self._recent_files:
            self._recent_files.remove(norm)
        self._recent_files.insert(0, norm)
        self._recent_files = self._recent_files[:10]
        try:
            self._recent_files_path().write_text(json.dumps(self._recent_files, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass
        self._refresh_recent_menu()

    def _refresh_recent_menu(self):
        if not hasattr(self, "recent_menu"):
            return
        self.recent_menu.clear()
        if not self._recent_files:
            act = self.recent_menu.addAction("(최근 문서 없음)")
            act.setEnabled(False)
            return
        for fp in self._recent_files:
            act = self.recent_menu.addAction(f"{os.path.basename(fp)}  —  {fp}")
            act.triggered.connect(lambda checked=False, p=fp: self.open_file(p))

    def _run_autosave_backup(self):
        """변경된 문서의 텍스트 스냅샷을 LocalAppData/FreeOffice/autosave에 주기적으로 백업합니다."""
        if not self._dirty_editors:
            return
        try:
            as_dir = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "FreeOffice" / "autosave"
            as_dir.mkdir(parents=True, exist_ok=True)
            for ed in list(self._dirty_editors):
                if hasattr(ed, "get_content_for_ai") and hasattr(ed, "filepath"):
                    name = os.path.basename(ed.filepath)
                    (as_dir / f"{name}.autosave.txt").write_text(ed.get_content_for_ai(), encoding="utf-8")
        except Exception:
            pass

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                ext = os.path.splitext(url.toLocalFile())[1].lower()
                if ext in (".hwp", ".hwpx", ".docx", ".xlsx", ".pptx", ".pdf"):
                    event.acceptProposedAction()
                    return
        super().dragEnterEvent(event)

    def dropEvent(self, event):
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                local_path = url.toLocalFile()
                if os.path.isfile(local_path):
                    self.open_file(local_path)
            event.acceptProposedAction()
            return
        super().dropEvent(event)

    def closeEvent(self, event):
        if self._dirty_editors:
            self._run_autosave_backup()
        super().closeEvent(event)

    def _close_all_tabs(self):
        while self.doc_tabs.count() > 0:
            self.doc_tabs.removeTab(0)
        self.lbl_status_file.setText("문서 없음")
        self.lbl_status_stats.setText("글자수: 0자")

    def _on_active_tab_changed(self, index: int):
        editor = self.doc_tabs.widget(index)
        if editor and hasattr(editor, "filepath"):
            self.lbl_status_file.setText(f"현재 문서: {editor.filepath}")
            self._update_status_stats()
        else:
            self.lbl_status_file.setText("문서 없음")
            self.lbl_status_stats.setText("글자수: 0자")

    def _update_status_stats(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "canvas") and hasattr(editor.canvas, "get_page_summary_text"):
            if hasattr(self, "lbl_status_page"):
                self.lbl_status_page.setText(editor.canvas.get_page_summary_text())
        elif editor and hasattr(editor, "pdf_doc"):
            if hasattr(self, "lbl_status_page"):
                self.lbl_status_page.setText(f"PDF 쪽: {editor.current_page + 1} / {editor.pdf_doc.get_page_count()}")
        elif editor and hasattr(editor, "pptx_doc"):
            if hasattr(self, "lbl_status_page"):
                self.lbl_status_page.setText(f"슬라이드: {editor.current_slide_idx + 1} / {editor.pptx_doc.get_slide_count()}")
        elif hasattr(self, "lbl_status_page"):
            self.lbl_status_page.setText("-")

        if editor and hasattr(editor, "text_edit"):
            txt = editor.text_edit.toPlainText().replace(" ", "").replace("\n", "")
            self.lbl_status_stats.setText(f"공백제외 글자수: {len(txt):,}자")
        elif editor and hasattr(editor, "get_content_for_ai"):
            txt = editor.get_content_for_ai().replace(" ", "").replace("\n", "")
            self.lbl_status_stats.setText(f"글자수: {len(txt):,}자")

    # ==========================================
    # 편집 및 서식 액션 핸들러
    # ==========================================

    def _undo_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "undo"):
            editor.undo()
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.undo()

    def _redo_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "redo"):
            editor.redo()
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.redo()

    def _cut_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "cut"):
            editor.cut()
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.cut()

    def _copy_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "copy"):
            editor.copy()
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.copy()

    def _paste_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "paste"):
            editor.paste()
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.paste()

    def _select_all_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "selectAll"):
            editor.selectAll()
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.selectAll()

    def _find_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "open_find_dialog"):
            editor.open_find_dialog()
        elif editor and hasattr(editor, "text_edit"):
            dlg = FindReplaceDialog(editor.text_edit, initial_mode="find", parent=self)
            dlg.show()

    def _replace_active_doc(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "open_replace_dialog"):
            editor.open_replace_dialog()
        elif editor and hasattr(editor, "text_edit"):
            dlg = FindReplaceDialog(editor.text_edit, initial_mode="replace", parent=self)
            dlg.show()

    def _open_font_dialog(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "open_font_dialog"):
            editor.open_font_dialog()
        elif editor and hasattr(editor, "text_edit"):
            ok, font = QFontDialog.getFont(editor.text_edit.currentFont(), self, "글자 모양 및 글꼴 설정")
            if ok:
                editor.text_edit.setCurrentFont(font)

    def _toggle_bold(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "toggle_bold"):
            editor.toggle_bold()
        elif editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "toggle_bold"):
            editor.text_edit.toggle_bold()

    def _toggle_italic(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "toggle_italic"):
            editor.toggle_italic()
        elif editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "toggle_italic"):
            editor.text_edit.toggle_italic()

    def _toggle_underline(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "toggle_underline"):
            editor.toggle_underline()
        elif editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "toggle_underline"):
            editor.text_edit.toggle_underline()

    def _align_left(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "set_alignment"):
            editor.set_alignment(Qt.AlignmentFlag.AlignLeft)
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.setAlignment(Qt.AlignmentFlag.AlignLeft)

    def _align_center(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "set_alignment"):
            editor.set_alignment(Qt.AlignmentFlag.AlignHCenter)
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.setAlignment(Qt.AlignmentFlag.AlignCenter)

    def _align_right(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "set_alignment"):
            editor.set_alignment(Qt.AlignmentFlag.AlignRight)
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.setAlignment(Qt.AlignmentFlag.AlignRight)

    def _align_justify(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "set_alignment"):
            editor.set_alignment(Qt.AlignmentFlag.AlignJustify)
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.setAlignment(Qt.AlignmentFlag.AlignJustify)

    def _clear_formatting(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "toolbar") and hasattr(editor.toolbar, "_clear_formatting"):
            editor.toolbar._clear_formatting()

    def _insert_image(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "insert_image"):
            editor.insert_image()
        elif editor and hasattr(editor, "text_edit"):
            img_path, _ = QFileDialog.getOpenFileName(self, "그림 삽입", "", "이미지 파일 (*.png *.jpg *.jpeg *.bmp *.gif)")
            if img_path:
                norm = img_path.replace("\\", "/")
                cur = editor.text_edit.textCursor()
                cur.insertHtml(f'<p><img src="{norm}" style="max-width: 100%; height: auto;"/></p>')

    def _insert_date_time(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "insert_date_time"):
            editor.insert_date_time()
        elif editor and hasattr(editor, "text_edit"):
            now_str = datetime.now().strftime("%Y년 %m월 %d일 %H:%M")
            cur = editor.text_edit.textCursor()
            cur.insertText(now_str)

    # ==========================================
    # 표(Table) 상용 메뉴 액션 핸들러
    # ==========================================

    def _open_table_properties(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "open_table_properties_dialog"):
            editor.open_table_properties_dialog()
        else:
            QMessageBox.information(self, "안내", "현재 열린 문서는 표 속성 설정을 지원하지 않습니다.")

    def _move_table_up(self):
        editor = self.doc_tabs.currentWidget()
        ok = False
        if editor and hasattr(editor, "move_table_up"):
            ok = editor.move_table_up()
        elif editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "move_table_up"):
            ok = editor.text_edit.move_table_up()
        if not ok:
            self.statusBar().showMessage("표를 더 이상 위로 이동할 수 없습니다.", 2000)

    def _move_table_down(self):
        editor = self.doc_tabs.currentWidget()
        ok = False
        if editor and hasattr(editor, "move_table_down"):
            ok = editor.move_table_down()
        elif editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "move_table_down"):
            ok = editor.text_edit.move_table_down()
        if not ok:
            self.statusBar().showMessage("표를 더 이상 아래로 이동할 수 없습니다.", 2000)

    def _distribute_table_columns(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "distribute_columns_evenly"):
            editor.distribute_columns_evenly()
        elif editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "distribute_columns_evenly"):
            editor.text_edit.distribute_columns_evenly()

    def _fit_table_to_width(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "fit_table_to_page_width"):
            editor.fit_table_to_page_width()
        elif editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "fit_table_to_page_width"):
            editor.text_edit.fit_table_to_page_width()

    def _table_align_left(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "set_table_alignment"):
            editor.set_table_alignment(Qt.AlignmentFlag.AlignLeft)
        elif editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "set_table_alignment"):
            editor.text_edit.set_table_alignment(Qt.AlignmentFlag.AlignLeft)

    def _table_align_center(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "set_table_alignment"):
            editor.set_table_alignment(Qt.AlignmentFlag.AlignHCenter)
        elif editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "set_table_alignment"):
            editor.text_edit.set_table_alignment(Qt.AlignmentFlag.AlignHCenter)

    def _table_align_right(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "set_table_alignment"):
            editor.set_table_alignment(Qt.AlignmentFlag.AlignRight)
        elif editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "set_table_alignment"):
            editor.text_edit.set_table_alignment(Qt.AlignmentFlag.AlignRight)

    def _get_active_table(self) -> Optional[QTextTable]:
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "text_edit"):
            return editor.text_edit.textCursor().currentTable()
        return None

    def _table_insert_row_below(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "insert_row_below"):
            editor.insert_row_below()
            return
        if editor and hasattr(editor, "_on_tbl_view_add_row") and hasattr(editor, "tabs") and editor.tabs.currentIndex() == 1:
            editor._on_tbl_view_add_row()
            return
        tbl = self._get_active_table()
        if tbl and editor and hasattr(editor, "text_edit"):
            cell = tbl.cellAt(editor.text_edit.textCursor())
            tbl.insertRows(cell.row() + 1, 1)

    def _table_insert_row_above(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "insert_row_above"):
            editor.insert_row_above()
            return
        if editor and hasattr(editor, "_on_tbl_view_add_row") and hasattr(editor, "tabs") and editor.tabs.currentIndex() == 1:
            editor._on_tbl_view_add_row()
            return
        tbl = self._get_active_table()
        if tbl and editor and hasattr(editor, "text_edit"):
            cell = tbl.cellAt(editor.text_edit.textCursor())
            tbl.insertRows(cell.row(), 1)

    def _table_insert_col_right(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "insert_col_right"):
            editor.insert_col_right()
            return
        if editor and hasattr(editor, "_on_tbl_view_add_col") and hasattr(editor, "tabs") and editor.tabs.currentIndex() == 1:
            editor._on_tbl_view_add_col()
            return
        tbl = self._get_active_table()
        if tbl and editor and hasattr(editor, "text_edit"):
            cell = tbl.cellAt(editor.text_edit.textCursor())
            tbl.insertColumns(cell.column() + 1, 1)

    def _table_insert_col_left(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "insert_col_left"):
            editor.insert_col_left()
            return
        if editor and hasattr(editor, "_on_tbl_view_add_col") and hasattr(editor, "tabs") and editor.tabs.currentIndex() == 1:
            editor._on_tbl_view_add_col()
            return
        tbl = self._get_active_table()
        if tbl and editor and hasattr(editor, "text_edit"):
            cell = tbl.cellAt(editor.text_edit.textCursor())
            tbl.insertColumns(cell.column(), 1)

    def _table_delete_row(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "delete_row"):
            editor.delete_row()
            return
        if editor and hasattr(editor, "_on_tbl_view_del_row") and hasattr(editor, "tabs") and editor.tabs.currentIndex() == 1:
            editor._on_tbl_view_del_row()
            return
        tbl = self._get_active_table()
        if tbl and editor and hasattr(editor, "text_edit"):
            cell = tbl.cellAt(editor.text_edit.textCursor())
            tbl.removeRows(cell.row(), 1)

    def _table_delete_col(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "delete_col"):
            editor.delete_col()
            return
        if editor and hasattr(editor, "_on_tbl_view_del_col") and hasattr(editor, "tabs") and editor.tabs.currentIndex() == 1:
            editor._on_tbl_view_del_col()
            return
        tbl = self._get_active_table()
        if tbl and editor and hasattr(editor, "text_edit"):
            cell = tbl.cellAt(editor.text_edit.textCursor())
            tbl.removeColumns(cell.column(), 1)

    def _table_delete_entire(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "delete_table"):
            editor.text_edit.delete_table()

    def _table_merge_cells(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "merge_cells"):
            editor.merge_cells()
            return
        tbl = self._get_active_table()
        if tbl and editor and hasattr(editor, "text_edit"):
            tbl.mergeCells(editor.text_edit.textCursor())

    def _table_split_cell(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "split_cells"):
            editor.split_cells()
            return
        tbl = self._get_active_table()
        if tbl and editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "_split_current_cell"):
            cell = tbl.cellAt(editor.text_edit.textCursor())
            editor.text_edit._split_current_cell(tbl, cell.row(), cell.column())

    def _table_cell_color(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "set_cell_color"):
            editor.set_cell_color()
            return
        tbl = self._get_active_table()
        if tbl and editor and hasattr(editor, "text_edit") and hasattr(editor.text_edit, "_set_cell_bg_color"):
            cell = tbl.cellAt(editor.text_edit.textCursor())
            editor.text_edit._set_cell_bg_color(cell)

    # ==========================================
    # 도구 및 기타 다이얼로그
    # ==========================================

    def _open_doc_stats_dialog(self):
        editor = self.doc_tabs.currentWidget()
        if editor:
            dlg = DocumentStatisticsDialog(editor, parent=self)
            dlg.exec()
        else:
            QMessageBox.information(self, "안내", "열려 있는 문서가 없습니다.")

    def _show_quick_word_count(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "get_content_for_ai"):
            txt = editor.get_content_for_ai()
            char_w = len(txt)
            char_wo = len(txt.replace(" ", "").replace("\n", ""))
            words = len([w for w in txt.split() if w.strip()])
            QMessageBox.information(
                self, "문서 글자수",
                f"• 공백 포함 글자수: {char_w:,} 자\n"
                f"• 공백 제외 글자수: {char_wo:,} 자\n"
                f"• 낱말(단어) 수: {words:,} 개\n"
                f"• 200자 원고지 환산: 약 {round(char_w / 200.0, 1)} 장"
            )
        else:
            QMessageBox.information(self, "안내", "현재 열린 문서가 없습니다.")

    def _clear_ai_chat(self):
        if hasattr(self.ai_panel, "clear_chat_history"):
            self.ai_panel.clear_chat_history()
            self.statusBar().showMessage("AI 대화 내역이 초기화되었습니다.", 3000)
        elif hasattr(self.ai_panel, "chat_history"):
            self.ai_panel.chat_history.clear()
            self.statusBar().showMessage("AI 대화 내역이 초기화되었습니다.", 3000)

    def _show_shortcuts_guide(self):
        dlg = ShortcutsGuideDialog(parent=self)
        dlg.exec()

    def _show_about_dialog(self):
        msg = (
            "<h3>Free Office (FreeO) 3.1 정식 상용 에디션</h3>"
            "<p><b>한컴 HWP/HWPX · MS Office · Adobe Acrobat 완전 통합 AI 오피스 스위트</b></p>"
            "<hr>"
            "<p>• 한컴/Word 실제 다중 페이지 분할 캔버스 · F7 용지/여백 1:1 반영 · Ctrl+Enter 쪽 나누기</p>"
            "<p>• 한컴 HWP 5.0 정식 파서 + KS X 6101 HWPX 이미지/차트/서식/용지 무손실 왕복 저장</p>"
            "<p>• MS Excel 실시간 수식 계산 엔진(SUM/AVERAGE/IF/VLOOKUP 등) + 서식·병합 보존 + Undo/Redo</p>"
            "<p>• MS PowerPoint 16:9 비주얼 슬라이드 캔버스 · 테마 프리셋 · 보고서➔PPTX 원클릭 자동 생성</p>"
            "<p>• Adobe Acrobat 수준 PDF 썸네일 · 검색 하이라이트 · 메모/형광펜 주석 · 병합/분할</p>"
            "<p>• AI Copilot 3.0 (Gemini Hydrogen/Neon + 오프라인 GGUF + @다중문서 교차 참조)</p>"
            "<p style='color: #818CF8;'>개발: FreeO Lab (조대훈 교수님 에디션)</p>"
        )
        QMessageBox.about(self, "Free Office 3.1 정보", msg)

    # ==========================================
    # 컨텍스트 제공 및 AI 연동
    # ==========================================

    def _get_active_doc_text(self) -> str:
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "get_content_for_ai"):
            return editor.get_content_for_ai()
        return ""

    def _get_all_open_docs_context(self) -> dict:
        """열려 있는 모든 탭의 {파일명: 텍스트} 딕셔너리를 반환합니다 (@다중문서 참조용)."""
        docs = {}
        for i in range(self.doc_tabs.count()):
            ed = self.doc_tabs.widget(i)
            if ed and hasattr(ed, "get_content_for_ai"):
                fname = os.path.basename(getattr(ed, "filepath", f"문서_{i+1}"))
                try:
                    docs[fname] = ed.get_content_for_ai()
                except Exception:
                    pass
        return docs

    def _get_active_editor(self):
        return self.doc_tabs.currentWidget()

    def _get_current_editor(self):
        return self.doc_tabs.currentWidget()

    def _trigger_page_setup(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "canvas"):
            editor.canvas.open_page_setup_dialog()
        elif editor and hasattr(editor, "_open_page_setup"):
            editor._open_page_setup()
        else:
            QMessageBox.information(self, "안내", "현재 열린 문서는 용지 설정을 지원하지 않습니다.")

    def _insert_page_break(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "insert_page_break"):
            editor.insert_page_break()
        elif editor and hasattr(editor, "canvas") and hasattr(editor.canvas, "insert_page_break"):
            editor.canvas.insert_page_break()
        else:
            QMessageBox.information(self, "안내", "현재 열린 문서는 쪽 나누기를 지원하지 않습니다.")

    def _trigger_table_dialog(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "canvas"):
            editor.canvas.open_table_creation_dialog()
        elif editor and hasattr(editor, "_open_table_dialog"):
            editor._open_table_dialog()
        else:
            QMessageBox.information(self, "안내", "현재 열린 문서는 표 만들기를 지원하지 않습니다.")

    def _insert_ai_at_cursor(self, text_or_html: str):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "insert_at_cursor"):
            editor.insert_at_cursor(text_or_html)
        elif editor and hasattr(editor, "apply_ai_text"):
            editor.apply_ai_text(text_or_html)
        else:
            QMessageBox.information(self, "안내", "현재 열린 문서는 커서 삽입을 지원하지 않습니다.")

    def _replace_ai_selection(self, new_text: str):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "replace_selection"):
            editor.replace_selection(new_text)
        elif editor and hasattr(editor, "apply_ai_text"):
            editor.apply_ai_text(new_text)
        else:
            QMessageBox.information(self, "안내", "현재 열린 문서는 선택 교체를 지원하지 않습니다.")

    def _on_ai_direct_apply(self, content: str, task_type: str):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "direct_apply_ai_content"):
            editor.direct_apply_ai_content(content, task_type)
            self.statusBar().showMessage("✅ AI 결과가 본문 편집창에 직접 반영되었습니다. (실행 취소 가능)", 5000)
        elif editor and hasattr(editor, "insert_at_cursor"):
            editor.insert_at_cursor(content)
            self.statusBar().showMessage("✅ AI 결과가 현재 커서에 삽입되었습니다.", 5000)
        else:
            self.statusBar().showMessage("현재 문서는 AI 직접 반영을 지원하지 않습니다.", 3000)

    def _on_ai_undo(self):
        editor = self.doc_tabs.currentWidget()
        if editor and hasattr(editor, "undo_last_ai_action"):
            ok = editor.undo_last_ai_action()
            if ok:
                self.statusBar().showMessage("↩️ 본문 내용이 AI 수정 이전 상태로 복원되었습니다.", 5000)
            else:
                self.statusBar().showMessage("되돌릴 이전 내용이 없습니다.", 3000)
        elif editor and hasattr(editor, "text_edit"):
            editor.text_edit.undo()
            self.statusBar().showMessage("↩️ 실행 취소되었습니다.", 3000)

    # ==========================================
    # 상호 변환 헬퍼 메서드
    # ==========================================

    def _conv_hwpx_to_docx(self):
        editor = self.doc_tabs.currentWidget()
        if not isinstance(editor, HWPXEditorWidget):
            QMessageBox.warning(self, "변환 불가", "현재 탭에 한컴 HWPX 문서가 열려 있어야 합니다.")
            return
        editor.hwpx_doc.set_page_setup(*editor.canvas.get_page_setup())
        editor.hwpx_doc.sync_from_qtextdocument(editor.text_edit.document())
        editor.hwpx_doc.save(editor.filepath)
        target, _ = QFileDialog.getSaveFileName(self, "Word로 변환 저장", os.path.splitext(editor.filepath)[0] + ".docx", "Word (*.docx)")
        if target:
            DocumentConverter.hwpx_to_docx(editor.filepath, target)
            self.open_file(target)

    def _conv_hwpx_to_pdf(self):
        editor = self.doc_tabs.currentWidget()
        if not isinstance(editor, HWPXEditorWidget):
            QMessageBox.warning(self, "변환 불가", "현재 탭에 한컴 HWPX 문서가 열려 있어야 합니다.")
            return
        target, _ = QFileDialog.getSaveFileName(self, "PDF로 변환 저장", os.path.splitext(editor.filepath)[0] + ".pdf", "PDF (*.pdf)")
        if target:
            editor.export_pdf(target)
            self.open_file(target)

    def _conv_docx_to_hwpx(self):
        editor = self.doc_tabs.currentWidget()
        if not isinstance(editor, DOCXEditorWidget):
            QMessageBox.warning(self, "변환 불가", "현재 탭에 MS Word 문서가 열려 있어야 합니다.")
            return
        editor.docx_doc.save_from_qtextdocument(editor.text_edit.document(), editor.filepath, page_setup=editor.canvas.get_page_setup())
        target, _ = QFileDialog.getSaveFileName(self, "HWPX로 변환 저장", os.path.splitext(editor.filepath)[0] + ".hwpx", "한컴 HWPX (*.hwpx)")
        if target:
            DocumentConverter.docx_to_hwpx(editor.filepath, target)
            self.open_file(target)

    def _conv_docx_to_pdf(self):
        editor = self.doc_tabs.currentWidget()
        if not isinstance(editor, DOCXEditorWidget):
            QMessageBox.warning(self, "변환 불가", "현재 탭에 MS Word 문서가 열려 있어야 합니다.")
            return
        target, _ = QFileDialog.getSaveFileName(self, "PDF로 변환 저장", os.path.splitext(editor.filepath)[0] + ".pdf", "PDF (*.pdf)")
        if target:
            editor.export_pdf(target)
            self.open_file(target)

    def _conv_pdf_to_docx(self):
        editor = self.doc_tabs.currentWidget()
        if not isinstance(editor, PDFEditorWidget):
            QMessageBox.warning(self, "변환 불가", "현재 탭에 PDF 문서가 열려 있어야 합니다.")
            return
        target, _ = QFileDialog.getSaveFileName(self, "Word로 변환 저장", os.path.splitext(editor.filepath)[0] + ".docx", "Word (*.docx)")
        if target:
            DocumentConverter.pdf_to_docx(editor.filepath, target)
            self.open_file(target)

    def _conv_pdf_to_hwpx(self):
        editor = self.doc_tabs.currentWidget()
        if not isinstance(editor, PDFEditorWidget):
            QMessageBox.warning(self, "변환 불가", "현재 탭에 PDF 문서가 열려 있어야 합니다.")
            return
        target, _ = QFileDialog.getSaveFileName(self, "HWPX로 변환 저장", os.path.splitext(editor.filepath)[0] + ".hwpx", "한컴 HWPX (*.hwpx)")
        if target:
            DocumentConverter.pdf_to_hwpx(editor.filepath, target)
            self.open_file(target)

    def _conv_hwpx_to_pptx(self):
        editor = self.doc_tabs.currentWidget()
        if not isinstance(editor, HWPXEditorWidget):
            QMessageBox.warning(self, "변환 불가", "현재 탭에 한컴 HWPX 문서가 열려 있어야 합니다.")
            return
        editor.hwpx_doc.sync_from_qtextdocument(editor.text_edit.document())
        editor.hwpx_doc.save(editor.filepath)
        target, _ = QFileDialog.getSaveFileName(self, "PowerPoint 발표자료 저장", os.path.splitext(editor.filepath)[0] + ".pptx", "MS PowerPoint (*.pptx)")
        if target:
            DocumentConverter.hwpx_to_pptx(editor.filepath, target)
            self.open_file(target)

    def _conv_docx_to_pptx(self):
        editor = self.doc_tabs.currentWidget()
        if not isinstance(editor, DOCXEditorWidget):
            QMessageBox.warning(self, "변환 불가", "현재 탭에 MS Word 문서가 열려 있어야 합니다.")
            return
        editor.docx_doc.save_from_qtextdocument(editor.text_edit.document(), editor.filepath)
        target, _ = QFileDialog.getSaveFileName(self, "PowerPoint 발표자료 저장", os.path.splitext(editor.filepath)[0] + ".pptx", "MS PowerPoint (*.pptx)")
        if target:
            DocumentConverter.docx_to_pptx(editor.filepath, target)
            self.open_file(target)

    def _conv_xlsx_to_hwpx_report(self):
        editor = self.doc_tabs.currentWidget()
        if not isinstance(editor, XLSXEditorWidget):
            QMessageBox.warning(self, "변환 불가", "현재 탭에 MS Excel 문서가 열려 있어야 합니다.")
            return
        editor._sync_table_to_model()
        editor.xlsx_doc.save(editor.filepath)
        target, _ = QFileDialog.getSaveFileName(self, "한컴 HWPX 보고서 저장", os.path.splitext(editor.filepath)[0] + "_보고서.hwpx", "한컴 HWPX (*.hwpx)")
        if target:
            DocumentConverter.xlsx_to_hwpx_report(editor.filepath, target)
            self.open_file(target)
