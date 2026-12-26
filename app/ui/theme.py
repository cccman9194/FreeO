# -*- coding: utf-8 -*-
"""
theme.py - 상용 소프트웨어급 모던 UI 테마 (다크 및 라이트 HSL 팔레트, 세련된 QSS)
"""

DARK_THEME_QSS = """
/* 기본 위젯 스타일 */
QWidget {
    background-color: #0F172A;
    color: #F8FAFC;
    font-family: "Pretendard", "맑은 고딕", "Malgun Gothic", "Segoe UI", sans-serif;
    font-size: 10pt;
    selection-background-color: #4F46E5;
    selection-color: #FFFFFF;
}

/* 메인 윈도우 */
QMainWindow {
    background-color: #0F172A;
}

/* 메뉴바 */
QMenuBar {
    background-color: #1E293B;
    color: #F8FAFC;
    border-bottom: 1px solid #334155;
    padding: 4px 6px;
    font-weight: 500;
}

QMenuBar::item {
    background: transparent;
    padding: 6px 12px;
    border-radius: 4px;
}

QMenuBar::item:selected {
    background-color: #334155;
    color: #818CF8;
}

QMenu {
    background-color: #1E293B;
    color: #F8FAFC;
    border: 1px solid #334155;
    border-radius: 8px;
    padding: 6px;
}

QMenu::item {
    padding: 8px 24px 8px 16px;
    border-radius: 4px;
}

QMenu::item:selected {
    background-color: #4F46E5;
    color: #FFFFFF;
}

QMenu::separator {
    height: 1px;
    background-color: #334155;
    margin: 4px 8px;
}

/* 툴바 */
QToolBar {
    background-color: #1E293B;
    border-bottom: 1px solid #334155;
    spacing: 6px;
    padding: 6px 12px;
}

QToolButton {
    background-color: #334155;
    color: #F8FAFC;
    border: 1px solid #475569;
    border-radius: 6px;
    padding: 6px 12px;
    font-weight: 500;
}

QToolButton:hover {
    background-color: #4F46E5;
    border-color: #6366F1;
    color: #FFFFFF;
}

QToolButton:pressed {
    background-color: #3730A3;
}

/* 탭 바 */
QTabWidget::pane {
    border: 1px solid #334155;
    background-color: #0F172A;
    border-radius: 0px 0px 8px 8px;
}

QTabBar::tab {
    background-color: #1E293B;
    color: #94A3B8;
    border: 1px solid #334155;
    border-bottom: none;
    padding: 8px 18px;
    margin-right: 2px;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    font-weight: 500;
}

QTabBar::tab:selected {
    background-color: #0F172A;
    color: #818CF8;
    border-top: 2px solid #6366F1;
}

QTabBar::tab:hover:!selected {
    background-color: #273549;
    color: #E2E8F0;
}

/* 버튼 */
QPushButton {
    background-color: #4F46E5;
    color: #FFFFFF;
    border: none;
    border-radius: 6px;
    padding: 8px 16px;
    font-weight: 600;
}

QPushButton:hover {
    background-color: #6366F1;
}

QPushButton:pressed {
    background-color: #3730A3;
}

QPushButton:disabled {
    background-color: #334155;
    color: #64748B;
}

/* 서식 툴바 전용 버튼 (패딩 및 가시성 보장) */
QWidget#FormattingToolbar QPushButton {
    background-color: #334155;
    color: #FFFFFF;
    border: 1px solid #475569;
    border-radius: 4px;
    padding: 2px 7px;
    font-size: 11px;
    font-weight: 600;
    min-height: 24px;
}

QWidget#FormattingToolbar QPushButton:hover {
    background-color: #4F46E5;
    border-color: #6366F1;
    color: #FFFFFF;
}

QWidget#FormattingToolbar QPushButton:checked {
    background-color: #6366F1;
    border: 1px solid #A5B4FC;
    color: #FFFFFF;
}

/* 보조 버튼 */
QPushButton[secondary="true"] {
    background-color: #1E293B;
    color: #E2E8F0;
    border: 1px solid #475569;
}

QPushButton[secondary="true"]:hover {
    background-color: #334155;
    border-color: #64748B;
}

/* 텍스트 에디트 및 인풋 */
QTextEdit, QPlainTextEdit, QLineEdit {
    background-color: #1E293B;
    color: #F8FAFC;
    border: 1px solid #334155;
    border-radius: 6px;
    padding: 8px;
    line-height: 1.6;
}

QTextEdit:focus, QPlainTextEdit:focus, QLineEdit:focus {
    border: 1px solid #6366F1;
    background-color: #162032;
}

/* 테이블 위젯 (엑셀/표 편집기) */
QTableWidget {
    background-color: #1E293B;
    color: #F8FAFC;
    gridline-color: #334155;
    border: 1px solid #334155;
    border-radius: 6px;
}

QHeaderView::section {
    background-color: #0F172A;
    color: #818CF8;
    padding: 6px;
    font-weight: 600;
    border: 1px solid #334155;
}

QTableWidget::item:selected {
    background-color: #4F46E5;
    color: #FFFFFF;
}

/* 스크롤바 */
QScrollBar:vertical {
    border: none;
    background-color: #0F172A;
    width: 10px;
    margin: 0px;
}

QScrollBar::handle:vertical {
    background-color: #334155;
    min-height: 24px;
    border-radius: 5px;
}

QScrollBar::handle:vertical:hover {
    background-color: #475569;
}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
}

QScrollBar:horizontal {
    border: none;
    background-color: #0F172A;
    height: 10px;
    margin: 0px;
}

QScrollBar::handle:horizontal {
    background-color: #334155;
    min-width: 24px;
    border-radius: 5px;
}

/* 상태 표시줄 */
QStatusBar {
    background-color: #1E293B;
    color: #94A3B8;
    border-top: 1px solid #334155;
    font-size: 9pt;
}

/* 스플리터 */
QSplitter::handle {
    background-color: #334155;
}

QSplitter::handle:horizontal {
    width: 2px;
}

QSplitter::handle:vertical {
    height: 2px;
}

/* 그룹 박스 */
QGroupBox {
    border: 1px solid #334155;
    border-radius: 8px;
    margin-top: 18px;
    padding-top: 12px;
    font-weight: 600;
}

QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    padding: 0 8px;
    color: #818CF8;
}
"""

LIGHT_THEME_QSS = """
/* 기본 위젯 스타일 (클린 화이트) */
QWidget {
    background-color: #F8FAFC;
    color: #0F172A;
    font-family: "Pretendard", "맑은 고딕", "Malgun Gothic", "Segoe UI", sans-serif;
    font-size: 10pt;
    selection-background-color: #4F46E5;
    selection-color: #FFFFFF;
}

QMainWindow {
    background-color: #F8FAFC;
}

QMenuBar {
    background-color: #FFFFFF;
    color: #0F172A;
    border-bottom: 1px solid #E2E8F0;
    padding: 4px 6px;
    font-weight: 500;
}

QMenuBar::item:selected {
    background-color: #EEF2FF;
    color: #4F46E5;
}

QMenu {
    background-color: #FFFFFF;
    color: #0F172A;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    padding: 6px;
}

QMenu::item:selected {
    background-color: #4F46E5;
    color: #FFFFFF;
}

QToolBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #E2E8F0;
    spacing: 6px;
    padding: 6px 12px;
}

QToolButton {
    background-color: #F1F5F9;
    color: #1E293B;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 6px 12px;
    font-weight: 500;
}

QToolButton:hover {
    background-color: #4F46E5;
    border-color: #4338CA;
    color: #FFFFFF;
}

QTabWidget::pane {
    border: 1px solid #E2E8F0;
    background-color: #FFFFFF;
    border-radius: 0px 0px 8px 8px;
}

QTabBar::tab {
    background-color: #F1F5F9;
    color: #64748B;
    border: 1px solid #CBD5E1;
    border-bottom: none;
    padding: 8px 18px;
    margin-right: 2px;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    font-weight: 500;
}

QTabBar::tab:selected {
    background-color: #FFFFFF;
    color: #4F46E5;
    border-top: 2px solid #4F46E5;
}

QPushButton {
    background-color: #4F46E5;
    color: #FFFFFF;
    border: none;
    border-radius: 6px;
    padding: 8px 16px;
    font-weight: 600;
}

QPushButton:hover {
    background-color: #4338CA;
}

/* 서식 툴바 전용 라이트 버튼 */
QWidget#FormattingToolbar QPushButton {
    background-color: #F1F5F9;
    color: #1E293B;
    border: 1px solid #CBD5E1;
    border-radius: 4px;
    padding: 2px 7px;
    font-size: 11px;
    font-weight: 600;
    min-height: 24px;
}

QWidget#FormattingToolbar QPushButton:hover {
    background-color: #EEF2FF;
    border-color: #4F46E5;
    color: #4F46E5;
}

QWidget#FormattingToolbar QPushButton:checked {
    background-color: #4F46E5;
    border: 1px solid #4338CA;
    color: #FFFFFF;
}

QTextEdit, QPlainTextEdit, QLineEdit {
    background-color: #FFFFFF;
    color: #0F172A;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 8px;
}

QTableWidget {
    background-color: #FFFFFF;
    color: #0F172A;
    gridline-color: #E2E8F0;
    border: 1px solid #E2E8F0;
}

QHeaderView::section {
    background-color: #F1F5F9;
    color: #4F46E5;
    padding: 6px;
    font-weight: 600;
    border: 1px solid #E2E8F0;
}

QStatusBar {
    background-color: #FFFFFF;
    color: #334155;
    border-top: 1px solid #CBD5E1;
}

QGroupBox {
    border: 1px solid #CBD5E1;
    border-radius: 8px;
    margin-top: 16px;
    padding-top: 10px;
    font-weight: 600;
}

QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    padding: 0 8px;
    color: #4338CA;
}

QRadioButton::indicator {
    width: 14px;
    height: 14px;
    border-radius: 8px;
    border: 2px solid #64748B;
    background-color: #FFFFFF;
}

QRadioButton::indicator:checked {
    border: 2px solid #4F46E5;
    background-color: #4F46E5;
}
"""
