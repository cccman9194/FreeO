# -*- coding: utf-8 -*-
"""
formatting_toolbar.py - 상용 오피스급 위지윅 서식 리본 툴바
한컴오피스 / MS Word 표준 벤치마크: 글꼴, 크기, 1pt 증감, 가(볼드/이탤릭/밑줄/취소선), 색상,
오피스 표준 수평 막대 문단 정렬 아이콘 4종, 줄 간격 및 글자 모양 설정
"""

from PyQt6.QtWidgets import (
    QWidget, QHBoxLayout, QComboBox, QPushButton, QColorDialog,
    QFrame, QTextEdit, QFontDialog
)
from PyQt6.QtGui import (
    QFont, QTextCursor, QTextCharFormat, QTextBlockFormat, 
    QColor, QTextListFormat, QTextTableFormat, QPixmap, QPainter, QPen, QIcon
)
from PyQt6.QtCore import Qt, pyqtSignal, QSize


TOOLBAR_QSS = """
QWidget#FormattingToolbar {
    background-color: #1E293B;
    border: 1px solid #334155;
    border-radius: 6px;
    padding: 3px;
}

QComboBox {
    background-color: #0F172A;
    color: #F8FAFC;
    border: 1px solid #475569;
    border-radius: 4px;
    padding: 2px 6px;
    font-size: 11px;
    font-weight: 500;
    min-height: 24px;
}

QComboBox::drop-down {
    border: none;
    width: 14px;
}

QComboBox QAbstractItemView {
    background-color: #1E293B;
    color: #F8FAFC;
    selection-background-color: #4F46E5;
    selection-color: #FFFFFF;
    border: 1px solid #475569;
}

QPushButton {
    background-color: #334155;
    color: #FFFFFF;
    border: 1px solid #475569;
    border-radius: 4px;
    padding: 3px 8px;
    font-size: 11px;
    font-weight: 600;
    min-height: 24px;
}

QPushButton:hover {
    background-color: #4F46E5;
    border-color: #6366F1;
    color: #FFFFFF;
}

QPushButton:checked {
    background-color: #6366F1;
    border: 1px solid #A5B4FC;
    color: #FFFFFF;
}

QPushButton:pressed {
    background-color: #3730A3;
}
"""


def create_alignment_icon(align_type: str) -> QIcon:
    """오피스 표준 문단 정렬 수평 막대 4줄 아이콘 동적 생성 (Left, Center, Right, Justify)"""
    lines = {
        'left': [(4, 5, 20, 5), (4, 9, 14, 9), (4, 13, 20, 13), (4, 17, 11, 17)],
        'center': [(4, 5, 20, 5), (7, 9, 17, 9), (4, 13, 20, 13), (8, 17, 16, 17)],
        'right': [(4, 5, 20, 5), (10, 9, 20, 9), (4, 13, 20, 13), (13, 17, 20, 17)],
        'justify': [(4, 5, 20, 5), (4, 9, 20, 9), (4, 13, 20, 13), (4, 17, 20, 17)]
    }

    # Off (Normal) state - Slate color
    pix_off = QPixmap(24, 24)
    pix_off.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix_off)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    pen = QPen(QColor('#CBD5E1'), 2.0, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap)
    p.setPen(pen)
    for x1, y1, x2, y2 in lines.get(align_type, []):
        p.drawLine(x1, y1, x2, y2)
    p.end()

    # On (Checked) state - Bright White
    pix_on = QPixmap(24, 24)
    pix_on.fill(Qt.GlobalColor.transparent)
    p2 = QPainter(pix_on)
    p2.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    pen2 = QPen(QColor('#FFFFFF'), 2.2, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap)
    p2.setPen(pen2)
    for x1, y1, x2, y2 in lines.get(align_type, []):
        p2.drawLine(x1, y1, x2, y2)
    p2.end()

    icon = QIcon()
    icon.addPixmap(pix_off, QIcon.Mode.Normal, QIcon.State.Off)
    icon.addPixmap(pix_on, QIcon.Mode.Normal, QIcon.State.On)
    return icon


class OfficeFormattingToolbar(QWidget):
    formatting_changed = pyqtSignal()

    def __init__(self, target_editor: QTextEdit, parent=None, is_dark: bool = True):
        super().__init__(parent)
        self.setObjectName("FormattingToolbar")
        self.editor = target_editor
        self.is_dark = is_dark
        self.setStyleSheet(TOOLBAR_QSS)
        self._init_ui()
        self._connect_signals()
        self.apply_theme(is_dark)

    def apply_theme(self, is_dark: bool):
        self.is_dark = bool(is_dark)
        if is_dark:
            self.setStyleSheet(TOOLBAR_QSS)
        else:
            self.setStyleSheet("""
                QWidget#FormattingToolbar {
                    background-color: #F1F5F9;
                    border: 1px solid #CBD5E1;
                    border-radius: 6px;
                    padding: 3px;
                }
                QComboBox {
                    background-color: #FFFFFF;
                    color: #0F172A;
                    border: 1px solid #CBD5E1;
                    border-radius: 4px;
                    padding: 2px 6px;
                    font-size: 11px;
                    min-height: 24px;
                }
                QComboBox QAbstractItemView {
                    background-color: #FFFFFF;
                    color: #0F172A;
                    selection-background-color: #4F46E5;
                    selection-color: #FFFFFF;
                }
                QPushButton {
                    background-color: #FFFFFF;
                    color: #0F172A;
                    border: 1px solid #CBD5E1;
                    border-radius: 4px;
                    padding: 3px 8px;
                    font-size: 11px;
                    font-weight: 600;
                    min-height: 24px;
                }
                QPushButton:hover {
                    background-color: #EEF2FF;
                    border-color: #4F46E5;
                    color: #4F46E5;
                }
                QPushButton:checked {
                    background-color: #4F46E5;
                    border: 1px solid #4338CA;
                    color: #FFFFFF;
                }
            """)

    def _init_ui(self):
        layout = QHBoxLayout(self)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        # 1. 문단 스타일 (제목1, 제목2, 본문)
        self.combo_style = QComboBox()
        self.combo_style.setMinimumWidth(85)
        self.combo_style.addItems(["본문", "제목 1 (H1)", "제목 2 (H2)", "제목 3 (H3)"])
        self.combo_style.currentIndexChanged.connect(self._on_style_changed)
        layout.addWidget(self.combo_style)

        self._add_separator(layout)

        # 2. 글꼴 선택
        self.combo_font = QComboBox()
        self.combo_font.setMinimumWidth(105)
        fonts = [
            "맑은 고딕", "함초롬바탕", "함초롬돋움", "KoPub돋움", 
            "나눔고딕", "Aptos", "Calibri", "바탕", "돋움", "굴림"
        ]
        self.combo_font.addItems(fonts)
        self.combo_font.currentTextChanged.connect(self._on_font_family_changed)
        layout.addWidget(self.combo_font)

        # 3. 글자 크기 선택 및 1pt 미세 조절 버튼
        self.combo_size = QComboBox()
        self.combo_size.setMinimumWidth(58)
        self.combo_size.setEditable(True)
        sizes = ["8", "9", "10", "10.5", "11", "12", "14", "16", "18", "20", "24", "28", "36", "48"]
        self.combo_size.addItems(sizes)
        self.combo_size.setCurrentText("10.5")
        self.combo_size.currentTextChanged.connect(self._on_font_size_changed)
        layout.addWidget(self.combo_size)

        self.btn_size_up = QPushButton("A▲")
        self.btn_size_up.setToolTip("글자 크기 1pt 확대 (Alt+Shift+E)")
        self.btn_size_up.setFixedSize(28, 26)
        self.btn_size_up.clicked.connect(self._on_size_up)
        layout.addWidget(self.btn_size_up)

        self.btn_size_down = QPushButton("A▼")
        self.btn_size_down.setToolTip("글자 크기 1pt 축소 (Alt+Shift+R)")
        self.btn_size_down.setFixedSize(28, 26)
        self.btn_size_down.clicked.connect(self._on_size_down)
        layout.addWidget(self.btn_size_down)

        self._add_separator(layout)

        # 4. 한컴/Word 표준 글자 모양 서식 4종 토글 (가 굵게/기울임/밑줄/취소선)
        self.btn_bold = self._create_toggle_btn("가", "굵게 (Bold / Ctrl+B / Alt+Shift+B)", bold=True)
        self.btn_bold.clicked.connect(self._toggle_bold)
        layout.addWidget(self.btn_bold)

        self.btn_italic = self._create_toggle_btn("가", "기울임 (Italic / Ctrl+I / Alt+Shift+I)", italic=True)
        self.btn_italic.clicked.connect(self._toggle_italic)
        layout.addWidget(self.btn_italic)

        self.btn_underline = self._create_toggle_btn("가", "밑줄 (Underline / Ctrl+U / Alt+Shift+U)", underline=True)
        self.btn_underline.clicked.connect(self._toggle_underline)
        layout.addWidget(self.btn_underline)

        self.btn_strike = self._create_toggle_btn("가", "취소선 (Strikethrough / Alt+Shift+D)", strike=True)
        self.btn_strike.clicked.connect(self._toggle_strike)
        layout.addWidget(self.btn_strike)

        self._add_separator(layout)

        # 5. 색상 버튼
        self.btn_color = self._create_action_btn("🎨 글자색", "글자 색상 지정", self._pick_text_color)
        layout.addWidget(self.btn_color)

        self.btn_highlight = self._create_action_btn("🖍️ 형광펜", "배경 강조색(형광펜) 지정", self._pick_highlight_color)
        layout.addWidget(self.btn_highlight)

        self._add_separator(layout)

        # 6. 문단 정렬 4종 (텍스트 대신 오피스 표준 수평 막대 표시 아이콘 적용)
        self.btn_align_left = self._create_align_btn("left", "왼쪽 정렬 (Ctrl+L / Ctrl+Alt+L)", lambda: self._set_alignment(Qt.AlignmentFlag.AlignLeft))
        layout.addWidget(self.btn_align_left)

        self.btn_align_center = self._create_align_btn("center", "가운데 정렬 (Ctrl+E / Ctrl+Alt+C)", lambda: self._set_alignment(Qt.AlignmentFlag.AlignCenter))
        layout.addWidget(self.btn_align_center)

        self.btn_align_right = self._create_align_btn("right", "오른쪽 정렬 (Ctrl+R / Ctrl+Alt+R)", lambda: self._set_alignment(Qt.AlignmentFlag.AlignRight))
        layout.addWidget(self.btn_align_right)

        self.btn_align_justify = self._create_align_btn("justify", "양쪽 정렬 (Ctrl+J / Ctrl+Alt+A)", lambda: self._set_alignment(Qt.AlignmentFlag.AlignJustify))
        layout.addWidget(self.btn_align_justify)

        self._add_separator(layout)

        # 7. 문단 줄 간격 (한컴/Word 표준)
        self.combo_line_spacing = QComboBox()
        self.combo_line_spacing.setMinimumWidth(82)
        self.combo_line_spacing.setToolTip("문단 줄 간격 설정 (한컴 160% 표준)")
        self.combo_line_spacing.addItems(["130%", "160% (기본)", "180%", "200%"])
        self.combo_line_spacing.setCurrentText("160% (기본)")
        self.combo_line_spacing.currentTextChanged.connect(self._on_line_spacing_changed)
        layout.addWidget(self.combo_line_spacing)

        # 8. 글자 모양 설정 창 호출 버튼
        self.btn_font_dialog = self._create_action_btn("Aa 글자 모양...", "글꼴 및 서식 상세 대화상자 (Alt+L)", self._open_font_dialog)
        layout.addWidget(self.btn_font_dialog)

        layout.addStretch()

    def _create_action_btn(self, text: str, tooltip: str, callback):
        btn = QPushButton(text)
        btn.setToolTip(tooltip)
        btn.clicked.connect(callback)
        return btn

    def _create_toggle_btn(self, text: str, tooltip: str, bold=False, italic=False, underline=False, strike=False):
        btn = QPushButton(text)
        btn.setCheckable(True)
        btn.setToolTip(tooltip)
        btn.setFixedSize(30, 26)
        font = btn.font()
        font.setFamily("맑은 고딕")
        if bold: font.setBold(True)
        if italic: font.setItalic(True)
        if underline: font.setUnderline(True)
        if strike: font.setStrikeOut(True)
        btn.setFont(font)
        return btn

    def _create_align_btn(self, align_type: str, tooltip: str, callback):
        btn = QPushButton()
        btn.setCheckable(True)
        btn.setIcon(create_alignment_icon(align_type))
        btn.setIconSize(QSize(20, 20))
        btn.setFixedSize(30, 26)
        btn.setToolTip(tooltip)
        btn.clicked.connect(callback)
        return btn

    def _add_separator(self, layout):
        line = QFrame()
        line.setFrameShape(QFrame.Shape.VLine)
        line.setFrameShadow(QFrame.Shadow.Sunken)
        line.setStyleSheet("color: #475569; max-height: 20px;")
        layout.addWidget(line)

    def _connect_signals(self):
        if self.editor:
            self.editor.cursorPositionChanged.connect(self.update_format_state)

    def update_format_state(self):
        """커서 위치에 따라 툴바 버튼들의 상태를 실시간 동기화합니다."""
        if not self.editor:
            return

        try:
            cursor = self.editor.textCursor()
            fmt = cursor.charFormat()
            font = fmt.font()
            block_fmt = cursor.blockFormat()

            # 볼드, 이탤릭, 언더라인, 취소선
            self.btn_bold.blockSignals(True)
            self.btn_bold.setChecked(font.weight() >= QFont.Weight.Bold)
            self.btn_bold.blockSignals(False)

            self.btn_italic.blockSignals(True)
            self.btn_italic.setChecked(font.italic())
            self.btn_italic.blockSignals(False)

            self.btn_underline.blockSignals(True)
            self.btn_underline.setChecked(font.underline())
            self.btn_underline.blockSignals(False)

            self.btn_strike.blockSignals(True)
            self.btn_strike.setChecked(font.strikeOut())
            self.btn_strike.blockSignals(False)

            # 폰트 패밀리
            family = font.family()
            if family:
                self.combo_font.blockSignals(True)
                idx = self.combo_font.findText(family)
                if idx >= 0:
                    self.combo_font.setCurrentIndex(idx)
                self.combo_font.blockSignals(False)

            # 폰트 사이즈
            pt_size = font.pointSizeF() if font.pointSizeF() > 0 else fmt.fontPointSize()
            if pt_size > 0:
                self.combo_size.blockSignals(True)
                sz_str = str(int(pt_size) if pt_size.is_integer() else pt_size)
                self.combo_size.setCurrentText(sz_str)
                self.combo_size.blockSignals(False)

            # 정렬 상태 (수평 막대 아이콘 버튼)
            align = block_fmt.alignment()
            is_justify = bool(align & Qt.AlignmentFlag.AlignJustify)
            self.btn_align_left.setChecked(bool(align & Qt.AlignmentFlag.AlignLeft) and not is_justify)
            self.btn_align_center.setChecked(bool(align & Qt.AlignmentFlag.AlignHCenter))
            self.btn_align_right.setChecked(bool(align & Qt.AlignmentFlag.AlignRight))
            self.btn_align_justify.setChecked(is_justify)
        except Exception:
            pass

    def _on_font_family_changed(self, family: str):
        if family and self.editor:
            self.editor.setFontFamily(family)
            self.formatting_changed.emit()

    def _on_font_size_changed(self, size_str: str):
        try:
            sz = float(size_str)
            if sz > 0 and self.editor:
                self.editor.setFontPointSize(sz)
                self.formatting_changed.emit()
        except ValueError:
            pass

    def _on_size_up(self):
        if not self.editor: return
        cur = self.editor.fontPointSize()
        if cur <= 0: cur = 10.5
        new_sz = min(72.0, cur + 1.0)
        self.editor.setFontPointSize(new_sz)
        self.combo_size.setCurrentText(str(int(new_sz) if new_sz.is_integer() else new_sz))
        self.formatting_changed.emit()

    def _on_size_down(self):
        if not self.editor: return
        cur = self.editor.fontPointSize()
        if cur <= 0: cur = 10.5
        new_sz = max(6.0, cur - 1.0)
        self.editor.setFontPointSize(new_sz)
        self.combo_size.setCurrentText(str(int(new_sz) if new_sz.is_integer() else new_sz))
        self.formatting_changed.emit()

    def _toggle_bold(self, checked: bool):
        if self.editor:
            weight = QFont.Weight.Bold if checked else QFont.Weight.Normal
            self.editor.setFontWeight(weight)
            self.formatting_changed.emit()

    def _toggle_italic(self, checked: bool):
        if self.editor:
            self.editor.setFontItalic(checked)
            self.formatting_changed.emit()

    def _toggle_underline(self, checked: bool):
        if self.editor:
            self.editor.setFontUnderline(checked)
            self.formatting_changed.emit()

    def _toggle_strike(self, checked: bool):
        if self.editor:
            fmt = QTextCharFormat()
            fmt.setFontStrikeOut(checked)
            self._merge_char_format(fmt)
            self.formatting_changed.emit()

    def _pick_text_color(self):
        if self.editor:
            color = QColorDialog.getColor(self.editor.textColor(), self, "글자 색상 선택")
            if color.isValid():
                self.editor.setTextColor(color)
                self.formatting_changed.emit()

    def _pick_highlight_color(self):
        if self.editor:
            color = QColorDialog.getColor(QColor("#FFF1D2"), self, "형광펜 강조색 선택")
            if color.isValid():
                self.editor.setTextBackgroundColor(color)
                self.formatting_changed.emit()

    def _set_alignment(self, alignment: Qt.AlignmentFlag):
        if self.editor:
            self.editor.setAlignment(alignment)
            self.update_format_state()
            self.formatting_changed.emit()

    def _on_line_spacing_changed(self, text: str):
        if not self.editor:
            return
        pct_map = {"130%": 130, "160% (기본)": 160, "160%": 160, "180%": 180, "200%": 200}
        pct = pct_map.get(text, 160)
        cursor = self.editor.textCursor()
        block_fmt = cursor.blockFormat()
        block_fmt.setLineHeight(pct, QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
        cursor.setBlockFormat(block_fmt)
        self.formatting_changed.emit()

    def _open_font_dialog(self):
        if not self.editor:
            return
        current_font = self.editor.currentFont()
        ok, font = QFontDialog.getFont(current_font, self, "글자 모양 설정 (한컴 Alt+L 표준)")
        if ok:
            self.editor.setCurrentFont(font)
            self.update_format_state()
            self.formatting_changed.emit()

    def _on_style_changed(self, idx: int):
        if not self.editor: return
        fmt = QTextCharFormat()
        if idx == 1:  # 제목 1 (H1)
            fmt.setFontPointSize(20)
            fmt.setFontWeight(QFont.Weight.Bold)
            fmt.setForeground(QColor("#818CF8" if self.is_dark else "#1E3A8A"))
        elif idx == 2:  # 제목 2 (H2)
            fmt.setFontPointSize(16)
            fmt.setFontWeight(QFont.Weight.Bold)
            fmt.setForeground(QColor("#A5B4FC" if self.is_dark else "#1D4ED8"))
        elif idx == 3:  # 제목 3 (H3)
            fmt.setFontPointSize(13)
            fmt.setFontWeight(QFont.Weight.Bold)
            fmt.setForeground(QColor("#C7D2FE" if self.is_dark else "#2563EB"))
        else:  # 본문
            fmt.setFontPointSize(10.5)
            fmt.setFontWeight(QFont.Weight.Normal)
            fmt.setForeground(QColor("#F8FAFC" if self.is_dark else "#0F172A"))
        
        self._merge_char_format(fmt)
        self.formatting_changed.emit()

    def _clear_formatting(self):
        """선택 영역 또는 현재 커서 서식을 기본 본문 서식으로 깔끔하게 초기화합니다."""
        if not self.editor:
            return
        fmt = QTextCharFormat()
        fmt.setFontFamily("맑은 고딕")
        fmt.setFontPointSize(10.5)
        fmt.setFontWeight(QFont.Weight.Normal)
        fmt.setFontItalic(False)
        fmt.setFontUnderline(False)
        fmt.setFontStrikeOut(False)
        fmt.setForeground(QColor("#F8FAFC" if self.is_dark else "#0F172A"))
        fmt.clearBackground()
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            cursor.select(QTextCursor.SelectionType.WordUnderCursor)
        cursor.setCharFormat(fmt)
        self.editor.setCurrentCharFormat(fmt)
        self.update_format_state()
        self.formatting_changed.emit()

    def _merge_char_format(self, fmt: QTextCharFormat):
        if not self.editor: return
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            cursor.select(QTextCursor.SelectionType.WordUnderCursor)
        cursor.mergeCharFormat(fmt)
        self.editor.mergeCurrentCharFormat(fmt)
