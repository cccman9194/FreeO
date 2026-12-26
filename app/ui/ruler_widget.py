# -*- coding: utf-8 -*-
"""
ruler_widget.py - 한컴오피스 규격 상단 마우스 대화형 가로 눈금자 (Ruler)
밀리미터(mm) 단위 눈금 표시, 세로/가로 용지 규격 1:1 픽셀 동기화,
좌/우/제본 여백 시각화, 마우스 드래그로 여백 및 첫 줄 들여쓰기 실시간 조절 지원
"""

from PyQt6.QtWidgets import QWidget
from PyQt6.QtGui import QPainter, QColor, QFont, QPen, QBrush, QPolygon, QMouseEvent
from PyQt6.QtCore import Qt, pyqtSignal, QPoint

try:
    from core.hwp_spec import STANDARD_PAPERS, get_paper_dimensions_mm, mm_to_px
except ImportError:
    from app.core.hwp_spec import STANDARD_PAPERS, get_paper_dimensions_mm, mm_to_px


class OfficeHorizontalRuler(QWidget):
    margins_changed = pyqtSignal(float, float)  # (left_mm, right_mm)
    indent_changed = pyqtSignal(float)          # (indent_mm)

    def __init__(self, paper_name: str = "A4", parent=None, is_landscape: bool = False, is_dark: bool = True):
        super().__init__(parent)
        self.paper_name = paper_name if paper_name in STANDARD_PAPERS else "A4"
        self.is_landscape = is_landscape
        self.is_dark = is_dark
        self.paper_width_mm, self.paper_height_mm = get_paper_dimensions_mm(self.paper_name, self.is_landscape)
        self.setFixedHeight(26)
        self.setFixedWidth(mm_to_px(self.paper_width_mm))

        # 여백 (기본: 공공기관 표준 좌 30mm, 우 30mm)
        self.left_margin_mm = 30.0
        self.right_margin_mm = 30.0
        self.gutter_mm = 0.0
        self.indent_mm = 0.0  # 첫 줄 들여쓰기 (mm)

        # 드래그 상태 관리
        self._dragging_target = None  # 'left', 'right', 'indent'
        self.setMouseTracking(True)

    @property
    def paper(self):
        return STANDARD_PAPERS.get(self.paper_name, STANDARD_PAPERS["A4"])

    def apply_theme(self, is_dark: bool):
        self.is_dark = is_dark
        self.update()

    def set_paper_size(self, paper_name: str, is_landscape: bool = False):
        if paper_name in STANDARD_PAPERS:
            self.paper_name = paper_name
        self.is_landscape = bool(is_landscape)
        self.paper_width_mm, self.paper_height_mm = get_paper_dimensions_mm(self.paper_name, self.is_landscape)
        self.setFixedWidth(mm_to_px(self.paper_width_mm))
        self.set_margins(self.left_margin_mm, self.right_margin_mm, self.gutter_mm)
        self.update()

    def set_margins(self, left_mm: float, right_mm: float, gutter_mm: float = 0.0):
        self.gutter_mm = max(0.0, float(gutter_mm))
        max_left = max(0.0, self.paper_width_mm - self.gutter_mm - 20.0)
        self.left_margin_mm = max(0.0, min(float(left_mm), max_left))
        max_right = max(0.0, self.paper_width_mm - self.gutter_mm - self.left_margin_mm - 20.0)
        self.right_margin_mm = max(0.0, min(float(right_mm), max_right))
        self.update()

    def set_indent(self, indent_mm: float):
        self.indent_mm = max(-20.0, min(float(indent_mm), 60.0))
        self.update()

    def _x_to_mm(self, x: float) -> float:
        w = max(1, self.width())
        return (x / w) * self.paper_width_mm

    def _mm_to_x(self, mm: float) -> int:
        w = self.width()
        return int(round((mm / max(1.0, self.paper_width_mm)) * w))

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        w = self.width()
        h = self.height()

        gutter_x = self._mm_to_x(self.gutter_mm)
        left_x = self._mm_to_x(self.gutter_mm + self.left_margin_mm)
        right_x = self._mm_to_x(self.paper_width_mm - self.right_margin_mm)

        # 1. 배경 채우기 (다크/라이트 대응)
        if self.is_dark:
            margin_bg = QColor("#1E293B")
            gutter_bg = QColor("#0F172A")
            body_bg = QColor("#334155")
            border_col = QColor("#475569")
            tick_col = QColor("#94A3B8")
            text_col = QColor("#E2E8F0")
        else:
            margin_bg = QColor("#CBD5E1")
            gutter_bg = QColor("#94A3B8")
            body_bg = QColor("#FFFFFF")
            border_col = QColor("#94A3B8")
            tick_col = QColor("#475569")
            text_col = QColor("#0F172A")

        painter.fillRect(0, 0, w, h, margin_bg)
        if gutter_x > 0:
            painter.fillRect(0, 0, gutter_x, h, gutter_bg)
        painter.fillRect(left_x, 0, max(0, right_x - left_x), h, body_bg)

        # 테두리 선
        painter.setPen(border_col)
        painter.drawRect(0, 0, w - 1, h - 1)

        # 2. 눈금 및 숫자 그리기 (본문 시작점 기준 또는 용지 좌측 기준 cm 표시)
        pen_tick = QPen(tick_col)
        pen_tick.setWidth(1)
        painter.setPen(pen_tick)

        font = QFont("맑은 고딕", 7)
        painter.setFont(font)

        total_mm = int(self.paper_width_mm)
        for mm in range(0, total_mm + 1, 2):
            x = self._mm_to_x(mm)
            if mm % 10 == 0:
                painter.setPen(pen_tick)
                painter.drawLine(x, h - 9, x, h - 2)
                painter.setPen(text_col)
                text = str(mm // 10)
                painter.drawText(x - 7, 2, 16, 12, Qt.AlignmentFlag.AlignCenter, text)
            elif mm % 5 == 0:
                painter.setPen(pen_tick)
                painter.drawLine(x, h - 6, x, h - 2)
            else:
                painter.setPen(pen_tick)
                painter.drawLine(x, h - 4, x, h - 2)

        # 3. 여백 및 들여쓰기 마커 (한컴 스타일 인디케이터)
        self._draw_marker(painter, left_x, h - 8, is_top=False, color=QColor("#6366F1"))
        indent_x = self._mm_to_x(self.gutter_mm + self.left_margin_mm + self.indent_mm)
        self._draw_marker(painter, indent_x, 3, is_top=True, color=QColor("#38BDF8"))
        self._draw_marker(painter, right_x, h - 8, is_top=False, color=QColor("#6366F1"))

    def _draw_marker(self, painter: QPainter, cx: int, cy: int, is_top: bool, color: QColor):
        painter.save()
        painter.setPen(QPen(QColor("#FFFFFF"), 1))
        painter.setBrush(QBrush(color))
        poly = QPolygon()
        if is_top:
            poly.append(QPoint(cx - 5, cy))
            poly.append(QPoint(cx + 5, cy))
            poly.append(QPoint(cx, cy + 6))
        else:
            poly.append(QPoint(cx, cy))
            poly.append(QPoint(cx - 5, cy + 6))
            poly.append(QPoint(cx + 5, cy + 6))
        painter.drawPolygon(poly)
        painter.restore()

    def mousePressEvent(self, event: QMouseEvent):
        if event.button() == Qt.MouseButton.LeftButton:
            x = event.position().x()
            y = event.position().y()
            left_x = self._mm_to_x(self.gutter_mm + self.left_margin_mm)
            right_x = self._mm_to_x(self.paper_width_mm - self.right_margin_mm)
            indent_x = self._mm_to_x(self.gutter_mm + self.left_margin_mm + self.indent_mm)

            if abs(x - indent_x) <= 7 and y <= 13:
                self._dragging_target = "indent"
            elif abs(x - left_x) <= 7:
                self._dragging_target = "left"
            elif abs(x - right_x) <= 7:
                self._dragging_target = "right"

    def mouseMoveEvent(self, event: QMouseEvent):
        x = event.position().x()
        if self._dragging_target:
            cur_mm = self._x_to_mm(x)
            if self._dragging_target == "left":
                new_left = round(
                    max(0.0, min(cur_mm - self.gutter_mm, self.paper_width_mm - self.gutter_mm - self.right_margin_mm - 20.0)),
                    1,
                )
                self.left_margin_mm = new_left
                self.margins_changed.emit(self.left_margin_mm, self.right_margin_mm)
            elif self._dragging_target == "right":
                right_from_edge = self.paper_width_mm - cur_mm
                new_right = round(
                    max(0.0, min(right_from_edge, self.paper_width_mm - self.gutter_mm - self.left_margin_mm - 20.0)),
                    1,
                )
                self.right_margin_mm = new_right
                self.margins_changed.emit(self.left_margin_mm, self.right_margin_mm)
            elif self._dragging_target == "indent":
                self.indent_mm = round(max(-20.0, min(cur_mm - (self.gutter_mm + self.left_margin_mm), 60.0)), 1)
                self.indent_changed.emit(self.indent_mm)
            self.update()
        else:
            left_x = self._mm_to_x(self.gutter_mm + self.left_margin_mm)
            right_x = self._mm_to_x(self.paper_width_mm - self.right_margin_mm)
            indent_x = self._mm_to_x(self.gutter_mm + self.left_margin_mm + self.indent_mm)
            if abs(x - left_x) <= 7 or abs(x - right_x) <= 7 or abs(x - indent_x) <= 7:
                self.setCursor(Qt.CursorShape.SizeHorCursor)
            else:
                self.setCursor(Qt.CursorShape.ArrowCursor)

    def mouseReleaseEvent(self, event: QMouseEvent):
        self._dragging_target = None
