# -*- coding: utf-8 -*-
"""
ruler_widget.py - 한컴오피스 규격 상단 마우스 대화형 가로 눈금자 (Ruler)
밀리미터(mm) 단위 눈금 표시, 좌/우 여백 시각화, 마우스 드래그로 여백 및 첫 줄 들여쓰기 조절 지원
"""

from PyQt6.QtWidgets import QWidget
from PyQt6.QtGui import QPainter, QColor, QFont, QPen, QBrush, QPolygon, QMouseEvent
from PyQt6.QtCore import Qt, pyqtSignal, QPoint

try:
    from core.hwp_spec import STANDARD_PAPERS, px_to_mm, mm_to_px
except ImportError:
    from app.core.hwp_spec import STANDARD_PAPERS, px_to_mm, mm_to_px


class OfficeHorizontalRuler(QWidget):
    margins_changed = pyqtSignal(float, float)  # (left_mm, right_mm)
    indent_changed = pyqtSignal(float)          # (indent_mm)

    def __init__(self, paper_name: str = "A4", parent=None):
        super().__init__(parent)
        self.paper = STANDARD_PAPERS.get(paper_name, STANDARD_PAPERS["A4"])
        self.setFixedHeight(26)
        
        # 여백 (기본: 공공기관 표준 좌 30mm, 우 30mm)
        self.left_margin_mm = 30.0
        self.right_margin_mm = 30.0
        self.indent_mm = 0.0  # 첫 줄 들여쓰기 (mm)
        
        # 드래그 상태 관리
        self._dragging_target = None  # 'left', 'right', 'indent'
        self._hover_target = None
        self.setMouseTracking(True)

    def set_paper_size(self, paper_name: str):
        if paper_name in STANDARD_PAPERS:
            self.paper = STANDARD_PAPERS[paper_name]
            self.update()

    def set_margins(self, left_mm: float, right_mm: float):
        self.left_margin_mm = max(5.0, min(left_mm, self.paper.width_mm - 20.0))
        self.right_margin_mm = max(5.0, min(right_mm, self.paper.width_mm - self.left_margin_mm - 10.0))
        self.update()

    def _x_to_mm(self, x: int) -> float:
        """위젯 내부 X 좌표를 용지 mm 좌표로 스케일 변환"""
        w = max(1, self.width())
        return (x / w) * self.paper.width_mm

    def _mm_to_x(self, mm: float) -> int:
        """용지 mm 좌표를 위젯 내부 X 좌표로 변환"""
        w = self.width()
        return int((mm / self.paper.width_mm) * w)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        w = self.width()
        h = self.height()

        left_x = self._mm_to_x(self.left_margin_mm)
        right_x = self._mm_to_x(self.paper.width_mm - self.right_margin_mm)

        # 1. 배경 채우기
        # 여백 영역 (짙은 톤)
        margin_bg = QColor("#1E293B")
        # 인쇄 본문 영역 (밝은 작업 톤)
        body_bg = QColor("#334155")

        painter.fillRect(0, 0, left_x, h, margin_bg)
        painter.fillRect(left_x, 0, max(0, right_x - left_x), h, body_bg)
        painter.fillRect(right_x, 0, max(0, w - right_x), h, margin_bg)

        # 테두리 선
        painter.setPen(QColor("#475569"))
        painter.drawLine(0, h - 1, w, h - 1)

        # 2. 눈금 및 숫자 그리기
        pen_tick = QPen(QColor("#94A3B8"))
        pen_tick.setWidth(1)
        painter.setPen(pen_tick)

        font = QFont("맑은 고딕", 7)
        painter.setFont(font)

        total_mm = int(self.paper.width_mm)
        for mm in range(0, total_mm + 1, 2):
            x = self._mm_to_x(mm)
            if mm % 10 == 0:
                # 10mm(1cm) 주 눈금 및 레이블
                painter.drawLine(x, h - 9, x, h - 2)
                text = str(mm // 10)
                painter.drawText(x - 6, h - 11, 14, 10, Qt.AlignmentFlag.AlignCenter, text)
            elif mm % 5 == 0:
                # 5mm 보조 눈금
                painter.drawLine(x, h - 6, x, h - 2)
            else:
                # 2mm 미세 눈금
                painter.drawLine(x, h - 4, x, h - 2)

        # 3. 여백 및 들여쓰기 마커 (한컴 스타일 인디케이터)
        # (1) 좌측 여백 마커 (하단 정삼각형)
        self._draw_marker(painter, left_x, h - 8, is_top=False, color=QColor("#6366F1"))
        
        # (2) 첫 줄 들여쓰기 마커 (상단 역삼각형)
        indent_x = self._mm_to_x(self.left_margin_mm + self.indent_mm)
        self._draw_marker(painter, indent_x, 4, is_top=True, color=QColor("#38BDF8"))

        # (3) 우측 여백 마커 (하단 정삼각형)
        self._draw_marker(painter, right_x, h - 8, is_top=False, color=QColor("#6366F1"))

    def _draw_marker(self, painter: QPainter, cx: int, cy: int, is_top: bool, color: QColor):
        painter.save()
        painter.setPen(QPen(QColor("#FFFFFF"), 1))
        painter.setBrush(QBrush(color))
        poly = QPolygon()
        if is_top:
            # 역삼각형 ▼
            poly.append(QPoint(cx - 5, cy))
            poly.append(QPoint(cx + 5, cy))
            poly.append(QPoint(cx, cy + 6))
        else:
            # 정삼각형 ▲
            poly.append(QPoint(cx, cy))
            poly.append(QPoint(cx - 5, cy + 6))
            poly.append(QPoint(cx + 5, cy + 6))
        painter.drawPolygon(poly)
        painter.restore()

    def mousePressEvent(self, event: QMouseEvent):
        if event.button() == Qt.MouseButton.LeftButton:
            x = event.position().x()
            left_x = self._mm_to_x(self.left_margin_mm)
            right_x = self._mm_to_x(self.paper.width_mm - self.right_margin_mm)
            indent_x = self._mm_to_x(self.left_margin_mm + self.indent_mm)

            if abs(x - indent_x) <= 6 and event.position().y() <= 12:
                self._dragging_target = "indent"
            elif abs(x - left_x) <= 6:
                self._dragging_target = "left"
            elif abs(x - right_x) <= 6:
                self._dragging_target = "right"

    def mouseMoveEvent(self, event: QMouseEvent):
        x = event.position().x()
        if self._dragging_target:
            cur_mm = self._x_to_mm(x)
            if self._dragging_target == "left":
                self.left_margin_mm = max(5.0, min(cur_mm, self.paper.width_mm - self.right_margin_mm - 15.0))
                self.margins_changed.emit(self.left_margin_mm, self.right_margin_mm)
            elif self._dragging_target == "right":
                right_from_edge = self.paper.width_mm - cur_mm
                self.right_margin_mm = max(5.0, min(right_from_edge, self.paper.width_mm - self.left_margin_mm - 15.0))
                self.margins_changed.emit(self.left_margin_mm, self.right_margin_mm)
            elif self._dragging_target == "indent":
                self.indent_mm = max(-20.0, min(cur_mm - self.left_margin_mm, 50.0))
                self.indent_changed.emit(self.indent_mm)
            self.update()
        else:
            # 커서 변경
            left_x = self._mm_to_x(self.left_margin_mm)
            right_x = self._mm_to_x(self.paper.width_mm - self.right_margin_mm)
            if abs(x - left_x) <= 6 or abs(x - right_x) <= 6:
                self.setCursor(Qt.CursorShape.SizeHorCursor)
            else:
                self.setCursor(Qt.CursorShape.ArrowCursor)

    def mouseReleaseEvent(self, event: QMouseEvent):
        self._dragging_target = None
