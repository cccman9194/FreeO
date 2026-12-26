# -*- coding: utf-8 -*-
"""
page_canvas.py - 한컴/MS Word 표준 규격 다중 페이지(Multi-Page) 위지윅 용지 캔버스 및 고성능 본문 편집기
- 실제 용지 규격(A4, A3, B5, Letter × 세로/가로) 및 정밀 4면·머리말·꼬리말·제본 여백(mm) 1:1 반영
- 본문이 용지 높이를 초과하거나 쪽 나누기(Ctrl+Enter) 시 실시간 다중 페이지 분할 및 쪽 번호 렌더링
- 한컴 스타일 여백 조판 부호(┐ ┌ ┘ └), 1:1 용지 정렬 상단 눈금자, 다크/라이트 고대비 모드
- 인쇄/PDF 내보내기 시 용지 규격·방향·여백 자동 적용 및 다크모드 잉크 색상 자동 정규화
"""

from typing import Optional, List, Tuple
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QScrollArea, QTextEdit,
    QMenu, QColorDialog, QInputDialog, QFrame
)
from PyQt6.QtGui import (
    QFont, QTextCursor, QTextCharFormat, QTextBlockFormat, QTextFormat,
    QColor, QTextTable, QTextTableCell, QTextTableFormat, QTextLength,
    QKeyEvent, QMouseEvent, QPainter, QPen, QBrush, QPageSize, QPageLayout,
    QTextDocument
)
from PyQt6.QtCore import Qt, pyqtSignal, QPoint, QRectF, QTimer, QMarginsF, QSizeF

try:
    from core.hwp_spec import (
        STANDARD_PAPERS, STANDARD_MARGINS, PageMargins,
        mm_to_px, px_to_mm, get_paper_dimensions_mm, get_standard_margins
    )
    from ui.ruler_widget import OfficeHorizontalRuler
    from ui.page_setup_dialog import PageSetupDialog
    from ui.table_dialog import TableCreationDialog
    from ui.table_properties_dialog import TablePropertiesDialog
except ImportError:
    from app.core.hwp_spec import (
        STANDARD_PAPERS, STANDARD_MARGINS, PageMargins,
        mm_to_px, px_to_mm, get_paper_dimensions_mm, get_standard_margins
    )
    from app.ui.ruler_widget import OfficeHorizontalRuler
    from app.ui.page_setup_dialog import PageSetupDialog
    from app.ui.table_dialog import TableCreationDialog
    from app.ui.table_properties_dialog import TablePropertiesDialog


# 페이지네이션 내부 사용자 속성 키 (문서 본래 문단 여백 및 강제 쪽 나누기 보존용)
PROP_BASE_TOP_MARGIN = int(QTextFormat.Property.UserProperty) + 101
PROP_PAGE_BREAK = int(QTextFormat.Property.UserProperty) + 102
PAGE_GAP_PX = 28


class HancomTextEdit(QTextEdit):
    """한컴오피스 단축키, 실시간 다중 페이지 분할 렌더링, 표(Table) 인터랙티브 리사이징 지원 편집기"""
    page_setup_requested = pyqtSignal()
    table_create_requested = pyqtSignal()
    table_properties_requested = pyqtSignal()
    pagination_changed = pyqtSignal(int, int)  # (current_page_1based, total_pages)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("PaginatedEditor")
        self.setAcceptRichText(True)
        self.setMouseTracking(True)
        self.viewport().setMouseTracking(True)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.viewport().setAutoFillBackground(False)

        self._waiting_for_n_combo = False
        self._is_dark_mode = True

        # 다중 페이지 레이아웃 기하학 상태 (기본 A4 세로 + 공공기관 표준 여백)
        self._page_w_px = mm_to_px(210.0)
        self._page_h_px = mm_to_px(297.0)
        self._left_px = mm_to_px(30.0)
        self._right_px = mm_to_px(30.0)
        self._top_px = mm_to_px(35.0)
        self._bottom_px = mm_to_px(30.0)
        self._raw_top_px = mm_to_px(20.0)
        self._raw_bottom_px = mm_to_px(15.0)
        self._header_px = mm_to_px(15.0)
        self._footer_px = mm_to_px(15.0)
        self._gutter_px = 0
        self._page_gap_px = PAGE_GAP_PX
        self._page_count = 1
        self._current_page = 1
        self._repaginating = False
        self._manual_break_ys: List[float] = []

        # 실시간 리페이지네이션 디바운스 타이머
        self._repaginate_timer = QTimer(self)
        self._repaginate_timer.setSingleShot(True)
        self._repaginate_timer.setInterval(25)
        self._repaginate_timer.timeout.connect(lambda: self.repaginate(join_undo=True))

        # 마우스 인터랙티브 표 리사이징 상태 변수
        self._hover_mode: Optional[str] = None  # None, 'col', 'table_right'
        self._hover_table: Optional[QTextTable] = None
        self._hover_col_idx: int = -1

        self._resizing_mode: Optional[str] = None
        self._resizing_table: Optional[QTextTable] = None
        self._resizing_col_idx: int = -1
        self._drag_start_x: int = 0
        self._drag_start_widths: List[float] = []

        self.textChanged.connect(self._on_internal_text_changed)
        self.cursorPositionChanged.connect(self._update_current_page_from_cursor)

    # ==========================================
    # 다중 페이지 지오메트리 및 페이지 분할 엔진
    # ==========================================

    def set_theme_mode(self, is_dark: bool):
        self._is_dark_mode = bool(is_dark)
        text_col = "#FFFFFF" if is_dark else "#0F172A"
        self.setStyleSheet(f"""
            QTextEdit#PaginatedEditor {{
                background-color: transparent;
                color: {text_col};
                border: none;
                padding: 0px;
                margin: 0px;
                font-family: '맑은 고딕', '함초롬바탕', sans-serif;
                font-size: 10.5pt;
                selection-background-color: #4F46E5;
                selection-color: #FFFFFF;
            }}
        """)
        self.viewport().update()

    def set_page_geometry(
        self,
        page_w_px: int,
        page_h_px: int,
        left_px: int,
        right_px: int,
        top_px: int,
        bottom_px: int,
        raw_top_px: int,
        raw_bottom_px: int,
        header_px: int,
        footer_px: int,
        gutter_px: int,
    ):
        self._page_w_px = max(200, int(page_w_px))
        self._page_h_px = max(240, int(page_h_px))

        # 본문 영역 최소 80px 이상 보장
        max_lr = max(0, self._page_w_px - 80)
        if left_px + right_px > max_lr:
            ratio = max_lr / max(1, left_px + right_px)
            left_px = int(left_px * ratio)
            right_px = int(right_px * ratio)

        max_tb = max(0, self._page_h_px - 80)
        if top_px + bottom_px > max_tb:
            ratio = max_tb / max(1, top_px + bottom_px)
            top_px = int(top_px * ratio)
            bottom_px = int(bottom_px * ratio)

        self._left_px = max(0, int(left_px))
        self._right_px = max(0, int(right_px))
        self._top_px = max(0, int(top_px))
        self._bottom_px = max(0, int(bottom_px))
        self._raw_top_px = max(0, int(raw_top_px))
        self._raw_bottom_px = max(0, int(raw_bottom_px))
        self._header_px = max(0, int(header_px))
        self._footer_px = max(0, int(footer_px))
        self._gutter_px = max(0, int(gutter_px))

        self.setFixedWidth(self._page_w_px)
        self._apply_root_frame_margins()
        self.repaginate(join_undo=False)

    def get_body_width_px(self) -> float:
        return float(max(80, self._page_w_px - self._left_px - self._right_px))

    def get_body_height_px(self) -> float:
        return float(max(80, self._page_h_px - self._top_px - self._bottom_px))

    def get_page_count(self) -> int:
        return max(1, self._page_count)

    def get_current_page(self) -> int:
        return max(1, min(self._current_page, self._page_count))

    @property
    def page_stride_px(self) -> int:
        return self._page_h_px + self._page_gap_px

    def _apply_root_frame_margins(self):
        """QTextDocument 루트 프레임에 정확한 좌/우/상/하 여백을 적용합니다."""
        doc = self.document()
        doc.setDocumentMargin(0.0)
        root_frame = doc.rootFrame()
        rf = root_frame.frameFormat()
        need_update = (
            abs(rf.leftMargin() - self._left_px) > 0.5
            or abs(rf.rightMargin() - self._right_px) > 0.5
            or abs(rf.topMargin() - self._top_px) > 0.5
            or abs(rf.bottomMargin() - self._bottom_px) > 0.5
            or rf.padding() != 0.0
            or rf.border() != 0.0
        )
        if need_update:
            prev_block = self.signalsBlocked()
            self.blockSignals(True)
            try:
                rf.setLeftMargin(float(self._left_px))
                rf.setRightMargin(float(self._right_px))
                rf.setTopMargin(float(self._top_px))
                rf.setBottomMargin(float(self._bottom_px))
                rf.setPadding(0.0)
                rf.setBorder(0.0)
                root_frame.setFrameFormat(rf)
            finally:
                self.blockSignals(prev_block)
        doc.setTextWidth(float(self._page_w_px))

    def setHtml(self, text: str):
        super().setHtml(text)
        self._apply_root_frame_margins()
        self.repaginate(join_undo=False)

    def setPlainText(self, text: str):
        super().setPlainText(text)
        self._apply_root_frame_margins()
        self.repaginate(join_undo=False)

    def _on_internal_text_changed(self):
        if self._repaginating:
            return
        self._repaginate_timer.start()

    def insert_page_break(self):
        """현재 커서 위치에서 다음 페이지로 강제 쪽 나누기(Ctrl+Enter)를 삽입합니다."""
        cur = self.textCursor()
        cur.beginEditBlock()
        cur.insertBlock()
        bf = cur.blockFormat()
        bf.setProperty(PROP_PAGE_BREAK, True)
        bf.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        cur.setBlockFormat(bf)
        cur.endEditBlock()
        self.setTextCursor(cur)
        self.repaginate(join_undo=True)

    def repaginate(self, join_undo: bool = False):
        """
        지정된 용지 규격(page_w × page_h)과 여백(top, bottom, left, right)에 맞추어
        모든 문단 및 표의 수직 위치를 실시간 페이지 분할 레이아웃으로 정렬합니다.
        """
        if self._repaginating:
            return
        self._repaginating = True
        prev_blocked = self.signalsBlocked()
        self.blockSignals(True)
        try:
            self._apply_root_frame_margins()

            doc = self.document()
            layout = doc.documentLayout()
            stride = float(self.page_stride_px)
            page_h = float(self._page_h_px)
            top_m = float(self._top_px)
            bot_m = float(self._bottom_px)
            body_h = self.get_body_height_px()

            saved_cursor = self.textCursor()
            saved_pos = saved_cursor.position()
            saved_anchor = saved_cursor.anchor()

            edit_cur = QTextCursor(doc)

            def _apply_block_margin(blk, blk_fmt, new_top: float, base_top: float, use_join: bool):
                blk_fmt.setProperty(PROP_BASE_TOP_MARGIN, base_top)
                blk_fmt.setTopMargin(new_top)
                if use_join and doc.isUndoAvailable():
                    edit_cur.joinPreviousEditBlock()
                else:
                    edit_cur.beginEditBlock()
                edit_cur.setPosition(blk.position())
                edit_cur.setBlockFormat(blk_fmt)
                edit_cur.endEditBlock()

            def _apply_table_margin(tbl, tbl_fmt, new_top: float, base_top: float, use_join: bool):
                tbl_fmt.setProperty(PROP_BASE_TOP_MARGIN, base_top)
                tbl_fmt.setTopMargin(new_top)
                if use_join and doc.isUndoAvailable():
                    edit_cur.joinPreviousEditBlock()
                else:
                    edit_cur.beginEditBlock()
                tbl.setFormat(tbl_fmt)
                edit_cur.endEditBlock()

            # Pass 1: 이전에 삽입된 페이지네이션 여분 topMargin을 일괄 원복 후 endEditBlock()으로 자연 레이아웃 확정
            root_frame = doc.rootFrame()
            reset_needed = False
            it_chk = root_frame.begin()
            while not it_chk.atEnd():
                fr = it_chk.currentFrame()
                bl = it_chk.currentBlock()
                if fr is not None and isinstance(fr, QTextTable):
                    tf = fr.format()
                    if tf.hasProperty(PROP_BASE_TOP_MARGIN) and abs(float(tf.topMargin()) - float(tf.property(PROP_BASE_TOP_MARGIN))) > 0.5:
                        reset_needed = True
                        break
                elif bl.isValid():
                    bf = bl.blockFormat()
                    if bf.hasProperty(PROP_BASE_TOP_MARGIN) and abs(float(bf.topMargin()) - float(bf.property(PROP_BASE_TOP_MARGIN))) > 0.5:
                        reset_needed = True
                        break
                it_chk += 1

            if reset_needed:
                if join_undo and doc.isUndoAvailable():
                    edit_cur.joinPreviousEditBlock()
                else:
                    edit_cur.beginEditBlock()
                it_rst = root_frame.begin()
                while not it_rst.atEnd():
                    fr = it_rst.currentFrame()
                    bl = it_rst.currentBlock()
                    if fr is not None and isinstance(fr, QTextTable):
                        tf = fr.format()
                        if tf.hasProperty(PROP_BASE_TOP_MARGIN):
                            bt = float(tf.property(PROP_BASE_TOP_MARGIN))
                            if abs(float(tf.topMargin()) - bt) > 0.5:
                                tf.setTopMargin(bt)
                                fr.setFormat(tf)
                    elif bl.isValid():
                        bf = bl.blockFormat()
                        if bf.hasProperty(PROP_BASE_TOP_MARGIN):
                            bt = float(bf.property(PROP_BASE_TOP_MARGIN))
                            if abs(float(bf.topMargin()) - bt) > 0.5:
                                bf.setTopMargin(bt)
                                edit_cur.setPosition(bl.position())
                                edit_cur.setBlockFormat(bf)
                    it_rst += 1
                edit_cur.endEditBlock()

            # Pass 2: 위에서 아래로 순회하며 페이지 경계를 넘는 문단/표마다 즉시 반영(실시간 레이아웃 갱신)
            _ = layout.documentSize()  # Qt 지연 레이아웃(Lazy Layout) 강제 완료로 모든 문단 좌표 확정
            manual_break_ys: List[float] = []
            max_content_bottom = top_m + 10.0
            it = root_frame.begin()
            item_index = 0
            any_edited = reset_needed

            while not it.atEnd():
                frame = it.currentFrame()
                block = it.currentBlock()

                if frame is not None and isinstance(frame, QTextTable):
                    tfmt = frame.format()
                    base_top = float(tfmt.property(PROP_BASE_TOP_MARGIN)) if tfmt.hasProperty(PROP_BASE_TOP_MARGIN) else float(tfmt.topMargin())

                    f_rect = layout.frameBoundingRect(frame)
                    nat_top = f_rect.top()
                    nat_bottom = f_rect.bottom()
                    nat_h = f_rect.height()

                    k = max(0, int(nat_top // stride))
                    p_top = k * stride + top_m
                    p_bottom = k * stride + page_h - bot_m

                    extra = 0.0
                    if nat_top < p_top - 0.5:
                        extra = p_top - nat_top
                    elif nat_top >= p_bottom - 0.5:
                        extra = (k + 1) * stride + top_m - nat_top
                    elif nat_bottom > p_bottom + 0.5 and (nat_top > p_top + 2.0) and nat_h <= body_h:
                        extra = (k + 1) * stride + top_m - nat_top

                    if extra > 0.5:
                        _apply_table_margin(frame, tfmt, base_top + extra, base_top, join_undo or any_edited)
                        any_edited = True
                        f_rect = layout.frameBoundingRect(frame)

                    max_content_bottom = max(max_content_bottom, f_rect.bottom())
                    item_index += 1

                elif block.isValid():
                    bf = block.blockFormat()
                    base_top = float(bf.property(PROP_BASE_TOP_MARGIN)) if bf.hasProperty(PROP_BASE_TOP_MARGIN) else float(bf.topMargin())

                    has_manual_break = (
                        bool(bf.property(PROP_PAGE_BREAK))
                        or bool(bf.pageBreakPolicy() & QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
                    )

                    b_rect = layout.blockBoundingRect(block)
                    nat_top = b_rect.top()
                    nat_bottom = b_rect.bottom()

                    k = max(0, int(nat_top // stride))
                    p_top = k * stride + top_m
                    p_bottom = k * stride + page_h - bot_m

                    extra = 0.0
                    if has_manual_break and item_index > 0:
                        target_y = (k + 1) * stride + top_m if nat_top >= p_top - 1.0 else p_top
                        extra = max(0.0, target_y - nat_top)
                    elif nat_top < p_top - 0.5:
                        extra = p_top - nat_top
                    elif nat_top >= p_bottom - 0.5:
                        extra = (k + 1) * stride + top_m - nat_top
                    elif nat_bottom > p_bottom + 0.5 and (nat_top > p_top + 2.0):
                        extra = (k + 1) * stride + top_m - nat_top

                    if extra > 0.5:
                        _apply_block_margin(block, bf, base_top + extra, base_top, join_undo or any_edited)
                        any_edited = True
                        b_rect = layout.blockBoundingRect(block)

                    if has_manual_break and item_index > 0:
                        manual_break_ys.append(b_rect.top())

                    max_content_bottom = max(max_content_bottom, b_rect.bottom())
                    item_index += 1

                it += 1

            self._manual_break_ys = manual_break_ys

            # 총 페이지 수 계산
            last_page_idx = max(0, int(max(0.0, max_content_bottom - 1.0) // stride))
            # 만약 마지막 콘텐츠가 해당 페이지의 본문 영역 아래(하단 여백/갭)로 넘어갔으면 다음 페이지 확보
            if max_content_bottom > last_page_idx * stride + page_h - 1.0:
                last_page_idx += 1
            new_page_count = max(1, last_page_idx + 1)
            self._page_count = new_page_count

            total_height = int(new_page_count * self._page_h_px + (new_page_count - 1) * self._page_gap_px)
            if self.height() != total_height:
                self.setFixedHeight(total_height)

            # 커서 복원
            doc_len = max(0, doc.characterCount() - 1)
            rest_cur = self.textCursor()
            rest_cur.setPosition(min(saved_anchor, doc_len))
            if saved_pos != saved_anchor:
                rest_cur.setPosition(min(saved_pos, doc_len), QTextCursor.MoveMode.KeepAnchor)
            self.setTextCursor(rest_cur)

            self.viewport().update()
        finally:
            self.blockSignals(prev_blocked)
            self._repaginating = False

        self._update_current_page_from_cursor()

    def _update_current_page_from_cursor(self):
        try:
            cur_rect = self.cursorRect()
            y = max(0, cur_rect.top())
            page_idx = int(y // max(1, self.page_stride_px))
            self._current_page = max(1, min(page_idx + 1, self._page_count))
            self.pagination_changed.emit(self._current_page, self._page_count)
        except Exception:
            pass

    def paintEvent(self, event):
        """실제 용지 시트(1..N쪽), 페이지 간격(Gap), 그림자, 한컴 여백 조판 부호, 쪽 번호 렌더링"""
        painter = QPainter(self.viewport())
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, False)

        vp_rect = self.viewport().rect()
        ev_rect = event.rect()

        if self._is_dark_mode:
            desk_bg = QColor("#0B0F19")
            paper_bg = QColor("#1E293B")
            paper_border = QColor("#334155")
            shadow_col = QColor(0, 0, 0, 95)
            corner_col = QColor("#475569")
            guide_col = QColor("#334155")
            gutter_col = QColor(15, 23, 42, 130)
            pnum_col = QColor("#94A3B8")
            pb_col = QColor("#818CF8")
        else:
            desk_bg = QColor("#CBD5E1")
            paper_bg = QColor("#FFFFFF")
            paper_border = QColor("#94A3B8")
            shadow_col = QColor(15, 23, 42, 45)
            corner_col = QColor("#94A3B8")
            guide_col = QColor("#CBD5E1")
            gutter_col = QColor(226, 232, 240, 180)
            pnum_col = QColor("#64748B")
            pb_col = QColor("#4F46E5")

        # 1. 작업 공간(책상) 배경
        painter.fillRect(ev_rect, desk_bg)

        w = self._page_w_px
        h = self._page_h_px
        stride = self.page_stride_px

        first_p = max(0, ev_rect.top() // max(1, stride))
        last_p = min(self._page_count - 1, ev_rect.bottom() // max(1, stride))

        for p_idx in range(first_p, last_p + 1):
            py = p_idx * stride
            page_rect = QRectF(0, py, w - 1, h - 1)

            # 페이지 하단 미세 그림자
            painter.fillRect(QRectF(2, py + h, w - 2, 4), shadow_col)

            # 종이 본체
            painter.fillRect(page_rect, paper_bg)

            # 제본 여백(Gutter) 음영 표시
            if self._gutter_px > 0:
                painter.fillRect(QRectF(1, py + 1, self._gutter_px, h - 2), gutter_col)

            # 머리말 / 꼬리말 구분 점선
            dash_pen = QPen(guide_col, 1, Qt.PenStyle.DotLine)
            painter.setPen(dash_pen)
            if self._header_px > 0:
                hy = py + self._raw_top_px
                painter.drawLine(self._left_px, hy, w - self._right_px, hy)
            if self._footer_px > 0:
                fy = py + h - self._raw_bottom_px
                painter.drawLine(self._left_px, fy, w - self._right_px, fy)

            # 한컴 한글 스타일 4개 모서리 여백 조판 부호 (┐ ┌ ┘ └)
            bx1 = self._left_px
            by1 = py + self._top_px
            bx2 = w - self._right_px
            by2 = py + h - self._bottom_px
            arm = 12
            painter.setPen(QPen(corner_col, 1))
            # 좌상단 (┘ 형태)
            painter.drawLine(bx1 - arm, by1, bx1, by1)
            painter.drawLine(bx1, by1 - arm, bx1, by1)
            # 우상단 (└ 형태)
            painter.drawLine(bx2, by1, bx2 + arm, by1)
            painter.drawLine(bx2, by1 - arm, bx2, by1)
            # 좌하단 (┐ 형태)
            painter.drawLine(bx1 - arm, by2, bx1, by2)
            painter.drawLine(bx1, by2, bx1, by2 + arm)
            # 우하단 (┌ 형태)
            painter.drawLine(bx2, by2, bx2 + arm, by2)
            painter.drawLine(bx2, by2, bx2, by2 + arm)

            # 용지 외곽 테두리
            painter.setPen(QPen(paper_border, 1))
            painter.drawRect(page_rect)

            # 하단 쪽 번호 (- 1 -, - 2 -)
            painter.setPen(pnum_col)
            painter.setFont(QFont("맑은 고딕", 8))
            footer_y = py + h - max(22, self._bottom_px // 2 + 8)
            painter.drawText(
                QRectF(0, footer_y, w, 18),
                Qt.AlignmentFlag.AlignCenter,
                f"- {p_idx + 1} / {self._page_count} -",
            )

        # 강제 쪽 나누기 표시 배지
        if self._manual_break_ys:
            painter.setFont(QFont("맑은 고딕", 7))
            for my in self._manual_break_ys:
                badge_y = int(my) - 16
                if ev_rect.top() - 20 <= badge_y <= ev_rect.bottom() + 20:
                    painter.setPen(QPen(pb_col, 1, Qt.PenStyle.DashLine))
                    painter.drawLine(self._left_px, badge_y + 8, w - self._right_px, badge_y + 8)
                    painter.setPen(pb_col)
                    painter.drawText(
                        QRectF(self._left_px, badge_y - 1, w - self._left_px - self._right_px, 14),
                        Qt.AlignmentFlag.AlignCenter,
                        " 쪽 나누기 ",
                    )

        painter.end()
        super().paintEvent(event)

    # ==========================================
    # 키보드 단축키 (한컴/Word 표준 + Ctrl+Enter 쪽 나누기)
    # ==========================================

    def keyPressEvent(self, event: QKeyEvent):
        key = event.key()
        modifiers = event.modifiers()

        # 0. Ctrl + Enter / Return: 강제 쪽 나누기 (한컴/Word 표준)
        if modifiers == Qt.KeyboardModifier.ControlModifier and key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self.insert_page_break()
            event.accept()
            return

        # 0-1. 일반 Enter: 쪽 나누기 속성이 다음 문단으로 자동 상속되지 않도록 정리
        if modifiers == Qt.KeyboardModifier.NoModifier and key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            had_pb = bool(self.textCursor().blockFormat().property(PROP_PAGE_BREAK))
            super().keyPressEvent(event)
            if had_pb:
                cur = self.textCursor()
                bf = cur.blockFormat()
                bf.clearProperty(PROP_PAGE_BREAK)
                bf.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_Auto)
                cur.setBlockFormat(bf)
            return

        # 1. F7: 편집 용지 설정 다이얼로그 호출
        if key == Qt.Key.Key_F7 and modifiers == Qt.KeyboardModifier.NoModifier:
            self.page_setup_requested.emit()
            event.accept()
            return

        # 2. Ctrl + N 시퀀스 감지 (Ctrl+N, T: 표 만들기 / Ctrl+N, K: 표 속성)
        if modifiers == Qt.KeyboardModifier.ControlModifier and key == Qt.Key.Key_N:
            self._waiting_for_n_combo = True
            super().keyPressEvent(event)
            return

        if self._waiting_for_n_combo:
            self._waiting_for_n_combo = False
            if key == Qt.Key.Key_T:
                self.table_create_requested.emit()
                event.accept()
                return
            elif key == Qt.Key.Key_K:
                self.open_table_properties_dialog()
                event.accept()
                return

        # 3. Alt + Shift 단축키 (한컴 표준 글자 모양 & 표 위/아래 이동)
        alt_shift = (modifiers == (Qt.KeyboardModifier.AltModifier | Qt.KeyboardModifier.ShiftModifier))
        if alt_shift:
            if key == Qt.Key.Key_Up:
                if self.move_table_up():
                    event.accept()
                    return
            elif key == Qt.Key.Key_Down:
                if self.move_table_down():
                    event.accept()
                    return
            elif key == Qt.Key.Key_B:
                self.toggle_bold()
                event.accept()
                return
            elif key == Qt.Key.Key_I:
                self.toggle_italic()
                event.accept()
                return
            elif key == Qt.Key.Key_U:
                self.toggle_underline()
                event.accept()
                return
            elif key == Qt.Key.Key_D:
                self.toggle_strike()
                event.accept()
                return
            elif key in (Qt.Key.Key_E, Qt.Key.Key_C):
                self.adjust_font_size(+1)
                event.accept()
                return
            elif key in (Qt.Key.Key_R, Qt.Key.Key_N):
                self.adjust_font_size(-1)
                event.accept()
                return

        # 4. Ctrl + Alt 단축키 (문단 정렬)
        ctrl_alt = (modifiers == (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier))
        if ctrl_alt:
            if key == Qt.Key.Key_A:
                self.setAlignment(Qt.AlignmentFlag.AlignJustify)
                event.accept()
                return
            elif key == Qt.Key.Key_C:
                self.setAlignment(Qt.AlignmentFlag.AlignCenter)
                event.accept()
                return
            elif key == Qt.Key.Key_R:
                self.setAlignment(Qt.AlignmentFlag.AlignRight)
                event.accept()
                return
            elif key == Qt.Key.Key_L:
                self.setAlignment(Qt.AlignmentFlag.AlignLeft)
                event.accept()
                return

        # 5. Tab / Shift + Tab (표 내부 셀 이동 및 자동 행 추가)
        cursor = self.textCursor()
        table = cursor.currentTable()
        if table:
            if key == Qt.Key.Key_Tab and modifiers == Qt.KeyboardModifier.NoModifier:
                self._handle_table_tab_forward(table, cursor)
                event.accept()
                return
            elif key == Qt.Key.Key_Backtab or (key == Qt.Key.Key_Tab and (modifiers & Qt.KeyboardModifier.ShiftModifier)):
                self._handle_table_tab_backward(table, cursor)
                event.accept()
                return

        super().keyPressEvent(event)

    def _handle_table_tab_forward(self, table: QTextTable, cursor: QTextCursor):
        try:
            cell = table.cellAt(cursor)
            if not cell or not cell.isValid():
                return
            row = cell.row()
            col = cell.column()
            total_rows = table.rows()
            total_cols = table.columns()

            if row == total_rows - 1 and col == total_cols - 1:
                table.appendRows(1)
                next_cell = table.cellAt(row + 1, 0)
                if next_cell and next_cell.isValid():
                    self.setTextCursor(next_cell.firstCursorPosition())
            else:
                if col < total_cols - 1:
                    next_cell = table.cellAt(row, col + 1)
                else:
                    next_cell = table.cellAt(row + 1, 0)
                if next_cell and next_cell.isValid():
                    self.setTextCursor(next_cell.firstCursorPosition())
        except Exception:
            pass

    def _handle_table_tab_backward(self, table: QTextTable, cursor: QTextCursor):
        try:
            cell = table.cellAt(cursor)
            if not cell or not cell.isValid():
                return
            row = cell.row()
            col = cell.column()
            total_cols = table.columns()

            if row == 0 and col == 0:
                return

            if col > 0:
                prev_cell = table.cellAt(row, col - 1)
            else:
                prev_cell = table.cellAt(row - 1, total_cols - 1)
            if prev_cell and prev_cell.isValid():
                self.setTextCursor(prev_cell.firstCursorPosition())
        except Exception:
            pass

    def toggle_bold(self):
        fmt = QTextCharFormat()
        fmt.setFontWeight(QFont.Weight.Normal if self.fontWeight() > QFont.Weight.Normal else QFont.Weight.Bold)
        self.mergeCurrentCharFormat(fmt)

    def toggle_italic(self):
        fmt = QTextCharFormat()
        fmt.setFontItalic(not self.fontItalic())
        self.mergeCurrentCharFormat(fmt)

    def toggle_underline(self):
        fmt = QTextCharFormat()
        fmt.setFontUnderline(not self.fontUnderline())
        self.mergeCurrentCharFormat(fmt)

    def toggle_strike(self):
        cur_strike = self.currentCharFormat().fontStrikeOut()
        fmt = QTextCharFormat()
        fmt.setFontStrikeOut(not cur_strike)
        self.mergeCurrentCharFormat(fmt)

    def adjust_font_size(self, delta: int):
        cur_size = self.fontPointSize()
        if cur_size <= 0:
            cur_size = 10.5
        new_size = max(6.0, min(72.0, cur_size + delta))
        fmt = QTextCharFormat()
        fmt.setFontPointSize(new_size)
        self.mergeCurrentCharFormat(fmt)

    # ==========================================
    # 마우스 인터랙티브 표 크기 조절 (Hover & Drag)
    # ==========================================

    def _get_table_col_widths(self, table: QTextTable) -> List[float]:
        try:
            if not table:
                return []
            num_cols = table.columns()
            if num_cols <= 0:
                return []

            fmt = table.format()
            constraints = fmt.columnWidthConstraints()
            if constraints and len(constraints) == num_cols:
                return [max(25.0, float(c.rawValue())) for c in constraints]

            layout = self.document().documentLayout()
            f_rect = layout.frameBoundingRect(table)
            avg_w = max(40.0, f_rect.width() / max(1, num_cols))
            return [avg_w] * num_cols
        except Exception:
            num_cols = table.columns() if table else 1
            return [100.0] * max(1, num_cols)

    def _check_table_hover(self, pos: QPoint):
        """마우스 커서가 표 열 구분선 또는 표 우측 끝에 위치하는지 검사"""
        try:
            cur = self.cursorForPosition(pos)
            tbl = cur.currentTable()
            if tbl is None:
                for offset in (-8, 8, -15, 15):
                    c = self.cursorForPosition(pos + QPoint(offset, 0))
                    if c.currentTable():
                        tbl = c.currentTable()
                        break

            if tbl is None:
                self._hover_mode = None
                self._hover_table = None
                self._hover_col_idx = -1
                self.viewport().unsetCursor()
                return

            layout = self.document().documentLayout()
            f_rect = layout.frameBoundingRect(tbl)
            v_val = self.verticalScrollBar().value()
            h_val = self.horizontalScrollBar().value()
            tbl_top = f_rect.top() - v_val
            tbl_bottom = f_rect.bottom() - v_val
            tbl_left = f_rect.left() - h_val

            if not (tbl_top - 5 <= pos.y() <= tbl_bottom + 5):
                self._hover_mode = None
                self._hover_table = None
                self._hover_col_idx = -1
                self.viewport().unsetCursor()
                return

            cols = tbl.columns()
            if cols <= 0:
                return

            col_widths = self._get_table_col_widths(tbl)
            cur_x = tbl_left
            for c in range(cols - 1):
                cur_x += col_widths[c]
                if abs(pos.x() - cur_x) <= 6:
                    self._hover_mode = 'col'
                    self._hover_table = tbl
                    self._hover_col_idx = c
                    self.viewport().setCursor(Qt.CursorShape.SplitHCursor)
                    return

            tbl_right = tbl_left + sum(col_widths)
            if abs(pos.x() - tbl_right) <= 8:
                self._hover_mode = 'table_right'
                self._hover_table = tbl
                self._hover_col_idx = cols - 1
                self.viewport().setCursor(Qt.CursorShape.SplitHCursor)
                return

            self._hover_mode = None
            self._hover_table = None
            self._hover_col_idx = -1
            self.viewport().unsetCursor()
        except Exception:
            self._hover_mode = None
            self._hover_table = None
            self._hover_col_idx = -1
            self.viewport().unsetCursor()

    def mousePressEvent(self, event: QMouseEvent):
        try:
            if event.button() == Qt.MouseButton.LeftButton:
                pt_x = int(event.position().x() if hasattr(event, "position") else event.pos().x())
                if self._hover_mode in ('col', 'table_right') and self._hover_table:
                    self._resizing_mode = self._hover_mode
                    self._resizing_table = self._hover_table
                    self._resizing_col_idx = self._hover_col_idx
                    self._drag_start_x = pt_x
                    self._drag_start_widths = self._get_table_col_widths(self._hover_table)
                    event.accept()
                    return
        except Exception:
            pass
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent):
        try:
            pt = event.position().toPoint() if hasattr(event, "position") else event.pos()
            if self._resizing_mode in ('col', 'table_right') and self._resizing_table:
                dx = pt.x() - self._drag_start_x
                c = self._resizing_col_idx if self._resizing_mode == 'col' else len(self._drag_start_widths) - 1
                if 0 <= c < len(self._drag_start_widths):
                    new_widths = list(self._drag_start_widths)
                    new_widths[c] = max(25.0, self._drag_start_widths[c] + dx)
                    fmt = self._resizing_table.format()
                    fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, w) for w in new_widths])
                    self._resizing_table.setFormat(fmt)
                event.accept()
                return

            self._check_table_hover(pt)
        except Exception:
            pass
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent):
        try:
            if self._resizing_mode:
                self._resizing_mode = None
                self._resizing_table = None
                self.viewport().unsetCursor()
                self.textChanged.emit()
                event.accept()
                return
        except Exception:
            pass
        super().mouseReleaseEvent(event)

    # ==========================================
    # 표 위치 이동 및 고급 제어 메서드
    # ==========================================

    def open_table_properties_dialog(self, table: Optional[QTextTable] = None):
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            self.table_create_requested.emit()
            return
        dlg = TablePropertiesDialog(table, self, parent=self)
        dlg.exec()
        self.repaginate(join_undo=True)

    def move_table_up(self, table: Optional[QTextTable] = None) -> bool:
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return False

        start_pos = table.firstPosition() - 1
        end_pos = table.lastPosition() + 1
        cur = self.textCursor()
        cur.setPosition(start_pos)
        cur.setPosition(end_pos, QTextCursor.MoveMode.KeepAnchor)
        tbl_html = cur.selection().toHtml()

        cur.setPosition(start_pos)
        if not cur.movePosition(QTextCursor.MoveOperation.PreviousBlock):
            return False

        rem_cur = self.textCursor()
        rem_cur.setPosition(start_pos)
        rem_cur.setPosition(end_pos, QTextCursor.MoveMode.KeepAnchor)
        rem_cur.removeSelectedText()

        ins_cur = self.textCursor()
        ins_cur.setPosition(rem_cur.position())
        ins_cur.movePosition(QTextCursor.MoveOperation.PreviousBlock)
        ins_cur.movePosition(QTextCursor.MoveOperation.StartOfBlock)
        ins_cur.insertHtml(tbl_html)
        ins_cur.insertHtml('<p></p>')
        self.setTextCursor(ins_cur)
        self.textChanged.emit()
        return True

    def move_table_down(self, table: Optional[QTextTable] = None) -> bool:
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return False

        start_pos = table.firstPosition() - 1
        end_pos = table.lastPosition() + 1
        cur = self.textCursor()
        cur.setPosition(start_pos)
        cur.setPosition(end_pos, QTextCursor.MoveMode.KeepAnchor)
        tbl_html = cur.selection().toHtml()

        cur.setPosition(end_pos)
        if not cur.movePosition(QTextCursor.MoveOperation.NextBlock):
            return False

        rem_cur = self.textCursor()
        rem_cur.setPosition(start_pos)
        rem_cur.setPosition(end_pos, QTextCursor.MoveMode.KeepAnchor)
        rem_cur.removeSelectedText()

        ins_cur = self.textCursor()
        ins_cur.setPosition(rem_cur.position())
        if not ins_cur.atEnd():
            ins_cur.movePosition(QTextCursor.MoveOperation.NextBlock)
            ins_cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
        ins_cur.insertHtml('<p></p>')
        ins_cur.insertHtml(tbl_html)
        self.setTextCursor(ins_cur)
        self.textChanged.emit()
        return True

    def delete_table(self, table: Optional[QTextTable] = None) -> bool:
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return False
        start_pos = table.firstPosition() - 1
        end_pos = table.lastPosition() + 1
        cur = self.textCursor()
        cur.setPosition(start_pos)
        cur.setPosition(end_pos, QTextCursor.MoveMode.KeepAnchor)
        cur.removeSelectedText()
        self.textChanged.emit()
        return True

    def set_table_alignment(self, alignment: Qt.AlignmentFlag, table: Optional[QTextTable] = None):
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return
        fmt = table.format()
        fmt.setAlignment(alignment)
        table.setFormat(fmt)
        self.textChanged.emit()

    def distribute_columns_evenly(self, table: Optional[QTextTable] = None) -> bool:
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return False
        fmt = table.format()
        num_cols = table.columns()
        layout = self.document().documentLayout()
        f_rect = layout.frameBoundingRect(table)
        total_w = f_rect.width() if f_rect.width() > 50 else self.get_body_width_px()
        avg_w = total_w / max(1, num_cols)
        fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, avg_w) for _ in range(num_cols)])
        table.setFormat(fmt)
        self.textChanged.emit()
        return True

    def fit_table_to_page_width(self, table: Optional[QTextTable] = None, target_width: Optional[float] = None) -> bool:
        """표를 현재 편집 용지·여백 기준 본문 너비(100%)에 맞춤"""
        if table is None:
            table = self.textCursor().currentTable()
        if not table:
            return False
        w = float(target_width) if target_width is not None else max(120.0, self.get_body_width_px() - 6.0)
        fmt = table.format()
        num_cols = table.columns()
        avg_w = w / max(1, num_cols)
        fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, avg_w) for _ in range(num_cols)])
        table.setFormat(fmt)
        self.textChanged.emit()
        return True

    # ==========================================
    # 컨텍스트 메뉴 (우클릭 표 편집 + 쪽 나누기)
    # ==========================================

    def contextMenuEvent(self, event):
        menu = self.createStandardContextMenu()
        cursor = self.textCursor()
        table = cursor.currentTable()

        menu.addSeparator()
        act_pb = menu.addAction("📄 쪽 나누기 삽입 (Ctrl+Enter)")
        act_pb.triggered.connect(self.insert_page_break)
        act_ps = menu.addAction("📐 편집 용지 설정 (F7)...")
        act_ps.triggered.connect(self.page_setup_requested.emit)

        if table:
            menu.addSeparator()
            tbl_menu = menu.addMenu("📊 표(Table) 상용 제어")

            act_props = tbl_menu.addAction("📐 표/셀 속성 (Ctrl+N, K / P)...")
            act_props.triggered.connect(lambda: self.open_table_properties_dialog(table))

            tbl_menu.addSeparator()

            pos_menu = tbl_menu.addMenu("🧭 표 위치 및 정렬")
            pos_menu.addAction("⬅️ 왼쪽 정렬").triggered.connect(lambda: self.set_table_alignment(Qt.AlignmentFlag.AlignLeft, table))
            pos_menu.addAction("⏺️ 가운데 정렬").triggered.connect(lambda: self.set_table_alignment(Qt.AlignmentFlag.AlignHCenter, table))
            pos_menu.addAction("➡️ 오른쪽 정렬").triggered.connect(lambda: self.set_table_alignment(Qt.AlignmentFlag.AlignRight, table))
            pos_menu.addSeparator()
            pos_menu.addAction("⬆️ 한 문단 위로 이동 (Alt+Shift+Up)").triggered.connect(lambda: self.move_table_up(table))
            pos_menu.addAction("⬇️ 한 문단 아래로 이동 (Alt+Shift+Down)").triggered.connect(lambda: self.move_table_down(table))

            size_menu = tbl_menu.addMenu("↔️ 크기 맞춤")
            size_menu.addAction("↔️ 모든 열 너비 균등 분배").triggered.connect(lambda: self.distribute_columns_evenly(table))
            size_menu.addAction("↔️ 본문 너비(100%)에 맞춤").triggered.connect(lambda: self.fit_table_to_page_width(table))

            tbl_menu.addSeparator()

            cell = table.cellAt(cursor)
            row = cell.row()
            col = cell.column()

            tbl_menu.addAction("➕ 아래에 행 삽입").triggered.connect(lambda: table.insertRows(row + 1, 1))
            tbl_menu.addAction("➕ 위에 행 삽입").triggered.connect(lambda: table.insertRows(row, 1))
            tbl_menu.addAction("➕ 오른쪽에 열 삽입").triggered.connect(lambda: table.insertColumns(col + 1, 1))
            tbl_menu.addAction("➕ 왼쪽에 열 삽입").triggered.connect(lambda: table.insertColumns(col, 1))

            tbl_menu.addSeparator()

            tbl_menu.addAction("❌ 현재 행 삭제").triggered.connect(lambda: table.removeRows(row, 1))
            tbl_menu.addAction("❌ 현재 열 삭제").triggered.connect(lambda: table.removeColumns(col, 1))
            tbl_menu.addAction("🗑️ 표 전체 삭제").triggered.connect(lambda: self.delete_table(table))

            tbl_menu.addSeparator()

            tbl_menu.addAction("🔲 선택 셀 합치기 (M)").triggered.connect(lambda: table.mergeCells(cursor))
            tbl_menu.addAction("✂️ 셀 분할 (S)...").triggered.connect(lambda: self._split_current_cell(table, row, col))
            tbl_menu.addAction("🎨 셀 배경색 지정...").triggered.connect(lambda: self._set_cell_bg_color(cell))

        menu.exec(event.globalPos())

    def _split_current_cell(self, table: QTextTable, row: int, col: int):
        num_rows, ok1 = QInputDialog.getInt(self, "셀 분할", "분할할 행(줄) 수:", 1, 1, 10)
        if not ok1:
            return
        num_cols, ok2 = QInputDialog.getInt(self, "셀 분할", "분할할 열(칸) 수:", 2, 1, 10)
        if ok2 and (num_rows > 1 or num_cols > 1):
            table.splitCell(row, col, num_rows, num_cols)

    def _set_cell_bg_color(self, cell: QTextTableCell):
        color = QColorDialog.getColor(QColor("#334155"), self, "셀 배경색 선택")
        if color.isValid():
            fmt = cell.format()
            fmt.setBackground(color)
            cell.setFormat(fmt)


class A4PageCanvasWidget(QWidget):
    """
    한컴/MS Word 표준 다중 페이지 용지 캔버스
    - 1:1 정렬 상단 눈금자 + 다중 페이지 분할 본문 편집기 + 인쇄/PDF 레이아웃 완벽 연동
    """
    text_changed = pyqtSignal()
    page_setup_changed = pyqtSignal(str, bool, object)  # (paper_name, is_landscape, PageMargins)
    page_info_changed = pyqtSignal(int, int)            # (current_page, total_pages)

    def __init__(self, parent=None, is_dark_mode: bool = True):
        super().__init__(parent)
        self.paper_name = "A4"
        self.is_landscape = False
        self.margins = get_standard_margins("public_default")
        self.is_dark_mode = is_dark_mode

        self._init_ui()
        self.apply_theme_style(self.is_dark_mode)
        self._apply_margins_to_editor()

    def _init_ui(self):
        root_layout = QVBoxLayout(self)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        # 1. 상단 1:1 용지 정렬 눈금자 스크롤 바 (항상 상단 고정, 가로 스크롤만 본문과 1:1 동기화)
        self.ruler_scroll = QScrollArea()
        self.ruler_scroll.setWidgetResizable(True)
        self.ruler_scroll.setFixedHeight(30)
        self.ruler_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.ruler_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.ruler_scroll.setFrameShape(QFrame.Shape.NoFrame)

        self.ruler_container = QWidget()
        self.ruler_container.setStyleSheet("background-color: transparent;")
        ruler_lay = QHBoxLayout(self.ruler_container)
        # 본문 scroll_area 수직 스크롤바(10px) 폭을 보정해 눈금자와 용지 좌우 경계를 0px 오차로 정렬
        ruler_lay.setContentsMargins(24, 2, 34, 2)
        ruler_lay.setAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter)

        self.ruler = OfficeHorizontalRuler(self.paper_name, self.ruler_container, is_landscape=self.is_landscape, is_dark=self.is_dark_mode)
        self.ruler.margins_changed.connect(self._on_ruler_margins_changed)
        self.ruler.indent_changed.connect(self._on_ruler_indent_changed)
        ruler_lay.addWidget(self.ruler)

        self.ruler_scroll.setWidget(self.ruler_container)
        root_layout.addWidget(self.ruler_scroll)

        # 2. 스크롤 뷰포트 (다중 페이지 오피스 작업 공간)
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setFrameShape(QFrame.Shape.NoFrame)
        self.scroll_area.horizontalScrollBar().valueChanged.connect(
            self.ruler_scroll.horizontalScrollBar().setValue
        )

        self.container_widget = QWidget()
        self.container_widget.setStyleSheet("background-color: transparent;")
        container_layout = QHBoxLayout(self.container_widget)
        container_layout.setContentsMargins(24, 20, 24, 32)
        container_layout.setAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop)

        # 3. 페이지 카드 컨테이너 (하위 호환을 위해 self.page_card 이름 유지)
        self.page_card = QWidget()
        self.page_card.setObjectName("PageCard")
        self.page_card.setStyleSheet("background-color: transparent; border: none;")

        card_layout = QVBoxLayout(self.page_card)
        card_layout.setContentsMargins(0, 0, 0, 0)
        card_layout.setSpacing(0)

        # 4. 다중 페이지 분할 본문 편집기
        self.editor = HancomTextEdit(self.page_card)
        _default_font = QFont("맑은 고딕")
        _default_font.setPointSizeF(10.5)
        self.editor.setFont(_default_font)
        self.editor.textChanged.connect(self.text_changed)
        self.editor.page_setup_requested.connect(self.open_page_setup_dialog)
        self.editor.table_create_requested.connect(self.open_table_creation_dialog)
        self.editor.table_properties_requested.connect(self.open_table_properties_dialog)
        self.editor.pagination_changed.connect(self._on_pagination_changed)
        self.editor.cursorPositionChanged.connect(self._ensure_cursor_visible_in_scroll)

        card_layout.addWidget(self.editor)
        container_layout.addWidget(self.page_card)
        self.scroll_area.setWidget(self.container_widget)
        root_layout.addWidget(self.scroll_area)

    def apply_theme_style(self, is_dark: bool):
        """다크모드/라이트모드에 맞춘 작업공간, 눈금자 및 다중 페이지 캔버스 스타일링"""
        self.is_dark_mode = bool(is_dark)
        if is_dark:
            self.ruler_scroll.setStyleSheet("QScrollArea { background-color: #0F172A; border-bottom: 1px solid #334155; }")
            self.scroll_area.setStyleSheet("QScrollArea { background-color: #0B0F19; border: none; }")
        else:
            self.ruler_scroll.setStyleSheet("QScrollArea { background-color: #E2E8F0; border-bottom: 1px solid #94A3B8; }")
            self.scroll_area.setStyleSheet("QScrollArea { background-color: #CBD5E1; border: none; }")
        self.ruler.apply_theme(self.is_dark_mode)
        self.editor.set_theme_mode(self.is_dark_mode)

    def _apply_margins_to_editor(self):
        w_mm, h_mm = get_paper_dimensions_mm(self.paper_name, self.is_landscape)
        page_w_px = mm_to_px(w_mm)
        page_h_px = mm_to_px(h_mm)

        gutter_px = mm_to_px(self.margins.gutter_mm)
        left_px = mm_to_px(self.margins.left_mm + self.margins.gutter_mm)
        right_px = mm_to_px(self.margins.right_mm)
        raw_top_px = mm_to_px(self.margins.top_mm)
        raw_bottom_px = mm_to_px(self.margins.bottom_mm)
        header_px = mm_to_px(self.margins.header_mm)
        footer_px = mm_to_px(self.margins.footer_mm)
        top_px = raw_top_px + header_px
        bottom_px = raw_bottom_px + footer_px

        self.page_card.setFixedWidth(page_w_px)
        self.ruler.set_paper_size(self.paper_name, self.is_landscape)
        self.ruler.set_margins(self.margins.left_mm, self.margins.right_mm, self.margins.gutter_mm)

        self.editor.set_page_geometry(
            page_w_px=page_w_px,
            page_h_px=page_h_px,
            left_px=left_px,
            right_px=right_px,
            top_px=top_px,
            bottom_px=bottom_px,
            raw_top_px=raw_top_px,
            raw_bottom_px=raw_bottom_px,
            header_px=header_px,
            footer_px=footer_px,
            gutter_px=gutter_px,
        )

    def apply_page_setup(self, paper_name: str, is_landscape: bool, margins: PageMargins, emit_signal: bool = True):
        """외부(파일 로드, AI 액션, 다이얼로그)에서 용지 규격/방향/여백을 안전하게 일괄 적용합니다."""
        self.paper_name = paper_name if paper_name in STANDARD_PAPERS else "A4"
        self.is_landscape = bool(is_landscape)
        self.margins = margins.clone() if margins else get_standard_margins("public_default")
        self._apply_margins_to_editor()
        if emit_signal:
            self.page_setup_changed.emit(self.paper_name, self.is_landscape, self.margins.clone())

    def get_page_setup(self) -> Tuple[str, bool, PageMargins]:
        return self.paper_name, self.is_landscape, self.margins.clone()

    def get_page_count(self) -> int:
        return self.editor.get_page_count()

    def get_current_page(self) -> int:
        return self.editor.get_current_page()

    def get_page_summary_text(self) -> str:
        orient = "가로" if self.is_landscape else "세로"
        return (
            f"쪽: {self.get_current_page()} / {self.get_page_count()} | "
            f"{self.paper_name} {orient} | "
            f"여백 상{self.margins.top_mm:.0f} 하{self.margins.bottom_mm:.0f} "
            f"좌{self.margins.left_mm:.0f} 우{self.margins.right_mm:.0f}mm"
        )

    def _on_pagination_changed(self, current_page: int, total_pages: int):
        self.page_info_changed.emit(current_page, total_pages)

    def _ensure_cursor_visible_in_scroll(self):
        try:
            crect = self.editor.cursorRect()
            pt = self.editor.mapTo(self.container_widget, crect.center())
            self.scroll_area.ensureVisible(pt.x(), pt.y(), 40, 60)
            # 현재 문단 들여쓰기를 눈금자에 동기화
            indent_px = self.editor.textCursor().blockFormat().textIndent()
            self.ruler.set_indent(px_to_mm(int(indent_px)))
        except Exception:
            pass

    def _on_ruler_margins_changed(self, left_mm: float, right_mm: float):
        self.margins.left_mm = left_mm
        self.margins.right_mm = right_mm
        self._apply_margins_to_editor()
        self.page_setup_changed.emit(self.paper_name, self.is_landscape, self.margins.clone())

    def _on_ruler_indent_changed(self, indent_mm: float):
        cur = self.editor.textCursor()
        bf = cur.blockFormat()
        bf.setTextIndent(float(mm_to_px(indent_mm)))
        cur.setBlockFormat(bf)
        self.text_changed.emit()

    def open_page_setup_dialog(self):
        dlg = PageSetupDialog(
            current_paper=self.paper_name,
            current_margins=self.margins,
            is_landscape=self.is_landscape,
            parent=self
        )
        if dlg.exec() == PageSetupDialog.DialogCode.Accepted:
            paper_key, landscape, margins = dlg.get_result()
            self.apply_page_setup(paper_key, landscape, margins, emit_signal=True)

    def insert_page_break(self):
        self.editor.insert_page_break()

    def open_table_creation_dialog(self):
        dlg = TableCreationDialog(parent=self)
        if dlg.exec() == TableCreationDialog.DialogCode.Accepted:
            rows, cols, has_header, autofit = dlg.get_result()
            self.insert_table(rows, cols, has_header)

    def open_table_properties_dialog(self):
        self.editor.open_table_properties_dialog()

    def insert_table(self, rows: int, cols: int, has_header: bool = True):
        try:
            cursor = self.editor.textCursor()
            table_fmt = QTextTableFormat()
            table_fmt.setBorder(1)
            border_col = QColor("#64748B") if self.is_dark_mode else QColor("#475569")
            table_fmt.setBorderBrush(border_col)
            table_fmt.setBorderStyle(QTextTableFormat.BorderStyle.BorderStyle_Solid)
            table_fmt.setCellPadding(6)
            table_fmt.setCellSpacing(0)
            table_fmt.setAlignment(Qt.AlignmentFlag.AlignCenter)

            # 현재 편집 용지 및 여백에 따른 실제 본문 가용 폭으로 균등 계산
            avail_w = max(120.0, self.editor.get_body_width_px() - 6.0)
            each_col_w = max(35.0, avail_w / max(1, cols))
            constraints = [QTextLength(QTextLength.Type.FixedLength, each_col_w) for _ in range(cols)]
            table_fmt.setColumnWidthConstraints(constraints)

            table = cursor.insertTable(rows, cols, table_fmt)
            if not table:
                return

            if has_header and rows > 0:
                hdr_bg = QColor("#334155") if self.is_dark_mode else QColor("#F1F5F9")
                for c in range(cols):
                    cell = table.cellAt(0, c)
                    if cell and cell.isValid():
                        cell_fmt = cell.format()
                        cell_fmt.setBackground(hdr_bg)
                        cell.setFormat(cell_fmt)
                        c_cursor = cell.firstCursorPosition()
                        c_fmt = QTextCharFormat()
                        c_fmt.setFontWeight(QFont.Weight.Bold)
                        c_fmt.setForeground(QColor("#FFFFFF") if self.is_dark_mode else QColor("#0F172A"))
                        c_cursor.setCharFormat(c_fmt)
                        c_cursor.insertText(f"항목 {c + 1}")

            first_cell = table.cellAt(0, 0)
            if first_cell and first_cell.isValid():
                self.editor.setTextCursor(first_cell.firstCursorPosition())
            self.editor.repaginate(join_undo=True)
            self.text_changed.emit()
        except Exception as e:
            print(f"표 삽입 오류: {e}")

    # ==========================================
    # 인쇄 / PDF 내보내기용 용지 설정 및 클린 문서 생성
    # ==========================================

    def configure_printer(self, printer) -> None:
        """현재 캔버스에 설정된 용지 규격(A4/A3/B5/Letter), 방향, 여백(mm)을 QPrinter에 정확히 적용합니다."""
        page_size_map = {
            "A4": QPageSize.PageSizeId.A4,
            "A3": QPageSize.PageSizeId.A3,
            "B5": QPageSize.PageSizeId.B5,
            "Letter": QPageSize.PageSizeId.Letter,
        }
        p_id = page_size_map.get(self.paper_name, QPageSize.PageSizeId.A4)
        page_size = QPageSize(p_id)
        orientation = (
            QPageLayout.Orientation.Landscape
            if self.is_landscape
            else QPageLayout.Orientation.Portrait
        )
        margins = QMarginsF(
            self.margins.left_mm + self.margins.gutter_mm,
            self.margins.top_mm + self.margins.header_mm,
            self.margins.right_mm,
            self.margins.bottom_mm + self.margins.footer_mm,
        )
        layout = QPageLayout(page_size, orientation, margins, QPageLayout.Unit.Millimeter)
        printer.setPageLayout(layout)

    def create_printable_document(self) -> QTextDocument:
        """
        인쇄/PDF 출력 전용 클린 문서 복제본을 생성합니다.
        - 화면 페이지네이션용 여분 topMargin을 원복하여 QPrinter 자체 페이지 분할과 이중 여백 방지
        - 강제 쪽 나누기(PROP_PAGE_BREAK)를 표준 PageBreak_AlwaysBefore로 보존
        - 다크모드 밝은 글자색(#FFFFFF/#F8FAFC 등)을 인쇄용 진한 검정(#0F172A)으로 자동 변환
        """
        clone = self.editor.document().clone()
        clone.setDocumentMargin(0.0)
        rf = clone.rootFrame().frameFormat()
        rf.setLeftMargin(0.0)
        rf.setRightMargin(0.0)
        rf.setTopMargin(0.0)
        rf.setBottomMargin(0.0)
        clone.rootFrame().setFrameFormat(rf)

        light_inks = {"#ffffff", "#f8fafc", "#e2e8f0", "#cbd5e1", "#f1f5f9"}
        dark_bgs = {"#1e293b", "#0f172a", "#0b0f19", "#334155"}

        cur = QTextCursor(clone)
        root_frame = clone.rootFrame()
        it = root_frame.begin()
        while not it.atEnd():
            frame = it.currentFrame()
            block = it.currentBlock()
            if frame is not None and isinstance(frame, QTextTable):
                tfmt = frame.format()
                if tfmt.hasProperty(PROP_BASE_TOP_MARGIN):
                    tfmt.setTopMargin(float(tfmt.property(PROP_BASE_TOP_MARGIN)))
                if tfmt.background().color().isValid() and tfmt.background().color().name().lower() in dark_bgs:
                    tfmt.setBackground(QColor("#FFFFFF"))
                frame.setFormat(tfmt)
                for r in range(frame.rows()):
                    for c in range(frame.columns()):
                        cell = frame.cellAt(r, c)
                        cfmt = cell.format()
                        if cfmt.background().color().isValid() and cfmt.background().color().name().lower() in dark_bgs:
                            cfmt.setBackground(QColor("#F1F5F9" if r == 0 else "#FFFFFF"))
                            cell.setFormat(cfmt)
            elif block.isValid():
                bf = block.blockFormat()
                changed = False
                if bf.hasProperty(PROP_BASE_TOP_MARGIN):
                    bf.setTopMargin(float(bf.property(PROP_BASE_TOP_MARGIN)))
                    changed = True
                if bf.property(PROP_PAGE_BREAK):
                    bf.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
                    changed = True
                if changed:
                    cur.setPosition(block.position())
                    cur.setBlockFormat(bf)
            it += 1

        # 전체 블록(표 셀 내부 포함)의 다크모드용 흰 텍스트를 인쇄용 검정으로 정규화
        blk = clone.begin()
        while blk.isValid():
            b_it = blk.begin()
            while not b_it.atEnd():
                frag = b_it.fragment()
                if frag.isValid() and not frag.charFormat().isImageFormat():
                    cf = frag.charFormat()
                    fg = cf.foreground().color()
                    if fg.isValid() and fg.name().lower() in light_inks:
                        cur.setPosition(frag.position())
                        cur.setPosition(frag.position() + frag.length(), QTextCursor.MoveMode.KeepAnchor)
                        new_cf = QTextCharFormat()
                        new_cf.setForeground(QColor("#0F172A"))
                        cur.mergeCharFormat(new_cf)
                b_it += 1
            blk = blk.next()

        return clone

    def print_to_printer(self, printer) -> None:
        self.configure_printer(printer)
        printable_doc = self.create_printable_document()
        printable_doc.print(printer)
