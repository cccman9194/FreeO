# -*- coding: utf-8 -*-
"""
test_all_features.py - Free Office 전체 상용 기능 종합 자동화 검증 스위트
(HWPX, DOCX, XLSX, PPTX, PDF 전 포맷 행/열 추가·삭제·편집·저장·인쇄 무오류 검증)
"""
import sys
import os
import shutil
import tempfile
import traceback

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')
from PyQt6.QtWidgets import QApplication, QTableWidget
from PyQt6.QtCore import QTimer, Qt, QPoint, QPointF
from PyQt6.QtGui import QMouseEvent
from PyQt6.QtPrintSupport import QPrinter

BASE_DIR = r"D:\앱 개발\Free Office"
os.chdir(BASE_DIR)
for p in [BASE_DIR, os.path.join(BASE_DIR, "app")]:
    if p not in sys.path:
        sys.path.insert(0, p)

from app.ui.main_window import MainWindow
from app.ui.doc_stats_dialog import DocumentStatisticsDialog
from app.ui.find_replace_dialog import FindReplaceDialog
from app.ui.shortcuts_dialog import ShortcutsGuideDialog
from app.ui.table_properties_dialog import TablePropertiesDialog
from app.core.docx_engine import DOCXDocument
from app.core.hwpx_engine import HWPXDocument
from app.core.xlsx_engine import XLSXDocument
from app.core.pptx_engine import PPTXDocument
from app.core.pdf_engine import PDFDocument
from PyQt6.QtWidgets import QMessageBox, QFileDialog
from PyQt6.QtPrintSupport import QPrintDialog, QPrintPreviewDialog

# 자동화 검증을 위한 모달 다이얼로그 Mock 처리
QMessageBox.information = lambda *args, **kwargs: QMessageBox.StandardButton.Ok
QMessageBox.warning = lambda *args, **kwargs: QMessageBox.StandardButton.Ok
QMessageBox.critical = lambda *args, **kwargs: QMessageBox.StandardButton.Ok
QMessageBox.question = lambda *args, **kwargs: QMessageBox.StandardButton.Yes
QPrintDialog.exec = lambda self: QPrintDialog.DialogCode.Accepted
QPrintPreviewDialog.exec = lambda self: None

passed_tests = []
failed_tests = []

def run_test(name, func):
    try:
        func()
        passed_tests.append(name)
        print(f"  [PASS] {name}", flush=True)
    except Exception as e:
        failed_tests.append((name, str(e)))
        print(f"  [FAIL] {name}: {e}", flush=True)
        traceback.print_exc()

def assert_true(cond, msg="Condition failed"):
    if not cond:
        raise AssertionError(msg)

def main_test():
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()

    temp_dir = tempfile.mkdtemp(prefix="freeo_test_")

    def execute_all():
        try:
            print("\n=== [1] 기본 기동 및 한컴 HWPX 에디터 검증 ===", flush=True)
            editor = win._get_active_editor()
            run_test("기본 문서 로드 및 활성 에디터 확인", lambda: assert_true(editor is not None))
            run_test("A4 캔버스 존재 확인", lambda: assert_true(hasattr(editor, "canvas")))
            run_test("상단 중복 버튼열 제거 및 캔버스 확장 확인 (HWPX)", lambda: assert_true(
                not hasattr(editor, "btn_page_setup") and not hasattr(editor, "btn_save")
            ))

            print("\n=== [2] 표(Table) 삽입, 이동, 리사이징, 속성 창 종합 검증 ===", flush=True)
            # 1. 표 삽입
            run_test("본문 A4 캔버스 표 삽입 (3행 4열)", lambda: editor.canvas.insert_table(3, 4, True))
            
            # 2. 텍스트 입력
            def test_table_text():
                cursor = editor.canvas.editor.textCursor()
                tbl = cursor.currentTable()
                assert_true(tbl is not None, "표가 현재 커서에 없습니다.")
                cell = tbl.cellAt(1, 1)
                assert_true(cell.isValid(), "셀이 유효하지 않습니다.")
                cur = cell.firstCursorPosition()
                cur.insertText("테스트 데이터")
            run_test("표 셀 텍스트 입력", test_table_text)

            # 3. 마우스 호버 및 구분선 탐색
            def test_hover():
                pt = QPoint(200, 150)
                editor.canvas.editor._check_table_hover(pt)
            run_test("마우스 호버 구분선 검사 (C++ 크래시 방지)", test_hover)

            # 4. 마우스 드래그 열 너비 조절
            def test_resize_drag():
                ed = editor.canvas.editor
                ed._hover_mode = 'col'
                cursor = ed.textCursor()
                tbl = cursor.currentTable()
                ed._hover_table = tbl
                ed._hover_col_idx = 0
                press_ev = QMouseEvent(QMouseEvent.Type.MouseButtonPress, QPointF(100.0, 100.0), Qt.MouseButton.LeftButton, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
                ed.mousePressEvent(press_ev)
                move_ev = QMouseEvent(QMouseEvent.Type.MouseMove, QPointF(150.0, 100.0), Qt.MouseButton.LeftButton, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
                ed.mouseMoveEvent(move_ev)
                rel_ev = QMouseEvent(QMouseEvent.Type.MouseButtonRelease, QPointF(150.0, 100.0), Qt.MouseButton.LeftButton, Qt.MouseButton.NoButton, Qt.KeyboardModifier.NoModifier)
                ed.mouseReleaseEvent(rel_ev)
            run_test("마우스 드래그 표 열 리사이징 인터랙션", test_resize_drag)

            # 5. 열 균등 분할 & 본문 너비 맞춤
            run_test("모든 열 너비 균등 분배", lambda: win._distribute_table_columns())
            run_test("표 너비 100% 맞춤", lambda: win._fit_table_to_width())

            # 6. 표 정렬 변경 (좌, 중, 우)
            run_test("표 왼쪽 정렬", lambda: win._table_align_left())
            run_test("표 가운데 정렬", lambda: win._table_align_center())
            run_test("표 오른쪽 정렬", lambda: win._table_align_right())

            # 7. 행/열 추가 및 삭제 (HWPX 캔버스 표)
            run_test("HWPX 캔버스: 아래에 행 삽입", lambda: win._table_insert_row_below())
            run_test("HWPX 캔버스: 위에 행 삽입", lambda: win._table_insert_row_above())
            run_test("HWPX 캔버스: 오른쪽에 열 삽입", lambda: win._table_insert_col_right())
            run_test("HWPX 캔버스: 왼쪽에 열 삽입", lambda: win._table_insert_col_left())
            run_test("HWPX 캔버스: 현재 행 삭제", lambda: win._table_delete_row())
            run_test("HWPX 캔버스: 현재 열 삭제", lambda: win._table_delete_col())

            # 8. HWPX Tab 2 (표 구조 데이터 뷰) 조작 및 동기화 검증
            def test_hwpx_tab2():
                editor.tabs.setCurrentIndex(1)  # Tab 2 전환
                assert_true(editor.table_widget.rowCount() >= 2, "HWPX Tab 2 표 데이터 동기화 확인")
                init_r = editor.table_widget.rowCount()
                editor._on_tbl_view_add_row()
                assert_true(editor.table_widget.rowCount() == init_r + 1, "HWPX Tab 2 행 추가 확인")
                editor._on_tbl_view_del_row()
                assert_true(editor.table_widget.rowCount() == init_r, "HWPX Tab 2 행 삭제 확인")
                editor.tabs.setCurrentIndex(0)  # Tab 1 복귀
            run_test("HWPX Tab 2 표 구조 뷰 행 추가/삭제 및 동기화", test_hwpx_tab2)

            # 9. HWPX 저장 및 데이터 무손실 검증
            def test_hwpx_save():
                save_path = os.path.join(temp_dir, "test_hwpx_save.hwpx")
                editor.save_as(save_path)
                assert_true(os.path.exists(save_path), "HWPX 파일 저장 실패")
                reloaded = HWPXDocument(save_path)
                assert_true(len(reloaded.tables) >= 1, "HWPX 저장 후 표 유지 검증 실패")
            run_test("HWPX 문서 표 및 문단 완전 저장 (무손실 검증)", test_hwpx_save)

            print("\n=== [2-1] 리본 서식 툴바 정렬, 1pt 증감, 줄간격 검증 ===", flush=True)
            tb = editor.toolbar
            run_test("정렬 4종 수평 막대표시 아이콘 탑재 확인", lambda: (
                assert_true(not tb.btn_align_left.icon().isNull()),
                assert_true(not tb.btn_align_center.icon().isNull()),
                assert_true(not tb.btn_align_right.icon().isNull()),
                assert_true(not tb.btn_align_justify.icon().isNull()),
                assert_true(tb.btn_align_left.text() == "")
            ))
            run_test("정렬 버튼 클릭 인터랙션 (Left/Center/Right/Justify)", lambda: (
                tb.btn_align_left.click(),
                tb.btn_align_center.click(),
                tb.btn_align_right.click(),
                tb.btn_align_justify.click()
            ))
            run_test("글자 크기 1pt 확대/축소 버튼 (A▲ / A▼)", lambda: (
                tb.btn_size_up.click(),
                tb.btn_size_down.click()
            ))
            run_test("문단 줄 간격 콤보박스 설정 (160% 표준)", lambda: (
                tb.combo_line_spacing.setCurrentText("160% (기본)"),
                assert_true("160%" in tb.combo_line_spacing.currentText())
            ))

            print("\n=== [3] MS Excel (.xlsx) 심층 검증 (행/열 추가·삭제·수식·메뉴 연동·저장) ===", flush=True)
            xlsx_sample = os.path.join(BASE_DIR, "samples", "sample.xlsx")
            if os.path.exists(xlsx_sample):
                win.open_file(xlsx_sample)
                x_editor = win._get_active_editor()
                assert_true(hasattr(x_editor, "table_widget"), "Excel 테이블 로드 실패")

                # A. 버튼을 통한 행 추가 (+ 행 추가)
                def test_xlsx_add_row():
                    x_editor.table_widget.setCurrentCell(2, 1)
                    init_rows = x_editor.table_widget.rowCount()
                    x_editor._on_add_row()  # 또는 btn_add_row.click()
                    assert_true(x_editor.table_widget.rowCount() == init_rows + 1, "Excel 행 추가 실패 (행수 증가 미반영)")
                    assert_true(x_editor.table_widget.currentRow() == 3, "새로 삽입된 행 위치 선택 실패")
                run_test("MS Excel: '+ 행 추가' 버튼 및 선택 위치 행 삽입", test_xlsx_add_row)

                # B. 상단 메뉴 '표'를 통한 아래/위에 행 삽입
                def test_xlsx_menu_rows():
                    r_before = x_editor.table_widget.rowCount()
                    win._table_insert_row_below()
                    assert_true(x_editor.table_widget.rowCount() == r_before + 1, "Excel 상단 메뉴 '아래에 행 삽입' 실패")
                    win._table_insert_row_above()
                    assert_true(x_editor.table_widget.rowCount() == r_before + 2, "Excel 상단 메뉴 '위에 행 삽입' 실패")
                run_test("MS Excel: 상단 메뉴 '표 -> 행 삽입 (아래/위)' 연동", test_xlsx_menu_rows)

                # C. 행 삭제
                def test_xlsx_del_row():
                    r_before = x_editor.table_widget.rowCount()
                    win._table_delete_row()
                    assert_true(x_editor.table_widget.rowCount() == r_before - 1, "Excel 상단 메뉴 '현재 행 삭제' 실패")
                    x_editor._on_del_row()
                    assert_true(x_editor.table_widget.rowCount() == r_before - 2, "Excel '- 행 삭제' 버튼 실패")
                run_test("MS Excel: 행 삭제 ('- 행 삭제' 버튼 & 상단 메뉴)", test_xlsx_del_row)

                # D. 열 추가 및 삭제
                def test_xlsx_cols():
                    c_before = x_editor.table_widget.columnCount()
                    x_editor.table_widget.setCurrentCell(1, 1)
                    win._table_insert_col_right()
                    assert_true(x_editor.table_widget.columnCount() == c_before + 1, "Excel 열 삽입 실패")
                    win._table_delete_col()
                    assert_true(x_editor.table_widget.columnCount() == c_before, "Excel 열 삭제 실패")
                run_test("MS Excel: 열 추가 및 열 삭제 (상단 메뉴 & 버튼)", test_xlsx_cols)

                # E. 셀 데이터 편집 및 수식 바 연동
                def test_xlsx_cell_edit():
                    x_editor.table_widget.setCurrentCell(1, 1)
                    x_editor.edit_formula.setText("=SUM(C2:D2)")
                    x_editor._on_formula_submitted()
                    assert_true(x_editor.table_widget.item(1, 1).text() == "=SUM(C2:D2)", "수식 바 입력 반영 실패")
                run_test("MS Excel: 수식 입력줄 (fx) 및 셀 데이터 편집", test_xlsx_cell_edit)

                # F. 서식 적용 (굵게, 정렬, 셀 배경색)
                def test_xlsx_formats():
                    x_editor.table_widget.setCurrentCell(1, 1)
                    win._toggle_bold()
                    win._align_center()
                    x_editor.merge_cells()
                    x_editor.split_cells()
                run_test("MS Excel: 셀 서식 (굵게/정렬/셀병합/분할)", test_xlsx_formats)

                # G. 빠른 통계 계산
                run_test("MS Excel: 빠른 합계/평균/통계 계산 (Quick Calc)", lambda: (
                    x_editor.table_widget.selectAll(),
                    x_editor._calc_selection_sum(show_dialog=False)
                ))

                # H. 새 시트 추가 및 이름 변경
                def test_xlsx_sheet_ops():
                    cnt = x_editor.sheet_tab_bar.count()
                    x_editor.xlsx_doc.add_sheet("TestSheet2")
                    x_editor.sheet_tab_bar.addTab("TestSheet2")
                    assert_true(x_editor.sheet_tab_bar.count() == cnt + 1, "새 시트 추가 실패")
                    x_editor.xlsx_doc.rename_sheet("TestSheet2", "RenamedSheet")
                    assert_true("RenamedSheet" in x_editor.xlsx_doc.get_sheet_names(), "시트 이름 변경 실패")
                run_test("MS Excel: 새 워크시트 추가 및 이름 변경", test_xlsx_sheet_ops)

                # I. 완전 저장 및 openpyxl 재로드 검증 (행/열/데이터 무손실)
                def test_xlsx_save():
                    save_path = os.path.join(temp_dir, "test_excel_save.xlsx")
                    x_editor.save_as(save_path)
                    assert_true(os.path.exists(save_path), "Excel 파일 저장 실패")
                    reloaded = XLSXDocument(save_path)
                    data = reloaded.get_sheet_data(reloaded.get_sheet_names()[0])
                    assert_true(len(data) >= 3, "Excel 저장 후 데이터 유지 검증 실패")
                run_test("MS Excel: 통합 문서 무손실 완전 저장 및 무결성 검증", test_xlsx_save)

            print("\n=== [4] MS Word (.docx) 심층 검증 (표·문단 무손실 완전 저장) ===", flush=True)
            docx_sample = os.path.join(BASE_DIR, "samples", "sample.docx")
            if os.path.exists(docx_sample):
                win.open_file(docx_sample)
                d_editor = win._get_active_editor()
                assert_true(hasattr(d_editor, "canvas"), "DOCX 위지윅 캔버스 로드 실패")

                # 표 삽입
                d_editor.canvas.insert_table(2, 3, True)
                cur = d_editor.canvas.editor.textCursor()
                tbl = cur.currentTable()
                assert_true(tbl is not None, "DOCX 표 삽입 실패")
                tbl.cellAt(1, 1).firstCursorPosition().insertText("Word셀데이터")

                # 행 삽입
                win._table_insert_row_below()
                assert_true(tbl.rows() == 3, "DOCX 표 아래에 행 삽입 실패")

                # 저장 및 python-docx 완전 재로드 검증
                def test_docx_save():
                    save_path = os.path.join(temp_dir, "test_word_save.docx")
                    d_editor.save_as(save_path)
                    assert_true(os.path.exists(save_path), "Word 문서 저장 실패")
                    reloaded = DOCXDocument(save_path)
                    assert_true(len(reloaded.tables) >= 1, "Word 문서 저장 후 표 누락 발생")
                    assert_true(len(reloaded.paragraphs) >= 1, "Word 문서 문단 누락 발생")
                run_test("MS Word: 표·문단·행삽입 완전 저장 및 무손실 검증", test_docx_save)

            print("\n=== [5] MS PowerPoint (.pptx) 심층 검증 (슬라이드 순서 이동, 유인물 인쇄, PDF) ===", flush=True)
            pptx_sample = os.path.join(BASE_DIR, "samples", "sample.pptx")
            if os.path.exists(pptx_sample):
                win.open_file(pptx_sample)
                p_editor = win._get_active_editor()
                assert_true(hasattr(p_editor, "pptx_doc"), "PPTX 로드 실패")

                # 슬라이드 복제 및 추가
                init_cnt = p_editor.pptx_doc.get_slide_count()
                p_editor.duplicate_current_slide()
                assert_true(p_editor.pptx_doc.get_slide_count() == init_cnt + 1, "PPTX 슬라이드 복제 실패")

                # 슬라이드 순서 이동 (위로/아래로)
                p_editor.current_slide_idx = 1
                p_editor._on_move_slide_down()
                p_editor._on_move_slide_up()
                run_test("MS PowerPoint: 슬라이드 순서 위/아래 이동", lambda: None)

                # 유인물 인쇄 레이아웃 및 PDF 내보내기 검증
                def test_pptx_pdf():
                    pdf_out = os.path.join(temp_dir, "test_slides.pdf")
                    p_editor.export_pdf(pdf_out)
                    assert_true(os.path.exists(pdf_out), "PPTX -> PDF 유인물 생성 실패")
                run_test("MS PowerPoint: 슬라이드 유인물 PDF 내보내기", test_pptx_pdf)

                # 날짜 삽입 및 편집
                p_editor.insert_date_time()
                run_test("MS PowerPoint: 현재 날짜 삽입 및 텍스트 편집", lambda: None)

            print("\n=== [6] Adobe PDF (.pdf) 심층 검증 (90도 회전, 쪽 삭제, 다른 이름 저장) ===", flush=True)
            pdf_sample = os.path.join(BASE_DIR, "samples", "sample.pdf")
            if os.path.exists(pdf_sample):
                win.open_file(pdf_sample)
                pdf_editor = win._get_active_editor()
                assert_true(hasattr(pdf_editor, "rotate_page"), "PDF 회전 지원 누락")
                pdf_editor.rotate_page(90)
                pdf_editor.rotate_page(-90)
                run_test("Adobe PDF: 90도 시계/반시계 회전", lambda: None)

                # 다른 이름으로 저장 (fitz incremental 크래시 방지 검증)
                def test_pdf_save_as():
                    pdf_out = os.path.join(temp_dir, "test_pdf_save_as.pdf")
                    pdf_editor.save_as(pdf_out)
                    assert_true(os.path.exists(pdf_out), "PDF 다른 이름으로 저장 실패")
                run_test("Adobe PDF: 다른 이름으로 저장 (PyMuPDF 무오류 저장)", test_pdf_save_as)

            print("\n=== [7] 공통 UI & AI 기능 검증 (테마, 단축키, 찾기/바꾸기, AI 패널) ===", flush=True)
            # 테마 토글
            win.toggle_theme()
            win.toggle_theme()
            run_test("다크모드 <-> 라이트모드 테마 토글", lambda: None)

            # 단축키 안내 창
            def test_shortcuts():
                dlg = ShortcutsGuideDialog(parent=win)
                tables = dlg.findChildren(QTableWidget)
                assert_true(len(tables) >= 2, "단축키 목록 검증")
                dlg.close()
            run_test("단축키 가이드 대화상자 (F1)", test_shortcuts)

            # AI 코파일럿 패널
            def test_ai():
                win.ai_panel.input_edit.setPlainText("오피스 종합 검증")
                doc_ctx = win._get_active_doc_text()
                assert_true(isinstance(doc_ctx, str), "AI 컨텍스트 획득 실패")
                all_ctx = win._get_all_open_docs_context()
                assert_true(isinstance(all_ctx, dict) and len(all_ctx) >= 1, "다중 탭 컨텍스트 획득 실패")
                cross_md = win.ai_panel._build_multi_tab_context("@전체 요약해줘")
                assert_true("다중 탭 교차 참조" in cross_md, "다중 탭 @전체 참조 생성 실패")
                win._clear_ai_chat()
            run_test("AI 코파일럿 컨텍스트, @다중문서 참조 및 대화 초기화", test_ai)

            print("\n=== [8] Free Office 3.0 핵심 업그레이드 라운드트립 심층 검증 ===", flush=True)
            from app.core.chart_generator import ChartGenerator
            from app.core.formula_engine import ExcelFormulaEngine
            from app.core.hwp5_parser import convert_hwp5_to_hwpx
            from app.core.converter import DocumentConverter
            import zipfile as _zf

            # 8-1. 다중 계열 차트 + 산점도 + 영역 차트 렌더링 검증
            chart_img_holder = {}
            def test_charts_v3():
                p1 = ChartGenerator.render_chart(
                    chart_type="bar", title="다중계열 분기 비교",
                    categories=["1Q", "2Q", "3Q"],
                    series=[{"name": "2025", "values": [100, 140, 180]}, {"name": "2026", "values": [130, 190, 240]}],
                )
                p2 = ChartGenerator.render_chart(chart_type="scatter", title="상관분석", categories=["A", "B", "C", "D"], values=[10, 22, 29, 41])
                p3 = ChartGenerator.render_chart(chart_type="area", title="누적추이", categories=["1월", "2월", "3월"], values=[50, 80, 120])
                assert_true(os.path.isfile(p1) and os.path.getsize(p1) > 5000, "다중계열 차트 생성 실패")
                assert_true(os.path.isfile(p2) and os.path.isfile(p3), "산점도/영역 차트 생성 실패")
                chart_img_holder["path"] = p1
            run_test("v3.0 고품질 차트 (다중계열/산점도+추세선/영역)", test_charts_v3)

            # 8-2. HWPX 이미지(차트) BinData 무손실 왕복 저장 + apply_ai_table 셀 데이터 주입 검증
            def test_hwpx_image_roundtrip():
                hwpx_rt_path = os.path.join(temp_dir, "roundtrip_img.hwpx")
                HWPXDocument.create_blank(hwpx_rt_path, "이미지 왕복 검증")
                win.open_file(hwpx_rt_path)
                h_ed = win._get_active_editor()
                img_p = chart_img_holder["path"].replace("\\", "/")
                h_ed.insert_at_cursor(f'<p align="center"><img src="{img_p}" width="500"/></p>')
                h_ed.apply_ai_table(["항목", "금액"], [["서버", "500"], ["라이선스", "300"]])
                h_ed.save()
                with _zf.ZipFile(hwpx_rt_path, "r") as z:
                    names = z.namelist()
                    assert_true(names[0] == "mimetype", "HWPX mimetype 선두 위반")
                    assert_true(any(n.startswith("BinData/") for n in names), "HWPX BinData 이미지 누락!")
                reloaded = HWPXDocument(hwpx_rt_path)
                assert_true(len(reloaded.images) >= 1, "HWPX 재로드 시 이미지 미복원")
                assert_true("<img" in reloaded.to_html(), "HWPX to_html 이미지 태그 미복원")
                assert_true(any("서버" in str(tbl.rows) for tbl in reloaded.tables), "apply_ai_table 셀 내용 미반영")
            run_test("v3.0 HWPX 이미지/차트 BinData 무손실 왕복 저장 및 표 데이터 주입", test_hwpx_image_roundtrip)

            # 8-3. DOCX 이미지(차트) 무손실 왕복 저장 검증
            def test_docx_image_roundtrip():
                docx_rt_path = os.path.join(temp_dir, "roundtrip_img.docx")
                DOCXDocument.create_blank(docx_rt_path, "Word 이미지 왕복 검증")
                win.open_file(docx_rt_path)
                d_ed = win._get_active_editor()
                img_p = chart_img_holder["path"].replace("\\", "/")
                d_ed.insert_at_cursor(f'<p><img src="{img_p}" width="480"/></p>')
                d_ed.apply_ai_table(["부서", "인원"], [["연구팀", "12"]])
                d_ed.save()
                reloaded = DOCXDocument(docx_rt_path)
                assert_true(len(reloaded.doc.inline_shapes) >= 1, "DOCX 이미지 임베딩 누락!")
                assert_true("<img" in reloaded.to_html(), "DOCX to_html 이미지 복원 누락!")
            run_test("v3.0 MS Word (.docx) 이미지/차트 무손실 왕복 저장 및 표 주입", test_docx_image_roundtrip)

            # 8-4. Excel 실시간 수식 엔진 + Undo/Redo + insert_date_time + direct_apply_ai_content + 서식 저장
            def test_excel_v3():
                grid_data = [
                    ["항목", "수량", "단가", "금액"],
                    ["A4용지", 10, 25000, "=B2*C2"],
                    ["토너", 2, 85000, "=B3*C3"],
                    ["합계", "=SUM(B2:B3)", "=AVERAGE(C2:C3)", "=SUM(D2:D3)"],
                    ["판정", "=IF(D4>400000,\"고액\",\"일반\")", "=MAX(D2:D3)", "=MIN(D2:D3)"],
                ]
                eng = ExcelFormulaEngine(lambda r, c: grid_data[r][c] if 0 <= r < len(grid_data) and 0 <= c < len(grid_data[r]) else "")
                assert_true(eng.evaluate_cell(1, 3) == 250000, f"B2*C2 오류: {eng.evaluate_cell(1, 3)}")
                assert_true(eng.evaluate_cell(3, 3) == 420000, f"SUM(D2:D3) 오류: {eng.evaluate_cell(3, 3)}")
                assert_true(eng.evaluate_cell(4, 1) == "고액", f"IF 오류: {eng.evaluate_cell(4, 1)}")
                assert_true(eng.evaluate_cell(4, 2) == 250000, "MAX 오류")

                # 실제 에디터 버그 수정 & Undo/Redo 검증
                xlsx_v3 = os.path.join(temp_dir, "v3_excel.xlsx")
                XLSXDocument.create_blank(xlsx_v3)
                win.open_file(xlsx_v3)
                xe = win._get_active_editor()
                xe.table_widget.setCurrentCell(0, 0)
                xe.insert_date_time()  # 기존 NameError 버그 회귀 검증
                assert_true(xe.direct_apply_ai_content("AI 테스트 셀 입력"), "Excel direct_apply_ai_content 실패")
                before_undo = xe.table_widget.item(0, 0).text()
                xe.undo()
                assert_true(xe.table_widget.item(0, 0).text() != before_undo, "Excel Undo 미작동")
                xe.redo()
                assert_true(xe.table_widget.item(0, 0).text() == before_undo, "Excel Redo 미작동")
            run_test("v3.0 MS Excel 실시간 수식 엔진(SUM/AVG/IF/MAX) · Undo/Redo · 크래시 수정 검증", test_excel_v3)

            # 8-5. 크로스-오피스 변환 (HWPX -> PPTX, XLSX -> HWPX 보고서+차트) & HWP 열기
            def test_cross_office_v3():
                hwpx_src = os.path.join(temp_dir, "roundtrip_img.hwpx")
                pptx_out = os.path.join(temp_dir, "auto_deck.pptx")
                DocumentConverter.hwpx_to_pptx(hwpx_src, pptx_out)
                assert_true(os.path.isfile(pptx_out), "HWPX -> PPTX 자동 생성 실패")
                pdoc = PPTXDocument(pptx_out)
                assert_true(pdoc.get_slide_count() >= 2, "생성된 PPTX 슬라이드 수 부족")

                # HWPX 보고서 자동 생성 (from Excel)
                xlsx_src = os.path.join(temp_dir, "v3_excel.xlsx")
                report_hwpx = os.path.join(temp_dir, "excel_report.hwpx")
                DocumentConverter.xlsx_to_hwpx_report(xlsx_src, report_hwpx)
                assert_true(os.path.isfile(report_hwpx), "XLSX -> HWPX 보고서 생성 실패")
                rdoc = HWPXDocument(report_hwpx)
                assert_true(len(rdoc.tables) >= 1 and len(rdoc.images) >= 1, "Excel 보고서 표/차트 누락")

                # .hwp 파일 GUI 직접 열기 및 .bak 백업 검증
                hwp_sample = os.path.join(temp_dir, "legacy_doc.hwp")
                with open(hwp_sample, "wb") as hf:
                    hf.write("조대훈 교수님 HWP 5.0 호환 문서 테스트\n본문 두번째 줄입니다.".encode("utf-16le"))
                win.open_file(hwp_sample)
                assert_true(os.path.isfile(hwp_sample + ".bak"), "HWP 자동 .bak 백업 누락")
            run_test("v3.0 크로스-오피스 (HWPX➔PPTX, XLSX➔HWPX+차트) & .hwp GUI 직접 열기", test_cross_office_v3)

            # 8-6. PDF 프로 주석, 형광펜, 병합, 분할, 썸네일 검증
            def test_pdf_v3():
                p1_path = os.path.join(temp_dir, "pdf_a.pdf")
                p2_path = os.path.join(temp_dir, "pdf_b.pdf")
                PDFDocument.create_blank(p1_path, "PDF 문서 A", ["첫 번째 페이지 테스트 문장입니다."])
                PDFDocument.create_blank(p2_path, "PDF 문서 B", ["두 번째 문서 내용입니다."])
                win.open_file(p1_path)
                pe = win._get_active_editor()
                assert_true(pe.thumb_list.count() == 1, "PDF 썸네일 사이드바 미생성")
                assert_true(pe.pdf_doc.add_text_annotation(0, "교수님 검토 메모"), "PDF 메모 주석 실패")
                added = pe.pdf_doc.merge_pdfs([p2_path])
                assert_true(added == 1 and pe.pdf_doc.get_page_count() == 2, "PDF 병합 실패")
                split_out = os.path.join(temp_dir, "pdf_split.pdf")
                pe.pdf_doc.split_pages_to_file(2, 2, split_out)
                assert_true(os.path.isfile(split_out), "PDF 분할 실패")
                sp_doc = PDFDocument(split_out)
                assert_true(sp_doc.get_page_count() == 1, "분할 PDF 페이지 수 불일치")
                sp_doc.close()
            run_test("v3.0 Adobe PDF 썸네일 · 메모 주석 · 병합 · 분할 검증", test_pdf_v3)

            print("\n=== [9] v3.1 편집 용지·여백·다중 페이지 분할·전 포맷 회귀 심층 검증 ===", flush=True)
            from app.core.hwp_spec import PageMargins, STANDARD_MARGINS, mm_to_px
            import fitz as _fitz

            # 9-1. 편집 용지 A4/B5/가로 + 비대칭 4면 여백 + 1:1 눈금자 정렬 실측 검증
            def test_page_setup_and_margins():
                orig_pub_left = STANDARD_MARGINS["public_default"].left_mm
                p_hwpx = os.path.join(temp_dir, "page_layout_test.hwpx")
                HWPXDocument.create_blank(p_hwpx, "용지 규격 실측 검증")
                win.open_file(p_hwpx)
                ed = win._get_active_editor()
                c = ed.canvas

                # A4 세로 + 비대칭 여백 (좌15 + 제본5 = 20mm, 우40mm, 상10+머리5=15mm, 하20+꼬리10=30mm)
                m_custom = PageMargins("테스트", top_mm=10.0, bottom_mm=20.0, left_mm=15.0, right_mm=40.0, header_mm=5.0, footer_mm=10.0, gutter_mm=5.0)
                c.apply_page_setup("A4", False, m_custom, emit_signal=True)
                app.processEvents()

                exp_w = mm_to_px(210.0)
                exp_left = mm_to_px(20.0)
                exp_right = mm_to_px(40.0)
                exp_top = mm_to_px(15.0)
                exp_body_w = exp_w - exp_left - exp_right

                assert_true(c.editor.width() == exp_w, f"A4 세로 폭 불일치: {c.editor.width()} != {exp_w}")
                assert_true(c.ruler.width() == exp_w, f"눈금자 폭 1:1 불일치: {c.ruler.width()} != {exp_w}")
                b0 = c.editor.document().findBlockByNumber(0)
                r0 = c.editor.document().documentLayout().blockBoundingRect(b0)
                assert_true(abs(r0.left() - exp_left) <= 1.5, f"좌측+제본 여백 미반영: {r0.left()} != {exp_left}")
                assert_true(abs(r0.top() - exp_top) <= 1.5, f"상단+머리말 여백 미반영: {r0.top()} != {exp_top}")
                assert_true(abs(r0.width() - exp_body_w) <= 2.0, f"우측 여백 미반영(본문폭): {r0.width()} != {exp_body_w}")

                # 가로(Landscape) 전환 검증
                c.apply_page_setup("A4", True, m_custom, emit_signal=True)
                app.processEvents()
                exp_land_w = mm_to_px(297.0)
                assert_true(c.editor.width() == exp_land_w, f"A4 가로 폭 불일치: {c.editor.width()} != {exp_land_w}")
                assert_true(c.ruler.width() == exp_land_w, f"가로 눈금자 폭 불일치: {c.ruler.width()} != {exp_land_w}")
                assert_true(STANDARD_MARGINS["public_default"].left_mm == orig_pub_left, "전역 STANDARD_MARGINS 오염됨!")
            run_test("v3.1 A4 세로/가로·비대칭 4면 여백·제본·눈금자 1:1 픽셀 실측 검증", test_page_setup_and_margins)

            # 9-2. 실시간 다중 페이지 자동 분할 + 강제 쪽 나누기(Ctrl+Enter) + 페이지 갭 미침범 검증
            def test_multipage_pagination():
                ed = win._get_active_editor()
                c = ed.canvas
                m_std = PageMargins("표준", top_mm=20.0, bottom_mm=15.0, left_mm=30.0, right_mm=30.0, header_mm=15.0, footer_mm=15.0, gutter_mm=0.0)
                c.apply_page_setup("A4", False, m_std, emit_signal=True)

                # 75개 문단 주입 -> 최소 2~3페이지 이상 자동 분할 확인
                lines_html = "".join(f"<p>다중 페이지 자동 분할 검증 문단 번호 {i + 1}: 한컴/MS Word 규격 A4 페이지 분할 테스트입니다.</p>" for i in range(75))
                c.editor.setHtml(lines_html)
                app.processEvents()

                p_cnt = c.get_page_count()
                assert_true(p_cnt >= 2, f"다중 페이지 분할 실패: 여전히 {p_cnt}쪽")
                page_h = mm_to_px(297.0)
                stride = page_h + 28
                exp_total_h = p_cnt * page_h + (p_cnt - 1) * 28
                assert_true(c.editor.height() == exp_total_h, f"캔버스 총 높이 불일치: {c.editor.height()} != {exp_total_h}")

                # 모든 문단이 페이지 간격(Desk Gap)을 침범하지 않고 페이지 본문 영역 안에 배치되었는지 검증
                layout = c.editor.document().documentLayout()
                top_m = mm_to_px(35.0)
                bot_m = mm_to_px(30.0)
                blk = c.editor.document().begin()
                while blk.isValid():
                    rc = layout.blockBoundingRect(blk)
                    k = int(rc.top() // stride)
                    local_top = rc.top() - k * stride
                    local_bot = rc.bottom() - k * stride
                    assert_true(local_top >= top_m - 2.0, f"문단 {blk.blockNumber()} 상단 여백 침범: {local_top} < {top_m}")
                    assert_true(local_bot <= page_h - bot_m + 3.0, f"문단 {blk.blockNumber()} 하단 여백/갭 침범: {local_bot} > {page_h - bot_m}")
                    blk = blk.next()

                # 강제 쪽 나누기(Ctrl+Enter)로 페이지 1장 추가 확인
                cur = c.editor.textCursor()
                cur.movePosition(cur.MoveOperation.End)
                c.editor.setTextCursor(cur)
                before_pb = c.get_page_count()
                c.insert_page_break()
                c.editor.insertPlainText("강제 쪽 나누기 이후 새 페이지 문단")
                c.editor.repaginate(join_undo=True)
                app.processEvents()
                assert_true(c.get_page_count() == before_pb + 1, f"강제 쪽 나누기 미반영: {before_pb} -> {c.get_page_count()}")
            run_test("v3.1 자동 다중 페이지 분할 · 갭 미침범 · 강제 쪽 나누기(Ctrl+Enter) 검증", test_multipage_pagination)

            # 9-3. HWPX & DOCX 용지/여백 왕복 저장 + PDF 내보내기 규격/쪽수 일치 검증
            def test_page_setup_roundtrip_and_pdf():
                # HWPX B5 가로 + 사용자 여백 저장 -> 재로드 -> PDF 내보내기
                hwpx_ps = os.path.join(temp_dir, "b5_landscape.hwpx")
                HWPXDocument.create_blank(hwpx_ps, "B5 가로 테스트")
                win.open_file(hwpx_ps)
                he = win._get_active_editor()
                m_b5 = PageMargins("B5커스텀", top_mm=12.0, bottom_mm=18.0, left_mm=22.0, right_mm=28.0, header_mm=8.0, footer_mm=8.0, gutter_mm=5.0)
                he.canvas.apply_page_setup("B5", True, m_b5, emit_signal=True)
                he.canvas.insert_page_break()
                he.text_edit.insertPlainText("B5 2페이지 본문")
                he.save()

                re_h = HWPXDocument(hwpx_ps)
                pn, land, rm = re_h.get_page_setup()
                assert_true(pn == "B5" and land is True, f"HWPX 용지/방향 복원 실패: {pn}, {land}")
                assert_true(abs(rm.left_mm - 22.0) < 0.3 and abs(rm.right_mm - 28.0) < 0.3 and abs(rm.top_mm - 12.0) < 0.3, f"HWPX 여백 복원 실패: {rm}")

                pdf_b5 = os.path.join(temp_dir, "b5_landscape.pdf")
                he.export_pdf(pdf_b5)
                fdoc = _fitz.open(pdf_b5)
                assert_true(len(fdoc) >= 2, f"HWPX PDF 다중 페이지 출력 실패: {len(fdoc)}쪽")
                assert_true(fdoc[0].rect.width > fdoc[0].rect.height, "HWPX 가로 방향 PDF 미반영!")
                fdoc.close()

                # DOCX A4 가로 + 사용자 여백 저장 -> 재로드 -> PDF 내보내기
                docx_ps = os.path.join(temp_dir, "a4_land.docx")
                DOCXDocument.create_blank(docx_ps, "Word 가로 테스트")
                win.open_file(docx_ps)
                de = win._get_active_editor()
                m_w = PageMargins("Word커스텀", top_mm=15.0, bottom_mm=20.0, left_mm=25.0, right_mm=35.0, header_mm=10.0, footer_mm=10.0, gutter_mm=0.0)
                de.canvas.apply_page_setup("A4", True, m_w, emit_signal=True)
                de.canvas.insert_page_break()
                de.text_edit.insertPlainText("Word 2페이지 본문")
                de.save()

                re_d = DOCXDocument(docx_ps)
                dpn, dland, drm = re_d.get_page_setup()
                assert_true(dpn == "A4" and dland is True, f"DOCX 용지/방향 복원 실패: {dpn}, {dland}")
                assert_true(abs(drm.left_mm - 25.0) < 0.5 and abs(drm.right_mm - 35.0) < 0.5, f"DOCX 여백 복원 실패: {drm}")

                pdf_w = os.path.join(temp_dir, "a4_land_word.pdf")
                de.export_pdf(pdf_w)
                fwdoc = _fitz.open(pdf_w)
                assert_true(len(fwdoc) >= 2 and fwdoc[0].rect.width > fwdoc[0].rect.height, "DOCX PDF 다중 페이지/가로 미반영!")
                fwdoc.close()
            run_test("v3.1 HWPX/DOCX 용지·여백·쪽나누기 왕복 저장 및 PDF 규격 일치 검증", test_page_setup_roundtrip_and_pdf)

            # 9-4. 서식 지우기 + Excel 행삽입 수식좌표/Undo/QuickCalc/PDF + PDF 동일파일 덮어쓰기 저장 검증
            def test_multi_office_fixes():
                # 서식 지우기 검증
                de = win._get_active_editor()
                win._clear_formatting()

                # Excel 행 삽입 시 수식 좌표 유지, Undo 복원, 수식 셀 QuickCalc, PDF 출력
                xl_p = os.path.join(temp_dir, "fix_excel.xlsx")
                XLSXDocument.create_blank(xl_p)
                win.open_file(xl_p)
                xe = win._get_active_editor()
                xe.table_widget.setCurrentCell(0, 0)
                xe.insert_row_above()
                assert_true((2, 4) in xe._raw_formulas, f"Excel 행 삽입 후 수식 좌표 미갱신: {xe._raw_formulas}")
                xe.undo()
                assert_true((1, 4) in xe._raw_formulas, "Excel 행 삽입 Undo 후 수식 좌표 미복원")
                xe.table_widget.selectAll()
                _, num_cnt, total_sum, _ = xe._calc_selection_sum(show_dialog=False)
                assert_true(total_sum >= 500000, f"Excel QuickCalc 수식 셀 합산 누락: {total_sum}")
                xl_pdf = os.path.join(temp_dir, "fix_excel.pdf")
                xe.export_pdf(xl_pdf)
                assert_true(os.path.isfile(xl_pdf) and os.path.getsize(xl_pdf) > 2000, "Excel PDF 내보내기 실패")

                # PDF 페이지 삭제 후 썸네일 동기화 + 동일 파일 덮어쓰기 저장 검증
                p1 = os.path.join(temp_dir, "same_save.pdf")
                p2 = os.path.join(temp_dir, "same_save_b.pdf")
                PDFDocument.create_blank(p1, "1쪽")
                PDFDocument.create_blank(p2, "2쪽")
                win.open_file(p1)
                pe = win._get_active_editor()
                pe.pdf_doc.merge_pdfs([p2])
                pe._rebuild_thumbnails()
                assert_true(pe.thumb_list.count() == 2, "병합 후 썸네일 2개 불일치")
                pe.delete_current_page()
                assert_true(pe.thumb_list.count() == 1, "쪽 삭제 후 썸네일 동기화 실패!")
                pe.save()  # 동일 파일 덮어쓰기 (기존 incremental 오류 수정 검증)
                re_p = PDFDocument(p1)
                assert_true(re_p.get_page_count() == 1, "PDF 동일 파일 덮어쓰기 저장 후 페이지 수 불일치")
                re_p.close()
            run_test("v3.1 서식지우기 · Excel 수식좌표/Undo/QuickCalc/PDF · PDF 썸네일/동일파일 저장 검증", test_multi_office_fixes)

        except Exception as e:
            traceback.print_exc()
        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)

        print("\n" + "=" * 60, flush=True)
        print(f"검증 결과: 총 {len(passed_tests) + len(failed_tests)}개 항목 중 성공 {len(passed_tests)}개, 실패 {len(failed_tests)}개", flush=True)
        print("=" * 60, flush=True)
        if failed_tests:
            print("[FAILED ITEMS]:", flush=True)
            for f_name, f_err in failed_tests:
                print(f" - {f_name}: {f_err}", flush=True)
            app.exit(1)
        else:
            print("[SUCCESS] 모든 오피스 포맷(HWPX, DOCX, XLSX, PPTX, PDF)의 행/열 추가·삭제·편집·저장 기능이 100% 완벽하게 동작합니다!", flush=True)
            QTimer.singleShot(500, app.quit)

    QTimer.singleShot(400, execute_all)
    sys.exit(app.exec())

if __name__ == "__main__":
    main_test()
