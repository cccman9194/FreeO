# -*- coding: utf-8 -*-
"""
find_replace_dialog.py - 한컴오피스 / MS Word 표준 찾기 및 바꾸기 (Find & Replace) 대화상자
단축키 Ctrl+F(찾기), Ctrl+H(바꾸기) 및 F3(다음 찾기), Shift+F3(이전 찾기) 지원
"""

from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit, 
    QPushButton, QCheckBox, QTabWidget, QWidget, QMessageBox, 
    QGridLayout, QFrame
)
from PyQt6.QtGui import QTextDocument, QTextCursor
from PyQt6.QtCore import Qt


class FindReplaceDialog(QDialog):
    """상용 수준의 문서 내 텍스트 찾기 및 바꾸기 대화상자"""

    def __init__(self, target_editor, initial_mode: str = "find", parent=None):
        super().__init__(parent)
        self.editor = target_editor
        self.setWindowTitle("찾기 및 바꾸기")
        self.resize(460, 260)
        self.setModal(False)  # 비모달 창으로 본문을 보며 찾기 가능

        self._init_ui()
        if initial_mode == "replace":
            self.tabs.setCurrentIndex(1)
            self.edit_replace_find.setFocus()
        else:
            self.tabs.setCurrentIndex(0)
            self.edit_find.setFocus()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        self.tabs = QTabWidget()

        # 1. 찾기 탭
        tab_find = QWidget()
        tf_layout = QGridLayout(tab_find)
        tf_layout.setContentsMargins(10, 10, 10, 10)
        tf_layout.setSpacing(8)

        tf_layout.addWidget(QLabel("찾을 내용(&N):"), 0, 0)
        self.edit_find = QLineEdit()
        self.edit_find.setPlaceholderText("검색할 단어 또는 문장 입력...")
        self.edit_find.returnPressed.connect(self.find_next)
        tf_layout.addWidget(self.edit_find, 0, 1)

        # 현재 커서에 선택된 텍스트가 있으면 자동 채우기
        if self.editor and hasattr(self.editor, "textCursor"):
            sel = self.editor.textCursor().selectedText()
            if sel and "\u2029" not in sel:
                self.edit_find.setText(sel)

        self.tabs.addTab(tab_find, "🔍 찾기 (Ctrl+F)")

        # 2. 바꾸기 탭
        tab_replace = QWidget()
        tr_layout = QGridLayout(tab_replace)
        tr_layout.setContentsMargins(10, 10, 10, 10)
        tr_layout.setSpacing(8)

        tr_layout.addWidget(QLabel("찾을 내용(&N):"), 0, 0)
        self.edit_replace_find = QLineEdit()
        self.edit_replace_find.setPlaceholderText("검색할 단어 또는 문장...")
        self.edit_replace_find.returnPressed.connect(self.find_next)
        if self.edit_find.text():
            self.edit_replace_find.setText(self.edit_find.text())
        tr_layout.addWidget(self.edit_replace_find, 0, 1)

        tr_layout.addWidget(QLabel("바꿀 내용(&P):"), 1, 0)
        self.edit_replace_to = QLineEdit()
        self.edit_replace_to.setPlaceholderText("대체할 단어 또는 문장...")
        self.edit_replace_to.returnPressed.connect(self.replace_current)
        tr_layout.addWidget(self.edit_replace_to, 1, 1)

        self.tabs.addTab(tab_replace, "🔄 바꾸기 (Ctrl+H)")

        layout.addWidget(self.tabs)

        # 옵션 체크박스
        opt_layout = QHBoxLayout()
        self.chk_case = QCheckBox("대/소문자 구분(&C)")
        self.chk_whole = QCheckBox("온전한 단어만(&W)")
        self.chk_backward = QCheckBox("이전 방향 검색(&B)")
        opt_layout.addWidget(self.chk_case)
        opt_layout.addWidget(self.chk_whole)
        opt_layout.addWidget(self.chk_backward)
        opt_layout.addStretch()
        layout.addLayout(opt_layout)

        # 상태 안내 라벨
        self.lbl_status = QLabel("")
        self.lbl_status.setStyleSheet("color: #38BDF8; font-size: 11px; font-weight: 500;")
        layout.addWidget(self.lbl_status)

        # 버튼 바
        btn_bar = QHBoxLayout()
        self.btn_find_next = QPushButton("다음 찾기(&F)")
        self.btn_find_next.setStyleSheet("background-color: #4338CA; color: white; padding: 5px 12px; font-weight: bold;")
        self.btn_find_next.clicked.connect(self.find_next)
        btn_bar.addWidget(self.btn_find_next)

        self.btn_replace = QPushButton("바꾸기(&R)")
        self.btn_replace.setStyleSheet("background-color: #334155; color: white; padding: 5px 10px;")
        self.btn_replace.clicked.connect(self.replace_current)
        btn_bar.addWidget(self.btn_replace)

        self.btn_replace_all = QPushButton("모두 바꾸기(&A)")
        self.btn_replace_all.setStyleSheet("background-color: #334155; color: white; padding: 5px 10px;")
        self.btn_replace_all.clicked.connect(self.replace_all)
        btn_bar.addWidget(self.btn_replace_all)

        btn_bar.addStretch()

        btn_close = QPushButton("닫기(&X)")
        btn_close.setStyleSheet("background-color: #475569; color: white; padding: 5px 12px;")
        btn_close.clicked.connect(self.close)
        btn_bar.addWidget(btn_close)

        layout.addLayout(btn_bar)

        # 탭 전환 시 찾을 내용 동기화
        self.tabs.currentChanged.connect(self._sync_inputs)

    def _sync_inputs(self, idx: int):
        if idx == 0:
            if self.edit_replace_find.text():
                self.edit_find.setText(self.edit_replace_find.text())
        else:
            if self.edit_find.text():
                self.edit_replace_find.setText(self.edit_find.text())

    def _get_search_text(self) -> str:
        if self.tabs.currentIndex() == 0:
            return self.edit_find.text()
        return self.edit_replace_find.text()

    def _get_find_flags(self) -> QTextDocument.FindFlag:
        flags = QTextDocument.FindFlag(0)
        if self.chk_case.isChecked():
            flags |= QTextDocument.FindFlag.FindCaseSensitively
        if self.chk_whole.isChecked():
            flags |= QTextDocument.FindFlag.FindWholeWords
        if self.chk_backward.isChecked():
            flags |= QTextDocument.FindFlag.FindBackward
        return flags

    def find_next(self) -> bool:
        target = self._get_search_text()
        if not target or not self.editor:
            self.lbl_status.setText("검색할 텍스트를 입력해주세요.")
            return False

        flags = self._get_find_flags()
        found = self.editor.find(target, flags)

        if not found:
            # 문서 처음(또는 뒤에서 역방향)부터 순환 검색
            cursor = self.editor.textCursor()
            if self.chk_backward.isChecked():
                cursor.movePosition(QTextCursor.MoveOperation.End)
            else:
                cursor.movePosition(QTextCursor.MoveOperation.Start)
            self.editor.setTextCursor(cursor)
            found = self.editor.find(target, flags)

        if found:
            self.lbl_status.setText(f"'{target}' 일치 항목을 찾았습니다.")
            return True
        else:
            self.lbl_status.setText(f"'{target}' 일치 항목을 찾을 수 없습니다.")
            return False

    def replace_current(self):
        target = self._get_search_text()
        replace_with = self.edit_replace_to.text()
        if not target or not self.editor:
            return

        cursor = self.editor.textCursor()
        if cursor.hasSelection() and (cursor.selectedText() == target or (not self.chk_case.isChecked() and cursor.selectedText().lower() == target.lower())):
            cursor.insertText(replace_with)
            self.lbl_status.setText(f"'{target}'을(를) '{replace_with}'(으)로 바꿨습니다.")
            self.find_next()
        else:
            if self.find_next():
                cur = self.editor.textCursor()
                cur.insertText(replace_with)
                self.lbl_status.setText(f"'{target}'을(를) '{replace_with}'(으)로 바꿨습니다.")

    def replace_all(self):
        target = self._get_search_text()
        replace_with = self.edit_replace_to.text()
        if not target or not self.editor:
            return

        flags = self._get_find_flags() & ~QTextDocument.FindFlag.FindBackward
        cursor = self.editor.textCursor()
        cursor.beginEditBlock()
        cursor.movePosition(QTextCursor.MoveOperation.Start)
        self.editor.setTextCursor(cursor)

        count = 0
        while self.editor.find(target, flags):
            c = self.editor.textCursor()
            c.insertText(replace_with)
            count += 1

        cursor.endEditBlock()
        if count > 0:
            self.lbl_status.setText(f"총 {count}건의 일치 항목을 모두 바꿨습니다.")
            QMessageBox.information(self, "바꾸기 완료", f"총 {count}개의 '{target}' 항목을 '{replace_with}'(으)로 성공적으로 변경했습니다.")
        else:
            self.lbl_status.setText(f"'{target}' 일치 항목이 없습니다.")
            QMessageBox.information(self, "안내", f"문서 내에 '{target}' 일치 항목이 없습니다.")
