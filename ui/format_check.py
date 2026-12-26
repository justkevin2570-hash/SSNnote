"""공문 서식 검사 칸 — 공문 작성 창 본문 오른쪽에 붙는다.

고칠 곳 목록: [종류] N줄 · 고치기 전(빨간 줄) → 고친 뒤(초록) · 까닭 · [고치기].
맨 아래 [모두 고치기 (N)]. 항목을 누르면 본문 그 자리로 간다.
"""
import html

from PyQt5.QtCore import Qt, pyqtSignal
from PyQt5.QtWidgets import (QFrame, QHBoxLayout, QLabel, QPushButton, QScrollArea, QSizePolicy,
                             QVBoxLayout, QWidget)

from ui.common import px

ORANGE = '#F59E0B'
ORANGE_SOFT = '#FFF4DE'
RED = '#DC2626'
GREEN = '#15803D'

KIND_COLORS = {
    '날짜': ('#E0F2FE', '#0369A1'), '시간': ('#E0F2FE', '#0369A1'),
    '띄어쓰기': ('#F3E8FF', '#7E22CE'), '금액': ('#DCFCE7', '#15803D'),
    '항목 기호': ('#FFEDD5', '#C2410C'), '들여쓰기': ('#FFEDD5', '#C2410C'),
    '붙임': ('#FCE7F3', '#BE185D'), '끝': ('#FCE7F3', '#BE185D'),
}

_STYLE = f"""
QFrame#FormatCheck {{ background: #FFFFFF; border: 1px solid #E5E7EB; border-radius: 10px; }}
QFrame#FormatCheck QLabel {{ background: transparent; }}
QLabel#FcTitle {{ font-weight: 700; color: #1E293B; }}
QLabel#FcCount {{ color: {ORANGE}; font-weight: 700; }}
QPushButton#FcClose {{ border: none; background: transparent; color: #94A3B8; font-size: 13px; padding: 0 4px; }}
QPushButton#FcClose:hover {{ color: #1E293B; }}
QScrollArea, QScrollArea > QWidget > QWidget {{ background: transparent; border: none; }}
QFrame#FcItem {{ background: #FFFFFF; border: 1px solid #EEF0F3; border-radius: 8px; }}
QFrame#FcItem:hover {{ border-color: #F5C77A; }}
QFrame#FcItem[current="true"] {{ background: {ORANGE_SOFT}; border-color: {ORANGE}; }}
QLabel#FcLine {{ color: #94A3B8; font-size: 11px; }}
QLabel#FcWhy {{ color: #64748B; font-size: 11px; }}
QPushButton#FcFix {{ background: #FFFFFF; border: 1px solid #E5E7EB; border-radius: 6px; padding: 2px 10px;
                     color: #1E293B; font-size: 11px; }}
QPushButton#FcFix:hover {{ border-color: {ORANGE}; color: #C2410C; }}
QPushButton#FcFixAll {{ background: {ORANGE}; border: none; border-radius: 8px; padding: 7px 0;
                        color: white; font-weight: 700; }}
QPushButton#FcFixAll:hover {{ background: #D97706; }}
QPushButton#FcFixAll:disabled {{ background: #FCD9A0; }}
QLabel#FcEmpty {{ color: {GREEN}; font-weight: 700; padding: 18px 0; }}
"""


def _short(s, n=22):
    s = s.replace('\n', ' ')
    return s if len(s) <= n else s[:n - 1] + '…'


class _Item(QFrame):
    clicked = pyqtSignal()

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            self.clicked.emit()
        super().mousePressEvent(e)


class FormatCheckPanel(QFrame):
    jump = pyqtSignal(object)        # Issue
    fix = pyqtSignal(object)         # Issue
    fix_all = pyqtSignal()
    closed = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName('FormatCheck')
        self.setStyleSheet(_STYLE)
        self.setFixedWidth(px(270))
        self.issues, self.items, self.current = [], [], None
        v = QVBoxLayout(self)
        v.setContentsMargins(12, 10, 10, 10)
        v.setSpacing(8)
        head = QHBoxLayout()
        head.setSpacing(6)
        title = QLabel('✓ 서식 검사')
        title.setObjectName('FcTitle')
        self.lbl_count = QLabel()
        self.lbl_count.setObjectName('FcCount')
        self.btn_close = QPushButton('✕')
        self.btn_close.setObjectName('FcClose')
        self.btn_close.setCursor(Qt.PointingHandCursor)
        self.btn_close.setToolTip('닫기 (Ctrl+E)')
        self.btn_close.clicked.connect(self.closed.emit)
        head.addWidget(title)
        head.addWidget(self.lbl_count)
        head.addStretch()
        head.addWidget(self.btn_close)
        v.addLayout(head)
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.body = QWidget()
        self.list = QVBoxLayout(self.body)
        self.list.setContentsMargins(0, 0, 2, 0)
        self.list.setSpacing(6)
        self.list.addStretch()
        self.scroll.setWidget(self.body)
        v.addWidget(self.scroll, 1)
        self.lbl_empty = QLabel('✓ 서식에 맞아요')
        self.lbl_empty.setObjectName('FcEmpty')
        self.lbl_empty.setAlignment(Qt.AlignCenter)
        v.addWidget(self.lbl_empty)
        self.btn_fix_all = QPushButton()
        self.btn_fix_all.setObjectName('FcFixAll')
        self.btn_fix_all.setCursor(Qt.PointingHandCursor)
        self.btn_fix_all.clicked.connect(self.fix_all.emit)
        v.addWidget(self.btn_fix_all)
        self.set_issues([])

    def set_issues(self, issues):
        self.issues = list(issues)
        self.current = None
        while self.list.count() > 1:
            w = self.list.takeAt(0).widget()
            if w is not None:
                w.deleteLater()
        self.items = []
        for iss in self.issues:
            card = self._card(iss)
            self.list.insertWidget(self.list.count() - 1, card)
            self.items.append(card)
        n = len(self.issues)
        fixable = sum(1 for i in self.issues if i.fixable)
        self.lbl_count.setText(f'{n}곳' if n else '')
        self.scroll.setVisible(bool(n))
        self.lbl_empty.setVisible(not n)
        self.btn_fix_all.setVisible(bool(n))
        self.btn_fix_all.setEnabled(bool(fixable))
        self.btn_fix_all.setText(f'모두 고치기 ({fixable})')

    def set_current(self, index):
        self.current = index
        for k, card in enumerate(self.items):
            card.setProperty('current', 'true' if k == index else 'false')
            card.style().unpolish(card)
            card.style().polish(card)
        if index is not None and 0 <= index < len(self.items):
            self.scroll.ensureWidgetVisible(self.items[index])

    def _card(self, iss):
        card = _Item()
        card.setObjectName('FcItem')
        card.setCursor(Qt.PointingHandCursor)
        card.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Minimum)
        lay = QVBoxLayout(card)
        lay.setContentsMargins(9, 7, 9, 7)
        lay.setSpacing(3)
        top = QHBoxLayout()
        top.setSpacing(6)
        bg, fg = KIND_COLORS.get(iss.kind, ('#F1F5F9', '#475569'))
        chip = QLabel(iss.kind)
        chip.setStyleSheet(f'background: {bg}; color: {fg}; border-radius: 6px; padding: 1px 6px; '
                           f'font-size: 11px; font-weight: 700;')
        line = QLabel(f'{iss.line}줄')
        line.setObjectName('FcLine')
        top.addWidget(chip)
        top.addWidget(line)
        top.addStretch()
        if iss.fixable:
            btn = QPushButton('고치기')
            btn.setObjectName('FcFix')
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(lambda _=False, i=iss: self.fix.emit(i))
            top.addWidget(btn)
        lay.addLayout(top)
        before = html.escape(_short(iss.before)).replace(' ', '&nbsp;')
        if iss.fixable:
            after = html.escape(_short(iss.after)).replace(' ', '&nbsp;')
            text = (f'<span style="color:{RED}; text-decoration: line-through;">{before}</span>'
                    f' <span style="color:#94A3B8;">→</span> '
                    f'<span style="color:{GREEN}; font-weight:700;">{after}</span>')
        else:
            text = f'<span style="color:{RED};">{before}</span>'
        diff = QLabel(text)
        diff.setTextFormat(Qt.RichText)
        diff.setWordWrap(True)
        lay.addWidget(diff)
        why = html.escape(iss.why) + (f'<br>{html.escape(iss.note)}' if iss.note else '')
        lbl_why = QLabel(why)
        lbl_why.setObjectName('FcWhy')
        lbl_why.setTextFormat(Qt.RichText)
        lbl_why.setWordWrap(True)
        lay.addWidget(lbl_why)
        card.clicked.connect(lambda i=iss: self.jump.emit(i))
        return card
