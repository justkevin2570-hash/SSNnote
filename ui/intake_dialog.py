"""ui/intake_dialog.py — 「공문 처리」 창: 왼쪽은 남은 공문, 오른쪽은 고른 공문의 정리표. 한 건씩 넣으면 목록에서 사라지고 아래 것이 올라온다.

값마다 근거가 된 원문 한 줄을 보여 준다([원문 보기]로 조각을 펼침). 본문은 [공문 전체 보기]를 눌러야 나온다.
처리하지 않고 닫은 공문은 남겨 둔다. 본문과 붙임의 글은 저장하지 않는다.
"""
import html
import json
import os
import re
import time
from datetime import date

from PyQt5.QtCore import QDate, QEasingCurve, QLocale, QPoint, QPropertyAnimation, Qt, QTime, QTimer, QUrl, pyqtSignal
from PyQt5.QtGui import QColor, QDesktopServices, QFont, QFontMetrics, QPainter
from PyQt5.QtWidgets import (QAbstractSpinBox, QApplication, QCheckBox, QDateEdit, QDialog, QFrame, QGridLayout, QHBoxLayout, QLabel, QLineEdit,
                             QMessageBox, QPlainTextEdit, QPushButton, QScrollArea, QStackedWidget, QStyle, QTextBrowser, QTimeEdit, QVBoxLayout, QWidget)

from .calendar_view import _DARK, _plain_tip, _ui_font
from .common import fit_to_screen, icon_png, px


class P:
    """이 창의 색: 연한 풀색 바탕에 초록 버튼."""
    if _DARK:
        BG, SURFACE, TOP, TAB, LINE = '#1B211D', '#161B18', '#222B24', '#2D3930', '#303B33'
        TEXT, TEXT2, MUTED, FAINT = '#E3EAE4', '#B9C5BC', '#9DAAA0', '#5C6B60'
        HOVER, SOFT, OFF = '#354338', '#2D3930', '#2A322C'
        PRIMARY, PRIMARY_TEXT, PRIMARY_HOVER, ACCENT = '#7CC49E', '#0F1A14', '#93D3B0', '#8FD6AE'
        MARK, ASK, ASK_BOX, ASK_LINE, NOTE, NOTE_TEXT = '#475619', '#F3B27A', '#2E261B', '#8A6528', '#E3EAE4', '#1B211D'
    else:
        BG, SURFACE, TOP, TAB, LINE = '#FFFFFF', '#F3F6EE', '#E6EDDC', '#D5E1C8', '#E3E9DD'
        TEXT, TEXT2, MUTED, FAINT = '#24302A', '#4A594F', '#617066', '#B4C1B0'
        HOVER, SOFT, OFF = '#CBDABC', '#DFE8D6', '#D3DCCE'
        PRIMARY, PRIMARY_TEXT, PRIMARY_HOVER, ACCENT = '#2E6B4F', '#FFFFFF', '#255942', '#2E6B4F'
        MARK, ASK, ASK_BOX, ASK_LINE, NOTE, NOTE_TEXT = '#DDF0A9', '#A8430B', '#FFF6EA', '#EBC28F', '#24302A', '#FFFFFF'


_W = '월화수목금토일'


def fmt_when(when: str) -> str:
    """'2027-01-08 10:00' → '1월 8일(금) 10:00' (올해 · 내년 초가 아니면 연도도)."""
    if not when:
        return '기한 없음'
    d = date.fromisoformat(when[:10])
    y = '' if abs((d - date.today()).days) < 300 else f'{d.year}년 '
    return f'{y}{d.month}월 {d.day}일({_W[d.weekday()]})' + (f' {when[11:16]}' if len(when) > 10 else '')


def left_text(when: str) -> str:
    n = (date.fromisoformat(when[:10]) - date.today()).days
    return '오늘까지예요' if n == 0 else f'{n}일 남음' if n > 0 else f'이미 {-n}일 지났어요'


def _label(text='', size=9.5, color=None, weight=QFont.Normal, wrap=True):
    lb = QLabel(text)
    lb.setTextFormat(Qt.PlainText)
    lb.setWordWrap(wrap)
    lb.setFont(_ui_font(size, weight))
    lb.setStyleSheet(f'color: {color or P.TEXT2};')
    return lb


class _Card(QFrame):
    def __init__(self, title='', ask=False):
        super().__init__()
        self.setObjectName('Card')
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(px(15), px(10), px(15), px(12))
        self.v.setSpacing(px(5))
        self.setStyleSheet(f"QFrame#Card {{ background: {P.ASK_BOX if ask else P.BG}; border: 1px solid {P.ASK_LINE if ask else P.LINE};"
                           f" border-radius: {px(10)}px; }}")
        if title:
            self.head = _label(title, 10.5, P.ASK if ask else P.TEXT, QFont.DemiBold)
            self.v.addWidget(self.head)

    def note(self, text):
        lb = _label(text)
        self.v.addWidget(lb)
        return lb


def _edit(text, size=12.5, weight=QFont.DemiBold):
    e = QLineEdit(text)
    e.setFont(_ui_font(size, weight))
    e.setCursorPosition(0)
    e.setTextMargins(-2, 0, 0, 0)                        # 글자 칸 안쪽 여백만큼 당겨 다른 글자와 왼쪽을 맞춘다
    e.setToolTip(_plain_tip(text))
    e.textChanged.connect(lambda t: e.setToolTip(_plain_tip(t)))
    e.setStyleSheet(f"QLineEdit {{ background: transparent; border: none; border-bottom: 1px solid transparent; padding: {px(2)}px 0;"
                    f" color: {P.TEXT}; }} QLineEdit:hover, QLineEdit:focus {{ border-bottom: 1px solid {P.FAINT}; }}")
    return e


class _NameEdit(QPlainTextEdit):
    """업무 이름 — 길면 여러 줄로 보여 끝이 잘리지 않는다 (Enter로 줄을 나누지는 않음)."""

    def __init__(self, text, size=12, weight=QFont.DemiBold):
        super().__init__(text)
        self.setFont(_ui_font(size, weight))
        self.setFrameShape(QFrame.NoFrame)
        self.document().setDocumentMargin(0)
        self.setTabChangesFocus(True)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setStyleSheet(f"QPlainTextEdit {{ background: transparent; border: none; border-bottom: 1px solid transparent; color: {P.TEXT}; }}"
                           f"QPlainTextEdit:hover, QPlainTextEdit:focus {{ border-bottom: 1px solid {P.FAINT}; }}")
        self.textChanged.connect(self._fit)
        self._fit()

    def text(self):
        return ' '.join(self.toPlainText().split())

    def _fit(self):
        self.setFixedHeight(max(1, int(self.document().size().height())) * self.fontMetrics().lineSpacing() + px(4))

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._fit()

    def keyPressEvent(self, e):
        if e.key() not in (Qt.Key_Return, Qt.Key_Enter):
            super().keyPressEvent(e)

    def wheelEvent(self, e):
        e.ignore()


def _online(how):
    """링크 등에서 바로 적어 내는 것 (따로 보낼 곳이 없다)."""
    return bool(re.search(r'링크|QR|구글|설문', how)) and '공문' not in how


def _how(how):
    """'아래 링크 접속 또는 QR 코드 스캔 후 신청' → '링크로 신청'."""
    return ('링크로 신청' if '신청' in how else '링크로 제출') if _online(how) and re.search('링크|QR', how) else how


def _link(text, size=10.5, color=None):
    b = QPushButton(text)
    b.setAutoDefault(False)
    b.setCursor(Qt.PointingHandCursor)
    f = _ui_font(size)
    f.setUnderline(True)
    b.setFont(f)
    b.setStyleSheet(f"QPushButton {{ border: none; background: transparent; color: {color or P.MUTED}; padding: 0; text-align: left; }}"
                    f"QPushButton:hover, QPushButton:focus {{ color: {P.ACCENT}; }}")
    return b


def _button(text, main=False):
    b = QPushButton(text)
    b.setAutoDefault(False)                              # Enter를 잘못 눌러 넣지 않게
    b.setCursor(Qt.PointingHandCursor)
    b.setFont(_ui_font(11.5, QFont.DemiBold))
    bg, fg, over = (P.PRIMARY, P.PRIMARY_TEXT, P.PRIMARY_HOVER) if main else (P.SOFT, P.ACCENT, P.HOVER)
    b.setStyleSheet(f"QPushButton {{ background: {bg}; color: {fg}; border: {px(2)}px solid {bg}; border-radius: {px(9)}px; padding: {px(9)}px {px(22)}px; }}"
                    f"QPushButton:hover {{ background: {over}; border-color: {over}; }} QPushButton:focus {{ border-color: {over if main else P.ACCENT}; outline: none; }}"
                    f"QPushButton:disabled {{ background: {P.OFF}; border-color: {P.OFF}; color: {P.MUTED}; }}")
    return b


def _check(text=''):
    c = QCheckBox(text)
    c.setFont(_ui_font(10.5))
    c.setCursor(Qt.PointingHandCursor)
    n = px(18)
    c.setStyleSheet(f"QCheckBox {{ spacing: {px(8)}px; color: {P.MUTED}; background: transparent; }}"
                    f"QCheckBox::indicator {{ width: {n}px; height: {n}px; border: 1px solid {P.MUTED}; border-radius: {px(5)}px; background: {P.BG}; }}"
                    f"QCheckBox::indicator:checked {{ background: {P.PRIMARY}; border-color: {P.PRIMARY}; image: url({icon_png('ph.check-bold', P.PRIMARY_TEXT, 28)}); }}"
                    f"QCheckBox::indicator:focus {{ border: {px(2)}px solid {P.ACCENT}; }}")
    return c


def _marked(text, marks, color='#DDF0A9'):
    """글자를 HTML로. marks에 있는 글자는 형광펜으로."""
    spans = sorted({(text.find(m), text.find(m) + len(m)) for m in marks if m and m in text})
    out, at = [], 0
    for a, b in spans:
        if a < at:
            continue
        out += [html.escape(text[at:a]), f'<span style="background-color:{color};">{html.escape(text[a:b])}</span>']
        at = b
    return ''.join(out) + html.escape(text[at:])


class Snippet(QFrame):
    """원문 조각 — 종이처럼 보이게 (어두운 모드에서도 흰 종이)."""

    def __init__(self, ev):
        super().__init__()
        self.setObjectName('Snip')
        self.setStyleSheet("QFrame#Snip { background: #FFFFFF; border: 1px solid #D9D6CC; }"
                           "QFrame#SnipHead { background: #F6F5F1; border: none; border-bottom: 1px solid #ECEAE4; }")
        v = QVBoxLayout(self)
        v.setContentsMargins(1, 1, 1, 1)
        v.setSpacing(0)
        head = QFrame()
        head.setObjectName('SnipHead')
        h = QHBoxLayout(head)
        h.setContentsMargins(px(10), px(3), px(10), px(3))
        src = _label('', 8.5, '#6B6960', wrap=False)
        src.setMinimumWidth(1)
        src.setText(QFontMetrics(src.font()).elidedText(ev.src, Qt.ElideMiddle, px(300)))
        src.setToolTip(_plain_tip(ev.src))
        h.addWidget(src, 1)
        if ev.path:
            b = _link('원본 열기', 9, '#4F5F54')
            b.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(ev.path)))
            h.addWidget(b)
        v.addWidget(head)
        self.body = QLabel()
        self.body.setTextFormat(Qt.RichText)
        self.body.setWordWrap(True)
        f = QFont('바탕')
        f.setStyleHint(QFont.Serif)
        f.setPointSizeF(9.5)
        self.body.setFont(f)
        self.body.setStyleSheet(f'color: #1D1D1D; padding: {px(6)}px {px(10)}px;')
        self.body.setText(self._html(ev))
        v.addWidget(self.body)

    @staticmethod
    def _html(ev):
        if not ev.table:
            return ''.join(f'<p style="margin:0 0 {px(3)}px 0;{"" if hot else " color:#A19E96;"}">{_marked(t, ev.marks if hot else ())}</p>'
                           for t, hot in ev.lines)
        out = []
        for i, r in enumerate(ev.table):
            head = len(ev.table) > 1 and i == 0
            out.append('<tr>' + ''.join(
                f'<td style="padding:{px(4)}px {px(6)}px;{" background-color:#F7F6F2; color:#77746C;" if head else ""}">'
                f'{html.escape(c) if head else _marked(c, ev.marks)}</td>' for c in r) + '</tr>')
        return ('<table width="100%" cellspacing="0" cellpadding="0" border="1" style="border-collapse:collapse; border-color:#BDBAB0;'
                ' border-style:solid;">' + ''.join(out) + '</table>')


class _Proof(QWidget):
    """근거: 값 옆의 [원문 보기](btn)를 누르면 그 아래에 원문 조각을 펼친다."""

    def __init__(self, ev):
        super().__init__()
        self.ev, self.snip = ev, None
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(0, 0, 0, 0)
        self.btn = _link('원문 보기')
        self.btn.clicked.connect(self.toggle)
        self.hide()

    def toggle(self, *_):
        if self.snip is None:
            self.snip = Snippet(self.ev)
            self.v.addWidget(self.snip)
        self.setVisible(self.isHidden())


def _beside(w, proof):
    """값과 그 오른쪽의 [원문 보기]."""
    box = QWidget()
    h = QHBoxLayout(box)
    h.setContentsMargins(0, 0, 0, 0)
    h.setSpacing(px(10))
    h.addWidget(w, 1)
    if proof:
        h.addWidget(proof.btn, 0, Qt.AlignVCenter)
    return box


class _DateEdit(QDateEdit):
    """휠로 화면을 내리다가 날짜가 바뀌지 않는다."""

    def wheelEvent(self, e):
        e.ignore()


class _TimeEdit(QTimeEdit):
    def wheelEvent(self, e):
        e.ignore()


class _Gist(QFrame):
    """핵심 요약 상자. [원문 보기]를 누르면 요약에 쓴 문장을 펼친다."""

    def __init__(self, rows, ev):
        super().__init__()
        self.ev, self.snip = ev, None
        self.setObjectName('Gist')
        self.setStyleSheet(f"QFrame#Gist {{ background: {P.SURFACE}; border: none; border-radius: {px(10)}px; }}")
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(px(16), px(12), px(16), px(12))
        self.v.setSpacing(px(10))
        h = QHBoxLayout()
        h.setSpacing(px(14))
        g = QGridLayout()
        g.setHorizontalSpacing(px(14))
        g.setVerticalSpacing(px(5))
        g.setColumnStretch(1, 1)
        for i, (k, t) in enumerate(rows):
            g.addWidget(_label(k, 11, P.ACCENT, QFont.DemiBold, wrap=False), i, 0, Qt.AlignTop)
            lb = _label(t, 11.5, P.TEXT, QFont.Medium)
            lb.setTextInteractionFlags(Qt.TextSelectableByMouse)
            g.addWidget(lb, i, 1)
        h.addLayout(g, 1)
        self.btn = _link('원문 보기')
        self.btn.clicked.connect(self.toggle)
        h.addWidget(self.btn, 0, Qt.AlignTop)
        self.v.addLayout(h)

    def toggle(self, *_):
        if self.snip is None:
            self.snip = Snippet(self.ev)
            self.v.addWidget(self.snip)
        else:
            self.snip.setVisible(self.snip.isHidden())


def _line():
    f = QFrame()
    f.setFixedHeight(1)
    f.setStyleSheet(f'background: {P.LINE}; border: none;')
    return f


NO_YEAR = 'intake_no_year'


def _breakable(name):
    """띄어쓰기 없는 긴 파일 이름도 줄이 바뀌게 (안 그러면 창이 옆으로 밀려 오른쪽 단추가 잘린다)."""
    return re.sub(r'([_.\-])', '\\1\u200b', name)


class ItemRow(QWidget):
    """낼 것 하나. solo(하나뿐)면 이름은 창 제목 자리에, 제출할 파일은 정리표의 제 칸에 놓인다."""

    def __init__(self, item, changed, editing=False, submits=(), solo=False, place=None):
        super().__init__()
        self.item, self._changed, self.solo = item, changed, solo
        self.submits = list(submits)
        self.touched = False                             # 날짜를 직접 고쳤는지
        g = QHBoxLayout(self)
        g.setContentsMargins(0, 0, 0, 0)
        g.setSpacing(px(11))
        self.cb = _check()
        self.cb.setChecked(item.checked)
        g.addWidget(self.cb, 0, Qt.AlignTop)             # 창에 붙인 다음에 보이게 (먼저 보이면 따로 뜬 창이 된다)
        self.cb.setVisible(not solo or bool(item.when) and not item.checked)     # 하나뿐이어도 확실하지 않은 날짜면 맞는지 체크하게
        self._v = v = QVBoxLayout()
        v.setSpacing(px(4))
        g.addLayout(v, 1)
        self._auto = item.name                           # 앱이 넣은 이름 (직접 고치면 연도 체크가 건드리지 않는다)
        self.name = _NameEdit(item.name, 19, QFont.Bold) if solo else _NameEdit(item.name)
        if not solo:
            v.addWidget(self.name)
        line = QHBoxLayout()
        line.setSpacing(px(10))
        self.lbl = _label('', 16 if solo else 14, P.TEXT, QFont.DemiBold, wrap=False)
        line.addWidget(self.lbl)
        self.left = _label('', 11.5, P.MUTED, wrap=False)
        line.addWidget(self.left)
        self.proof = _Proof(item.ev) if item.ev else None
        if self.proof:
            line.addWidget(self.proof.btn)
        line.addStretch()
        self.btn_date = _link('날짜 바꾸기')
        self.btn_date.clicked.connect(self._toggle_editor)
        line.addWidget(self.btn_date)
        v.addLayout(line)
        self.box = None
        self._at = v.count()                             # 날짜 고치는 칸이 들어갈 자리
        self.why = _label('', 10.5, P.ASK)
        v.addWidget(self.why)
        if self.proof:
            v.addWidget(self.proof)
        self.dest = None                                 # 업무마다 내는 곳이 다를 때만: 내는 곳 · 방법 한 줄 (눌러서 고친다)
        how = _how(item.how)
        if place:
            self.dest = _edit(place, 11.5, QFont.Medium)
            fit = lambda *_: self.dest.setFixedWidth(min(px(380), max(px(60), QFontMetrics(self.dest.font()).horizontalAdvance(self.dest.text()) + px(6))))
            self.dest.textChanged.connect(fit)
            fit()
            h = QHBoxLayout()
            h.setSpacing(0)
            h.addWidget(self.dest)
            if how:
                h.addWidget(_label('·  ' + how, 11.5, P.TEXT, QFont.Medium, wrap=False))
            h.addStretch()
            v.addLayout(h)
        elif how and how != '공문':
            v.addWidget(_label(how, 11.5, P.TEXT, QFont.Medium))
        self.files = QWidget(self)                       # 제출할 파일: 받은 서식은 눌러서 바로 연다
        fv = QVBoxLayout(self.files)
        fv.setContentsMargins(0, 0 if solo else px(4), 0, 0)
        fv.setSpacing(px(6))
        for x in self.submits:
            fv.addWidget(self._file_row(x))
        if not solo:
            v.addWidget(self.files)
        self.cb.toggled.connect(self._refresh)
        self.name.textChanged.connect(lambda *_: self._changed())
        if editing or (item.pick and not item.when):
            self._toggle_editor()
        self._refresh(quiet=True)

    def set_no_year(self, on):
        import intake_items
        if self.name.text() == self._auto:
            self._auto = ' '.join((intake_items.without_year(self.item.name) if on else self.item.name).split())
            self.name.setPlainText(self._auto)

    def full_name(self):
        """회신 공문 제목에 쓸 이름: 연도만 뺀 것이면 연도가 있는 원래 이름."""
        t = self.name.text().strip()
        return self.item.name if t == self._auto else t

    @staticmethod
    def _file_row(x):
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(px(10))
        lb = _label(x.name + (f' ({x.where})' if x.where else ''), 12, P.TEXT, QFont.Medium)
        h.addWidget(lb, 1)
        if x.path:
            b = _link('서식 열기')
            b.setToolTip(_plain_tip(os.path.basename(x.path) + (f' 안의 「{x.where}」' if x.where else '')))
            b.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(x.path)))
        else:
            b = _label('직접 준비', 10.5, P.MUTED, wrap=False)
            b.setToolTip('받은 붙임에 서식이 없어요. 학교에서 만든 파일을 내면 돼요')
        h.addWidget(b, 0, Qt.AlignVCenter)
        return w

    def _toggle_editor(self):
        if self.box is None:
            self._make_editor()
        else:
            self.box.setVisible(self.box.isHidden())

    def _make_editor(self):
        self.box = QWidget()
        h = QHBoxLayout(self.box)
        h.setContentsMargins(0, px(4), 0, px(4))
        h.setSpacing(px(8))
        when = self.item.when
        d = QDate.fromString(when[:10], 'yyyy-MM-dd') if when else QDate.currentDate()
        self.ed_date = _DateEdit(d)
        self.ed_date.setCalendarPopup(True)
        from .widgets import CustomCalendarWidget
        self.ed_date.setCalendarWidget(CustomCalendarWidget())
        self.ed_date.setLocale(QLocale(QLocale.Korean, QLocale.SouthKorea))
        self.ed_date.setDisplayFormat('yyyy. M. d. (ddd)')
        self.cb_time = _check('시각')
        self.cb_time.setChecked(len(when) > 10)
        self.ed_time = _TimeEdit(QTime.fromString(when[11:16], 'HH:mm') if len(when) > 10 else QTime(17, 0))
        self.ed_time.setDisplayFormat('HH:mm')
        self.ed_time.setEnabled(self.cb_time.isChecked())
        qss = f"border: 1px solid {P.FAINT}; border-radius: {px(7)}px; padding: {px(4)}px {px(8)}px; background: {P.BG}; color: {P.TEXT};"
        self.ed_date.setStyleSheet(f"QDateEdit {{ {qss} }} QDateEdit::drop-down {{ border: none; width: {px(18)}px; }}"
                                   f"QDateEdit::down-arrow {{ image: url({icon_png('ph.caret-down', P.MUTED, 14)}); width: {px(11)}px; height: {px(11)}px; }}")
        self.ed_time.setStyleSheet(f"QTimeEdit {{ {qss} }} QTimeEdit::up-button, QTimeEdit::down-button {{ width: 0; }}"
                                   f"QTimeEdit:disabled {{ color: {P.FAINT}; }}")
        for w in (self.ed_date, self.cb_time, self.ed_time):
            w.setFont(_ui_font(10.5))
            h.addWidget(w)
        self.ed_date.setMinimumWidth(QFontMetrics(self.ed_date.font()).horizontalAdvance('2026. 12. 30. (수)') + px(44))
        self.btn_none = _link('기한 없음')
        h.addWidget(self.btn_none)
        h.addStretch()
        self._v.insertWidget(self._at, self.box)
        self.ed_date.dateChanged.connect(self._picked)
        self.ed_date.calendarWidget().clicked.connect(lambda *_: QTimer.singleShot(0, self._picked))   # 보이던 날짜(오늘)를 그대로 골라도
        self.ed_time.timeChanged.connect(self._picked)
        self.cb_time.toggled.connect(lambda on: (self.ed_time.setEnabled(on), self._picked()))
        self.btn_none.clicked.connect(lambda: self.set_when(''))

    def _picked(self, *_):
        self.set_when(self.ed_date.date().toString('yyyy-MM-dd') + (self.ed_time.time().toString(' HH:mm') if self.cb_time.isChecked() else ''))

    def set_when(self, when):
        self.item.when, self.touched = when, True
        if self.cb.isChecked():
            self._refresh()
        else:
            self.cb.setChecked(True)

    def _refresh(self, *_, quiet=False):
        it = self.item
        unset = it.pick and not it.when and not self.touched
        self.lbl.setText('날짜를 정해 주세요' if unset else fmt_when(it.when))
        self.lbl.setStyleSheet(f'color: {P.ASK if unset else P.TEXT};')
        self.left.setText(left_text(it.when) if it.when else '')
        self.left.setStyleSheet(f"color: {P.ASK if it.when and it.when[:10] < date.today().isoformat() else P.MUTED};")     # 지난 기한은 눈에 띄게
        self.left.setVisible(bool(it.when))
        on = self.cb.isChecked()
        ask = not (self.touched or it.sure or it.event or it.pick)
        self.why.setText('' if self.touched else (it.why or '확인해 주세요') if ask else it.why)
        self.why.setStyleSheet(f'color: {P.ASK if ask else P.MUTED};')
        self.why.setVisible(bool(self.why.text()))
        self.files.setVisible(bool(self.submits) and (self.solo or on and bool(it.when or it.pick)))
        if not quiet:
            self._changed()

    def ready(self):
        return self.cb.isChecked() and bool(self.name.text().strip()) and not (self.item.pick and not self.item.when and not self.touched)


class IntakePane(QWidget):
    """공문 하나의 정리표: 제출기한 · 제출할 파일 · 제출할 곳 · 관련번호와 그 근거."""
    changed = pyqtSignal()

    def __init__(self, entry, window_id):
        super().__init__()
        self.entry, self._window_id = entry, window_id
        self._r, self._path, self._files, self._plan = entry.result, entry.path, list(entry.files), entry.plan
        self._dest_known = True
        self.title = self._r.tasks[0].name               # 연도를 빼기 전 이름
        self.rows = []
        self._built = False
        self._build()
        self._built = True

    def needed_height(self, w):
        lay = self._inner.layout()
        lay.activate()
        return lay.heightForWidth(w) if lay.hasHeightForWidth() else self._inner.sizeHint().height()

    # ── 화면 ─────────────────────────────────────────────────
    def _row(self, caption, *widgets):
        """정리표의 한 줄."""
        w = QWidget()
        o = QVBoxLayout(w)
        o.setContentsMargins(0, 0, 0, 0)
        o.setSpacing(0)
        o.addWidget(_line())
        h = QHBoxLayout()
        h.setContentsMargins(0, px(14), 0, px(14))
        h.setSpacing(px(14))
        cap = _label(caption, 11, P.MUTED, QFont.Medium, wrap=False)
        cap.setFixedWidth(QFontMetrics(cap.font()).horizontalAdvance('제출할 파일') + px(14))
        cap.setContentsMargins(0, px(3), 0, 0)
        h.addWidget(cap, 0, Qt.AlignTop)
        v = QVBoxLayout()
        v.setSpacing(px(4))
        for x in widgets:
            v.addWidget(x)
        h.addLayout(v, 1)
        o.addLayout(h)
        self._lv.addWidget(w)
        w.box, w.cap = v, cap
        return w

    def _build(self):
        import db
        r, p = self._r, self._plan
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        self._scroll = scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        inner = self._inner = QWidget()
        inner.setObjectName('Inner')
        lv = self._lv = QVBoxLayout(inner)
        lv.setContentsMargins(px(32), px(22), px(32), px(12))
        lv.setSpacing(0)
        scroll.setWidget(inner)
        root.addWidget(scroll, 1)

        dup = db.tasks_with_related_no(r.doc_no)
        self.dup = bool(dup) or self.entry.done_before
        self.hold = self.dup or self.entry.own           # 업무로 넣지 않는 것이 기본
        main = [it for it in p.items if not it.event]
        events = [it for it in p.items if it.event]
        solo = len(main) == 1
        self.info = not any(it.when or it.pick for it in main)       # 낼 것이 없는 안내 공문

        self._choose = p.dest_state == 'ask' and len(r.dest_options) > 1 and not self.info      # 보기 가운데 하나를 골라야 함
        self._dest_known = not self._choose
        self._split = not solo and not self._choose and any(it.dest for it in main)             # 업무마다 내는 곳이 다름

        cards = []
        if self.dup:
            cards.append(self._dup_card(dup))
        if self.entry.own:
            c = _Card('우리 학교에서 쓴 공문 같아요', ask=True)
            cards.append(c)
        if p.unread or not r.attach_ok:                  # 붙임은 문제가 있을 때만 알린다
            c = _Card('붙임을 확인해 주세요', ask=True)
            for name, why in p.unread[:12]:
                c.v.addWidget(_label(f'·  {_breakable(name)}   (읽지 못했어요: {why})', 10, P.TEXT))
            if not r.attach_ok:
                c.note(r.attach_note)
            if p.unread:
                c.note('읽지 못한 붙임에 기한이 더 있을 수 있어요. 열어서 봐 주세요')
            cards.append(c)
        for c in cards:
            lv.addWidget(c)
            lv.addSpacing(px(10))

        head = QVBoxLayout()
        head.setSpacing(px(4))
        lv.addLayout(head)
        self.h1 = None
        if not solo:
            self.h1 = _label(self.title, 19, P.TEXT, QFont.Bold)
            head.addWidget(self.h1)
        h = QHBoxLayout()
        h.setSpacing(px(18))
        b = _link('공문 전체 보기')
        b.setToolTip(_plain_tip(r.title))
        b.clicked.connect(self._show_body)
        h.addWidget(b)
        self.btn_more = _link('+ 날짜 추가')
        self.btn_more.clicked.connect(self._add_own)
        h.addWidget(self.btn_more)
        h.addStretch()
        head.addLayout(h)
        lv.addSpacing(px(14))

        self.gist = [] if self.entry.own else list(p.gist)
        if self.gist:
            lv.addWidget(_Gist(self.gist, p.gist_ev))
            lv.addSpacing(px(14))

        self.lbl_ask = _label(p.ask, 12.5, P.ASK, QFont.DemiBold)
        sec = self._row('제출기한', self.lbl_ask)
        self.lbl_ask.setVisible(bool(p.ask))
        self._items_box = QVBoxLayout()
        self._items_box.setSpacing(px(14))
        self._items_box.setContentsMargins(0, px(8) if p.ask else 0, 0, 0)
        sec.box.addLayout(self._items_box)
        for it in main:
            if it.why == p.ask:
                it.why = ''                              # 위에서 물은 말을 되풀이하지 않는다
            if self.info:
                it.checked = True                        # 안내 공문도 [업무 넣기]를 누르면 「기한 없음」으로 들어간다
            self._add_row(it, solo=solo)
        if solo:
            head.insertWidget(0, self.rows[0].name)
        self.sec_files = None
        if solo:
            self.sec_files = self._row('제출할 파일', self.rows[0].files)
            self.sec_files.setVisible(not self.info and bool(self.rows[0].submits))

        if p.if_needed:
            sec = self._row('해당할 때만', *(ItemRow._file_row(x) for x in p.if_needed[:4]))
        need = not self.info
        self.ed_dest = _edit(r.dest)
        self.ed_dest.setPlaceholderText('없으면 비워 두세요')
        self.ed_dest.textEdited.connect(lambda *_: self._set_dest(None))
        proof = _Proof(p.dest_ev) if p.dest_ev else None
        value = _beside(self.ed_dest, None if self._choose else proof)
        sec = self._row('제출할 곳' if need else '보낸 곳', value)
        sec.setVisible(not self._split)
        self.dest_why = _label(p.dest_why, 10.5, P.ASK)
        sec.box.addWidget(self.dest_why)
        self.dest_why.setVisible(need and p.dest_state == 'ask' and not self._choose and bool(p.dest_why))
        self._pick_box, self._dest_box = None, value
        if self._choose:                                 # 고르기 전에는 버튼만, 고른 뒤에는 고른 곳만
            self._pick_box = QWidget()
            g = QGridLayout(self._pick_box)
            g.setContentsMargins(0, 0, 0, 0)
            g.setSpacing(px(8))
            tall = sum(map(len, r.dest_labels)) > 30     # 이름이 길면 아래로 놓는다
            for i, (name, text) in enumerate(zip(r.dest_options, r.dest_labels)):
                b = _button(text)
                b.setFont(_ui_font(10.5, QFont.DemiBold))
                b.clicked.connect(lambda _, n=name: self._set_dest(n))
                g.addWidget(b, i if tall else 0, 0 if tall else i, Qt.AlignLeft)
            g.setColumnStretch(len(r.dest_options), 1)
            if proof:
                g.addWidget(proof.btn, 0, len(r.dest_options) + 1, Qt.AlignRight | Qt.AlignVCenter)
            sec.box.addWidget(self._pick_box)
            b = _link('바꾸기')
            b.clicked.connect(self._again)
            value.layout().addWidget(b, 0, Qt.AlignVCenter)
            value.hide()
        if proof:
            sec.box.addWidget(proof)

        self.ed_no = _edit(r.doc_no)
        self.ed_no.setPlaceholderText('없으면 비워 두세요')
        self.ed_no.setToolTip(_plain_tip(p.no_why))
        sec = self._row('관련번호', _beside(self.ed_no, proof := _Proof(p.no_ev) if p.no_ev else None))
        if not p.no_sure and p.no_why:
            sec.box.addWidget(_label(p.no_why, 10.5, P.ASK))
        if proof:
            sec.box.addWidget(proof)

        if events or p.notes:
            sec = self._row('참고')
            sec.box.setSpacing(px(14))
            for it in events:
                self._add_row(it, sec.box)
            for text, ev in p.notes[:8]:
                proof = _Proof(ev) if ev else None
                sec.box.addWidget(_beside(_label(text, 11, P.TEXT), proof))
                if proof:
                    sec.box.addWidget(proof)
        lv.addWidget(_line())
        lv.addSpacing(px(10))
        if not r.end_found:
            lv.addWidget(_label('본문의 끝을 찾지 못해 확실한 곳까지만 읽었어요', 10, P.ASK))
        lv.addStretch(1)                                 # 남는 높이는 모두 맨 아래로 (줄 사이가 벌어지지 않게)

    @staticmethod
    def _dup_card(names):
        c = _Card('이미 처리한 공문이에요', ask=True)
        c.note(f'관련번호가 같은 업무가 있어요: {names[0]}' + (f' 외 {len(names) - 1}개' if len(names) > 1 else '') if names
               else '「처리된 공문」에 번호가 같은 공문이 있어요')
        return c

    def check_dup(self):
        """방금 넣은 공문과 관련번호가 같으면 이 공문은 「이미 처리함」으로."""
        import db
        names = [] if self.dup else db.tasks_with_related_no(self.ed_no.text().strip())
        if names:
            self.dup = self.hold = True
            self._lv.insertWidget(0, self._dup_card(names))
            self._lv.insertSpacing(1, px(10))

    def _add_row(self, item, box=None, editing=False, solo=False):
        import intake_items
        place = item.dest or ('' if _online(item.how) else self._r.dest) if self._split and not item.event else None
        row = ItemRow(item, self._sync, editing, intake_items.submits_for(item, self._plan), solo, place)
        self.rows.append(row)
        (box if box is not None else self._items_box).addWidget(row)
        return row

    def set_no_year(self, on):
        import intake_items
        if self.h1:
            self.h1.setText(intake_items.without_year(self.title) if on else self.title)
        for r in self.rows:
            r.set_no_year(on)

    def _add_own(self):
        from intake_items import Item
        first = self.rows[0]
        if self.info and not first.item.when:            # 안내 공문: 「기한 없음」 자리에 날짜를 넣는다
            if first.box is None or first.box.isHidden():
                first._toggle_editor()
            first.set_when(first.ed_date.date().toString('yyyy-MM-dd'))
            return
        main = next((r for r in self.rows if r.item.main), first)
        if first.solo:
            first.cb.show()                              # 둘이 되었으니 하나를 뺄 수 있게
        row = self._add_row(Item(main.full_name(), date.today().isoformat(), pick=False, doc=True), editing=True)
        row.set_when(row.item.when)
        QApplication.processEvents()
        self._scroll.ensureWidgetVisible(row)

    # ── 고르기 ───────────────────────────────────────────────
    def _set_dest(self, name):
        if name is not None:
            self.ed_dest.setText(name)
        self._dest_known = True
        self.dest_why.hide()
        if self._pick_box:
            self._pick_box.hide()
            self._dest_box.show()
        self._sync()

    def _again(self):
        """[바꾸기]: 제출할 곳을 다시 고른다."""
        self._dest_known = False
        self._dest_box.hide()
        self._pick_box.show()
        self._sync()

    def chosen(self):
        """업무로 넣을 것들 [ItemRow]."""
        got = [r for r in self.rows if r.ready()]
        if self.info and any(r.item.event for r in got):  # 행사 날짜를 골랐으면 「기한 없음」 업무는 따로 만들지 않는다
            got = [r for r in got if r.item.when]
        return got

    def waiting(self):
        """아직 업무로 넣을 수 없으면 그 까닭, 넣을 수 있으면 ''."""
        got = self.chosen()
        picks = [r for r in self.rows if r.item.pick]
        known = not picks or any(r.item.pick or r.touched for r in got if not r.item.event)
        half = any(r.cb.isChecked() and not r.ready() for r in self.rows)      # 체크했는데 날짜나 이름이 비어 있음
        if not known or half:
            one = len(picks) == 1 and picks[0].solo and picks[0].item.when and not picks[0].cb.isChecked()
            return '날짜가 맞으면 체크해 주세요' if one else '날짜를 골라 주세요' if not known or all(r.name.text().strip() for r in self.rows) else '업무 이름을 적어 주세요'
        return '제출할 곳을 골라 주세요' if got and not self._dest_known else ''

    def doubts(self):
        """넣을 것 가운데 앱이 확신하지 못하는 것의 수."""
        return sum(not (r.item.sure or r.touched or r.item.event or r.item.pick) for r in self.chosen())

    def kind(self):
        """목록 차례: 0 날짜 등을 골라야 함 · 1 바로 넣을 수 있음 · 2 업무로 넣지 않음."""
        return 2 if self.hold or self.info else 0 if self.waiting() else 1 if self.chosen() else 2

    def order(self):
        return self.kind(), min((r.item.when for r in self.chosen() if r.item.when), default='9')

    def state(self):
        """목록의 둘째 줄 (글자, 눈에 띄게 할지)."""
        if self.hold:
            return '이미 처리함' if self.dup else '우리 학교 공문', False
        if self.waiting():
            return ('제출할 곳 고르기' if '곳' in self.waiting() else '이름 적기' if '이름' in self.waiting() else '날짜 고르기'), True
        got = self.chosen()
        if self.info and not any(r.item.when for r in got):
            return '안내', False
        if not got:
            return '업무 없음', False
        t = fmt_when(min((r.item.when for r in got if r.item.when), default='')) + (f' 외 {len(got) - 1}' if len(got) > 1 else '')
        return (t + ' · 확인 필요', True) if self.doubts() else (t, False)

    def _sync(self, *_):
        if self._built:
            self.changed.emit()

    # ── 끝내기 ───────────────────────────────────────────────
    def _show_body(self):
        d = QDialog(self, Qt.Dialog | Qt.WindowCloseButtonHint)
        d.setAttribute(Qt.WA_DeleteOnClose)
        d.setWindowTitle('공문 전체 보기')
        d.setStyleSheet(f'QDialog {{ background: {P.SURFACE}; }}')
        v = QVBoxLayout(d)
        v.setContentsMargins(px(14), px(14), px(14), px(14))
        v.setSpacing(px(10))
        view = QTextBrowser()
        view.setOpenLinks(False)
        view.setFont(_ui_font(10.5))
        view.setStyleSheet(f"QTextBrowser {{ background: {P.BG}; color: {P.TEXT}; border: 1px solid {P.LINE}; border-radius: {px(10)}px; padding: {px(10)}px; }}")
        text = '\n'.join(re.sub(r'\s*\t[\s\t]*', '   ·   ', l.strip('\t')).rstrip() for l in self._r.body.split('\n'))
        view.setPlainText(self._r.title + '\n\n' + text)
        v.addWidget(view)
        b = _button('본문 복사')
        b.clicked.connect(lambda: (QApplication.clipboard().setText(re.sub(r'\t+', '  ', self._r.body)), b.setText('✓ 복사됨')))
        v.addWidget(b, 0, Qt.AlignLeft)
        d.resize(int(self.width() * .9), int(self.height() * .95))
        d.show()
        self._body_view = view

    def save(self, paths):
        """고른 것을 업무로 넣는다 → [업무 id]. paths: {읽은 파일 경로: 옮긴 뒤의 경로}."""
        import db
        import intake_items
        at = lambda f: paths.get(f, f)
        no, dest = self.ed_no.text().strip(), self.ed_dest.text().strip()
        ids = []
        try:
            for i, row in enumerate(self.chosen()):
                it = row.item
                name, it.name = row.name.text().strip(), row.full_name()
                note = []
                to = row.dest.text().strip() if row.dest else '' if self._split and not it.event or _online(it.how) else dest
                if to and (self.info or it.when and not it.event):
                    note.append(f"{'보낸 곳' if self.info else '제출할 곳'}: {to}")
                how = it.how or (self._r.method if i == 0 and it.submits is None else '')
                if how:
                    note.append(f'제출방법: {how}')
                if self.gist:
                    note += ([''] if note else []) + [f'{k}: {v}' for k, v in self.gist]
                tid = db.add_task(self._window_id, name, it.when, recurrence=it.recurrence if it.when else '',
                                  notes='\n'.join(note), related_no=no)
                ids.append(tid)
                if row.submits and it.when:
                    db.set_task_submits(tid, json.dumps([dict(x.as_dict(), path=at(x.path) if x.path else '') for x in row.submits],
                                                        ensure_ascii=False))
                draft = intake_items.draft_for(it, self._plan, no)
                if draft:
                    db.set_task_draft(tid, draft)
        except Exception:
            for tid in ids:                              # 모두 넣거나 하나도 넣지 않는다 (다시 눌렀을 때 두 번 들어가지 않게)
                db.delete_task(tid)
            raise
        return ids


class _ErrorPane(QWidget):
    """읽지 못한 공문."""
    hold = dup = info = False
    rows = ()

    def __init__(self, entry):
        super().__init__()
        self.entry, self.title = entry, os.path.basename(entry.path)
        v = QVBoxLayout(self)
        v.setContentsMargins(px(32), px(22), px(32), px(12))
        c = _Card('읽지 못한 공문이에요', ask=True)
        c.v.addWidget(_label(_breakable(self.title), 12, P.TEXT, QFont.DemiBold))
        c.note(entry.error)
        c.note('파일은 그 자리에 그대로 둘게요.')
        b = _link('원본 열기')
        b.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(entry.path)))
        c.v.addWidget(b, 0, Qt.AlignLeft)
        v.addWidget(c)
        v.addStretch()

    def order(self):
        return 3, ''

    def state(self):
        return '읽지 못함', True

    def waiting(self):
        return ''


class _Elided(QLabel):
    """한 줄에 다 안 들어가면 끝을 …로. text()는 온전한 글자."""

    def __init__(self, text, size, color, weight):
        super().__init__(text)
        self.setTextFormat(Qt.PlainText)
        self.setFont(_ui_font(size, weight))
        self.setMinimumWidth(1)
        self.color(color)

    def color(self, c):
        self._c = QColor(c)
        self.update()

    def paintEvent(self, e):
        p = QPainter(self)
        p.setPen(self._c)
        r = self.contentsRect()
        p.drawText(r, Qt.AlignLeft | Qt.AlignVCenter, self.fontMetrics().elidedText(self.text(), Qt.ElideRight, r.width()))


class _ListRow(QFrame):
    """왼쪽 목록의 공문 하나."""
    clicked = pyqtSignal()

    def __init__(self, title, parent):
        super().__init__(parent)
        self.setObjectName('Row')
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.StrongFocus)
        v = QVBoxLayout(self)
        v.setContentsMargins(px(14), px(9), px(10), px(10))
        v.setSpacing(px(2))
        self.title = _Elided('', 11.5, P.TEXT, QFont.DemiBold)
        v.addWidget(self.title)
        self.info = _Elided('', 10.5, P.MUTED, QFont.Medium)
        v.addWidget(self.info)
        self.set_title(title)
        self.set_on(False)

    def set_title(self, t):
        self.title.setText(t)
        self.setToolTip(_plain_tip(t))
        self.setAccessibleName(t)

    def set_info(self, text, hot):
        self.info.setText(text)
        self.info.color(P.ASK if hot else P.MUTED)

    def set_on(self, on, ring=False):
        self.on = on
        self.title.color(P.ACCENT if on else P.TEXT)
        r = px(11)
        self.setStyleSheet(f"QFrame#Row {{ border: {px(2)}px solid {P.ACCENT if ring else 'transparent'}; border-top-left-radius: {r}px; border-bottom-left-radius: {r}px;"
                           f" background: {P.BG if on else P.TAB}; }}" + ('' if on else f"QFrame#Row:hover {{ background: {P.HOVER}; }}"))

    def keyReleaseEvent(self, e):
        if e.key() in (Qt.Key_Tab, Qt.Key_Backtab):      # 테두리는 Tab 키로 옮겨 왔을 때만
            self.set_on(self.on, ring=True)
        super().keyReleaseEvent(e)

    def focusOutEvent(self, e):
        self.set_on(self.on)
        super().focusOutEvent(e)

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            self.clicked.emit()

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key_Space, Qt.Key_Return, Qt.Key_Enter):
            self.clicked.emit()
        else:
            super().keyPressEvent(e)


class _Queue(QWidget):
    """남은 공문 목록. 한 번에 여섯까지 보이고, 하나를 빼면 아래 것이 한 칸씩 올라온다."""
    MOST = 6

    def __init__(self):
        super().__init__()
        self.rows, self._seen, self._anims = [], set(), {}
        self.more = _label('', 10.5, P.MUTED, wrap=False)
        self.more.setParent(self)

    def step(self):
        return max((r.sizeHint().height() for r in self.rows), default=px(60)) + px(8)

    def full_height(self):
        n = min(len(self.rows), self.MOST)
        return n * self.step() + (self.more.fontMetrics().height() + px(8) if len(self.rows) > n else 0)

    def fits(self):
        n, foot = len(self.rows), self.more.fontMetrics().height() + px(4)
        can = (self.height() + px(8)) // self.step()
        if n <= min(can, self.MOST):
            return n
        return max(1, min(self.MOST, (self.height() - foot) // self.step()))

    def place(self, move=False):
        h, n = self.step(), self.fits()
        for i, r in enumerate(self.rows):
            if i >= n:
                r.hide()
                self._seen.discard(r)
                continue
            to = QPoint(0, i * h)
            r.resize(self.width(), h - px(8))
            if r not in self._seen:
                self._seen.add(r)
                r.move(0, (i + 1) * h if move else i * h)
                r.show()
            if move and r.pos() != to:
                self._slide(r, to, 320)
            else:
                self._stop(r)
                r.move(to)
        rest = len(self.rows) - n
        self.more.setText(f'아래에 {rest}건 더 있어요' if rest > 0 else '')
        self.more.adjustSize()
        self.more.move(px(12), n * h - px(2))
        self.more.setVisible(rest > 0)

    def _stop(self, r):
        a = self._anims.pop(r, None)
        if a:
            a.stop()

    def _slide(self, r, to, ms):
        self._stop(r)
        a = self._anims[r] = QPropertyAnimation(r, b'pos', self)
        a.setDuration(ms)
        a.setEndValue(to)
        a.setEasingCurve(QEasingCurve.OutCubic)
        a.start()
        return a

    def take(self, r):
        """목록에서 뺀다: 왼쪽으로 빠져나가고 아래 것들이 올라온다."""
        self.rows.remove(r)
        self._seen.discard(r)
        r.setEnabled(False)
        r.set_on(False)
        r.lower()
        self._slide(r, QPoint(-self.width(), r.y()), 200).finished.connect(lambda: (self._anims.pop(r, None), r.hide(), r.deleteLater()))
        self.place(move=True)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self.place()


class IntakeDialog(QDialog):
    """「공문 처리」 창: 왼쪽은 남은 공문, 오른쪽은 고른 공문. 공문이 하나면 목록은 숨긴다."""

    def __init__(self, entries, memo, root='', left=()):
        super().__init__(memo, Qt.Dialog | Qt.WindowCloseButtonHint)
        self.setAttribute(Qt.WA_DeleteOnClose)
        self.setWindowModality(Qt.WindowModal)
        self.setWindowTitle('공문 처리')
        self._memo, self._root = memo, root
        self.entries = list(entries)
        self.left = list(left) + [(os.path.basename(f), '어느 공문의 붙임인지 알 수 없어요') for e in self.entries for f in e.loose]
        self.result_text = ''
        self.added, self.docs, self.filed = 0, 0, 0      # 넣은 업무 · 업무로 넣은 공문 · 파일만 정리한 공문
        self._ready_at = 0
        self._grab = None                                # 끌어서 옮기는 중이면 잡은 자리
        self.setStyleSheet(
            f"QDialog, QStackedWidget {{ background: {P.BG}; }} QLabel {{ background: transparent; color: {P.TEXT}; }}"
            f"QScrollArea, QWidget#Inner {{ background: transparent; border: none; }}"
            f"QWidget#Side {{ background: {P.TOP}; }} QWidget#Foot {{ background: {P.SURFACE}; }}"
            f"QScrollBar:vertical {{ width: {px(7)}px; background: transparent; margin: 0; }}"
            f"QScrollBar::handle:vertical {{ background: {P.FAINT}; border-radius: {px(3)}px; min-height: {px(30)}px; }}"
            f"QScrollBar::add-line, QScrollBar::sub-line, QScrollBar::add-page, QScrollBar::sub-page {{ height: 0; background: none; }}")
        self._build()
        self._set_no_year(self.cb_no_year.isChecked())
        self.show_pane(self.panes[0])
        self._place()
        self._rest_focus()

    def _build(self):
        import db
        import intake_items
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)
        body = QHBoxLayout()
        body.setSpacing(0)
        v.addLayout(body, 1)
        self.panes = sorted((_ErrorPane(e) if e.error else IntakePane(e, self._memo.window_id) for e in self.entries), key=lambda p: p.order())
        self.many = len(self.panes) > 1 or bool(self.left)

        self.side = QWidget()
        self.side.setObjectName('Side')
        self.side.setAttribute(Qt.WA_StyledBackground)
        sv = QVBoxLayout(self.side)
        sv.setContentsMargins(px(16), px(20), 0, px(14))
        sv.setSpacing(px(12))
        self.lbl_count = _label('', 13, P.TEXT, QFont.DemiBold, wrap=False)
        self.lbl_count.setContentsMargins(px(12), 0, 0, 0)
        sv.addWidget(self.lbl_count)
        self.queue = _Queue()
        sv.addWidget(self.queue, 1)
        if self.left:
            lb = self.lbl_left = _label(f'그대로 두는 파일 {len(self.left)}개', 10.5, P.MUTED, wrap=False)
            lb.setContentsMargins(px(12), 0, 0, 0)
            lb.setToolTip(_plain_tip('\n'.join(f'{n}: {why}' for n, why in self.left[:12]) + (f'\n외 {len(self.left) - 12}개' if len(self.left) > 12 else '')))
            sv.addWidget(lb)
        body.addWidget(self.side, 10)
        self.side.setVisible(self.many)
        self.stack = QStackedWidget()
        body.addWidget(self.stack, 29)
        for p in self.panes:
            p.row = _ListRow(p.title, self.queue)
            p.row.clicked.connect(lambda p=p: self.show_pane(p))
            self.queue.rows.append(p.row)
            self.stack.addWidget(p)
            if isinstance(p, IntakePane):
                p.changed.connect(self._sync)

        foot = self.foot = QWidget()
        foot.setObjectName('Foot')
        foot.setAttribute(Qt.WA_StyledBackground)
        row = QHBoxLayout(foot)
        row.setContentsMargins(px(28), px(13), px(32), px(13))
        row.setSpacing(px(10))
        self.btn_folder = _link('공문 폴더 열기', 11)
        self.btn_folder.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(self._root)))
        row.addWidget(self.btn_folder)
        self.btn_folder.setVisible(bool(self._root))
        row.addSpacing(px(10))
        self.cb_no_year = _check('업무 제목에 연도 빼기')
        self.cb_no_year.setToolTip('업무 목록에서만 빠져요. [공문 작성]의 제목에는 연도가 그대로 들어가요')
        self.cb_no_year.setChecked(db.get_setting(NO_YEAR) == '1')
        self.has_year = any(intake_items.without_year(r.item.name) != r.item.name for p in self.panes for r in p.rows)
        self.cb_no_year.toggled.connect(lambda on: (db.set_setting(NO_YEAR, '1' if on else '0'), self._set_no_year(on)))   # 다음 공문에도 그대로
        row.addWidget(self.cb_no_year)
        self.cb_no_year.setVisible(self.has_year)
        self.lbl_wait = _label('', 11, P.ASK, QFont.DemiBold, wrap=False)
        self.lbl_wait.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        row.addWidget(self.lbl_wait, 1)
        self.btn_skip = _button('업무로 넣지 않기')
        self.btn_skip.clicked.connect(lambda: self._out(self.pane.hold))
        row.addWidget(self.btn_skip)
        self.btn_add = _button('업무 넣기', main=True)
        self.btn_add.clicked.connect(self._on_main)
        row.addWidget(self.btn_add)
        v.addWidget(foot)

        self.note = QLabel(self)                         # 방금 넣은 것을 잠깐 알려 준다
        self.note.setTextFormat(Qt.PlainText)
        self.note.setFont(_ui_font(11, QFont.Medium))
        self.note.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.note.setStyleSheet(f"background: {P.NOTE}; color: {P.NOTE_TEXT}; border-radius: {px(9)}px; padding: {px(9)}px {px(16)}px;")
        self.note.hide()
        self._note_timer = QTimer(self)
        self._note_timer.setSingleShot(True)
        self._note_timer.timeout.connect(self.note.hide)

    def _place(self):
        scr = (self._memo.screen() if hasattr(self._memo, 'screen') else None) or QApplication.primaryScreen()
        a = scr.availableGeometry()
        w = min(px(1040 if self.many else 780), int(a.width() * .92))
        inner = w * 29 // 39 if self.many else w
        need = max([p.needed_height(inner) for p in self.panes if isinstance(p, IntakePane)][:self.queue.MOST] or [0])
        if self.many:
            need = max(need, self.queue.full_height() + px(80) + (px(30) if self.left else 0))
        bar = self._bar()
        h = max(px(420), min(need + self.foot.sizeHint().height() + px(4), int(a.height() * .88), a.height() - bar))
        c = self._memo.frameGeometry().center()
        x, y, w, h = fit_to_screen(c.x() - w // 2, c.y() - h // 2, w, h)
        self.setGeometry(x, max(y, a.top() + bar), w, h)     # 이 자리는 제목 줄을 뺀 안쪽이라, 제목 줄만큼 내려야 잡고 옮길 수 있다

    def _bar(self):
        """창 제목 줄의 높이 (띄우기 전에는 어림값)."""
        got = self.geometry().top() - self.frameGeometry().top() if self.isVisible() else 0
        return got or max(px(32), self.style().pixelMetric(QStyle.PM_TitleBarHeight) + px(8))

    def showEvent(self, e):
        super().showEvent(e)
        QTimer.singleShot(0, self._keep_bar)

    def _keep_bar(self):
        """제목 줄이 화면 위로 나가 있으면 내린다."""
        scr = QApplication.screenAt(self.geometry().center()) or QApplication.primaryScreen()
        out = scr.availableGeometry().top() - self.frameGeometry().top()
        if out > 0:
            self.move(self.x(), self.y() + out)

    # 제목 줄이 아니어도 빈 곳을 잡고 끌면 창이 움직인다
    def mousePressEvent(self, e):
        self._grab = e.globalPos() - self.pos() if e.button() == Qt.LeftButton else None

    def mouseMoveEvent(self, e):
        if self._grab is not None and e.buttons() & Qt.LeftButton:
            self.move(e.globalPos() - self._grab)

    def mouseReleaseEvent(self, e):
        self._grab = None

    @property
    def pane(self):
        """지금 보는 공문. 모두 끝났으면 None."""
        w = self.stack.currentWidget()
        return w if w in self.panes else None

    def show_pane(self, pane):
        self.stack.setCurrentWidget(pane)
        for p in self.panes:
            p.row.set_on(p is pane)
        self._sync()

    def _set_no_year(self, on):
        """「업무 제목에 연도 빼기」는 함께 처리하는 공문 모두에 한꺼번에."""
        import intake_items
        for p in self.panes:
            if isinstance(p, IntakePane):
                p.set_no_year(on)
                p.row.set_title(intake_items.without_year(p.title) if on else p.title)

    def _sync(self, *_):
        self.lbl_count.setText(f'남은 공문 {len(self.panes)}건' if self.panes else '모두 처리했어요')
        for p in self.panes:
            p.row.set_info(*p.state())
        p = self.pane
        self.cb_no_year.setVisible(self.has_year and bool(p))
        main, skip, wait = '닫기', '', ''
        if isinstance(p, _ErrorPane):
            main = '그대로 두기'
        elif p:
            n, wait = len(p.chosen()), p.waiting()
            add = f'업무 {n}개 넣기' if n > 1 else '업무 넣기'
            if p.hold:
                main, skip, wait = '파일만 정리하기', '그래도 ' + add if n and not wait else '', ''
            elif n or wait:
                main, skip = add, '업무로 넣지 않기'
            else:
                main = '파일만 정리하기'
        self.btn_add.setText(main)
        self.btn_add.setEnabled(not wait)
        self.btn_skip.setText(skip)
        self.btn_skip.setVisible(bool(skip))
        self.lbl_wait.setText(wait)

    # ── 처리하기 ─────────────────────────────────────────────
    def _on_main(self):
        p = self.pane
        if p is None:
            self.accept()
        elif isinstance(p, _ErrorPane):
            self._next(p, '')
        else:
            self._out(not p.hold and bool(p.chosen()))

    def _out(self, add):
        """지금 보는 공문 한 건: 파일을 「처리된 공문」으로 옮긴 다음 업무를 넣고 목록에서 뺀다. 못 옮기면 업무도 넣지 않는다."""
        import doc_folder
        p = self.pane
        if not isinstance(p, IntakePane) or time.monotonic() < self._ready_at or (add and (p.waiting() or not p.chosen())):
            return                                       # 두 번 눌러서 다음 공문까지 들어가지 않게
        e, moved, ids = p.entry, None, []
        try:
            moved = doc_folder.finish(e.all_files, self._root, e.prefix) if self._root else None
            if add:
                ids = p.save(moved.paths if moved else {})
        except doc_folder.CantMove as why:
            return self._failed(str(why))
        except Exception as x:
            print(f'[intake] 처리 실패: {type(x).__name__}')
            if moved:
                moved.undo()
            return self._failed('업무로 넣지 못했어요' if add else '파일을 정리하지 못했어요')
        self.added += len(ids)
        self.docs += bool(ids)
        self.filed += not ids
        if ids:
            self._memo._refresh_tasks()
            for tid in ids:
                self._memo._highlight_task(tid)
            for x in self.panes:
                if x is not p and isinstance(x, IntakePane):
                    x.check_dup()
        from .intake_folder import refresh_buttons
        refresh_buttons()
        self._next(p, ('업무로 넣었어요: ' if ids else '파일만 정리했어요: ') + p.row.title.text())

    def _rest_focus(self):
        """글자 칸이 아니라 버튼에 둔다 (Esc 한 번에 닫히고, 스페이스바로 이어서 넣을 수 있게)."""
        (self.btn_add if self.btn_add.isEnabled() else self.stack).setFocus()

    def keyPressEvent(self, e):
        if e.key() == Qt.Key_Escape and isinstance(self.focusWidget(), (QLineEdit, QPlainTextEdit, QAbstractSpinBox)):
            self._rest_focus()                           # 글자를 고치던 중이면 고치기만 끝낸다. 한 번 더 누르면 닫힘
            return
        super().keyPressEvent(e)

    def _failed(self, why):
        QMessageBox.warning(self, '공문 처리', f'이 공문은 처리하지 못했어요. 파일은 그대로 있어요.\n\n{why}')

    def _next(self, p, said):
        """처리한 공문을 빼고, 그 자리로 올라온 공문을 보여 준다."""
        self._ready_at = time.monotonic() + .4
        i = self.panes.index(p)
        self.panes.remove(p)
        self.queue.take(p.row)
        if self.panes:
            self.show_pane(self.panes[min(i, len(self.panes) - 1)])
        elif not self.many or not (self.docs or self.filed):
            self.accept()
            return
        else:
            self.stack.addWidget(self._done_page())
            self.stack.setCurrentIndex(self.stack.count() - 1)
            self._sync()
        self.stack.removeWidget(p)
        p.hide()
        p.deleteLater()
        self._rest_focus()
        if said:
            self._tell(said)

    def _tell(self, text):
        n = self.note
        n.setText(QFontMetrics(n.font()).elidedText(text, Qt.ElideRight, self.width() // 2 - px(40)))
        n.adjustSize()
        n.move(px(16), self.foot.y() + (self.foot.height() - n.height()) // 2)
        n.show()
        n.raise_()
        self._note_timer.start(1900)

    def _summary(self):
        got = [f'업무 {self.added}개를 넣었어요'] if self.added else []
        return ', '.join(got + ([f'공문 {self.filed}건은 파일만 정리했어요'] if self.filed else []))

    def _done_page(self):
        w = QWidget()
        v = QVBoxLayout(w)
        v.setSpacing(px(8))
        v.addStretch()
        for t, size, color, weight in (('모두 끝났어요', 19, P.TEXT, QFont.Bold), (self._summary(), 12, P.MUTED, QFont.Normal)):
            lb = _label(t, size, color, weight)
            lb.setAlignment(Qt.AlignCenter)
            v.addWidget(lb)
        v.addStretch()
        return w

    def done(self, code):
        """어떻게 닫든: 처리하던 중이면 남은 공문을 공문 폴더에 두고, 무엇을 했는지 업무창에 알린다."""
        if (self.docs or self.filed) and not self.result_text:
            rest = [p for p in self.panes if isinstance(p, IntakePane)]
            if self._root:
                import doc_folder
                for p in rest:                           # 끌어다 놓은 공문이면 다음에 할 수 있게
                    doc_folder.keep(p.entry.all_files, self._root, p.entry.prefix)
            if rest or not self.many:
                self.result_text = self._summary() + (f'\n{len(rest)}건은 남겨 두었어요' if rest else '')
        super().done(code)
