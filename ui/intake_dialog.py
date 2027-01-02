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

from PyQt5.QtCore import QDate, QEasingCurve, QObject, QPoint, QPropertyAnimation, QRect, QSize, Qt, QTime, QTimer, QUrl, pyqtSignal
from PyQt5.QtGui import QColor, QDesktopServices, QFont, QFontMetrics, QPainter, QTextLayout, QTextOption
from PyQt5.QtWidgets import (QAbstractSpinBox, QApplication, QCheckBox, QDialog, QFrame, QGridLayout, QHBoxLayout, QLabel, QLineEdit, QMenu,
                             QMessageBox, QPlainTextEdit, QPushButton, QScrollArea, QStackedWidget, QStyle, QTextBrowser, QTimeEdit, QVBoxLayout, QWidget)

from . import intake_design as design
from .calendar_view import _plain_tip, _ui_font
from .common import fit_to_screen, icon_png, px
from .intake_design import P, color as _c, paint
from .native_frame import CAPTION_HIDDEN


_W = '월화수목금토일'


def fmt_cell(when: str) -> str:
    """표 안의 날짜: '1. 8.(금) 10:00'."""
    if not when:
        return '기한 없음'
    d = date.fromisoformat(when[:10])
    y = '' if abs((d - date.today()).days) < 300 else f'{d.year}. '
    return f'{y}{d.month}. {d.day}.({_W[d.weekday()]})' + (f' {when[11:16]}' if len(when) > 10 else '')


def left_text(when: str) -> str:
    n = (date.fromisoformat(when[:10]) - date.today()).days
    return '오늘까지' if n == 0 else f'{n}일 남음' if n > 0 else f'이미 {-n}일 지났어요'


def _label(text='', size=9.5, color='MUTED', weight=QFont.Normal, wrap=True):
    lb = QLabel(text)
    lb.setTextFormat(Qt.PlainText)
    lb.setWordWrap(wrap)
    lb.setFont(_ui_font(size, weight))
    return paint(lb, lambda: f'color: {_c(color)};')


class _Card(QFrame):
    def __init__(self, title='', ask=False):
        super().__init__()
        self.setObjectName('Card')
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(px(15), px(10), px(15), px(12))
        self.v.setSpacing(px(5))
        paint(self, lambda: f"QFrame#Card {{ background: {P.ASK_BOX if ask else P.PAPER}; border: 1px solid {P.ASK_LINE if ask else P.LINE};"
                            f" border-radius: {px(3)}px; }}")
        if title:
            self.head = _label(title, 11.5, 'ASK' if ask else 'TEXT', QFont.DemiBold)
            self.v.addWidget(self.head)

    def note(self, text):
        lb = _label(text, 10.5)
        self.v.addWidget(lb)
        return lb


def _edit(text, size=12.5, weight=QFont.DemiBold):
    e = QLineEdit(text)
    e.setFont(_ui_font(size, weight))
    e.setCursorPosition(0)
    e.setTextMargins(-2, 0, 0, 0)                        # 글자 칸 안쪽 여백만큼 당겨 다른 글자와 왼쪽을 맞춘다
    e.setToolTip(_plain_tip(text))
    e.textChanged.connect(lambda t: e.setToolTip(_plain_tip(t)))
    return paint(e, lambda: f"QLineEdit {{ background: transparent; border: none; border-bottom: 1px solid transparent; padding: {px(1)}px 0;"
                            f" color: {P.TEXT}; }} QLineEdit:hover, QLineEdit:focus {{ border-bottom: 1px solid {P.MUTED}; }}")


class _NameEdit(QPlainTextEdit):
    """업무 이름 · 제출할 곳 — 길면 여러 줄로 보여 끝이 잘리지 않는다 (Enter로 줄을 나누지는 않음)."""

    def __init__(self, text, size=12, weight=QFont.DemiBold):
        super().__init__(text)
        self.setFont(_ui_font(size, weight))
        self.setFrameShape(QFrame.NoFrame)
        self.document().setDocumentMargin(0)
        self.setTabChangesFocus(True)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        paint(self, lambda: f"QPlainTextEdit {{ background: transparent; border: none; border-bottom: 1px solid transparent; color: {P.TEXT}; }}"
                            f"QPlainTextEdit:hover, QPlainTextEdit:focus {{ border-bottom: 1px solid {P.MUTED}; }}")
        self.setMinimumWidth(px(110))                     # 좁은 화면에서는 이름 칸이 먼저 줄어든다
        self.document().documentLayout().documentSizeChanged.connect(lambda *_: self._fit())      # 줄 수는 칸 너비가 정해진 뒤에 바뀐다
        self._fit()

    def text(self):
        return ' '.join(self.toPlainText().split())

    def setText(self, t):
        self.setPlainText(t)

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


def _link(text, size=10.5, color='LINK'):
    b = QPushButton(text)
    b.setAutoDefault(False)
    b.setCursor(Qt.PointingHandCursor)
    f = _ui_font(size)
    f.setUnderline(True)
    b.setFont(f)
    return paint(b, lambda: f"QPushButton {{ border: none; background: transparent; color: {_c(color)}; padding: 0; text-align: left; }}"
                            f"QPushButton:hover, QPushButton:focus {{ color: {P.TEXT if color == 'LINK' else _c(color)}; }}")


def _button(text, main=False):
    b = QPushButton(text)
    b.setAutoDefault(False)                              # Enter를 잘못 눌러 넣지 않게
    b.setCursor(Qt.PointingHandCursor)
    b.setFont(_ui_font(11.5, QFont.DemiBold))

    def qss():
        bg, fg, over, edge = (P.GO, P.GO_TEXT, P.GO_HOVER, P.GO) if main else (P.PAPER, P.DK, P.HV, P.DK)
        return (f"QPushButton {{ background: {bg}; color: {fg}; border: 1px solid {edge}; border-radius: {px(4)}px; padding: {px(9)}px {px(22)}px; }}"
                f"QPushButton:hover {{ background: {over}; }} QPushButton:focus {{ border: {px(2)}px solid {P.TEXT if main else P.DK};"
                f" padding: {px(9) - px(2) + 1}px {px(22) - px(2) + 1}px; outline: none; }}"
                f"QPushButton:disabled {{ background: {P.BG}; border-color: {P.SLINE}; color: {P.MUTED}; }}")
    return paint(b, qss)


def _small(text):
    b = _button(text)
    b.setFont(_ui_font(10.5, QFont.DemiBold))
    return paint(b, lambda: f"QPushButton {{ background: {P.PAPER}; color: {P.DK}; border: 1px solid {P.DK}; border-radius: {px(3)}px; padding: {px(4)}px {px(11)}px; }}"
                            f"QPushButton:hover, QPushButton:focus {{ background: {P.HV}; }}")


def _check(text=''):
    c = QCheckBox(text)
    c.setFont(_ui_font(10.5))
    c.setCursor(Qt.PointingHandCursor)
    n = px(18)
    return paint(c, lambda: (
        f"QCheckBox {{ spacing: {px(8)}px; color: {P.TEXT}; background: transparent; }}"
        f"QCheckBox::indicator {{ width: {n}px; height: {n}px; border: 1px solid {P.DK}; background: {P.PAPER}; }}"
        f"QCheckBox::indicator:checked {{ background: {P.TICK_BG}; image: url({icon_png('ph.check-bold', P.TICK, 28)}); }}"
        f"QCheckBox::indicator:hover {{ background: {P.TICK_BG if P.NAME == 'yuja' else P.HV}; }} QCheckBox::indicator:unchecked:hover {{ background: {P.HV}; }}"
        f"QCheckBox::indicator:focus {{ border: {px(2)}px solid {P.DK}; }}"))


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


def _pads():
    return px(12), px(10), px(12), px(10)


def _pull(cell):
    """날짜 단추 안쪽 여백만큼 칸을 당겨 날짜 글자가 다른 칸과 왼쪽이 맞게."""
    a, b, c, d = _pads()
    cell.layout().setContentsMargins(a - px(5), b, c, d)
    return cell


class _Proof(QFrame):
    """근거: 값 옆의 [원문](btn)을 누르면 그 아래에 원문 조각을 펼친다. 표에서는 한 줄을 다 쓰는 칸이다."""

    def __init__(self, ev):
        super().__init__()
        self.ev, self.snip = ev, None
        self.setObjectName('Cell')
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(*_pads())
        self.btn = _link('원문')
        self.btn.clicked.connect(self.toggle)
        self.hide()

    def toggle(self, *_):
        if self.snip is None:
            self.snip = Snippet(self.ev)
            self.v.addWidget(self.snip)
        self.setVisible(self.isHidden())


def _beside(w, proof):
    """값과 그 오른쪽의 [원문]."""
    box = QWidget()
    h = QHBoxLayout(box)
    h.setContentsMargins(0, 0, 0, 0)
    h.setSpacing(px(10))
    h.addWidget(w, 1)
    if proof:
        h.addWidget(proof.btn, 0, Qt.AlignVCenter)
    return box


def _stack(*widgets, gap=3):
    """위에서 아래로 쌓은 칸 하나."""
    box = QWidget()
    v = QVBoxLayout(box)
    v.setContentsMargins(0, 0, 0, 0)
    v.setSpacing(px(gap))
    for w in widgets:
        v.addWidget(w)
    return box


class _Table(QFrame):
    """공문서 표. 칸 사이 1픽셀 틈으로 바탕(선 색)이 비쳐 칸 선이 된다."""

    def __init__(self, heads=()):
        super().__init__()
        self.setObjectName('Table')
        self.g = QGridLayout(self)
        m = max(2, px(2))
        self.g.setContentsMargins(0, 0, 0, 0)
        self.g.setSpacing(1)
        self.n = 0
        paint(self, lambda: f"QFrame#Table {{ background: {P.LINE}; border: {m}px solid {P.DK}; }}"
                            f"QFrame#Cell {{ background: {P.PAPER}; border: none; }}"
                            f"QFrame#Head {{ background: {P.HEAD}; border: none; }}"
                            f"QFrame#Top {{ background: {P.HEAD}; border: none; border-bottom: 1px solid {P.DK}; }}")
        for i, t in enumerate(heads):
            self.head(t, i, 'Top')
        self.n += bool(heads)

    def cell(self, w, col, row=None, rows=1, cols=1, name='Cell'):
        c = QFrame()
        c.setObjectName(name)
        v = QVBoxLayout(c)
        v.setContentsMargins(*_pads())
        v.addStretch()
        if w is not None:
            v.addWidget(w)
        v.addStretch()
        self.g.addWidget(c, self.n if row is None else row, col, rows, cols)
        return c

    def head(self, text, col=0, name='Head'):
        lb = _label(text, 11.5, 'TEXT', QFont.DemiBold, wrap=False)
        lb.setAlignment(Qt.AlignCenter)
        return self.cell(lb, col, name=name)

    def row(self, caption, w, proof=None):
        """[이름 | 값] 한 줄."""
        a, b = self.head(caption), self.cell(w, 1)
        a.setFixedWidth(QFontMetrics(_ui_font(11.5, QFont.DemiBold)).horizontalAdvance('해당할 때만') + px(26))
        self.n += 1
        self.g.setColumnStretch(1, 1)
        if proof:
            self.wide(proof, 2)
        return a, b

    def wide(self, w, cols):
        self.g.addWidget(w, self.n, 0, 1, cols)
        self.n += 1


class _TimeEdit(QTimeEdit):
    """휠로 화면을 내리다가 시각이 바뀌지 않는다."""

    def wheelEvent(self, e):
        e.ignore()


class _DatePop(QFrame):
    """날짜를 누르면 뜨는 달력. [확인]을 눌러야 바뀐다 (Esc · 바깥을 누르면 그대로)."""
    picked = pyqtSignal(str)

    def __init__(self, when, parent):
        super().__init__(parent, Qt.Popup)
        from .widgets import CustomCalendarWidget
        self.setObjectName('Pop')
        self.setAttribute(Qt.WA_DeleteOnClose)
        v = QVBoxLayout(self)
        v.setContentsMargins(px(12), px(10), px(12), px(12))
        v.setSpacing(px(10))
        self.cal = CustomCalendarWidget(self)
        self.cal.setSelectedDate(QDate.fromString(when[:10], 'yyyy-MM-dd') if when else QDate.currentDate())
        self.cal.setMinimumSize(px(290), px(232))
        self.cal.activated.connect(self._ok)             # 두 번 누르기 · Enter
        v.addWidget(self.cal)
        h = QHBoxLayout()
        h.setSpacing(px(8))
        self.cb_time = _check('시각')
        self.cb_time.setChecked(len(when) > 10)
        self.ed_time = _TimeEdit(QTime.fromString(when[11:16], 'HH:mm') if len(when) > 10 else QTime(17, 0))
        self.ed_time.setDisplayFormat('HH:mm')
        self.ed_time.setFont(_ui_font(11, QFont.DemiBold))
        self.ed_time.setEnabled(self.cb_time.isChecked())
        self.cb_time.toggled.connect(self.ed_time.setEnabled)
        paint(self.ed_time, lambda: f"QTimeEdit {{ border: 1px solid {P.DK}; border-radius: {px(3)}px; padding: {px(3)}px {px(7)}px; background: {P.PAPER}; color: {P.TEXT}; }}"
                                    f"QTimeEdit:disabled {{ color: {P.MUTED}; border-color: {P.LINE}; }}"
                                    f"QTimeEdit::up-button, QTimeEdit::down-button {{ width: 0; }}")
        self.btn_none = _link('기한 없음')
        self.btn_none.clicked.connect(lambda: self._give(''))
        self.btn_ok = _button('확인', main=True)
        self.btn_ok.clicked.connect(self._ok)
        for w in (self.cb_time, self.ed_time):
            h.addWidget(w)
        h.addStretch()
        h.addWidget(self.btn_none)
        h.addWidget(self.btn_ok)
        v.addLayout(h)
        paint(self, lambda: f"QFrame#Pop {{ background: {P.PAPER}; border: 1px solid {P.DK}; }}")

    def _ok(self, *_):
        self._give(self.cal.selectedDate().toString('yyyy-MM-dd') + (self.ed_time.time().toString(' HH:mm') if self.cb_time.isChecked() else ''))

    def _give(self, when):
        self.picked.emit(when)
        self.close()

    def keyPressEvent(self, e):
        if e.key() == Qt.Key_Escape:
            self.close()
        elif e.key() in (Qt.Key_Return, Qt.Key_Enter):
            self._ok()
        else:
            super().keyPressEvent(e)

    def show_at(self, w):
        """w 바로 아래에. 자리가 없으면 위에."""
        self.adjustSize()
        at, over = w.mapToGlobal(QPoint(0, w.height() + px(3))), w.mapToGlobal(QPoint(0, -px(3)))
        a = (QApplication.screenAt(over) or QApplication.primaryScreen()).availableGeometry()
        y = at.y() if at.y() + self.height() <= a.bottom() else max(a.top(), over.y() - self.height())
        self.move(max(a.left(), min(at.x(), a.right() - self.width())), y)
        self.show()
        self.cal.setFocus()


NO_YEAR = 'intake_no_year'


def _breakable(name):
    """띄어쓰기 없는 긴 파일 이름도 줄이 바뀌게 (안 그러면 창이 옆으로 밀려 오른쪽 단추가 잘린다)."""
    return re.sub(r'([_.\-])', '\\1\u200b', name)


def _seen(w, on):
    """보이기 · 숨기기. 아직 창에 붙지 않은 것은 보이게 하지 않는다 (따로 뜬 창이 된다)."""
    if not on or w.parentWidget():
        w.setVisible(bool(on))


def _files(submits):
    """제출할 파일 이름들."""
    return _stack(*(_label(f'-  {_breakable(x.name)}' + (f' ({x.where})' if x.where else ''), 11, 'MUTED', QFont.Medium) for x in submits), gap=2)


class ItemRow(QObject):
    """낼 것 하나의 칸들: cb(넣기) · task(이름과 파일) · when(날짜) · to(제출할 곳) · proof(원문)."""

    def __init__(self, item, changed, submits=(), solo=False, place=None, how=''):
        super().__init__()
        self.item, self._changed, self.solo = item, changed, solo
        self.submits = list(submits)
        self.touched = False                             # 날짜를 직접 고쳤는지
        self.pop = None
        self.cb = _check()
        self.cb.setChecked(item.checked)
        self._auto = item.name                           # 앱이 넣은 이름 (직접 고치면 연도 체크가 건드리지 않는다)
        self.name = _NameEdit(item.name, 19, QFont.Bold) if solo else _NameEdit(item.name, 12)
        self.files = _files(self.submits)
        self.why = _label('', 10.5, 'ASK')
        self.proof = _Proof(item.ev) if item.ev else None
        self.lbl = b = QPushButton()                     # 날짜: 누르면 달력
        b.setAutoDefault(False)
        b.setCursor(Qt.PointingHandCursor)
        b.setFont(_ui_font(12.5, QFont.Bold))
        b.setToolTip('눌러서 날짜 바꾸기')
        b.clicked.connect(self.open_date)
        paint(b, self._date_qss)
        self.left = _label('', 10.5, 'MUTED', wrap=False)
        self.left.setContentsMargins(px(5), 0, 0, 0)
        dates = _stack(gap=0)
        for w in (self.lbl, self.left):
            dates.layout().addWidget(w, 0, Qt.AlignLeft)
        self.when = _beside(dates, self.proof)
        self.dest = None                                 # 업무마다 내는 곳이 다를 때만 (눌러서 고친다)
        got = []
        if place:
            self.dest = _NameEdit(place, 11.5, QFont.Medium)
            got.append(self.dest)
        if how:
            got.append(_label(how, 11.5, 'TEXT', QFont.Medium))
        self.to = _stack(*got, gap=2) if got else None
        self.cb.toggled.connect(self._refresh)
        self.name.textChanged.connect(lambda *_: self._changed())
        self._refresh(quiet=True)

    def task(self):
        """이름 · 제출할 파일 · 확인할 말."""
        name = self.name
        if self.item.event and not self.item.attend:
            name = QWidget()
            h = QHBoxLayout(name)
            h.setContentsMargins(0, 0, 0, 0)
            h.setSpacing(px(5))
            h.addWidget(_label('(참고)', 12, 'MUTED', QFont.Medium, wrap=False), 0, Qt.AlignTop)
            h.addWidget(self.name, 1, Qt.AlignTop)
        return _stack(name, self.files, self.why)

    def block(self, inside=()):
        """표 한 칸에 모두 넣을 때: 체크 칸과 그 오른쪽에 나머지."""
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(px(12))
        h.addWidget(self.cb, 0, Qt.AlignTop)
        self.cb.setVisible(not self.solo or bool(self.item.when) and not self.item.checked)     # 하나뿐이어도 확실하지 않은 날짜면 맞는지 체크하게
        self.why.setContentsMargins(px(5), 0, 0, 0)
        top = _stack(*inside)
        top.layout().setContentsMargins(px(5), 0, 0, 0)
        h.addWidget(_stack(*([top] if inside else []), self.when, self.why), 1)
        if inside or not self.cb.isHidden():
            self.show_check()
        return w

    def show_check(self):
        self.cb.show()
        self.cb.parentWidget().layout().setContentsMargins(px(5), 0, 0, 0)

    def _date_qss(self):
        ask = self.unset()
        return (f"QPushButton {{ background: transparent; color: {P.ASK if ask else P.TEXT}; text-align: left; padding: {px(1)}px {px(5) - 1}px;"
                f" border: 1px solid {P.ASK if ask else 'transparent'}; border-radius: {px(3)}px; }}"
                f"QPushButton:hover, QPushButton:focus {{ background: {P.HV}; border-bottom: 1px solid {P.ASK if ask else P.DK}; }}")

    def unset(self):
        return self.item.pick and not self.item.when and not self.touched

    def open_date(self, *_):
        self.pop = p = _DatePop(self.item.when, self.lbl.window())
        p.picked.connect(self.set_when)
        p.destroyed.connect(lambda: setattr(self, 'pop', None))
        p.show_at(self.lbl)

    def set_no_year(self, on):
        import intake_items
        if self.name.text() == self._auto:
            self._auto = ' '.join((intake_items.without_year(self.item.name) if on else self.item.name).split())
            self.name.setPlainText(self._auto)

    def full_name(self):
        """회신 공문 제목에 쓸 이름: 연도만 뺀 것이면 연도가 있는 원래 이름."""
        t = self.name.text().strip()
        return self.item.name if t == self._auto else t

    def set_when(self, when):
        self.item.when, self.touched = when, True
        if self.cb.isChecked():
            self._refresh()
        else:
            self.cb.setChecked(True)

    def _refresh(self, *_, quiet=False):
        it = self.item
        self.lbl.setText('날짜 고르기' if self.unset() else fmt_cell(it.when))
        self.lbl.setStyleSheet(self._date_qss())
        days = (date.fromisoformat(it.when[:10]) - date.today()).days if it.when else 99
        near = days <= 7                                 # 일주일 안이거나 지난 것은 눈에 띄게
        self.left.setText(left_text(it.when) if it.when else '')
        self.left.setFont(_ui_font(10.5, QFont.Bold if near else QFont.Normal))
        paint(self.left, lambda: f"color: {P.ASK if near else P.MUTED};")
        _seen(self.left, bool(it.when))
        ask = not (self.touched or it.sure or it.event or it.pick)
        self.why.setText('' if self.touched else (it.why or '확인해 주세요') if ask else it.why)
        paint(self.why, lambda: f'color: {P.ASK if ask else P.MUTED};')
        _seen(self.why, bool(self.why.text()))
        _seen(self.files, bool(self.submits) and (self.solo or self.cb.isChecked() and bool(it.when or it.pick)))
        if not quiet:
            self._changed()

    def ready(self):
        return self.cb.isChecked() and bool(self.name.text().strip()) and not (self.item.pick and not self.item.when and not self.touched)


def _paper(outer):
    """창 바탕 위에 놓인 흰 종이 → 그 안의 세로 배치."""
    m = px(16)
    outer.setContentsMargins(m, m, m, m)
    sheet = QFrame()
    sheet.setObjectName('Paper')
    outer.addWidget(sheet)
    v = QVBoxLayout(sheet)
    v.setContentsMargins(px(24), px(20), px(24), px(22))
    v.setSpacing(0)
    return v


class IntakePane(QWidget):
    """공문 하나의 정리표. 위 표는 공문 내용, 아래 표는 업무(이름 · 파일 | 제출기한 | 제출할 곳).

    낼 것이 하나면 이름은 제목 자리에 놓고 나머지도 위 표에 함께 적는다 (같은 말이 두 번 나오지 않게)."""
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
        lv = self._lv = _paper(QVBoxLayout(inner))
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
        self._split = not solo and not self._choose and any(it.dest or _online(it.how) for it in main)      # 업무마다 내는 곳이 다름

        cards = []
        if self.dup:
            cards.append(self._dup_card(dup))
        if self.entry.own:
            c = _Card('우리 학교에서 쓴 공문 같아요', ask=True)
            cards.append(c)
        for c in cards:
            lv.addWidget(c)
            lv.addSpacing(px(10))

        self.h1 = None
        if not solo:
            self.h1 = _label(self.title, 19, 'TEXT', QFont.Bold)
            self.h1.setAlignment(Qt.AlignCenter)
            lv.addWidget(self.h1)
        at_title = lv.count()
        lv.addSpacing(px(8))
        h = QHBoxLayout()
        h.setSpacing(px(18))
        only = self._only = _Proof(p.only_ev) if p.only and not self.info and not self.entry.own else None
        self.btn_only = only and only.btn                # 꼭 내지 않아도 되는 공문: 누르면 그렇게 적힌 원문
        if only:
            only.btn.setText(p.only)
            only.btn.setFont(_ui_font(10.5, QFont.Bold))
            paint(only.btn, lambda: f"QPushButton {{ border: none; background: transparent; color: {_c('ASK')}; padding: 0; text-align: left; }}"
                                    f"QPushButton:hover, QPushButton:focus {{ text-decoration: underline; }}")
            only.v.setContentsMargins(0, px(8), 0, 0)
            h.addWidget(only.btn)
        h.addStretch()
        b = _link('공문 전체 보기')
        b.setToolTip(_plain_tip(r.title))
        b.clicked.connect(self._show_body)
        h.addWidget(b)
        self.btn_more = _link('날짜 추가')
        self.btn_more.clicked.connect(self._add_own)
        h.addWidget(self.btn_more)
        lv.addLayout(h)
        if only:
            lv.addWidget(only)
        lv.addSpacing(px(8))

        t = self._form = _Table()                        # 위 표: 공문 내용
        self.gist = [] if self.entry.own else list(p.gist)
        self.gist_proof = _Proof(p.gist_ev) if self.gist and p.gist_ev else None
        for i, (k, text) in enumerate(self.gist):
            lb = _label(text, 11.5, 'TEXT', QFont.Medium)
            lb.setTextInteractionFlags(Qt.TextSelectableByMouse)
            t.row(k, _beside(lb, None if i else self.gist_proof))
        if self.gist_proof:
            t.wide(self.gist_proof, 2)

        for it in main:
            if it.why == p.ask:
                it.why = ''                              # 위에서 물은 말을 되풀이하지 않는다
            if self.info:
                it.checked = True                        # 안내 공문도 [업무 넣기]를 누르면 「기한 없음」으로 들어간다
        self.lbl_ask = _label(p.ask, 12, 'ASK', QFont.DemiBold)
        self._dates = None
        if solo:
            row = self._new_row(main[0], solo=True)
            row.name.document().setDefaultTextOption(QTextOption(Qt.AlignCenter))
            lv.insertWidget(at_title, row.name)
            self._dates = _stack(self.lbl_ask, row.block(), gap=10)
            self.lbl_ask.setContentsMargins(px(5), 0, 0, 0)
            _pull(t.row('날짜' if main[0].attend else '제출기한', self._dates, row.proof)[1])
            if not self.info and row.submits:
                t.row('제출할 파일', row.files)
        self._dest_cell(solo)

        self.ed_no = _edit(r.doc_no, 11.5, QFont.Medium)
        self.ed_no.setPlaceholderText('없으면 비워 두세요')
        self.ed_no.setToolTip(_plain_tip(p.no_why))
        proof = _Proof(p.no_ev) if p.no_ev else None
        no = _beside(self.ed_no, proof)
        t.row('관련번호', _stack(no, _label(p.no_why, 10.5, 'ASK')) if not p.no_sure and p.no_why else no, proof)
        if p.if_needed:
            t.row('해당할 때만', _files(p.if_needed[:4]))
        for i, (text, ev) in enumerate(p.notes[:8]):
            proof = _Proof(ev) if ev else None
            t.row('' if i else '참고', _beside(_label(text, 11, 'TEXT', QFont.Medium), proof), proof)
        lv.addWidget(t)

        self._list = None
        if not solo or events:                           # 아래 표: 업무
            self._list = t = _Table(('넣기', ('일정' if any(it.attend for it in events) else '참고 일정') if solo else '업무 · 제출할 파일', '날짜' if solo else '제출기한') + (() if solo or not self._place else ('제출할 곳',)))
            t.g.setColumnStretch(1, 1)
            lv.addSpacing(px(14))
            if not solo:
                lv.addWidget(self.lbl_ask)
                lv.addSpacing(px(6) if p.ask else 0)
                self._put_rows(main)
            self._put_rows(events)
            lv.addWidget(t)
        self.lbl_ask.setVisible(bool(p.ask))
        self._look = self._look_table()
        if self._look:
            lv.addSpacing(px(14))
            lv.addWidget(self._look)
        if not r.end_found:
            lv.addSpacing(px(10))
            lv.addWidget(_label('본문의 끝을 찾지 못해 확실한 곳까지만 읽었어요', 10.5, 'ASK'))
        lv.addStretch(1)                                 # 남는 높이는 모두 맨 아래로 (줄 사이가 벌어지지 않게)

    def _look_table(self):
        """「직접 볼 것」: 화면에 나오지 않은 날짜와 읽지 못한 · 빠진 붙임. 없으면 None."""
        from intake_items import file_label
        p, r = self._plan, self._r
        rows = [] if self.entry.own else [(x.head, x.text, x) for x in p.missed[:8]]
        at = {os.path.basename(f): f for f in self._files}
        rows += [(file_label(name), why, at.get(name, '')) for name, why in p.unread[:12]]
        if not r.attach_ok:
            rows.append(('빠진 붙임', r.attach_note, ''))
        if not rows:
            return None
        t = _Table()
        h = _label('직접 볼 것', 11.5, 'ASK', QFont.DemiBold, wrap=False)
        h.setAlignment(Qt.AlignCenter)
        t.cell(h, 0, cols=3, name='Top')
        t.n += 1
        wide = min(max(self._wide(12, QFont.Bold, a) for a, _, _ in rows), px(190)) + px(26)
        self.look = []                                   # 보이는 줄들 [(칸들, 근거)]
        for head, text, what in rows:
            a = _label(_breakable(head), 12, 'TEXT', QFont.Bold)
            buttons, proof = QWidget(), None
            b = QHBoxLayout(buttons)
            b.setContentsMargins(0, 0, 0, 0)
            b.setSpacing(px(10))
            b.addStretch()
            cells = [t.cell(a, 0), t.cell(_label(_breakable(text), 11, 'TEXT', QFont.Medium), 1), t.cell(buttons, 2)]
            cells[0].setFixedWidth(wide)
            t.n += 1
            if isinstance(what, str):
                if what:
                    go = _small('열기')
                    go.clicked.connect(lambda _, f=what: QDesktopServices.openUrl(QUrl.fromLocalFile(f)))
                    b.addWidget(go)
            else:
                proof = _Proof(what.ev)
                b.addWidget(proof.btn)
                go = _small('업무로 추가')
                go.clicked.connect(lambda _, x=what, k=len(self.look): self._add_missed(x, k))
                b.addWidget(go)
                t.wide(proof, 3)
            self.look.append((cells, proof))
        t.g.setColumnStretch(1, 1)
        return t

    def _add_missed(self, x, k):
        """「직접 볼 것」의 날짜를 업무로: 위의 날짜 칸에 이어지고 이 줄은 사라진다."""
        cells, proof = self.look[k]
        for c in cells + [proof]:
            c.hide()
        self.look[k] = None
        self._look.setVisible(any(self.look))
        self._add_row(x.name, x.when, x.ev, ask_date=not x.when)

    def _dest_cell(self, solo):
        """제출할 곳: 고르는 칸 · 하나뿐인 업무 · 안내 공문이면 위 표에, 업무가 여럿이면 아래 표의 오른쪽 칸(self._place)에."""
        r, p = self._r, self._plan
        need = self._need = not self.info and any(not it.event and not it.attend for it in p.items)      # 참석만 하는 공문은 낼 곳이 없다
        self.ed_dest = _NameEdit(r.dest, 11.5, QFont.Medium)
        self.ed_dest.setPlaceholderText('없으면 비워 두세요')
        self.ed_dest.textChanged.connect(lambda: self._set_dest(None))
        proof = _Proof(p.dest_ev) if p.dest_ev and not self._split else None
        value = _beside(self.ed_dest, None if self._choose else proof)
        self.dest_why = _label(p.dest_why, 10.5, 'ASK')
        self._pick_box, self._dest_box = None, value
        got = [value, self.dest_why]
        if self._choose:                                 # 고르기 전에는 버튼만, 고른 뒤에는 고른 곳만
            self._pick_box = QWidget()
            g = QGridLayout(self._pick_box)
            g.setContentsMargins(0, 0, 0, 0)
            g.setSpacing(px(8))
            tall = sum(map(len, r.dest_labels)) > 30     # 이름이 길면 아래로 놓는다
            for i, (name, text) in enumerate(zip(r.dest_options, r.dest_labels)):
                b = _button(text)
                b.setFont(_ui_font(11, QFont.DemiBold))
                b.clicked.connect(lambda _, n=name: self._set_dest(n))
                g.addWidget(b, i if tall else 0, 0 if tall else i, Qt.AlignLeft)
            g.setColumnStretch(len(r.dest_options), 1)
            if proof:
                g.addWidget(proof.btn, 0, len(r.dest_options) + 1, Qt.AlignRight | Qt.AlignVCenter)
            got.append(self._pick_box)
            b = _link('바꾸기')
            b.clicked.connect(self._again)
            value.layout().addWidget(b, 0, Qt.AlignVCenter)
        how = _how(self._main_how()) if solo and need else ''
        if how and how != '공문':
            got.append(_label(how, 11.5, 'TEXT', QFont.Medium))
        box = _stack(*got)
        self._place = self._place_proof = None
        if solo or self._choose or self.info:
            self._form.row('제출할 곳' if need else '보낸 곳', box, proof)
        else:
            self._place, self._place_proof = box, proof
            if self._split:
                box.setParent(self)                      # 업무마다 따로 적으므로 보이지 않는다
                box.hide()
        self.dest_why.setVisible(need and p.dest_state == 'ask' and not self._choose and bool(p.dest_why))
        value.setVisible(not self._choose and not (solo and need and _online(self._main_how())))

    def _main_how(self):
        return next((it.how for it in self._plan.items if not it.event), '')

    def _new_row(self, item, solo=False):
        import intake_items
        place, how = None, _how(item.how)
        if self._split and not item.event:
            place = item.dest or ('' if _online(item.how) else self._r.dest)
        row = ItemRow(item, self._sync, intake_items.submits_for(item, self._plan), solo, place, '' if solo or how == '공문' and not self._split else how)
        self.rows.append(row)
        return row

    def _put_rows(self, items):
        """아래 표에 업무 줄을 붙인다. 제출할 곳이 모두 같으면 오른쪽 칸 하나로 합친다."""
        t, first = self._list, self._list.n
        cols = 3 if self._place is None else 4
        merge = cols == 4 and not self._split and self._place.parentWidget() is None      # 합친 칸은 처음 한 번만
        rows = [self._new_row(it) for it in items]
        for row in rows:
            row.cb.setText('')
            t.cell(row.cb, 0).layout().setAlignment(row.cb, Qt.AlignCenter)
            task = row.task()
            if row.to and not self._split:
                task.layout().addWidget(row.to)
            t.cell(task, 1)
            _pull(t.cell(row.when, 2)).setFixedWidth(self._wide(12.5, QFont.Bold, '12. 31.(목) 17:00') + self._wide(10.5, QFont.Normal, '원문') + px(50))
            if cols == 4 and (self._split or row.item.event or not merge):
                to = row.to
                if not self._split and not row.item.event:                   # 나중에 추가한 날짜: 위 칸에 적은 곳을 그대로 따라 보인다
                    to = _label(self.ed_dest.text(), 11.5, 'TEXT', QFont.Medium)
                    self.ed_dest.textChanged.connect(lambda lb=to: lb.setText(self.ed_dest.text()))
                self._fit_dest(t.cell(to, 3))
            t.n += 1
            if row.proof:
                t.wide(row.proof, 4 if self._split and cols == 4 else 3)
        if merge and rows and not rows[0].item.event:
            self._fit_dest(t.cell(self._place, 3, first, t.n - first))
            if self._place_proof:
                t.wide(self._place_proof, 4)
        return rows

    @staticmethod
    def _wide(size, weight, text):
        return QFontMetrics(_ui_font(size, weight)).horizontalAdvance(text)

    def _fit_dest(self, cell):
        w = self._dest_width()
        cell.setMinimumWidth(w * 2 // 3)                 # 창이 좁으면 옆으로 밀려나지 않고 줄어든다
        cell.setMaximumWidth(w)

    def _dest_width(self):
        names = [self._r.dest] + [it.dest for it in self._plan.items]
        word = max(self._wide(11.5, QFont.Medium, x) for x in ['○○교육청 중등교육과'] + ' '.join(names).split())     # 기관 이름 가운데가 끊기지 않게
        return min(word, px(190)) + px(34) + (self._wide(10.5, QFont.Normal, '원문') + px(10) if self._place_proof else 0)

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

    def set_no_year(self, on):
        import intake_items
        if self.h1:
            self.h1.setText(intake_items.without_year(self.title) if on else self.title)
        for r in self.rows:
            r.set_no_year(on)

    def _add_own(self):
        first = self.rows[0]
        if self.info and not first.item.when:            # 안내 공문: 「기한 없음」 자리에 날짜를 넣는다
            first.open_date()
            return
        main = next((r for r in self.rows if r.item.main), first)
        self._add_row(main.full_name(), '', None, ask_date=True)

    def _add_row(self, name, when, ev, ask_date):
        from intake_items import Item
        first = self.rows[0]
        item = Item(name, when or date.today().isoformat(), ev=ev, pick=False, doc=ev is None)
        if first.solo:                                   # 하나뿐이던 공문: 제출기한 칸에 이어 적는다
            first.show_check()                           # 둘이 되었으니 하나를 뺄 수 있게
            row = self._new_row(item)
            self._dates.layout().addWidget(row.block([row.name, row.files]))
        else:
            row, = self._put_rows([item])
        row.set_when(row.item.when)
        QApplication.processEvents()
        self._scroll.ensureWidgetVisible(row.lbl)
        if ask_date and row.lbl.isVisible():
            row.open_date()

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
        if self.info and any(r.item.event or r.item.when for r in got):  # 행사 날짜를 골랐으면 「기한 없음」 업무는 따로 만들지 않는다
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

    def kind(self):
        """목록 차례: 0 날짜 등을 골라야 함 · 1 바로 넣을 수 있음 · 2 업무로 넣지 않음."""
        return 2 if self.hold or self.info else 0 if self.waiting() else 1 if self.chosen() else 2

    def order(self):
        return self.kind(), min((r.item.when for r in self.chosen() if r.item.when), default='9')

    def _sync(self, *_):
        if self._built:
            self.changed.emit()

    # ── 끝내기 ───────────────────────────────────────────────
    def _show_body(self):
        d = QDialog(self, Qt.Dialog | Qt.WindowCloseButtonHint)
        d.setAttribute(Qt.WA_DeleteOnClose)
        d.setWindowTitle('공문 전체 보기')
        d.setStyleSheet(f'QDialog {{ background: {P.BG}; }}')
        v = QVBoxLayout(d)
        v.setContentsMargins(px(14), px(14), px(14), px(14))
        v.setSpacing(px(10))
        view = QTextBrowser()
        view.setOpenLinks(False)
        view.setFont(_ui_font(10.5))
        view.setStyleSheet(f"QTextBrowser {{ background: {P.PAPER}; color: {P.TEXT}; border: 1px solid {P.LINE}; padding: {px(10)}px; }}")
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
        at = lambda f: paths.get(f, f if os.path.exists(f) else '')        # 그사이 없어진 파일은 잇지 않는다
        no, dest = self.ed_no.text().strip(), self.ed_dest.text().strip()
        ids = []
        try:
            for i, row in enumerate(self.chosen()):
                it = row.item
                name, it.name = row.name.text().strip(), row.full_name()
                note = []
                to = row.dest.text().strip() if row.dest else '' if self._split and not it.event or _online(it.how) else dest
                if to and (not self._need or it.when and not it.event):
                    note.append(f"{'제출할 곳' if self._need else '보낸 곳'}: {to}")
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
        v = _paper(QVBoxLayout(self))
        c = _Card('읽지 못한 공문이에요', ask=True)
        c.v.addWidget(_label(_breakable(self.title), 12, 'TEXT', QFont.DemiBold))
        c.note(entry.error)
        c.note('파일은 그 자리에 그대로 둘게요.')
        b = _link('원본 열기')
        b.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(entry.path)))
        c.v.addWidget(b, 0, Qt.AlignLeft)
        v.addWidget(c)
        v.addStretch()

    def order(self):
        return 3, ''

    def waiting(self):
        return ''


class _Title(QLabel):
    """두 줄까지 보이고, 더 길면 끝을 …로. text()는 온전한 글자."""

    def __init__(self):
        super().__init__()
        self.setTextFormat(Qt.PlainText)
        self.setMinimumWidth(1)

    def sizeHint(self):
        return QSize(px(200), self.fontMetrics().lineSpacing() * 2)

    def minimumSizeHint(self):
        return QSize(1, self.sizeHint().height())

    def lines(self):
        t, w, fm = self.text(), self.contentsRect().width(), self.fontMetrics()
        lay = QTextLayout(t, self.font())
        opt = QTextOption()
        opt.setWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
        lay.setTextOption(opt)
        lay.beginLayout()
        first = lay.createLine()
        if first.isValid():
            first.setLineWidth(w)
        lay.endLayout()
        n = first.textLength() if first.isValid() else len(t)
        rest = t[n:].strip()
        return [t[:n].strip()] + ([fm.elidedText(rest, Qt.ElideRight, w)] if rest else [])

    def paintEvent(self, e):
        p = QPainter(self)
        p.setPen(QColor(P.TEXT))
        r, h, ls = self.contentsRect(), self.fontMetrics().lineSpacing(), self.lines()
        y = r.top() + (r.height() - h * len(ls)) // 2
        for i, t in enumerate(ls):
            p.drawText(QRect(r.left(), y + i * h, r.width(), h), Qt.AlignLeft | Qt.AlignVCenter, t)


class _ListRow(QFrame):
    """왼쪽 목록의 공문 하나. 제목만 보인다."""
    clicked = pyqtSignal()

    def __init__(self, title, parent):
        super().__init__(parent)
        self.setObjectName('Row')
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.StrongFocus)
        v = QVBoxLayout(self)
        v.setContentsMargins(px(20), px(11), px(12), px(12))
        self.title = _Title()
        v.addWidget(self.title)
        self.set_title(title)
        self.set_on(False)

    def set_title(self, t):
        self.title.setText(t)
        self.setToolTip(_plain_tip(t))
        self.setAccessibleName(t)

    def set_on(self, on, ring=False):
        self.on = on
        self.title.setFont(_ui_font(11.5, QFont.Bold if on else QFont.Medium))
        self.layout().setContentsMargins(px(20) - (px(5) if on else 0), px(11), px(12), px(12))      # 왼쪽 막대만큼 당겨 글자 자리는 그대로
        paint(self, lambda: f"QFrame#Row {{ background: {P.PAPER if on else P.SIDE}; border: none;"
                            + ('' if on else f" border-bottom: 1px solid {P.SLINE};") + (f" border-left: {px(5)}px solid {P.BAR};" if on else '') + (f" border: {px(2)}px solid {P.DK};" if ring else '') + ' }'
                            + ('' if on else f"QFrame#Row:hover {{ background: {P.HOVER}; }}"))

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
        self.more = _label('', 10.5, 'MUTED', wrap=False)
        self.more.setParent(self)

    def step(self):
        return max((r.sizeHint().height() for r in self.rows), default=px(66))

    def full_height(self):
        n = min(len(self.rows), self.MOST)
        return n * self.step() + (self.more.fontMetrics().height() + px(16) if len(self.rows) > n else 0)

    def fits(self):
        n, foot = len(self.rows), self.more.fontMetrics().height() + px(12)
        can = self.height() // self.step()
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
            r.resize(self.width(), h)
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
        self.more.setText(f'외 {rest}건' if rest > 0 else '')
        self.more.adjustSize()
        self.more.move(px(20), n * h + px(8))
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
        self.late = 0                                    # 창을 연 뒤에 더 들어온 붙임 수
        self._ready_at = 0
        design.load(design.current())
        self._grab = None                                # 끌어서 옮기는 중이면 잡은 자리
        if CAPTION_HIDDEN:                               # Windows 제목 줄을 숨기고 머리줄이 대신한다 (공문 작성 창과 같게)
            self.setWindowFlags(self.windowFlags() | Qt.FramelessWindowHint)
        paint(self, lambda: (
            f"QDialog, QStackedWidget {{ background: {P.BG}; }} QLabel {{ background: transparent; color: {P.TEXT}; }}"
            f"QScrollArea, QWidget#Inner {{ background: transparent; border: none; }} QFrame#Paper {{ background: {P.PAPER}; border: none; }}"
            f"QWidget#Header {{ background: {P.PAPER}; border-bottom: 1px solid {P.SLINE}; }}"
            f"QPushButton#Win {{ background: transparent; border: none; border-radius: {px(4)}px; padding: 0; }}"
            f"QPushButton#Win:hover, QPushButton#Win:focus {{ background: {P.HV}; }} QPushButton#Win[close='true']:hover {{ background: {'#6B2A2A' if P.PAPER != '#FFFFFF' else '#FAD4D4'}; }}"
            f"QWidget#Side {{ background: {P.SIDE}; border-right: 1px solid {P.SLINE}; }} QWidget#Foot {{ background: {P.SIDE}; border-top: 1px solid {P.SLINE}; }}"
            f"QWidget#Count {{ border-bottom: 1px solid {P.SLINE}; }}"
            f"QScrollBar:vertical {{ width: {px(7)}px; background: transparent; margin: 0; }}"
            f"QScrollBar::handle:vertical {{ background: {P.SLINE}; border-radius: {px(3)}px; min-height: {px(30)}px; }}"
            f"QScrollBar::add-line, QScrollBar::sub-line, QScrollBar::add-page, QScrollBar::sub-page {{ height: 0; background: none; }}"
            f"QMenu {{ background: {P.PAPER}; border: 1px solid {P.DK}; padding: {px(5)}px 0; }}"
            f"QMenu::item {{ color: {P.TEXT}; padding: {px(7)}px {px(18)}px {px(7)}px {px(10)}px; }} QMenu::item:selected {{ background: {P.HV}; }}"
            f"QMenu::icon {{ padding-left: {px(10)}px; }}"))
        self._build()
        self._set_no_year(self.cb_no_year.isChecked())
        self.show_pane(self.panes[0])
        self._place()
        self._rest_focus()
        if CAPTION_HIDDEN:                               # 띄우기 전에 끝내야 기본 모양 창이 잠깐 보이지 않는다
            from .native_frame import setup_native_frame
            self.winId()
            setup_native_frame(self)

    # ── 머리줄 ───────────────────────────────────────────────
    def _make_header(self):
        """창 이름 · ⋯ 메뉴 · ✕ (Windows 제목 줄이 있는 곳에서는 ✕를 숨긴다)."""
        w = self._header = QWidget()
        w.setObjectName('Header')
        w.setAttribute(Qt.WA_StyledBackground)
        h = QHBoxLayout(w)
        h.setContentsMargins(px(20), px(5), px(8), px(5))
        h.setSpacing(px(4))
        h.addWidget(_label('공문 처리', 11, 'TEXT', QFont.DemiBold, wrap=False))
        h.addStretch()
        self.btn_menu, self.btn_close = QPushButton(), QPushButton()
        for b, tip, slot in ((self.btn_menu, '디자인', self._show_menu), (self.btn_close, '닫기', self.reject)):
            b.setObjectName('Win')
            b.setAutoDefault(False)
            b.setFixedSize(px(34), px(30))
            b.setIconSize(QSize(px(16), px(16)))
            b.setToolTip(tip)
            b.setAccessibleName('메뉴' if b is self.btn_menu else tip)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(slot)
            h.addWidget(b)
        self.btn_close.setProperty('close', True)
        self.btn_close.setFocusPolicy(Qt.NoFocus)
        self.btn_close.setVisible(CAPTION_HIDDEN)
        self._header_icons()
        return w

    def _header_icons(self):
        import qtawesome as qta
        self.btn_menu.setIcon(qta.icon('ph.dots-three-outline-fill', color=P.TEXT))
        self.btn_close.setIcon(qta.icon('ph.x-bold', color=P.TEXT))

    def _show_menu(self):
        """⋯ → 디자인 (공문 작성 창과 같은 방법)."""
        m = self._menu = QMenu(self)
        dm = m.addMenu('디자인')
        for x in (m, dm):
            x.setFont(_ui_font(11, QFont.Medium))
        self._design_actions = {}
        for key, label in design.LABELS.items():
            a = dm.addAction(design.swatch(key, px(18)), ('✓  ' if key == P.NAME else '     ') + label + ('  (기본)' if key == design.DEFAULT else ''))
            a.triggered.connect(lambda _=False, k=key: self.set_design(k))
            self._design_actions[key] = a
        m.exec_(self.btn_menu.mapToGlobal(self.btn_menu.rect().bottomLeft()))

    def set_design(self, name):
        """색만 바뀌고 고치던 것은 그대로. 고른 것은 기억한다."""
        import db
        db.set_setting(design.KEY, design.load(name))
        design.repaint(self)
        self._header_icons()

    def nativeEvent(self, event_type, message):
        if CAPTION_HIDDEN and event_type == b'windows_generic_MSG':
            try:
                from .native_frame import caption_native_event
                got = caption_native_event(self, message)
            except Exception:
                got = None
            if got is not None:
                return True, got
        return super().nativeEvent(event_type, message)

    def _is_caption_point(self, pos):
        """머리줄의 빈 곳이면 Windows 제목 줄처럼 (끌어서 옮기기)."""
        w = getattr(self, '_header', None)
        return bool(w) and w.geometry().contains(pos) and not isinstance(self.childAt(pos), QPushButton)

    def _build(self):
        import db
        import intake_items
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)
        v.addWidget(self._make_header())
        body = QHBoxLayout()
        body.setSpacing(0)
        v.addLayout(body, 1)
        self.panes = sorted((_ErrorPane(e) if e.error else IntakePane(e, self._memo.window_id) for e in self.entries), key=lambda p: p.order())
        self.many = len(self.panes) > 1 or bool(self.left)

        self.side = QWidget()
        self.side.setObjectName('Side')
        self.side.setAttribute(Qt.WA_StyledBackground)
        sv = QVBoxLayout(self.side)
        sv.setContentsMargins(0, 0, 1, px(14))
        sv.setSpacing(0)
        top = QWidget()
        top.setObjectName('Count')
        top.setAttribute(Qt.WA_StyledBackground)
        th = QHBoxLayout(top)
        th.setContentsMargins(px(20), px(16), px(12), px(13))
        self.lbl_count = _label('', 12, 'TEXT', QFont.Bold, wrap=False)
        th.addWidget(self.lbl_count)
        sv.addWidget(top)
        self.queue = _Queue()
        sv.addWidget(self.queue, 1)
        if self.left:
            lb = self.lbl_left = _label(f'그대로 두는 파일 {len(self.left)}개', 10.5, 'MUTED', wrap=False)
            lb.setContentsMargins(px(20), 0, 0, 0)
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
        row.setContentsMargins(px(20), px(12), px(20), px(12))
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
        self.lbl_wait = _label('', 11, 'ASK', QFont.DemiBold, wrap=False)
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
        paint(self.note, lambda: f"background: {P.TEXT}; color: {P.PAPER}; border-radius: {px(4)}px; padding: {px(9)}px {px(16)}px;")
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
        h = max(px(420), min(need + self._header.sizeHint().height() + self.foot.sizeHint().height() + px(4), int(a.height() * .88), a.height() - bar))
        c = self._memo.frameGeometry().center()
        x, y, w, h = fit_to_screen(c.x() - w // 2, c.y() - h // 2, w, h)
        self.setGeometry(x, max(y, a.top() + bar), w, h)     # 이 자리는 제목 줄을 뺀 안쪽이라, 제목 줄만큼 내려야 잡고 옮길 수 있다

    def _bar(self):
        """Windows 제목 줄의 높이 (띄우기 전에는 어림값). 머리줄이 대신하면 0."""
        if CAPTION_HIDDEN:
            return 0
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
        e, moved, ids, more = p.entry, None, [], []
        try:
            more = doc_folder.late(e.all_files, self._root, e.prefix)      # 창을 연 뒤에 더 내려받은 붙임도 함께
            moved = doc_folder.finish(e.all_files + more, self._root, e.prefix, need=add) if self._root else None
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
        self.late += len(more)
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
        got += [f'공문 {self.filed}건은 파일만 정리했어요'] if self.filed else []
        return ', '.join(got) + (f'\n늦게 받은 붙임 {self.late}개는 읽지 않고 옮기기만 했어요' if self.late else '')

    def _done_page(self):
        w = QWidget()
        v = _paper(QVBoxLayout(w))
        v.setSpacing(px(8))
        v.addStretch()
        for t, size, color, weight in (('모두 끝났어요', 19, 'TEXT', QFont.Bold), (self._summary(), 12, 'MUTED', QFont.Normal)):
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
