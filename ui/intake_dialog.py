"""ui/intake_dialog.py — 「공문 정리」 창: 낼 것마다 근거가 된 원문 조각을 보여 주고 업무와 공문 초안으로 넣는다.

왼쪽은 앱이 찾은 것, 오른쪽은 그 근거(원문 조각). 본문은 [공문 전체 보기]를 눌러야 나온다.
고를 것이 남아 있으면 넣는 단추가 눌리지 않는다. 본문과 붙임의 글은 저장하지 않는다.
"""
import html
import json
import os
import re
from datetime import date

from PyQt5.QtCore import QDate, QLocale, Qt, QTime, QUrl
from PyQt5.QtGui import QDesktopServices, QFont, QFontMetrics
from PyQt5.QtWidgets import (QApplication, QCheckBox, QDateEdit, QDialog, QFrame, QHBoxLayout, QLabel, QLineEdit,
                             QPlainTextEdit, QPushButton, QScrollArea, QSizePolicy, QTextBrowser, QTimeEdit, QVBoxLayout, QWidget)

from .calendar_view import P, _DARK, _ghost_button, _plain_tip, _primary_button, _ui_font
from .common import fit_to_screen, icon_png, px

if _DARK:
    BADGE = {'sure': ('#1F3A2B', '#8FD6AE'), 'ask': ('#4A3414', '#F3C480'), 'sender': ('#21385C', '#A9C6F5')}
    ASK_BOX, ASK_LINE, CHIP, CHIP_FG = '#2A2418', '#8A6528', '#21385C', '#A9C6F5'
else:
    BADGE = {'sure': ('#E2F3E8', '#23744A'), 'ask': ('#FDEBCF', '#8A4A08'), 'sender': ('#E7EDFB', '#3956A5')}
    ASK_BOX, ASK_LINE, CHIP, CHIP_FG = '#FFF9EF', '#E8A64A', '#E7EDFB', '#3956A5'
BADGE_TEXT = {'sure': '확실해요', 'ask': '확인해 주세요', 'sender': '보낸 곳이에요'}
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


class _Badge(QLabel):
    def __init__(self, kind=None):
        super().__init__()
        self.setFont(_ui_font(8.5, QFont.DemiBold))
        self.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)
        self.set(kind)

    def set(self, kind, text=''):
        self.kind = kind
        self.setVisible(bool(kind))
        if kind:
            bg, fg = BADGE[kind]
            self.setText(text or BADGE_TEXT[kind])
            self.setStyleSheet(f"color: {fg}; background: {bg}; border-radius: {px(8)}px; padding: {px(2)}px {px(9)}px;")


class _Card(QFrame):
    def __init__(self, title='', ask=False):
        super().__init__()
        self.setObjectName('Card')
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(px(15), px(10), px(15), px(12))
        self.v.setSpacing(px(5))
        self.setStyleSheet(f"QFrame#Card {{ background: {ASK_BOX if ask else P.BG}; border: 1px solid {ASK_LINE if ask else P.LINE};"
                           f" border-radius: {px(10)}px; }}")
        if title:
            self.head = _label(title, 9, P.MUTED, QFont.DemiBold)
            self.v.addWidget(self.head)

    def note(self, text):
        lb = _label(text)
        self.v.addWidget(lb)
        return lb


def _edit(text, size=10.5, weight=QFont.DemiBold):
    e = QLineEdit(text)
    e.setFont(_ui_font(size, weight))
    e.setCursorPosition(0)
    e.setToolTip(_plain_tip(text))
    e.textChanged.connect(lambda t: e.setToolTip(_plain_tip(t)))
    e.setStyleSheet(f"QLineEdit {{ background: transparent; border: none; border-bottom: 1px solid transparent; padding: {px(2)}px 0;"
                    f" color: {P.TEXT}; }} QLineEdit:hover, QLineEdit:focus {{ border-bottom: 1px solid {P.FAINT}; }}")
    return e


class _NameEdit(QPlainTextEdit):
    """업무 이름 — 길면 여러 줄로 보여 끝이 잘리지 않는다 (Enter로 줄을 나누지는 않음)."""

    def __init__(self, text):
        super().__init__(text)
        self.setFont(_ui_font(10.5, QFont.DemiBold))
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


def _link(text):
    b = QPushButton(text)
    b.setAutoDefault(False)
    b.setCursor(Qt.PointingHandCursor)
    b.setFont(_ui_font(9))
    b.setStyleSheet(f"QPushButton {{ border: none; background: transparent; color: {CHIP_FG}; padding: 0; text-align: left; }}"
                    "QPushButton:hover { text-decoration: underline; }")
    return b


def _marked(text, marks):
    """글자를 HTML로. marks에 있는 글자는 노랗게."""
    spans = sorted({(text.find(m), text.find(m) + len(m)) for m in marks if m and m in text})
    out, at = [], 0
    for a, b in spans:
        if a < at:
            continue
        out += [html.escape(text[at:a]), f'<span style="background-color:#FFE58A;">{html.escape(text[a:b])}</span>']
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
            b = _link('원본 열기')
            b.setStyleSheet(b.styleSheet().replace(CHIP_FG, '#3956A5'))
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


def _pair(left, ev):
    """왼쪽 값 : 오른쪽 원문 조각 = 5 : 6."""
    w = QWidget()
    h = QHBoxLayout(w)
    h.setContentsMargins(0, px(7), 0, px(7))
    h.setSpacing(px(16))
    h.addWidget(left, 5, Qt.AlignVCenter)
    if ev:
        h.addWidget(Snippet(ev), 6, Qt.AlignVCenter)
    else:
        h.addStretch(6)
    return w


class ItemRow(QWidget):
    """낼 것 하나: 체크 · 이름 · 날짜 · 상태 · [공문 1건] · 원문 조각."""

    def __init__(self, item, changed, editing=False):
        super().__init__()
        self.item, self._changed = item, changed
        self.touched = False                             # 날짜를 직접 고쳤는지
        left = QWidget()
        g = QHBoxLayout(left)
        g.setContentsMargins(0, 0, 0, 0)
        g.setSpacing(px(9))
        self.cb = QCheckBox()
        self.cb.setChecked(item.checked)
        self.cb.setCursor(Qt.PointingHandCursor)
        g.addWidget(self.cb, 0, Qt.AlignTop)
        v = QVBoxLayout()
        v.setSpacing(px(3))
        g.addLayout(v, 1)
        self.name = _NameEdit(item.name)
        v.addWidget(self.name)
        line = QHBoxLayout()
        line.setSpacing(px(8))
        self.lbl = _label('', 14, P.TEXT, QFont.Bold, wrap=False)
        line.addWidget(self.lbl)
        self.left = _label('', 9.5, wrap=False)
        line.addWidget(self.left)
        self.btn_date = _link('날짜 바꾸기')
        self.btn_date.clicked.connect(self._toggle_editor)
        line.addWidget(self.btn_date)
        line.addStretch()
        v.addLayout(line)
        self.why = _label('', 9)
        v.addWidget(self.why)
        self.box = None
        self._v = v
        chips = QHBoxLayout()
        chips.setSpacing(px(8))
        self.badge = _Badge()
        chips.addWidget(self.badge)
        self.chip = QPushButton()
        self.chip.setCheckable(True)
        self.chip.setChecked(item.doc)
        self.chip.setAutoDefault(False)
        self.chip.setCursor(Qt.PointingHandCursor)
        self.chip.setFont(_ui_font(8.5, QFont.DemiBold))
        self.chip.setToolTip('누르면 회신 공문 초안을 만들지 바꿔요')
        self.chip.setStyleSheet(
            f"QPushButton {{ border: 1px solid {P.LINE}; border-radius: {px(6)}px; padding: {px(2)}px {px(9)}px; background: transparent; color: {P.MUTED}; }}"
            f"QPushButton:checked {{ background: {CHIP}; color: {CHIP_FG}; border-color: {CHIP}; }}")
        chips.addWidget(self.chip)
        chips.addStretch()
        v.addLayout(chips)
        o = QVBoxLayout(self)
        o.setContentsMargins(0, 0, 0, 0)
        o.addWidget(_pair(left, item.ev))
        self.cb.toggled.connect(self._refresh)
        self.chip.toggled.connect(self._refresh)
        self.name.textChanged.connect(lambda *_: self._changed())
        if editing or (item.pick and not item.when):
            self._toggle_editor()
        self._refresh(quiet=True)

    def _toggle_editor(self):
        if self.box is None:
            self._make_editor()
        else:
            self.box.setVisible(self.box.isHidden())

    def _make_editor(self):
        self.box = QWidget()
        h = QHBoxLayout(self.box)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(px(6))
        when = self.item.when
        d = QDate.fromString(when[:10], 'yyyy-MM-dd') if when else QDate.currentDate()
        self.ed_date = QDateEdit(d)
        self.ed_date.setCalendarPopup(True)
        from .widgets import CustomCalendarWidget
        self.ed_date.setCalendarWidget(CustomCalendarWidget())
        self.ed_date.setLocale(QLocale(QLocale.Korean, QLocale.SouthKorea))
        self.ed_date.setDisplayFormat('yyyy. M. d. (ddd)')
        self.cb_time = QCheckBox('시각')
        self.cb_time.setChecked(len(when) > 10)
        self.ed_time = QTimeEdit(QTime.fromString(when[11:16], 'HH:mm') if len(when) > 10 else QTime(17, 0))
        self.ed_time.setDisplayFormat('HH:mm')
        self.ed_time.setEnabled(self.cb_time.isChecked())
        qss = f"border: 1px solid {P.LINE}; border-radius: {px(6)}px; padding: {px(3)}px {px(6)}px; background: {P.BG}; color: {P.TEXT};"
        self.ed_date.setStyleSheet(f"QDateEdit {{ {qss} }} QDateEdit::drop-down {{ border: none; width: {px(18)}px; }}"
                                   f"QDateEdit::down-arrow {{ image: url({icon_png('ph.caret-down', P.MUTED, 14)}); width: {px(11)}px; height: {px(11)}px; }}")
        self.ed_time.setStyleSheet(f"QTimeEdit {{ {qss} }} QTimeEdit::up-button, QTimeEdit::down-button {{ width: 0; }}"
                                   f"QTimeEdit:disabled {{ color: {P.FAINT}; }}")
        for w in (self.ed_date, self.cb_time, self.ed_time):
            w.setFont(_ui_font(9.5))
            h.addWidget(w)
        self.ed_date.setMinimumWidth(QFontMetrics(self.ed_date.font()).horizontalAdvance('2026. 12. 30. (수)') + px(38))
        self.btn_none = _link('기한 없음')
        h.addWidget(self.btn_none)
        h.addStretch()
        self._v.insertWidget(2, self.box)
        self.ed_date.dateChanged.connect(self._picked)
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
        self.left.setText(left_text(it.when) if it.when else '')
        self.left.setVisible(bool(it.when))
        self.why.setText('' if self.touched else it.why)
        self.why.setVisible(bool(self.why.text()))
        on = self.cb.isChecked()
        if it.event:
            self.badge.set(None)
        elif self.touched:
            self.badge.set('sure', '직접 정했어요')
        else:
            self.badge.set('sure' if it.sure or (it.pick and on) else 'ask')
        self.chip.setText('공문 1건' if self.chip.isChecked() else '공문 없음')
        self.chip.setVisible(on)
        if not quiet:
            self._changed()

    def ready(self):
        return self.cb.isChecked() and bool(self.name.text().strip()) and not (self.item.pick and not self.item.when and not self.touched)


class IntakeDialog(QDialog):
    def __init__(self, result, path, files, memo, plan=None):
        super().__init__(memo, Qt.Dialog | Qt.WindowCloseButtonHint)
        self.setAttribute(Qt.WA_DeleteOnClose)
        self.setWindowModality(Qt.WindowModal)
        self.setWindowTitle('공문 정리')
        if plan is None:
            import doc_intake
            import intake_items
            plan = intake_items.build(doc_intake.read_official(path), result, path)
        self._r, self._path, self._files, self._memo, self._plan = result, path, files, memo, plan
        self._dest_known = not (plan.dest_state == 'ask' and result.dest_options and any(i.when for i in plan.items))
        self.rows = []
        self.setStyleSheet(
            f"QDialog {{ background: {P.SURFACE}; }} QLabel, QCheckBox {{ background: transparent; color: {P.TEXT}; }}"
            f"QScrollArea, QWidget#Inner {{ background: transparent; border: none; }}"
            f"QScrollBar:vertical {{ width: {px(7)}px; background: transparent; margin: 0; }}"
            f"QScrollBar::handle:vertical {{ background: {P.FAINT}; border-radius: {px(3)}px; min-height: {px(30)}px; }}"
            f"QScrollBar::add-line, QScrollBar::sub-line, QScrollBar::add-page, QScrollBar::sub-page {{ height: 0; background: none; }}")
        self._build()
        self._sync()
        scr = (memo.screen() if hasattr(memo, 'screen') else None) or QApplication.primaryScreen()
        a = scr.availableGeometry()
        w = min(px(900), int(a.width() * .92))
        self.resize(w, 100)
        self._inner.layout().activate()
        need = self._inner.heightForWidth(w - px(40)) if self._inner.hasHeightForWidth() else self._inner.sizeHint().height()
        h = max(px(420), min(need + px(86), int(a.height() * .88)))
        self.resize(w, h)
        c = memo.frameGeometry().center()
        x, y, w, h = fit_to_screen(c.x() - w // 2, c.y() - h // 2, w, h)
        self.move(x, y)

    # ── 화면 ─────────────────────────────────────────────────
    def _build(self):
        r, p = self._r, self._plan
        root = QVBoxLayout(self)
        root.setContentsMargins(px(16), px(14), px(16), px(14))
        root.setSpacing(px(12))
        self._scroll = scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        inner = self._inner = QWidget()
        inner.setObjectName('Inner')
        lv = QVBoxLayout(inner)
        lv.setContentsMargins(0, 0, px(6), 0)
        lv.setSpacing(px(10))
        scroll.setWidget(inner)
        root.addWidget(scroll, 1)

        import db
        dup = db.tasks_with_related_no(r.doc_no)
        self.dup = bool(dup)
        if dup:
            c = _Card('이미 넣은 공문이에요', ask=True)
            c.note(f'관련번호가 같은 업무가 있어요: {dup[0]}' + (f' 외 {len(dup) - 1}개' if len(dup) > 1 else ''))
            lv.addWidget(c)
        if r.draft:
            c = _Card('받은 공문이 아닌 것 같아요', ask=True)
            c.note('시행일이 비어 있어서, 우리 학교에서 쓴 기안으로 보여요. 업무로 넣는 것은 그대로 할 수 있어요.')
            lv.addWidget(c)

        c = _Card('받은 공문')
        c.v.addWidget(_label(r.title, 12.5, P.TEXT, QFont.Bold))
        lv.addWidget(c)

        self.card_items = c = _Card('낼 것')
        self.lbl_ask = c.note(p.ask)
        self.lbl_ask.setVisible(bool(p.ask))
        if p.ask:
            c.setStyleSheet(c.styleSheet().replace(P.BG, ASK_BOX, 1).replace(P.LINE, ASK_LINE, 1))
        self._items_box = QVBoxLayout()
        self._items_box.setSpacing(0)
        c.v.addLayout(self._items_box)
        for it in p.items:
            if not it.event:
                self._add_row(it)
        self.btn_more = _link('+ 날짜 직접 추가')
        self.btn_more.clicked.connect(self._add_own)
        c.v.addWidget(self.btn_more, 0, Qt.AlignLeft)
        lv.addWidget(c)

        events = [it for it in p.items if it.event]
        if events or p.notes:
            c = _Card('참고  (체크하면 업무로도 넣어요)' if events else '참고  (날짜가 없어서 업무로 넣지 않아요)')
            for it in events:
                self._add_row(it, c.v)
            for text, ev in p.notes[:8]:
                c.v.addWidget(self._note_row(text, ev))
            lv.addWidget(c)

        c = _Card()
        left = QWidget()
        v = QVBoxLayout(left)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(px(3))
        v.addLayout(self._caption('관련번호', _Badge('sure' if p.no_sure else 'ask')))
        self.ed_no = _edit(r.doc_no)
        self.ed_no.setPlaceholderText('없으면 비워 두세요')
        v.addWidget(self.ed_no)
        v.addWidget(_label(p.no_why, 9))
        c.v.addWidget(_pair(left, p.no_ev))
        left = QWidget()
        v = QVBoxLayout(left)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(px(3))
        needs = any(i.when or i.pick for i in p.items if not i.event)
        self.badge_dest = _Badge(p.dest_state if needs or p.dest_state != 'ask' else None)
        v.addLayout(self._caption('제출할 곳' if needs else '공문을 보낸 곳', self.badge_dest))
        self.ed_dest = _edit(r.dest)
        self.ed_dest.setPlaceholderText('없으면 비워 두세요')
        self.ed_dest.textEdited.connect(lambda *_: self._set_dest(None))
        v.addWidget(self.ed_dest)
        if needs:
            v.addWidget(_label(p.dest_why, 9))
        for name in r.dest_options:
            b = _ghost_button(name)
            b.setAutoDefault(False)
            b.clicked.connect(lambda _, n=name: self._set_dest(n))
            v.addWidget(b, 0, Qt.AlignLeft)
        c.v.addWidget(_pair(left, p.dest_ev))
        lv.addWidget(c)

        if self._files or r.attach_names:
            c = _Card('붙임', ask=not r.attach_ok)
            for f in self._files[:12]:
                why = next((w for n, w in p.unread if n == os.path.basename(f)), '')
                lb = _label('·  ' + os.path.basename(f) + (f'   (읽지 못했어요: {why})' if why else ''), 9.5, P.TEXT)
                c.v.addWidget(lb)
            if len(self._files) > 12:
                c.note(f'외 {len(self._files) - 12}개')
            if not r.attach_ok:
                c.note(r.attach_note)
            if p.unread:
                c.note('읽지 못한 붙임에 기한이 더 있을 수 있어요. 열어서 봐 주세요.')
            lv.addWidget(c)
        lv.addWidget(_label(('본문의 끝을 찾지 못해 확실한 곳까지만 읽었어요.  ' if not r.end_found else '')
                            + '이 PC 안에서만 읽어요. 결재자 이름 · 전화 · 주소는 버렸고, 본문과 붙임의 글은 저장하지 않아요.', 9, P.MUTED))
        lv.addStretch()

        row = QHBoxLayout()
        row.setSpacing(px(8))
        b = _ghost_button('공문 전체 보기')
        b.setAutoDefault(False)
        b.clicked.connect(self._show_body)
        row.addWidget(b)
        self.lbl_wait = _label('', 9.5, BADGE['ask'][1], QFont.DemiBold, wrap=False)
        row.addStretch()
        row.addWidget(self.lbl_wait)
        b = _ghost_button('취소')
        b.setAutoDefault(False)
        b.clicked.connect(self.reject)
        row.addWidget(b)
        self.btn_add = _primary_button('업무 넣기')
        self.btn_add.setStyleSheet(self.btn_add.styleSheet() + f"QPushButton:disabled {{ background: {P.CHIP_HOVER}; color: {P.MUTED}; }}")
        self.btn_add.setAutoDefault(False)               # Enter를 잘못 눌러 넣지 않게
        self.btn_add.clicked.connect(self._on_add)
        row.addWidget(self.btn_add)
        root.addLayout(row)

    @staticmethod
    def _caption(text, badge):
        h = QHBoxLayout()
        h.setSpacing(px(8))
        h.addWidget(_label(text, 9, P.MUTED, QFont.DemiBold, wrap=False))
        h.addWidget(badge)
        h.addStretch()
        return h

    def _add_row(self, item, box=None, editing=False):
        box = box or self._items_box
        if box.count() and box is self._items_box:
            line = QFrame()
            line.setFixedHeight(1)
            line.setStyleSheet(f'background: {P.LINE};')
            box.addWidget(line)
        row = ItemRow(item, self._sync, editing)
        self.rows.append(row)
        box.addWidget(row)
        return row

    def _add_own(self):
        from intake_items import Item
        main = next((r for r in self.rows if r.item.main), self.rows[0])
        row = self._add_row(Item(main.name.text().strip(), date.today().isoformat(), pick=False, doc=True), editing=True)
        row.set_when(row.item.when)
        QApplication.processEvents()
        self._scroll.ensureWidgetVisible(row)

    def _note_row(self, text, ev):
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(0, 0, 0, 0)
        h = QHBoxLayout()
        h.addWidget(_label(text, 9.5, P.TEXT), 1)
        v.addLayout(h)
        if ev:
            b = _link('원문 보기')
            h.addWidget(b, 0, Qt.AlignTop)
            snip = Snippet(ev)
            snip.hide()
            v.addWidget(snip)
            b.clicked.connect(lambda: snip.setVisible(snip.isHidden()))
        return w

    # ── 고르기 ───────────────────────────────────────────────
    def _set_dest(self, name):
        if name is not None:
            self.ed_dest.setText(name)
        self._dest_known = True
        self.badge_dest.set('sure', '직접 정했어요')
        self._sync()

    def chosen(self):
        """넣을 것들 [ItemRow]."""
        return [r for r in self.rows if r.ready()]

    def _sync(self, *_):
        if not hasattr(self, 'btn_add'):
            return
        got = self.chosen()
        picks = [r for r in self.rows if r.item.pick]
        known = not picks or any(r.item.pick or r.touched for r in got if not r.item.event)
        half = any(r.cb.isChecked() and not r.ready() for r in self.rows)      # 체크했는데 날짜나 이름이 비어 있음
        ready = known and not half and self._dest_known
        n, k = len(got), sum(r.chip.isChecked() for r in got)
        self.card_items.head.setText(f'낼 것 {sum(not r.item.event and bool(r.item.when) for r in got)}번' if any(r.item.when for r in got) else '낼 것')
        self.btn_add.setEnabled(bool(ready and n))
        self.btn_add.setText((f'업무 {n}개' + (f' · 공문 {k}건' if k else '') + ' 넣기') if n else '업무 넣기')
        self.lbl_wait.setText('' if ready else '낼 날짜를 골라 주세요' if not known or half else '제출할 곳을 골라 주세요')

    # ── 끝내기 ───────────────────────────────────────────────
    def _show_body(self):
        d = QDialog(self, Qt.Dialog | Qt.WindowCloseButtonHint)
        d.setAttribute(Qt.WA_DeleteOnClose)
        d.setWindowTitle('공문 전체 보기')
        d.setStyleSheet(f'QDialog {{ background: {P.SURFACE}; }}')
        v = QVBoxLayout(d)
        v.setContentsMargins(px(14), px(14), px(14), px(14))
        view = QTextBrowser()
        view.setOpenLinks(False)
        view.setFont(_ui_font(10.5))
        view.setStyleSheet(f"QTextBrowser {{ background: {P.BG}; color: {P.TEXT}; border: 1px solid {P.LINE}; border-radius: {px(10)}px; padding: {px(10)}px; }}")
        text = '\n'.join(re.sub(r'\s*\t[\s\t]*', '   ·   ', l.strip('\t')).rstrip() for l in self._r.body.split('\n'))
        view.setPlainText(self._r.title + '\n\n' + text)
        v.addWidget(view)
        b = _ghost_button('본문 복사')
        b.setAutoDefault(False)
        b.clicked.connect(lambda: (QApplication.clipboard().setText(re.sub(r'\t+', '  ', self._r.body)), b.setText('✓ 복사됨')))
        v.addWidget(b, 0, Qt.AlignLeft)
        d.resize(int(self.width() * .7), int(self.height() * .85))
        d.show()
        self._body_view = view

    def _on_add(self):
        if not self.btn_add.isEnabled():
            return
        import db
        import intake_items
        no, dest = self.ed_no.text().strip(), self.ed_dest.text().strip()
        ids = []
        for i, row in enumerate(self.chosen()):
            it = row.item
            it.name, it.doc = row.name.text().strip(), row.chip.isChecked()
            note = []
            if dest and it.when and not it.event:
                note.append(f'제출할 곳: {dest}')
            if self._r.method and i == 0:
                note.append(f'제출방법: {self._r.method}')
            tid = db.add_task(self._memo.window_id, it.name, it.when, recurrence=it.recurrence if it.when else '',
                              notes='\n'.join(note), related_no=no)
            files = [self._path] + (self._files if i == 0 else [it.ev.path] if it.ev and it.ev.path not in ('', self._path) else [])
            db.set_task_attachments(tid, json.dumps(files, ensure_ascii=False))
            draft = intake_items.draft_for(it, self._plan, no)
            if draft:
                db.set_task_draft(tid, draft)
            ids.append(tid)
        self._memo._refresh_tasks()
        for tid in ids:
            self._memo._highlight_task(tid)
        self.accept()
