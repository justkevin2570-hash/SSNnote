"""ui/intake_dialog.py — 「공문 정리」 창: 읽은 내용을 확인하고 업무로 넣는다.

왼쪽: 제목 · 관련번호 · 제출기한 · 제출할 곳 · 할 일 · 붙임,  오른쪽: 본문 (어디를 보고 정했는지 색으로).
애매한 것이 남아 있으면 [업무 넣기]가 눌리지 않는다. 본문은 저장하지 않는다.
"""
import html
import json
import os
import re
from datetime import date

from PyQt5.QtCore import QDate, QLocale, Qt, QTime
from PyQt5.QtGui import QFont, QFontMetrics
from PyQt5.QtWidgets import (QApplication, QButtonGroup, QCheckBox, QDateEdit, QDialog, QFrame, QGridLayout, QHBoxLayout,
                             QLabel, QLineEdit, QPushButton, QRadioButton, QScrollArea, QTextBrowser, QTimeEdit,
                             QVBoxLayout, QWidget)

from .calendar_view import P, _DARK, _ghost_button, _plain_tip, _primary_button, _ui_font
from .common import fit_to_screen, icon_png, px

if _DARK:
    OK_BG, OK_FG, ASK_BG, ASK_FG, ASK_BOX, ASK_LINE = '#1F3A2B', '#8FD6AE', '#4A3414', '#F3C480', '#2A2418', '#8A6528'
    HL_DUE, HL_DEST, HL_TASK = '#5A4A14', '#1F4560', '#22472C'
else:
    OK_BG, OK_FG, ASK_BG, ASK_FG, ASK_BOX, ASK_LINE = '#E2F3E8', '#23744A', '#FDEBCF', '#8A4A08', '#FFF9EF', '#E8A64A'
    HL_DUE, HL_DEST, HL_TASK = '#FFE58A', '#CDE9FB', '#D5F0D6'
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


class _Card(QFrame):
    """이름 · 상태표(확실해요 / 확인해 주세요) · 내용."""

    def __init__(self, title):
        super().__init__()
        self.setObjectName('Card')
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(px(14), px(10), px(14), px(12))
        self.v.setSpacing(px(4))
        top = QHBoxLayout()
        self.name = QLabel(title)
        self.name.setFont(_ui_font(9, QFont.DemiBold))
        self.name.setStyleSheet(f'color: {P.MUTED};')
        top.addWidget(self.name, 1)
        self.state = QLabel()
        self.state.setFont(_ui_font(8.5, QFont.DemiBold))
        self.state.hide()
        top.addWidget(self.state)
        self.v.addLayout(top)
        self.set_state(None)

    def set_state(self, ok):
        ask = ok is False
        self.setStyleSheet(f"QFrame#Card {{ background: {ASK_BOX if ask else P.BG}; border: 1px solid {ASK_LINE if ask else P.LINE};"
                           f" border-radius: {px(10)}px; }}")
        self.state.setVisible(ok is not None)
        if ok is not None:
            self.state.setText('확실해요' if ok else '확인해 주세요')
            self.state.setStyleSheet(f"color: {OK_FG if ok else ASK_FG}; background: {OK_BG if ok else ASK_BG};"
                                     f" border-radius: {px(8)}px; padding: {px(2)}px {px(9)}px;")

    def note(self, text=''):
        lb = QLabel(text)
        lb.setTextFormat(Qt.PlainText)
        lb.setWordWrap(True)
        lb.setFont(_ui_font(9))
        lb.setStyleSheet(f'color: {P.TEXT2};')
        self.v.addWidget(lb)
        return lb


def _edit(text, size=10.5, weight=QFont.DemiBold):
    e = QLineEdit(text)
    e.setFont(_ui_font(size, weight))
    e.setCursorPosition(0)
    e.setToolTip(_plain_tip(text))
    e.setStyleSheet(f"QLineEdit {{ background: transparent; border: none; border-bottom: 1px solid transparent; padding: {px(2)}px 0;"
                    f" color: {P.TEXT}; }} QLineEdit:hover, QLineEdit:focus {{ border-bottom: 1px solid {P.FAINT}; }}")
    return e


class IntakeDialog(QDialog):
    def __init__(self, result, path, files, memo):
        super().__init__(memo, Qt.Dialog | Qt.WindowCloseButtonHint)
        self.setAttribute(Qt.WA_DeleteOnClose)
        self.setWindowModality(Qt.WindowModal)
        self.setWindowTitle('공문 정리')
        self._r, self._path, self._files, self._memo = result, path, files, memo
        self._due = result.deadline.when if (result.deadline and result.sure) else ''
        self._due_known = result.sure                    # 제출기한이 정해졌는지 (없음도 정해진 것)
        self._dest_known = not (result.dest_options and (result.deadline or not result.sure))
        self._rows = []
        self.setStyleSheet(
            f"QDialog {{ background: {P.SURFACE}; }} QLabel, QRadioButton, QCheckBox {{ background: transparent; color: {P.TEXT}; }}"
            f"QScrollArea, QWidget#Left {{ background: transparent; border: none; }}"
            f"QScrollBar:vertical {{ width: {px(7)}px; background: transparent; margin: 0; }}"
            f"QScrollBar::handle:vertical {{ background: {P.FAINT}; border-radius: {px(3)}px; min-height: {px(30)}px; }}"
            f"QScrollBar::add-line, QScrollBar::sub-line, QScrollBar::add-page, QScrollBar::sub-page {{ height: 0; background: none; }}")
        self._build()
        self._sync()
        scr = (memo.screen() if hasattr(memo, 'screen') else None) or QApplication.primaryScreen()
        a = scr.availableGeometry()
        w, h = min(px(980), int(a.width() * .92)), min(px(690), int(a.height() * .88))
        self.resize(w, h)
        c = memo.frameGeometry().center()
        x, y, w, h = fit_to_screen(c.x() - w // 2, c.y() - h // 2, w, h)
        self.move(x, y)

    # ── 화면 ─────────────────────────────────────────────────
    def _build(self):
        r = self._r
        root = QVBoxLayout(self)
        root.setContentsMargins(px(16), px(14), px(16), px(14))
        root.setSpacing(px(12))
        cols = QHBoxLayout()
        cols.setSpacing(px(14))
        root.addLayout(cols, 1)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        left = QWidget()
        left.setObjectName('Left')
        lv = QVBoxLayout(left)
        lv.setContentsMargins(0, 0, px(6), 0)
        lv.setSpacing(px(9))
        scroll.setWidget(left)
        cols.addWidget(scroll, 11)

        import db
        dup = db.tasks_with_related_no(r.doc_no)
        if dup:
            c = _Card('이미 넣은 공문이에요')
            c.set_state(False)
            c.note(f'관련번호가 같은 업무가 있어요: {dup[0]}' + (f' 외 {len(dup) - 1}개' if len(dup) > 1 else ''))
            lv.addWidget(c)
        self.dup = bool(dup)

        if r.draft:
            c = _Card('받은 공문이 아닌 것 같아요')
            c.note('시행일이 비어 있어서, 우리 학교에서 쓴 기안으로 보여요. 업무로 넣는 것은 그대로 할 수 있어요.')
            lv.addWidget(c)

        c = _Card('공문 제목')
        self.ed_title = _edit(r.title)
        c.v.addWidget(self.ed_title)
        lv.addWidget(c)

        c = self.card_no = _Card('관련번호 (회신할 때 쓰는 번호)')
        self.ed_no = _edit(r.doc_no)
        self.ed_no.setPlaceholderText('찾지 못했어요. 필요하면 적어 주세요')
        c.v.addWidget(self.ed_no)
        c.set_state(bool(r.doc_no))
        lv.addWidget(c)

        lv.addWidget(self._due_card())
        lv.addWidget(self._dest_card())
        lv.addWidget(self._task_card())
        if self._files or r.attach_names:
            lv.addWidget(self._attach_card())
        lv.addStretch()

        side = QVBoxLayout()
        side.setSpacing(px(6))
        cap = QLabel('본문  ·  어디를 보고 정했는지 색으로 표시했어요')
        cap.setFont(_ui_font(9, QFont.DemiBold))
        cap.setStyleSheet(f'color: {P.MUTED};')
        side.addWidget(cap)
        self.view = QTextBrowser()
        self.view.setOpenLinks(False)
        self.view.setFont(_ui_font(10.5))
        self.view.setStyleSheet(f"QTextBrowser {{ background: {P.BG}; color: {P.TEXT}; border: 1px solid {P.LINE};"
                                f" border-radius: {px(10)}px; padding: {px(10)}px; }}")
        side.addWidget(self.view, 1)
        safe = QLabel(('본문의 끝을 찾지 못해 확실한 곳까지만 읽었어요.\n' if not r.end_found else '')
                      + '결재자 이름 · 전화 · 주소는 읽자마자 버렸고, 본문은 저장하지 않아요.')
        safe.setWordWrap(True)
        safe.setFont(_ui_font(9))
        safe.setStyleSheet(f'color: {P.MUTED};')
        side.addWidget(safe)
        cols.addLayout(side, 9)

        row = QHBoxLayout()
        row.setSpacing(px(8))
        b = _ghost_button('본문 복사')
        b.setAutoDefault(False)
        b.clicked.connect(self._copy_body)
        row.addWidget(b)
        self.lbl_wait = QLabel()
        self.lbl_wait.setFont(_ui_font(9.5, QFont.DemiBold))
        self.lbl_wait.setStyleSheet(f'color: {ASK_FG};')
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

    def _due_card(self):
        r = self._r
        c = self.card_due = _Card('제출기한')
        line = QHBoxLayout()
        self.lbl_due = QLabel()
        self.lbl_due.setFont(_ui_font(15, QFont.Bold))
        line.addWidget(self.lbl_due)
        self.lbl_left = QLabel()
        self.lbl_left.setFont(_ui_font(9.5))
        self.lbl_left.setStyleSheet(f'color: {P.TEXT2};')
        line.addWidget(self.lbl_left, 1)
        self.btn_change = _ghost_button('바꾸기')
        self.btn_change.setAutoDefault(False)
        self.btn_change.clicked.connect(lambda: self.pick.setVisible(not self.pick.isVisible()))
        line.addWidget(self.btn_change)
        c.v.addLayout(line)
        self.lbl_ask = c.note(r.ask)
        self.lbl_ask.setVisible(bool(r.ask))

        self.pick = QWidget()
        g = QGridLayout(self.pick)
        g.setContentsMargins(0, px(4), 0, 0)
        g.setHorizontalSpacing(px(8))
        g.setVerticalSpacing(px(5))
        g.setColumnStretch(1, 1)
        self.group = QButtonGroup(self)
        self._choices = {}

        def radio(text, tip=''):
            b = QRadioButton(text)
            b.setFont(_ui_font(10, QFont.DemiBold))
            b.setCursor(Qt.PointingHandCursor)
            self.group.addButton(b)
            return b
        n = 0
        for f in r.options:
            b = radio(fmt_when(f.when))
            self._choices[b] = f.when
            g.addWidget(b, n, 0)
            q = QLabel()
            q.setTextFormat(Qt.PlainText)
            q.setFont(_ui_font(9))
            q.setStyleSheet(f'color: {P.TEXT2};')
            q.setMinimumWidth(1)
            q.setText(QFontMetrics(q.font()).elidedText((f.warn + '  ·  ' if f.warn else '행사 날짜 같아요  ·  ' if f.event else '') + f.quote, Qt.ElideRight, px(300)))
            q.setToolTip(_plain_tip((f.warn + '\n' if f.warn else '') + f.quote))
            g.addWidget(q, n, 1)
            n += 1
        self.rb_own = radio('직접 고르기')
        g.addWidget(self.rb_own, n, 0)
        own = QHBoxLayout()
        own.setSpacing(px(6))
        self.ed_date = QDateEdit(QDate.currentDate())
        self.ed_date.setCalendarPopup(True)
        from .widgets import CustomCalendarWidget
        self.ed_date.setCalendarWidget(CustomCalendarWidget())
        self.ed_date.setLocale(QLocale(QLocale.Korean, QLocale.SouthKorea))
        self.ed_date.setDisplayFormat('yyyy. M. d. (ddd)')
        self.cb_time = QCheckBox('시각')
        self.ed_time = QTimeEdit(QTime(17, 0))
        self.ed_time.setDisplayFormat('HH:mm')
        self.ed_time.setEnabled(False)
        for w in (self.ed_date, self.cb_time, self.ed_time):
            w.setFont(_ui_font(10))
            own.addWidget(w)
        qss = (f"border: 1px solid {P.LINE}; border-radius: {px(6)}px; padding: {px(3)}px {px(7)}px; background: {P.BG}; color: {P.TEXT};")
        self.ed_date.setStyleSheet(f"QDateEdit {{ {qss} }} QDateEdit::drop-down {{ border: none; width: {px(20)}px; }}"
                                   f"QDateEdit::down-arrow {{ image: url({icon_png('ph.caret-down', P.MUTED, 14)}); width: {px(11)}px; height: {px(11)}px; }}")
        self.ed_time.setStyleSheet(f"QTimeEdit {{ {qss} }} QTimeEdit::up-button, QTimeEdit::down-button {{ width: 0; }}"
                                   f"QTimeEdit:disabled {{ color: {P.FAINT}; }}")
        self.ed_date.setMinimumWidth(QFontMetrics(self.ed_date.font()).horizontalAdvance('2026. 12. 30. (수)') + px(48))
        own.addStretch()
        g.addLayout(own, n, 1)
        self.rb_none = radio('기한 없음')
        g.addWidget(self.rb_none, n + 1, 0)
        c.v.addWidget(self.pick)
        if r.sure:
            for b, when in self._choices.items():
                b.setChecked(when == self._due)
            if not self._due:
                self.rb_none.setChecked(True)
        self.pick.setVisible(not r.sure)
        self.group.buttonClicked.connect(self._on_pick)
        self.ed_date.dateChanged.connect(self._own_changed)
        self.ed_time.timeChanged.connect(self._own_changed)
        self.cb_time.toggled.connect(lambda on: (self.ed_time.setEnabled(on), self._own_changed()))
        return c

    def _dest_card(self):
        r = self._r
        needs = bool(r.deadline) or not r.sure
        c = self.card_dest = _Card('제출할 곳' if needs else '공문을 보낸 곳')
        self.ed_dest = _edit(r.dest)
        self.ed_dest.setPlaceholderText('찾지 못했어요. 필요하면 적어 주세요')
        c.v.addWidget(self.ed_dest)
        c.note(r.dest_note)
        if r.dest_options:
            row = QHBoxLayout()
            for name in r.dest_options:
                b = _ghost_button(name)
                b.setAutoDefault(False)
                b.clicked.connect(lambda _, n=name: self._set_dest(n))
                row.addWidget(b)
            row.addStretch()
            c.v.addLayout(row)
        self.ed_dest.textEdited.connect(lambda *_: self._set_dest(None))
        c.set_state(r.dest_sure)
        return c

    def _task_card(self):
        c = _Card('할 일  (체크한 것만 업무창에 들어가요)')
        for i, t in enumerate(self._r.tasks):
            box = QWidget()
            h = QHBoxLayout(box)
            h.setContentsMargins(0, 0, 0, 0)
            h.setSpacing(px(8))
            cb = QCheckBox()
            cb.setChecked(t.checked)
            cb.setCursor(Qt.PointingHandCursor)
            cb.toggled.connect(self._sync)
            ed = _edit(t.name, 10.5, QFont.Medium)
            ed.textChanged.connect(self._sync)
            when = QLabel()
            when.setFont(_ui_font(9.5))
            when.setStyleSheet(f'color: {P.TEXT2};')
            h.addWidget(cb)
            h.addWidget(ed, 1)
            h.addWidget(when)
            c.v.addWidget(box)
            self._rows.append((box, cb, ed, when, t, i == 0))
        return c

    def _attach_card(self):
        r = self._r
        c = self.card_attach = _Card('붙임  (열어 보지 않고 업무에 연결만 해요)')
        for f in self._files[:12]:
            lb = QLabel()
            lb.setTextFormat(Qt.PlainText)
            lb.setFont(_ui_font(10))
            lb.setMinimumWidth(1)
            lb.setText(QFontMetrics(lb.font()).elidedText('·  ' + os.path.basename(f), Qt.ElideMiddle, px(470)))
            lb.setToolTip(_plain_tip(os.path.basename(f)))
            c.v.addWidget(lb)
        if len(self._files) > 12:
            c.note(f'외 {len(self._files) - 12}개')
        if r.attach_note:
            c.note(r.attach_note)
        if not r.attach_ok:
            c.set_state(False)
        return c

    # ── 고르기 ───────────────────────────────────────────────
    def _on_pick(self, b):
        self._due_known = True
        if b is self.rb_none:
            self._due = ''
        elif b is self.rb_own:
            self._due = self._own()
        else:
            self._due = self._choices[b]
        self._sync()

    def _own(self):
        s = self.ed_date.date().toString('yyyy-MM-dd')
        return s + (self.ed_time.time().toString(' HH:mm') if self.cb_time.isChecked() else '')

    def _own_changed(self, *_):
        self.rb_own.setChecked(True)
        self._on_pick(self.rb_own)

    def _set_dest(self, name):
        if name is not None:
            self.ed_dest.setText(name)
        self._dest_known = True
        self.card_dest.set_state(True)
        self._sync()

    def chosen(self):
        """넣을 업무들 [(이름, 기한, 첫 업무인지)]."""
        return [(ed.text().strip(), self._due if main else t.when, main)
                for box, cb, ed, _, t, main in self._rows if not box.isHidden() and cb.isChecked() and ed.text().strip()]

    def _sync(self, *_):
        known = self._due_known
        self.card_due.set_state(known)
        self.lbl_due.setText(fmt_when(self._due) if known else '골라 주세요')
        self.lbl_left.setText(left_text(self._due) if known and self._due else '')
        self.btn_change.setVisible(self._r.sure)
        for box, cb, ed, when, t, main in self._rows:
            when.setText((fmt_when(self._due) if known else '기한을 골라 주세요') if main else fmt_when(t.when))
            if not main:                                 # 제출기한으로 고른 날짜의 할 일은 첫 줄과 겹치므로 숨김
                box.setVisible(not (self._due and t.when[:10] == self._due[:10]))
        n = len(self.chosen())
        ready = known and self._dest_known
        self.btn_add.setEnabled(bool(ready and n))
        self.btn_add.setText(f'업무 {n}개 넣기' if n else '업무 넣기')
        self.lbl_wait.setText('' if ready else '제출기한을 골라 주세요' if not known else '제출할 곳을 골라 주세요')
        self._render_body()

    def _render_body(self):
        marks = {}
        r = self._r
        for t in r.tasks[1:]:
            if t.line >= 0:
                marks[t.line] = HL_TASK
        if r.dest_line >= 0:
            marks[r.dest_line] = HL_DEST
        for f in r.options:
            if self._due and f.when[:10] == self._due[:10]:
                marks[f.line] = HL_DUE
        key = (tuple(sorted(marks.items())))
        if key == getattr(self, '_body_key', None):
            return
        self._body_key = key
        out = []
        for i, l in enumerate(r.body.split('\n')):
            s = html.escape(re.sub(r'\s*\t[\s\t]*', '   ·   ', l.strip('\t')).rstrip())
            lead = len(s) - len(s.lstrip(' '))
            s = '&nbsp;' * lead + s.lstrip(' ').replace('  ', '&nbsp; ')
            if i in marks and s:
                s = '&nbsp;' * lead + f'<span style="background-color:{marks[i]};">{s[6 * lead:]}</span>'
            out.append(f'<p style="margin:0 0 {px(5)}px 0; line-height:145%;">{s or "&nbsp;"}</p>')
        self.view.setHtml(''.join(out))

    # ── 끝내기 ───────────────────────────────────────────────
    def _copy_body(self):
        QApplication.clipboard().setText(re.sub(r'\t+', '  ', self._r.body))

    def _on_add(self):
        if not self.btn_add.isEnabled():
            return
        import db
        no, dest = self.ed_no.text().strip(), self.ed_dest.text().strip()
        note = []
        if dest and self._due:
            note.append(f'제출할 곳: {dest}')
        if self._r.method:
            note.append(f'제출방법: {self._r.method}')
        ids = []
        for name, when, main in self.chosen():
            tid = db.add_task(self._memo.window_id, name, when, notes='\n'.join(note) if main else '', related_no=no)
            files = [self._path] + (self._files if main else [])
            db.set_task_attachments(tid, json.dumps(files, ensure_ascii=False))
            ids.append(tid)
        self._memo._refresh_tasks()
        for tid in ids:
            self._memo._highlight_task(tid)
        self.accept()
