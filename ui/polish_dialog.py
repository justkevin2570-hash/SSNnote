"""ui/polish_dialog.py — 공문 다듬기 창: 왼쪽 원래 글 · 오른쪽 다듬은 글(고칠 수 있음).

서식은 AI 없이 바로 고치고, AI가 켜져 있으면 이어서 문장도 다듬는다 ([서식만]을 누르면 멈춤).
날짜 · 번호 같은 값이 달라지면 붉게 칠하고 아래에 적는다. [적용]을 눌러야 본문이 바뀐다.
"""
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QColor, QTextCursor
from PyQt5.QtWidgets import QDialog, QHBoxLayout, QLabel, QPushButton, QTextEdit, QVBoxLayout

from doc_polish import changed_facts, diff_spans, leftover_masks
from ui.common import px

RED, GREEN = '#A3200D', '#15803D'


class PolishDialog(QDialog):
    _DEL = QColor('#FDE9D9')      # 원래 글에서 빠진 단어
    _INS = QColor('#DCFCE7')      # 다듬은 글에서 새로 들어간 단어
    _BAD = QColor('#FBC4BC')      # 달라진 값

    def __init__(self, original, parent=None, fix=None, ask=None):
        """fix(글) -> (서식을 고친 글, 알려 줄 말 목록).
        ask(글, 끝나면 fn(글), 안 되면 fn(까닭)) -> 멈추기 함수. 없으면(AI 꺼짐) 서식만."""
        super().__init__(parent)
        import document_editor as E
        C = E.C
        self._fix = fix or (lambda t: (t, []))
        self._ask, self._stop, self._turn = ask, None, 0
        self._texts, self._source, self._mode, self._error = {'format': self._fix(original)[0]}, None, 'format', ''
        self.setWindowTitle('공문 다듬기')
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        self.setStyleSheet(E._style() + f"""
            QTextEdit#Polish {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R_CARD}px; padding: {px(6)}px; }}
            QPushButton {{ outline: none; }}
            QPushButton#Seg {{ background: {C.SURFACE}; color: {C.TEXT}; border: 1px solid {C.TEXT}; border-radius: 0;
                              padding: {px(6)}px {px(18)}px; font-weight: 700; }}
            QPushButton#Seg:checked {{ background: {C.TEXT}; color: {C.SURFACE}; }}""")
        scr = (parent.screen() if parent is not None and hasattr(parent, 'screen') else self.screen()).availableGeometry()
        self.resize(min(px(860), int(scr.width() * .94)), min(px(480), int(scr.height() * .85)))

        v = QVBoxLayout(self)
        v.setContentsMargins(px(22), px(18), px(22), px(18))
        v.setSpacing(px(12))
        top = QHBoxLayout()
        top.setSpacing(0)
        head = QLabel('공문 다듬기')
        head.setObjectName('DialogTitle')
        top.addWidget(head)
        top.addStretch()
        self.btn_format, self.btn_sentence = QPushButton('서식만'), QPushButton('문장까지')
        for b, mode in ((self.btn_format, 'format'), (self.btn_sentence, 'sentence')):
            b.setObjectName('Seg')
            b.setCheckable(True)
            b.setAutoDefault(False)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(lambda _=False, m=mode: self.set_mode(m))
            top.addWidget(b)
            if ask is None:
                b.hide()
        v.addLayout(top)

        cols = QHBoxLayout()
        cols.setSpacing(px(12))
        self._left, self._right = QTextEdit(), QTextEdit()
        for name, edit in (('원래 글', self._left), ('다듬은 글', self._right)):
            col = QVBoxLayout()
            col.setSpacing(px(6))
            lab = QLabel(name)
            lab.setObjectName('FieldLabel')
            col.addWidget(lab)
            edit.setObjectName('Polish')
            edit.setAcceptRichText(False)
            col.addWidget(edit, 1)
            cols.addLayout(col, 1)
        self._left.setPlainText(original)
        self._left.setReadOnly(True)
        self._right.textChanged.connect(self._mark)
        v.addLayout(cols, 1)

        row = QHBoxLayout()
        row.setSpacing(px(10))
        self._note = QLabel()
        self._note.setTextFormat(Qt.PlainText)
        self._note.setWordWrap(True)
        row.addWidget(self._note, 1)
        self._btn_cancel, self._btn_apply = QPushButton('취소'), QPushButton('적용')
        self._btn_apply.setObjectName('Primary')
        self._btn_apply.setDefault(True)
        for b, slot in ((self._btn_cancel, self.reject), (self._btn_apply, self.accept)):
            b.setMinimumSize(px(90), px(34))
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(slot)
            row.addWidget(b, 0, Qt.AlignBottom)
        self._btn_cancel.setAutoDefault(False)
        v.addLayout(row)
        E.keep_light(self)
        self._show('format')
        self._btn_apply.setFocus()
        if ask is not None:
            self.set_mode('sentence')

    def result_text(self) -> str:
        return self._right.toPlainText()

    def waiting(self) -> bool:
        return self._stop is not None

    # ── [서식만] · [문장까지] ──
    def set_mode(self, mode):
        self._error = ''
        if self.waiting():
            if mode == 'sentence':
                self._buttons()
                return
            self._halt()
        elif self._mode != mode:
            self._texts[self._mode] = self._right.toPlainText()      # 고친 것을 두고 간다
        if mode == 'sentence' and self._source != self._texts['format']:
            self._begin()
        else:
            self._show(mode)

    def _begin(self):
        self._turn += 1
        turn, source = self._turn, self._texts['format']
        self._mode, self._stop = 'sentence', lambda: None
        self._right.setReadOnly(True)
        self._buttons()
        self._mark()
        stop = self._ask(source, lambda t: self._done(turn, source, t), lambda why: self._failed(turn, why))
        if self._stop is not None and turn == self._turn:            # 바로 답이 온 것이 아니면
            self._stop = stop or (lambda: None)

    def _done(self, turn, source, text):
        if turn != self._turn or self._stop is None:
            return
        self._stop, self._source = None, source
        self._texts['sentence'] = self._fix(text)[0]
        self._show('sentence')

    def _failed(self, turn, why):
        if turn != self._turn or self._stop is None:
            return
        self._stop, self._error = None, why
        self._show('format')

    def _halt(self):
        stop, self._stop = self._stop, None
        self._turn += 1                                  # 늦게 온 답은 버린다
        if stop:
            stop()

    def done(self, code):
        if self.waiting():
            self._halt()
        super().done(code)

    # ── 보이기 ──
    def _show(self, mode):
        self._mode = mode
        self._right.setReadOnly(False)
        self._buttons()
        self._right.setPlainText(self._texts[mode])
        self._mark()

    def _buttons(self):
        self.btn_format.setChecked(self._mode == 'format')
        self.btn_sentence.setChecked(self._mode == 'sentence')
        self._btn_apply.setEnabled(not self.waiting())

    def _mark(self):
        old, new = self._left.toPlainText(), self._right.toPlainText()
        gone, came = diff_spans(old, new)
        facts = [] if self.waiting() else changed_facts(old, new)
        self._left.setExtraSelections(self._paint(self._left, gone, self._DEL) + self._paint(self._left, [f[1] for f in facts if f[1]], self._BAD, True))
        self._right.setExtraSelections(self._paint(self._right, came, self._INS) + self._paint(self._right, [f[2] for f in facts if f[2]], self._BAD, True))
        if self.waiting():
            return self._say('문장을 다듬는 중…', '')
        lines = [self._error] if self._error else []
        lines += [f[0] for f in facts[:4]] + ([f'그 밖에 달라진 값 {len(facts) - 4}곳'] if len(facts) > 4 else [])
        if leftover_masks(new) and not leftover_masks(old):
            lines.append('가린 표시(○○ · ***)가 남아 있어요')
        lines += self._fix(new)[1]
        if lines:
            self._say('\n'.join(lines), RED)
        else:
            self._say('✓ 고칠 서식이 없어요' if old == new and self._mode == 'format' else '', GREEN)

    def _say(self, text, color):
        self._note.setText(text)
        self._note.setStyleSheet(f'color: {color}; font-weight: 700;' if color else 'font-weight: 700;')

    @staticmethod
    def _paint(edit, spans, color, strong=False):
        out = []
        for s, e in spans:
            cur = QTextCursor(edit.document())
            cur.setPosition(s)
            cur.setPosition(e, QTextCursor.KeepAnchor)
            sel = QTextEdit.ExtraSelection()
            sel.cursor = cur
            sel.format.setBackground(color)
            if strong:
                sel.format.setForeground(QColor(RED))
            out.append(sel)
        return out
