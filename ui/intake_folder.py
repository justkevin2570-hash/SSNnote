"""ui/intake_folder.py — [공문 처리 ▾] 버튼과 공문 폴더 정하기.

왼쪽 절반: 공문 폴더에 모인 공문을 한꺼번에 처리 (새 공문이 없으면 폴더를 연다).
오른쪽 ▾ 또는 우클릭: 공문 폴더 열기 · 바꾸기.
빨간 숫자는 파일 이름만 보고 센다 (공문을 열어 보지 않는다).
"""
import os

from PyQt5.QtCore import QFileSystemWatcher, QObject, QPoint, QRectF, QSize, QStandardPaths, Qt, QTimer, QUrl, pyqtSignal
from PyQt5.QtGui import QColor, QDesktopServices, QFont, QFontMetrics, QPainter, QPainterPath, QPen
from PyQt5.QtWidgets import (QAbstractButton, QApplication, QButtonGroup, QDialog, QFileDialog, QHBoxLayout, QLabel, QMessageBox,
                             QRadioButton, QVBoxLayout, QWidget)

import doc_folder
from . import menu_style
from .common import pr_font, px
from .theme import qcolor

BADGE_BG = '#CF4A22'                                     # 흰 글자 대비 4.5:1 이상


# ── 폴더 정하기 ────────────────────────────────────────────────
def default_folder() -> str:
    desk = QStandardPaths.writableLocation(QStandardPaths.DesktopLocation) or os.path.expanduser('~')
    return os.path.normpath(os.path.join(desk, '공문'))     # OneDrive로 옮겨진 바탕 화면도 맞게 나온다


class FolderDialog(QDialog):
    def __init__(self, parent=None, title='공문을 어디에 모을까요?'):
        super().__init__(parent, Qt.Dialog | Qt.WindowCloseButtonHint)
        from .calendar_view import P, _ghost_button, _primary_button, _ui_font
        self.setWindowTitle('공문 폴더')
        self.path = default_folder()
        self._other = ''
        self.setStyleSheet(
            f"QDialog {{ background: {P.SURFACE}; }} QLabel {{ background: transparent; color: {P.TEXT}; }}"
            f"QRadioButton {{ background: {P.BG}; color: {P.TEXT}; border: 1px solid {P.LINE}; border-radius: {px(9)}px;"
            f" padding: {px(11)}px {px(13)}px; spacing: {px(9)}px; }}"
            f"QRadioButton:hover {{ background: {P.HOVER}; }}"
            f"QRadioButton:checked {{ border: 1px solid {P.TEXT}; }} QRadioButton:focus {{ outline: none; }}"
            f"QRadioButton::indicator {{ width: {px(9)}px; height: {px(9)}px; border-radius: {(px(9) + 2 * px(2)) // 2}px; border: {px(2)}px solid {P.MUTED}; background: {P.BG}; }}"
            f"QRadioButton::indicator:checked {{ width: {px(5)}px; height: {px(5)}px; border: {px(4)}px solid {P.TEXT}; border-radius: {(px(5) + 2 * px(4)) // 2}px; }}")
        v = QVBoxLayout(self)
        v.setContentsMargins(px(22), px(18), px(22), px(18))
        v.setSpacing(px(9))
        lb = QLabel(title)
        lb.setFont(_ui_font(13, QFont.Bold))
        lb.setWordWrap(True)
        v.addWidget(lb)
        lb = QLabel('에듀파인에서 내려받은 공문과 붙임을 이 폴더에 넣어 주세요.')
        lb.setFont(_ui_font(10))
        lb.setStyleSheet(f'color: {P.MUTED};')
        lb.setWordWrap(True)
        v.addWidget(lb)
        v.addSpacing(px(4))
        self.rb_new = QRadioButton('바탕 화면의 「공문」 폴더 쓰기' if os.path.isdir(self.path) else '바탕 화면에 「공문」 폴더 만들기')
        self.rb_other = QRadioButton('다른 폴더 고르기')
        self._group = QButtonGroup(self)
        for b in (self.rb_new, self.rb_other):
            b.setFont(_ui_font(10.5, QFont.DemiBold))
            b.setCursor(Qt.PointingHandCursor)
            self._group.addButton(b)
            v.addWidget(b)
        self.rb_new.setChecked(True)
        self.rb_other.clicked.connect(self._pick)
        v.addSpacing(px(8))
        h = QHBoxLayout()
        h.setSpacing(px(8))
        h.addStretch()
        b = _ghost_button('취소')
        b.setAutoDefault(False)
        b.clicked.connect(self.reject)
        h.addWidget(b)
        self.btn_ok = _primary_button('이 폴더로 정하기')
        self.btn_ok.setDefault(True)
        self.btn_ok.clicked.connect(self._ok)
        h.addWidget(self.btn_ok)
        v.addLayout(h)
        self.setMinimumWidth(px(420))

    def _pick(self):
        d = QFileDialog.getExistingDirectory(self, '공문 폴더 고르기', self._other or doc_folder.folder() or os.path.dirname(self.path))
        if d:
            self._other = os.path.normpath(d)
            fm = QFontMetrics(self.rb_other.font())
            self.rb_other.setText('다른 폴더:  ' + fm.elidedText(self._other, Qt.ElideMiddle, px(250)))
            self.rb_other.setToolTip(self._other)
        elif not self._other:
            self.rb_new.setChecked(True)

    def _ok(self):
        path = self._other if self.rb_other.isChecked() else self.path
        if not path:
            return self._pick()
        try:
            doc_folder.set_folder(path)
        except OSError:
            QMessageBox.warning(self, '공문 폴더', '이 폴더에는 만들 수 없어요. 다른 폴더를 골라 주세요.')
            return
        self.accept()


def ask_folder(win, title='공문을 어디에 모을까요?') -> str:
    if FolderDialog(win, title).exec_() != QDialog.Accepted:
        return ''
    refresh_buttons()
    return doc_folder.folder()


def ensure_folder(win) -> str:
    """정해 둔 공문 폴더. 없으면 물어본다. 취소하면 ''."""
    path = doc_folder.folder()
    if path and os.path.isdir(path):
        return path
    return ask_folder(win, '공문 폴더를 찾을 수 없어요. 다시 정해 주세요.' if path else '공문을 어디에 모을까요?')


# ── 새 공문 세기 (업무창이 여럿이어도 한 번만) ──────────────────
class _Watch(QObject):
    changed = pyqtSignal(int)

    def __init__(self, parent):
        super().__init__(parent)
        self._fs = QFileSystemWatcher(self)
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(400)                     # 여러 파일이 한꺼번에 들어와도 한 번만
        self._timer.timeout.connect(self.refresh)
        self._fs.directoryChanged.connect(self.soon)
        self.count, self.has_folder = 0, False

    def soon(self, *_):
        self._timer.start()

    def refresh(self):
        # 타이머에서도 불린다: 예외가 밖으로 나가면 PyQt가 앱을 통째로 끄므로, 못 읽으면 숫자를 그대로 둔다
        try:
            path = doc_folder.folder()
            ok = bool(path) and os.path.isdir(path)
            for d in self._fs.directories():
                if not ok or os.path.normcase(os.path.normpath(d)) != os.path.normcase(path):
                    self._fs.removePath(d)
            if ok and not self._fs.directories():
                self._fs.addPath(path)
            self.count, self.has_folder = len(doc_folder.scan(path)[0]) if ok else 0, bool(path)
        except Exception as e:
            print(f'[intake] 공문 폴더 확인 실패: {type(e).__name__}')
            return
        self.changed.emit(self.count)


_WATCH = None


def watch() -> _Watch:
    global _WATCH
    if _WATCH is None:
        _WATCH = _Watch(QApplication.instance())
    return _WATCH


def refresh_buttons():
    watch().refresh()


# ── 버튼 ──────────────────────────────────────────────────────
class _Half(QAbstractButton):
    """한 버튼의 왼쪽(글자 · 숫자) 또는 오른쪽(▾) 절반."""

    def __init__(self, box, caret=False):
        super().__init__(box)
        self._box, self._caret = box, caret
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.NoFocus)                  # 업무 추가 칸의 마감일 줄이 따라 나오지 않게
        self.setAttribute(Qt.WA_Hover)

    def _badge_font(self):
        f = QFont(self.font())
        f.setPointSizeF(max(6.5, f.pointSizeF() * .84))
        return f

    def _badge_size(self):
        fm = QFontMetrics(self._badge_font())
        h = fm.height() + px(1)
        return max(h, fm.horizontalAdvance(self._box.badge_text()) + px(9)), h

    def sizeHint(self):
        fm = QFontMetrics(self.font())
        h = fm.height() + px(8)
        if self._caret:
            return QSize(int(fm.height() * 1.35), h)
        w = fm.horizontalAdvance(self.text()) + px(18)
        return QSize(w + (self._badge_size()[0] + px(6) if self._box.count else 0), h)

    def paintEvent(self, e):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        fg, line, bg, hover = self._box.colors()
        w, h, r = self.width(), self.height(), px(7)
        # 두 절반이 한 버튼처럼 보이게: 전체 테두리를 그리고 자기 쪽만 남긴다
        whole = QRectF(-w if self._caret else 0, 0, w * 2, h).adjusted(.5, .5, -.5, -.5)
        path = QPainterPath()
        path.addRoundedRect(whole, r, r)
        p.setPen(QPen(line, 1))
        p.setBrush(hover if self.underMouse() or self.isDown() else bg)
        p.drawPath(path)
        if self._caret:
            p.drawLine(0, 0, 0, h)
            p.setBrush(Qt.NoBrush)
            c, u = QRectF(self.rect()).center(), self.fontMetrics().height() * .2
            pen = QPen(fg, max(1.4, u * .42), Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
            p.setPen(pen)
            tip = QPainterPath()
            tip.moveTo(c.x() - u, c.y() - u * .5)
            tip.lineTo(c.x(), c.y() + u * .5)
            tip.lineTo(c.x() + u, c.y() - u * .5)
            p.drawPath(tip)
            return
        p.setPen(fg)
        p.setFont(self.font())
        tw = self.fontMetrics().horizontalAdvance(self.text())
        total = tw + (self._badge_size()[0] + px(6) if self._box.count else 0)
        x = (w - total) / 2
        p.drawText(QRectF(x, 0, tw + 2, h), Qt.AlignLeft | Qt.AlignVCenter, self.text())
        if self._box.count:
            bw, bh = self._badge_size()
            rc = QRectF(x + tw + px(6), (h - bh) / 2, bw, bh)
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(BADGE_BG))
            p.drawRoundedRect(rc, bh / 2, bh / 2)
            p.setPen(QColor('#FFFFFF'))
            p.setFont(self._badge_font())
            p.drawText(rc, Qt.AlignCenter, self._box.badge_text())


class IntakeButton(QWidget):
    def __init__(self, win):
        super().__init__()
        self._win = win
        self.count = 0
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(0)
        self.main, self.more = _Half(self), _Half(self, caret=True)
        self.main.setText('공문 처리')
        self.main.setAccessibleName('공문 처리')
        self.more.setAccessibleName('공문 폴더 메뉴')
        self.more.setToolTip('공문 폴더 열기 · 바꾸기')
        h.addWidget(self.main)
        h.addWidget(self.more)
        self.main.clicked.connect(self.run)
        self.more.clicked.connect(self.show_menu)
        win.input_name.textChanged.connect(self._make_room)
        w = watch()
        w.changed.connect(self._set_count)
        self._set_count(w.count)
        self.refresh_soon()

    # ── 모양 ──
    def badge_text(self):
        return str(self.count) if self.count < 100 else '99+'

    def colors(self):
        ac = QColor(self._win._accent)
        line, bg, hover = QColor(ac), qcolor('#FFFFFF', 150), QColor(ac)
        line.setAlpha(150 if self.count else 90)
        if not self.count:
            bg = qcolor('#FFFFFF', 70)
        hover.setAlpha(70)
        return qcolor('#222222', 255 if self.count else 150), line, bg, hover

    def restyle(self):
        self.main.update()
        self.more.update()

    def fit(self, row_h, scale):
        """높이는 업무 추가 칸과 같게, 글자는 창의 글자 크기를 따라."""
        f = pr_font(10)
        f.setPointSizeF(10 * scale)
        f.setWeight(QFont.DemiBold)
        for b in (self.main, self.more):
            b.setFont(f)
            b.setFixedSize(b.sizeHint().width(), row_h)
        self.setFixedSize(self.main.width() + self.more.width(), row_h)

    def _set_count(self, n):
        self.count = n
        self.main.setToolTip(f'공문 폴더에 있는 공문 {n}건을 업무로 정리해요' if n else '새 공문이 없어요. 누르면 공문 폴더가 열려요'
                             if watch().has_folder else '공문 폴더에 모아 둔 공문을 한꺼번에 업무로 정리해요')
        if self.main.height():
            self.fit(self.height(), getattr(self._win, '_scale', 1.0))
        self.restyle()

    def refresh_soon(self):
        watch().soon()

    def _make_room(self, *_):
        """좁은 창에서 긴 업무 이름을 쓰는 동안에는 자리를 비켜 준다."""
        e, row = self._win.input_name, self.parentWidget()
        if row is None:
            return
        need = e.fontMetrics().horizontalAdvance(e.text()) + px(32)
        self.setVisible(need <= row.width() - self.width() - px(28))

    # ── 하는 일 ──
    def contextMenuEvent(self, e):
        self.show_menu()

    def show_menu(self):
        m = menu_style.make_menu(self._win)
        menu_style.add_action(m, '공문 폴더 열기', self.open_folder, icon='ph.folder-open')
        menu_style.add_action(m, '공문 폴더 바꾸기', self.change_folder, icon='ph.folder')
        self._menu = m                                   # 테스트용 참조
        s = menu_style.SHADOW
        w = m.sizeHint().width()
        m.popup(self.mapToGlobal(QPoint(self.width() - w + s, self.height() + px(3) - s)))

    def open_folder(self):
        path = ensure_folder(self._win)
        if path:
            QDesktopServices.openUrl(QUrl.fromLocalFile(path))

    def change_folder(self):
        ask_folder(self._win)

    def run(self):
        drop = self._win._intake_drop
        if drop.busy():
            return
        path = ensure_folder(self._win)
        if not path:
            return
        refresh_buttons()
        groups, left = doc_folder.scan(path)
        if groups:
            drop.start(groups, left, path)
            return
        if left:
            QMessageBox.information(self._win, '공문 처리', '처리할 수 있는 공문이 없어요.\n\n' + '\n'.join(f'· {n}: {why}' for n, why in left[:8]))
        QDesktopServices.openUrl(QUrl.fromLocalFile(path))


# ── 결과 알림 ──────────────────────────────────────────────────
class _Toast(QLabel):
    """업무창 아래에 잠깐 나오는 결과. 누르면 사라진다."""

    def __init__(self, win, text, seconds):
        super().__init__(text, win)
        self.setObjectName('IntakeToast')
        self.setTextFormat(Qt.PlainText)
        self.setWordWrap(True)
        self.setFont(pr_font(10))
        self.setStyleSheet(f'QLabel#IntakeToast {{ background: #2E2D29; color: #FFFFFF; border-radius: {px(9)}px; padding: {px(10)}px {px(13)}px; }}')
        m = px(10)
        w = min(win.width() - 2 * m, px(420))
        self.setFixedWidth(w)
        h = min(self.heightForWidth(w), max(px(40), win.height() - 2 * m))
        self.setGeometry((win.width() - w) // 2, win.height() - h - m, w, h)
        self.show()
        self.raise_()
        QTimer.singleShot(int(seconds * 1000), self.close)
        self.setAttribute(Qt.WA_DeleteOnClose)

    def mousePressEvent(self, e):
        self.close()


def show_toast(win, text, seconds=7):
    for old in win.findChildren(_Toast):
        old.close()
    return _Toast(win, text, seconds)
