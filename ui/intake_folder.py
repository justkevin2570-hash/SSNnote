"""ui/intake_folder.py — [공문 처리 ▾] 버튼과 공문 폴더 정하기.

왼쪽 절반: 공문 폴더에 모인 공문을 한꺼번에 처리 (새 공문이 없으면 폴더를 연다).
오른쪽 ▾ 또는 우클릭: 공문 폴더 열기 · 바꾸기.
빨간 숫자는 파일 이름만 보고 센다 (공문을 열어 보지 않는다).
"""
import os

from PyQt5.QtCore import QFileSystemWatcher, QObject, QPoint, QPointF, QRectF, QSize, QStandardPaths, Qt, QTimer, QUrl, pyqtSignal
from PyQt5.QtGui import QColor, QDesktopServices, QFont, QFontMetrics, QPainter, QPainterPath, QPen
from PyQt5.QtWidgets import (QAbstractButton, QApplication, QDialog, QFileDialog, QHBoxLayout, QLabel, QMessageBox,
                             QVBoxLayout, QWidget, QPushButton, QStyle, QStyleOptionButton)

import doc_folder
from . import menu_style
from .common import pr_font, px
from .theme import qcolor

BADGE_BG = '#CF4A22'                                     # 흰 글자 대비 4.5:1 이상


# ── 폴더 정하기 ────────────────────────────────────────────────
def _desktop() -> str:
    return QStandardPaths.writableLocation(QStandardPaths.DesktopLocation) or os.path.expanduser('~')


def pick_folder(win) -> str:
    """폴더 고르는 창. 고르면 그 폴더로 정하고, 취소하면 ''."""
    old = doc_folder.folder()
    d = QFileDialog.getExistingDirectory(win, '공문을 저장할 폴더 고르기', old if old and os.path.isdir(old) else _desktop())
    if not d:
        return ''
    try:
        path = doc_folder.set_folder(d)
    except OSError:
        QMessageBox.warning(win, '공문 폴더', '이 폴더에는 「처리된 공문」을 만들 수 없어요. 다른 폴더를 골라 주세요.')
        return ''
    refresh_buttons()
    return path


class _FolderButton(QPushButton):
    """폴더 그림 + 글자. 그림은 아이콘을 늘리지 않고 선으로 직접 그려 어느 배율에서도 또렷하다."""

    def _parts(self):
        fm = self.fontMetrics()
        return round(fm.height() * 1.3), round(fm.height() * .55), fm.horizontalAdvance(self.text())

    def sizeHint(self):
        icon, gap, w = self._parts()
        return QSize(icon + gap + w + px(52), icon + px(24))

    minimumSizeHint = sizeHint

    def paintEvent(self, _e):
        from .calendar_view import P
        opt = QStyleOptionButton()
        self.initStyleOption(opt)
        opt.text = ''
        p = QPainter(self)
        self.style().drawControl(QStyle.CE_PushButton, opt, p, self)
        icon, gap, w = self._parts()
        x = (self.width() - icon - gap - w) // 2
        color = qcolor(P.PRIMARY_TEXT)
        p.setPen(color)
        p.setFont(self.font())
        p.drawText(QRectF(x + icon + gap, 0, w + px(4), self.height()), Qt.AlignLeft | Qt.AlignVCenter, self.text())
        p.setRenderHint(QPainter.Antialiasing)
        p.translate(x, (self.height() - icon) / 2)
        p.scale(icon / 24, icon / 24)                    # 아래 좌표는 24칸 기준
        back = QPainterPath(QPointF(3.5, 18))            # 뒤판 (탭이 있는 쪽)
        for c, e in (((3.5, 4.5), (5, 4.5)), ((9.2, 4.5), (9.2, 4.5)), ((11.4, 7), (11.4, 7)), ((18.5, 7), (18.5, 8.5))):
            if e[0] == 5:
                back.lineTo(3.5, 6)
            elif e[0] == 18.5:
                back.lineTo(17, 7)
            back.quadTo(QPointF(*c), QPointF(*e))
        back.lineTo(18.5, 10.5)
        front = QPainterPath(QPointF(3.5, 19.5))         # 앞판 (열린 쪽)
        for pt in ((6.6, 10.5), (21.8, 10.5), (18.7, 19.5)):
            front.lineTo(*pt)
        front.closeSubpath()
        fill = qcolor(P.PRIMARY_TEXT)
        fill.setAlphaF(.28)
        p.fillPath(front, fill)
        p.setPen(QPen(color, 1.7, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        p.drawPath(back)
        p.drawPath(front)
        p.end()


class FolderDialog(QDialog):
    """[공문을 저장할 폴더 고르기] 버튼 하나. 누르면 폴더를 고른다."""

    def __init__(self, parent=None, note=''):
        super().__init__(parent, Qt.Dialog | Qt.WindowCloseButtonHint)
        from .calendar_view import P, _primary_button, _ui_font
        self.setWindowTitle('공문 폴더')
        self.setStyleSheet(f"QDialog {{ background: {P.SURFACE}; }} QLabel {{ background: transparent; color: {P.TEXT}; }}")
        v = QVBoxLayout(self)
        v.setContentsMargins(px(24), px(22), px(24), px(22))
        v.setSpacing(px(12))
        if note:
            lb = QLabel(note)
            lb.setFont(_ui_font(10))
            lb.setAlignment(Qt.AlignCenter)
            v.addWidget(lb)
        self.btn = _FolderButton('공문을 저장할 폴더 고르기')
        self.btn.setFont(_ui_font(11.5, QFont.DemiBold))
        self.btn.setStyleSheet(_primary_button('').styleSheet() + 'QPushButton:focus { outline: none; }')
        self.btn.setFocusPolicy(Qt.TabFocus)
        self.btn.clicked.connect(self._pick)
        v.addWidget(self.btn)

    def _pick(self):
        if pick_folder(self):
            self.accept()


def ensure_folder(win) -> str:
    """정해 둔 공문 폴더. 없으면 물어본다. 취소하면 ''."""
    path = doc_folder.folder()
    if path and os.path.isdir(path):
        return path
    ok = FolderDialog(win, '정해 둔 공문 폴더를 찾을 수 없어요.' if path else '').exec_() == QDialog.Accepted
    return doc_folder.folder() if ok else ''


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
        pick_folder(self._win)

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
