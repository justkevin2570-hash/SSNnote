"""ui/intro_video.py — 공문 처리 소개 영상: 한 번만 물어보는 카드 · 영상 열기.

- PC마다 한 번 (db 설정 'intro_video_asked'). 보든 안 보든 다시 묻지 않는다.
  다시 보기: 「…」 → 도움말 → 공문 처리 소개 영상.
- 환영 인사 · 첫 사용 안내 · 오늘 한눈에 보기가 떠 있으면 닫힐 때까지 기다린다.
- 영상은 앱에 들어 있고 (인터넷 없이) Windows의 영상 재생기로 연다.
"""
import os

from PyQt5.QtCore import QPointF, QRectF, QSize, Qt, QTimer, QUrl
from PyQt5.QtGui import QColor, QDesktopServices, QFont, QPainter, QPainterPath, QPixmap, QPolygonF
from PyQt5.QtWidgets import (QAbstractButton, QApplication, QDialog, QHBoxLayout, QLabel, QMessageBox,
                             QSizePolicy, QVBoxLayout)

from .common import _base_path, px

ASKED_KEY = 'intro_video_asked'
LENGTH = '1분 10초'
_DIR = os.path.join(_base_path(), 'assets', 'intro')
VIDEO = os.path.join(_DIR, '공문처리_소개.mp4')
PICTURE = os.path.join(_DIR, '첫장면.jpg')


def is_asked() -> bool:
    try:
        from db import get_setting
        return get_setting(ASKED_KEY, '') == '1'
    except Exception:
        return True


def mark_asked():
    try:
        from db import set_setting
        set_setting(ASKED_KEY, '1')
    except Exception:
        pass


def play(parent=None) -> bool:
    """영상을 Windows의 영상 재생기로 연다."""
    if os.path.exists(VIDEO) and QDesktopServices.openUrl(QUrl.fromLocalFile(VIDEO)):
        return True
    QMessageBox.warning(parent, '공문 처리 소개 영상', '영상을 열 수 없어요.')
    return False


class _Picture(QAbstractButton):
    """영상 첫 장면 + ▶ + 길이. 누르면 영상을 연다."""

    def __init__(self, radius, parent=None):
        super().__init__(parent)
        self._pix, self._radius = QPixmap(PICTURE), radius
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.NoFocus)
        self.setAccessibleName('영상 보기')
        self.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)

    def sizeHint(self):
        w = self.window().picture_width() if hasattr(self.window(), 'picture_width') else px(400)
        return QSize(w, round(w * 9 / 16))

    def paintEvent(self, _e):
        from .calendar_view import P, _ui_font
        w, h, r = self.width(), self.height(), self._radius
        p = QPainter(self)
        p.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
        top = QPainterPath()                                 # 위쪽 모서리만 둥글게
        top.setFillRule(Qt.WindingFill)
        top.addRoundedRect(QRectF(0, 0, w, h), r, r)
        top.addRect(QRectF(0, h / 2, w, h / 2))
        p.setClipPath(top)
        if not self._pix.isNull():
            ratio = self.devicePixelRatioF()
            pix = self._pix.scaled(round(w * ratio), round(h * ratio), Qt.IgnoreAspectRatio, Qt.SmoothTransformation)
            pix.setDevicePixelRatio(ratio)
            p.drawPixmap(0, 0, pix)
        dark = QColor(P.TEXT)
        dark.setAlphaF(.95 if self.underMouse() else .85)
        p.setPen(Qt.NoPen)
        p.setBrush(dark)
        c, d = QPointF(w / 2, h / 2), h * .15                 # ▶ 동그라미
        p.drawEllipse(c, d, d)
        f = _ui_font(9, QFont.DemiBold)
        p.setFont(f)
        fm = p.fontMetrics()
        gap = fm.height() * .4
        tag = QRectF(0, 0, fm.horizontalAdvance(LENGTH) + gap * 2, fm.height() + gap)
        tag.moveBottomRight(QPointF(w - gap * 1.5, h - gap * 1.5))
        p.drawRoundedRect(tag, gap * .7, gap * .7)
        p.setBrush(Qt.white)
        p.drawPolygon(QPolygonF([c + QPointF(-d * .28, -d * .42), c + QPointF(d * .46, 0), c + QPointF(-d * .28, d * .42)]))
        p.setPen(Qt.white)
        p.drawText(tag, Qt.AlignCenter, LENGTH)
        p.end()

    def enterEvent(self, e):
        self.update()
        super().enterEvent(e)

    leaveEvent = enterEvent


class AskCard(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent, Qt.Dialog | Qt.FramelessWindowHint)
        from .calendar_view import _ghost_button, _primary_button, _ui_font
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setAttribute(Qt.WA_DeleteOnClose)
        self.setWindowTitle('공문 처리 소개 영상')
        self._radius = px(12)
        v = QVBoxLayout(self)
        v.setContentsMargins(1, 1, 1, 1)                     # 테두리 자리
        v.setSpacing(0)
        v.setSizeConstraint(QVBoxLayout.SetFixedSize)
        self.picture = _Picture(self._radius, self)
        self.picture.clicked.connect(self.accept)
        v.addWidget(self.picture)
        body = QVBoxLayout()
        body.setContentsMargins(px(22), px(20), px(22), px(22))
        body.setSpacing(px(18))
        title = QLabel('공문 처리, 영상으로 볼까요?', self)
        title.setFont(_ui_font(13, QFont.Bold))
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet('background: transparent;')
        body.addWidget(title)
        row = QHBoxLayout()
        row.setSpacing(px(10))
        self.btn_no, self.btn_yes = _ghost_button('안 볼래요'), _primary_button('영상 보기')
        for b, slot in ((self.btn_no, self.reject), (self.btn_yes, self.accept)):
            b.setFont(_ui_font(10.5, QFont.DemiBold))
            b.setMinimumHeight(round(b.fontMetrics().height() * 2.3))
            b.setStyleSheet(b.styleSheet() + 'QPushButton:focus { outline: none; }')
            b.clicked.connect(slot)
            row.addWidget(b, 1)
        self.btn_yes.setDefault(True)
        body.addLayout(row)
        v.addLayout(body)

    def picture_width(self) -> int:
        """업무창 크기와 상관없이 읽기 좋은 너비. 작은 화면에서는 화면에 맞춰 줄인다."""
        scr = (self.parentWidget() or self).screen().availableGeometry()
        return min(px(400), int(scr.width() * .6), int(scr.height() * .6))

    def paintEvent(self, _e):
        from .calendar_view import P
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(QColor(P.LINE))
        p.setBrush(QColor(P.SURFACE))
        p.drawRoundedRect(QRectF(self.rect()).adjusted(.5, .5, -.5, -.5), self._radius, self._radius)
        p.end()

    def showEvent(self, e):
        super().showEvent(e)
        win = self.parentWidget()
        if win is None:
            return
        self.adjustSize()
        scr = win.screen().availableGeometry()
        at = win.frameGeometry().center() - self.rect().center()
        self.move(max(scr.left(), min(at.x(), scr.right() - self.width())),
                  max(scr.top(), min(at.y(), scr.bottom() - self.height())))

    def done(self, result):
        mark_asked()
        super().done(result)
        if result == QDialog.Accepted:
            play(self.parentWidget())


def _busy(win) -> bool:
    """다른 안내 · 창이 떠 있거나 업무창이 안 보이면 아직 묻지 않는다."""
    from . import onboarding
    from .dashboard_dialog import DashboardDialog
    if onboarding._ACTIVE or QApplication.activeModalWidget() or QApplication.activePopupWidget():
        return True
    if not win.isVisible() or win.isMinimized():
        return True
    return any(isinstance(w, DashboardDialog) and w.isVisible() for w in QApplication.topLevelWidgets())


def ask_when_free(win, first_ms=4000, every_ms=2000):
    """앱을 켠 뒤, 다른 안내가 다 끝나면 한 번 묻는다."""
    if is_asked() or not os.path.exists(VIDEO):
        return None
    timer = QTimer(win)
    timer.setInterval(first_ms)

    def tick():
        timer.setInterval(every_ms)
        try:
            if is_asked():                                   # 그사이 도움말에서 이미 봄
                timer.stop()
            elif not _busy(win):
                timer.stop()
                win._intro_card = AskCard(win)
                win._intro_card.show()
        except Exception as e:                               # 타이머에서 난 예외로 앱이 꺼지지 않게
            timer.stop()
            print(f'[intro_video] {e}')
    timer.timeout.connect(tick)
    timer.start()
    return timer
