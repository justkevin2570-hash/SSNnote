"""ui/intro_video.py — 공문 처리 소개 영상: 업무 목록 위 한 줄로 물어보기 · 영상 열기.

- PC마다 한 번 (db 설정 'intro_video_asked'). [영상 보기]나 ✕를 누를 때까지 한 줄이 남아 있고, 누르면 다시 묻지 않는다.
  다시 보기: 「…」 → 도움말 → 공문 처리 소개 영상.
- 환영 인사 · 첫 사용 안내 · 오늘 한눈에 보기가 떠 있으면 닫힐 때까지 기다린다.
- 영상은 앱에 들어 있고 (인터넷 없이) Windows의 영상 재생기로 연다.
"""
import os

from PyQt5.QtCore import QSize, Qt, QTimer, QUrl
from PyQt5.QtGui import QDesktopServices, QFont, QPixmap
from PyQt5.QtWidgets import QApplication, QFrame, QHBoxLayout, QLabel, QMessageBox, QPushButton

from .common import _base_path, px

ASKED_KEY = 'intro_video_asked'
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


class AskBar(QFrame):
    """업무 목록 위 한 줄: [그림] 공문 처리 기능, 영상으로 볼까요?  [영상 보기] ✕"""

    def __init__(self, win):
        super().__init__(win.content)
        from .calendar_view import _primary_button, _ui_font
        self._win = win
        self.setObjectName('IntroBar')
        self.setStyleSheet('#IntroBar { background: rgba(255, 255, 255, 190); border: none;'
                           f' border-bottom: 1px solid {getattr(win, "_sep_color", "rgba(0, 0, 0, 40)")}; }}')
        h = QHBoxLayout(self)
        h.setContentsMargins(px(12), px(8), px(8), px(8))
        h.setSpacing(px(10))
        self.text = QLabel('공문 처리 기능, 영상으로 볼까요?', self)
        self.text.setFont(_ui_font(10.5, QFont.DemiBold))
        self.text.setWordWrap(True)                          # 좁은 창에서는 두 줄로
        self.text.setStyleSheet('color: #2b2925; background: transparent;')
        self.btn_yes = _primary_button('영상 보기')
        self.btn_yes.setStyleSheet(self.btn_yes.styleSheet() + 'QPushButton:focus { outline: none; }')
        self.btn_yes.clicked.connect(self._yes)
        self.btn_no = QPushButton('✕', self)
        self.btn_no.setFont(_ui_font(10))
        self.btn_no.setToolTip('안 볼래요')
        self.btn_no.setAccessibleName('안 볼래요')
        self.btn_no.setCursor(Qt.PointingHandCursor)
        side = round(self.btn_no.fontMetrics().height() * 1.6)
        self.btn_no.setFixedSize(side, side)
        self.btn_no.setStyleSheet('QPushButton { border: none; background: transparent; color: #6b6558; padding: 0; outline: none;'
                                  f' border-radius: {side // 4}px; }}'
                                  'QPushButton:hover { background: rgba(0, 0, 0, 24); }')
        self.btn_no.clicked.connect(self._no)
        self.picture = QLabel(self)
        high = round(self.btn_yes.sizeHint().height() * 1.1)
        ratio = self.devicePixelRatioF()
        pix = QPixmap(PICTURE).scaledToHeight(round(high * ratio), Qt.SmoothTransformation)
        pix.setDevicePixelRatio(ratio)
        self.picture.setPixmap(pix)
        self.picture.setFixedSize(round(high * 16 / 9), high)
        self.picture.setCursor(Qt.PointingHandCursor)
        self.picture.mousePressEvent = lambda e: self._yes()
        for w in (self.picture, self.text, self.btn_yes, self.btn_no):
            h.addWidget(w, 1 if w is self.text else 0)
        for b in (self.btn_yes, self.btn_no):
            b.setFocusPolicy(Qt.NoFocus)                     # 업무를 쓰던 커서를 빼앗지 않는다

    def minimumSizeHint(self):
        return QSize(0, super().minimumSizeHint().height())  # 업무창을 좁히는 것을 막지 않는다

    def resizeEvent(self, e):
        super().resizeEvent(e)
        need = (self.picture.width() + self.btn_yes.sizeHint().width() + self.btn_no.width()
                + self.text.fontMetrics().horizontalAdvance(self.text.text()) + px(54))
        self.picture.setVisible(self.width() >= need)        # 좁으면 글이 먼저

    def _yes(self):
        win = self._win
        dismiss(win)
        play(win)

    def _no(self):
        dismiss(self._win)


def show_bar(win):
    """업무 추가 칸 바로 아래, 업무 목록 위에 끼워 넣는다."""
    bar = AskBar(win)
    lay = win._sep_date.parentWidget().layout()
    lay.insertWidget(lay.indexOf(win._sep_date) + 1, bar)
    bar.show()
    win._intro_bar = bar
    return bar


def dismiss(win):
    """대답했거나 도움말에서 이미 봤으면 한 줄을 치우고 다시 묻지 않는다."""
    mark_asked()
    bar, win._intro_bar = getattr(win, '_intro_bar', None), None
    if bar is not None:
        bar.hide()
        bar.deleteLater()


def _busy(win) -> bool:
    """다른 안내 · 창이 떠 있거나 업무창이 안 보이면 아직 묻지 않는다."""
    from . import onboarding
    from .dashboard_dialog import DashboardDialog
    if onboarding._ACTIVE or QApplication.activeModalWidget() or QApplication.activePopupWidget():
        return True
    if not win.isVisible() or win.isMinimized() or getattr(win, 'collapsed', False):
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
                show_bar(win)
        except Exception as e:                               # 타이머에서 난 예외로 앱이 꺼지지 않게
            timer.stop()
            print(f'[intro_video] {e}')
    timer.timeout.connect(tick)
    timer.start()
    return timer
