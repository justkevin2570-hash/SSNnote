"""ui/intake_design.py — 「공문 처리」 창의 디자인 (⋯ → 디자인): 색표와, 창을 연 채 색을 바꾸는 도우미.

틀과 기능은 모두 같고 색만 다르다. 색은 이름('TEXT', 'ASK' …)으로 적고 paint()로 입혀야 디자인을 바꿀 때 함께 바뀐다.
"""
from PyQt5.QtCore import QRectF, Qt
from PyQt5.QtGui import QColor, QIcon, QPainter, QPixmap
from PyQt5.QtWidgets import QWidget

from .calendar_view import _DARK

KEY, DEFAULT = 'intake_design', 'cream'
LABELS = {'cream': '크림 먹색', 'navy': '남색', 'sky': '하늘색', 'maroon': '팥색', 'yuja': '회색 유자'}

# 창 바탕 · 목록과 아래 줄 · 목록의 선 · 목록 위 마우스 · 표 머리 · 표의 선 · 진한 색(표 테두리 · 버튼) · 버튼 위 마우스 · 글 · 보조 글 · 링크 · 날짜 위 마우스 · 주의
_NAMES = ('BG', 'SIDE', 'SLINE', 'HOVER', 'HEAD', 'LINE', 'DK', 'DK_HOVER', 'TEXT', 'MUTED', 'LINK', 'HV', 'ASK')
_LIGHT = {
    'cream': '#F3ECDF #E9DFCD #D3C5AB #F1E9DB #F6F1E7 #CFC4B0 #2B2A27 #45433E #2B2A27 #574F40 #5A4520 #F1E6CF #A8320B',
    'navy': '#E3E8EF #D3DBE6 #B7C3D3 #E0E6EE #EDF1F6 #B9C3D0 #1F3A5F #2C4F7E #17212E #425166 #1F4E8C #DCE6F2 #B3261E',
    'sky': '#DCEBF7 #C8E0F2 #A6C8E2 #D9EAF7 #EAF4FB #B3CCDF #1B5E94 #174F7D #14293B #38536A #17609C #D6EAF9 #B3261E',
    'maroon': '#EFE6E4 #E3D5D2 #CBB5B1 #ECE1DF #F6EFED #D0C0BD #6E2B31 #87383F #2A1B1C #5E4648 #7A2E35 #F1DFDC #A3370A',
    'yuja': '#E9EAEB #DCDEE0 #C2C5C8 #E8EAEB #F1F2F3 #C4C7CA #33373B #4A4F54 #1D2022 #4B5055 #33506B #FBECC4 #A33A08',
}
_DARKS = {
    'cream': '#1D1B18 #26231F #3B362F #322E28 #2C2924 #4A443B #D9CDB8 #EADFCB #EDE7DC #B9AF9E #DCC79C #3F382D #F3B27A',
    'navy': '#171B21 #1F252E #323C49 #2A323E #252C36 #414C5A #A9C3E6 #C1D5F0 #E3E9F1 #A9B5C4 #9DC1F0 #2D3B4E #F4A79D',
    'sky': '#151C22 #1C262E #2E3D49 #263440 #222E38 #3D4E5B #8FC7EE #ABD6F4 #E1EBF2 #A5B7C4 #8FCBF5 #25404F #F4A79D',
    'maroon': '#1E1919 #282020 #413433 #352A2A #2E2625 #4D403F #E0A9AC #ECC0C2 #EFE4E3 #BEADAB #EDB4B6 #46302F #F3B27A',
    'yuja': '#1A1B1C #232527 #383B3E #2F3235 #292C2E #45494D #C6CBD0 #DADEE2 #E8EAEB #AEB3B8 #A9C8E4 #453B21 #F3B27A',
}

_DARK_PAPER = {'cream': '#211F1D', 'navy': '#1B2027', 'sky': '#192128', 'maroon': '#231D1D', 'yuja': '#1F2122'}


class P:
    """지금 디자인의 색. load()가 값을 채운다."""


def load(name):
    name = name if name in LABELS else DEFAULT
    for k, v in zip(_NAMES, (_DARKS if _DARK else _LIGHT)[name].split()):
        setattr(P, k, v)
    P.PAPER, P.DK_TEXT = (_DARK_PAPER[name], '#1A1A1A') if _DARK else ('#FFFFFF', '#FFFFFF')
    P.GO, P.GO_TEXT, P.GO_HOVER = P.DK, P.DK_TEXT, P.DK_HOVER
    P.TICK_BG, P.TICK, P.BAR = P.PAPER, P.DK, P.DK          # 체크 칸 · 고른 공문의 왼쪽 막대
    if name == 'yuja':
        P.GO, P.GO_TEXT, P.GO_HOVER = '#F5B82E', '#1D2022', '#FFC94D'
        P.TICK_BG, P.TICK, P.BAR = '#F5B82E', '#1D2022', '#F5B82E'
    P.ASK_BOX, P.ASK_LINE = ('#2E261B', '#8A6528') if _DARK else ('#FFF6EA', '#EBC28F')
    P.NAME = name
    return name


def current():
    from db import get_setting
    return get_setting(KEY) or DEFAULT


def color(c):
    """색 이름이면 지금 디자인의 색, 아니면 그대로."""
    return getattr(P, c, c)


def paint(w, qss):
    """qss: 색을 읽어 스타일을 만드는 함수. 디자인을 바꾸면 다시 부른다."""
    w._qss = qss
    w.setStyleSheet(qss())
    return w


def repaint(win):
    for w in [win] + win.findChildren(QWidget):
        if hasattr(w, '_qss'):
            w.setStyleSheet(w._qss())
        w.update()


def swatch(name, size):
    """메뉴에 놓는 작은 색 그림: 진한 색 · 바탕 · 흰 종이."""
    c = dict(zip(_NAMES, (_DARKS if _DARK else _LIGHT)[name].split()))
    icon = QIcon()
    for n in (1, 2, 3):
        pm = QPixmap(size * n, size * n)
        pm.setDevicePixelRatio(n)
        pm.fill(Qt.transparent)
        p = QPainter(pm)
        h = size * .72
        top = (size - h) / 2
        p.fillRect(QRectF(0, top, size, h), QColor(c['SIDE']))
        p.fillRect(QRectF(0, top, size * .36, h), QColor('#F5B82E' if name == 'yuja' else c['DK']))
        p.setPen(QColor(c['LINE']))
        p.drawRect(QRectF(.5, top + .5, size - 1, h - 1))
        p.end()
        icon.addPixmap(pm)
    return icon


load(DEFAULT)
