"""ui/dashboard_dialog.py — 「오늘 한눈에 보기」 창.

지난 마감 / 오늘 마감 / 이번 주 개수, 급한 업무 목록, 예산 집행률을 한 장에 보여준다.
「유자 젤리」 디자인: 제목표시줄 없는 둥근 창 · 시간대 하늘 · 말랑한 숫자 칸 · 도넛 예산.
업무를 누르면 해당 메모 창에서 그 업무를 강조한다.
"""

from datetime import date, datetime

from PyQt5.QtCore import Qt, QPointF, QRectF, pyqtSignal
from PyQt5.QtGui import QColor, QFont, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap
from PyQt5.QtWidgets import (
    QCheckBox, QDialog, QFrame, QHBoxLayout, QLabel, QPushButton,
    QVBoxLayout, QWidget,
)

import dashboard
from db import get_budget_items_in_total, get_open_tasks, get_setting, set_setting
from .common import px

SHOW_ON_START_KEY = 'dashboard_on_start'
LAST_SHOWN_KEY = 'dashboard_last_shown'
_MAX_ROWS = 5

# 이 창의 글꼴: 앱 공통 Pretendard (없는 PC는 맑은 고딕)
_FONT_FAMILIES = ['Pretendard GOV', 'Pretendard', 'Malgun Gothic']
_FONT_STACK = ', '.join(f"'{f}'" for f in _FONT_FAMILIES)


def _font(pt, weight=QFont.Normal) -> QFont:
    f = QFont(_FONT_FAMILIES[0], 10)
    f.setFamilies(_FONT_FAMILIES)
    f.setPointSizeF(pt)
    f.setWeight(weight)
    return f


# ── 색 (유자 젤리) ──
class Y:
    BG = '#FFFBEF'          # 창 바탕 (크림)
    EDGE = '#F2DDB0'        # 창 테두리
    TEXT = '#3B2F22'
    SUB = '#7A6A55'
    WARM = '#A0763A'        # 작은 제목 · 링크
    LINE = '#FFF0CF'        # 흰 카드 테두리
    LINE_HI = '#FFD58A'
    ACCENT = '#FFB84D'      # 말풍선 테두리 · 체크 동그라미 · 화이팅 단추
    ACCENT_DK = '#E0952A'
    RING_BG = '#FFF1D6'
    RING = '#FFB52E'
    RING_WARN = '#F76707'
    RING_OVER = '#E03131'


# 숫자 칸 (바탕, 글자, 아이콘)
TILES = (('지난 마감', 'overdue', '#FFE3E3', '#C92A2A', 'ph.fire-fill'),
         ('오늘 마감', 'today', '#FFE8CC', '#D9480F', 'ph.alarm-fill'),
         ('이번 주', 'week', '#E3F4E8', '#2B8A3E', 'ph.leaf-fill'))
SECTIONS = (('지난 마감', 'overdue', '#E03131', 'ph.fire-fill'),
            ('오늘', 'today', '#E8590C', 'ph.alarm-fill'),
            ('이번 주', 'week', '#2B8A3E', 'ph.leaf-fill'),
            ('중요 · 기한 없음', 'important', '#E8A317', 'ph.star-fill'))
# D-day 알약 (바탕, 글자)
BADGE = {'overdue': ('#E03131', '#FFFFFF'), 'today': ('#FF8A3D', '#FFFFFF'),
         'soon': ('#FFE8CC', '#D9480F'), 'week': ('#FFF1D6', '#B0671A'), 'later': ('#F3EEE3', '#7A6A55')}


def sky_kind(now: datetime = None) -> str:
    """시간대 하늘: 아침(5~11시) · 낮(11~17시) · 노을(17~20시) · 밤."""
    h = (now or datetime.now()).hour
    if 5 <= h < 11:
        return 'morning'
    if 11 <= h < 17:
        return 'day'
    if 17 <= h < 20:
        return 'sunset'
    return 'night'


SKY = {'morning': '#FFE7A8', 'day': '#FFEBC2', 'sunset': '#FFD2B8', 'night': '#DCD6F5'}


def ring_color(pct: float) -> str:
    """도넛 색: 90% 미만 유자색 · 90% 이상 진한 주황 · 100% 이상 빨강."""
    return Y.RING_OVER if pct >= 100 else (Y.RING_WARN if pct >= 90 else Y.RING)


def _style():
    from .common import icon_png
    return f"""
    QWidget {{ font-family: {_FONT_STACK}; color: {Y.TEXT}; }}
    QLabel {{ background: transparent; }}
    QLabel#Eyebrow {{ color: {Y.WARM}; font-size: 9.5pt; font-weight: 600; }}
    QLabel#Title {{ font-size: 20pt; font-weight: 800; }}
    QLabel#Section {{ color: {Y.WARM}; font-size: 9.5pt; font-weight: 800; }}
    QLabel#Count {{ color: #C9B48E; font-size: 9pt; font-weight: 700; }}
    QLabel#Muted {{ color: {Y.SUB}; font-size: 9pt; }}
    QFrame#Card {{ background: #FFFFFF; border: 2px solid {Y.LINE}; border-radius: 20px; }}
    QPushButton#TaskRow {{ background: #FFFFFF; border: 2px solid {Y.LINE}; border-radius: 15px; text-align: left; padding: 0; }}
    QPushButton#TaskRow:hover {{ border-color: {Y.LINE_HI}; background: #FFFDF6; }}
    QPushButton#Cheer {{
        background: {Y.ACCENT}; color: #5A3E00; border: none; border-bottom: 3px solid {Y.ACCENT_DK};
        border-radius: 17px; padding: 7px 20px 6px; font-size: 10.5pt; font-weight: 800;
    }}
    QPushButton#Cheer:hover {{ background: #FFC266; }}
    QPushButton#Cheer:pressed {{ border-bottom-width: 1px; padding-top: 9px; }}
    QPushButton#Link {{ background: transparent; border: none; color: {Y.WARM}; padding: 2px 0;
        font-size: 9.5pt; font-weight: 800; text-align: left; }}
    QPushButton#Link:hover {{ color: #7A4A00; }}
    QPushButton#Close {{ background: transparent; border: none; border-radius: 12px; }}
    QPushButton#Close:hover {{ background: rgba(255,255,255,0.6); }}
    QCheckBox {{ color: {Y.SUB}; spacing: 7px; font-size: 9.5pt; background: transparent; }}
    QCheckBox::indicator {{ width: 15px; height: 15px; border: 2px solid {Y.ACCENT}; border-radius: 5px; background: #FFFFFF; }}
    QCheckBox::indicator:checked {{ background: {Y.ACCENT}; border-color: {Y.ACCENT};
        image: url({icon_png('ph.check-bold', '#FFFFFF', 14)}); }}
"""


# ── 유주 (상황마다 표정 · 말이 달라짐, 같은 상황이면 날마다 문장 · 그림을 번갈아) ──
YUJU_LINES = {
    'overdue': ('지난 마감이 <b>{n}개</b> 있어요 ㅠㅠ 이것부터 같이 끝내 봐요!',
                '앗, 지난 마감 <b>{n}개</b>! 하나씩 차근차근 해 봐요.',
                '지난 마감 <b>{n}개</b>가 기다려요. 오늘 정리해 볼까요?'),
    'today': ('오늘 마감 <b>{n}개</b>! 끝내고 나면 마음이 가벼워요.',
              '오늘 마감 <b>{n}개</b>, 할 수 있어요!',
              '오늘 끝낼 일 <b>{n}개</b>. 유주가 응원할게요!'),
    'week': ('이번 주 마감 <b>{n}개</b>. 가까운 것부터 미리 해 두면 편해요.',
             '이번 주에 <b>{n}개</b>가 있어요. 오늘 하나만 먼저 해 볼까요?',
             '이번 주 마감 <b>{n}개</b>, 미리 해 두면 금요일이 여유로워요.'),
    'important': ('중요 표시한 업무 <b>{n}개</b>, 틈날 때 챙겨 봐요.',
                  '마감은 없지만 중요한 일 <b>{n}개</b>가 있어요.'),
    'free': ('급한 일이 하나도 없어요. 잠깐 쉬어 가도 괜찮아요 ☕',
             '오늘은 여유로운 날이에요! 미뤄 둔 일을 해 봐도 좋아요.',
             '급한 업무 끝! 오늘도 잘하고 있어요.'),
}
YUJU_IMAGES = {'overdue': ('teary',), 'today': ('fighting',), 'week': ('analyze', 'go'),
               'important': ('analyze', 'go'), 'free': ('snap', 'hello')}


def yuju_greeting(now: datetime = None) -> str:
    h = (now or datetime.now()).hour
    if 5 <= h < 11:
        return '좋은 아침이에요!'
    if 11 <= h < 17:
        return '오후도 힘내요!'
    return '오늘도 수고 많았어요!'


def yuju_state(s: dict, now: datetime = None) -> dict:
    """오늘 상황 → {'kind', 'image', 'greeting', 'line'}. 같은 상황이면 날짜에 따라 문장 · 그림을 번갈아."""
    now = now or datetime.now()
    day = now.date().toordinal()
    for kind, key in (('overdue', 'overdue'), ('today', 'today'), ('week', 'week'), ('important', 'important')):
        n = len(s.get(key) or [])
        if n:
            break
    else:
        kind, n = 'free', 0
    lines, images = YUJU_LINES[kind], YUJU_IMAGES[kind]
    return {'kind': kind, 'image': images[day % len(images)], 'greeting': yuju_greeting(now),
            'line': lines[day % len(lines)].format(n=n)}


def yuju_pixmap(name: str, height: int, dpr: float = 1.0) -> QPixmap:
    """assets/yuju/{name}.png를 화면 배율에 맞게 (없으면 빈 그림)."""
    import os
    from .common import _base_path
    pm = QPixmap(os.path.join(_base_path(), 'assets', 'yuju', f'{name}.png'))
    if pm.isNull():
        return pm
    pm = pm.scaledToHeight(int(height * dpr), Qt.SmoothTransformation)
    pm.setDevicePixelRatio(dpr)
    return pm


class _Bubble(QWidget):
    """유주 말풍선: 흰 바탕 · 유자색 테두리 · 아래 옅은 그림자 · 왼쪽 꼬리 (tail=False면 꼬리 없음)."""
    EDGE = '#FFB84D'
    SHADE = '#FFE0A6'
    TAIL = 10

    def __init__(self, greeting: str, line: str, tail=True, parent=None):
        super().__init__(parent)
        self.tail = tail
        lay = QVBoxLayout(self)
        lay.setContentsMargins((self.TAIL if tail else 0) + 15, 11, 15, 15)
        lay.setSpacing(2)
        self.lbl_hi = QLabel(greeting)
        self.lbl_hi.setStyleSheet('color: #C2410C; font-size: 9.5pt; font-weight: 800;')
        self.lbl_line = QLabel(line.replace('<b>', '<b style="color:#E8590C">'))
        self.lbl_line.setTextFormat(Qt.RichText)
        self.lbl_line.setWordWrap(True)
        self.lbl_line.setStyleSheet('font-size: 10.5pt;')
        lay.addWidget(self.lbl_hi)
        lay.addWidget(self.lbl_line)

    def _path(self, dy=0.0):
        left = self.TAIL if self.tail else 1.5
        r = QRectF(self.rect()).adjusted(left, 1.5, -1.5, -5.5).translated(0, dy)
        path = QPainterPath()
        path.addRoundedRect(r, 18, 18)
        if self.tail:                                    # 꼬리: 유주 쪽(왼쪽 아래)
            t = QPainterPath()
            y = r.bottom() - 18
            t.moveTo(r.left() + 1, y - 8)
            t.lineTo(1, y + 2)
            t.lineTo(r.left() + 1, y + 6)
            t.closeSubpath()
            path = path.united(t)
        return path

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(self.SHADE))                  # 아래로 살짝 비치는 그림자 (말랑)
        p.drawPath(self._path(4))
        p.setPen(QPen(QColor(self.EDGE), 2.5))
        p.setBrush(QColor('#FFFFFF'))
        p.drawPath(self._path())
        p.end()


def should_show_on_start(today: date = None) -> bool:
    """하루 한 번만 — 설정이 켜져 있고 오늘 아직 안 보여줬으면 True."""
    today = today or date.today()
    return get_setting(SHOW_ON_START_KEY, '1') != '0' and get_setting(LAST_SHOWN_KEY, '') != today.isoformat()


class _JellyTile(QFrame):
    """말랑한 숫자 칸: 파스텔 바탕 + 아래쪽 진한 띠(젤리 두께), 아이콘 · 큰 숫자 · 이름이 가운데."""

    def __init__(self, label, value, bg, fg, icon, parent=None):
        super().__init__(parent)
        import qtawesome as qta
        self._bg = QColor(bg)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(6, 10, 6, 12)
        lay.setSpacing(0)
        ic = QLabel()
        ic.setPixmap(qta.icon(icon, color=fg).pixmap(px(20), px(20)))
        ic.setAlignment(Qt.AlignCenter)
        val = QLabel(f'{value:,}')
        val.setFont(_font(23, QFont.ExtraBold))
        val.setAlignment(Qt.AlignCenter)
        val.setStyleSheet(f'color: {fg};')
        lbl = QLabel(label)
        lbl.setAlignment(Qt.AlignCenter)
        lbl.setStyleSheet(f'color: {fg}; font-size: 9pt; font-weight: 700;')
        for w in (ic, val, lbl):
            lay.addWidget(w)
        self.icon_label, self.value_label, self.name_label = ic, val, lbl
        self.setAccessibleName(f'{label} {value}건')

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)
        r = QRectF(self.rect())
        p.setBrush(self._bg.darker(108))
        p.drawRoundedRect(r, 18, 18)
        p.setBrush(self._bg)
        p.drawRoundedRect(r.adjusted(0, 0, 0, -4), 18, 18)
        p.end()


class _Donut(QWidget):
    """예산 도넛: 쓴 비율만큼 유자색 고리, 가운데 「66% / 썼어요」 (100% 넘으면 빨강 「넘었어요」)."""

    def __init__(self, pct: float, parent=None):
        super().__init__(parent)
        self.pct = max(0.0, pct)
        self.setFixedSize(px(108), px(108))
        self.setAccessibleName(f'예산 집행률 {pct:.1f}%')

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        thick = px(15)
        r = QRectF(self.rect()).adjusted(thick / 2 + 1, thick / 2 + 1, -thick / 2 - 1, -thick / 2 - 1)
        pen = QPen(QColor(Y.RING_BG), thick)
        pen.setCapStyle(Qt.FlatCap)
        p.setPen(pen)
        p.drawEllipse(r)
        span = min(self.pct, 100.0) / 100.0 * 360
        if span > 0:
            pen = QPen(QColor(ring_color(self.pct)), thick)
            pen.setCapStyle(Qt.RoundCap if span < 360 else Qt.FlatCap)
            p.setPen(pen)
            p.drawArc(r, 90 * 16, -int(span * 16))         # 12시 방향에서 시계 방향
        color = ring_color(self.pct) if self.pct >= 90 else '#D9480F'
        p.setPen(QColor(color))
        p.setFont(_font(17, QFont.ExtraBold))
        w, mid = self.width(), self.height() / 2
        p.drawText(QRectF(0, mid - px(30), w, px(32)), Qt.AlignHCenter | Qt.AlignBottom, f'{self.pct:.0f}%')
        p.setPen(QColor(Y.WARM))
        p.setFont(_font(8.5, QFont.Bold))
        p.drawText(QRectF(0, mid + px(2), w, px(20)), Qt.AlignHCenter | Qt.AlignTop,
                   '넘었어요' if self.pct > 100 else '썼어요')
        p.end()


def _check_circle() -> QLabel:
    """할 일 앞 빈 동그라미 (장식)."""
    c = QLabel()
    d = px(20)
    c.setFixedSize(d, d)
    c.setStyleSheet(f'border: 2px solid {Y.ACCENT}; border-radius: {d // 2}px; background: #FFFFFF;')
    c.setAttribute(Qt.WA_TransparentForMouseEvents)
    return c


class DashboardDialog(QDialog):
    jump_requested = pyqtSignal(dict)   # 업무 클릭 → 해당 메모 창에서 강조
    open_budget = pyqtSignal()
    RADIUS = 26

    def __init__(self, parent=None, summary: dict = None, now: datetime = None):
        super().__init__(parent, Qt.Window | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint)
        self.setAttribute(Qt.WA_TranslucentBackground)   # 둥근 모서리 바깥은 비침 (제목표시줄 없음)
        self.setWindowTitle('오늘 한눈에 보기')
        self.setStyleSheet(_style())
        self.setFont(_font(10))
        self.setFixedWidth(px(470))
        self.sky = sky_kind(now)
        self.tiles = []
        self.rows = []
        self._drag = None
        s = summary if summary is not None else dashboard.build_summary(get_open_tasks(), get_budget_items_in_total())
        self._build(s, now)
        set_setting(LAST_SHOWN_KEY, date.today().isoformat())
        self.resize(self.width(), self.sizeHint().height())

    # ── 그리기: 둥근 크림 바탕 + 위쪽 시간대 하늘 + 해/달 ──
    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        r = QRectF(self.rect()).adjusted(1, 1, -1, -1)
        path = QPainterPath()
        path.addRoundedRect(r, self.RADIUS, self.RADIUS)
        grad = QLinearGradient(0, 0, 0, px(210))
        grad.setColorAt(0, QColor(SKY[self.sky]))
        grad.setColorAt(1, QColor(Y.BG))
        p.fillPath(path, QColor(Y.BG))
        p.fillPath(path, grad)
        p.save()
        p.setClipPath(path)
        p.setPen(Qt.NoPen)
        cx, cy, rad = r.right() - px(92), r.top() + px(48), px(26)
        if self.sky == 'night':                          # 달 + 별
            p.setBrush(QColor('#FFF6D5'))
            p.drawEllipse(QPointF(cx, cy), rad, rad)
            p.setBrush(QColor(SKY['night']))
            p.drawEllipse(QPointF(cx + rad * 0.55, cy - rad * 0.35), rad * 0.85, rad * 0.85)
            p.setBrush(QColor('#FFFFFF'))
            for dx, dy, sz in ((-70, -14, 3), (-40, 22, 2), (34, -26, 2.5), (-110, 10, 2)):
                p.drawEllipse(QPointF(cx + px(dx), cy + px(dy)), px(sz), px(sz))
        else:
            sun = {'morning': '#FFC94A', 'day': '#FFD24D', 'sunset': '#FF9A5A'}[self.sky]
            if self.sky == 'sunset':
                cy += px(14)
            glow = QColor(sun)
            glow.setAlpha(64)
            p.setBrush(glow)
            p.drawEllipse(QPointF(cx, cy), rad + px(9), rad + px(9))
            p.setBrush(QColor(sun))
            p.drawEllipse(QPointF(cx, cy), rad, rad)
        p.restore()
        p.setPen(QPen(QColor(Y.EDGE), 1.2))
        p.setBrush(Qt.NoBrush)
        p.drawPath(path)
        p.end()

    # ── 제목표시줄이 없으니 빈 곳을 끌어서 옮긴다 ──
    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            self._drag = e.globalPos() - self.frameGeometry().topLeft()
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        if self._drag is not None and e.buttons() & Qt.LeftButton:
            self.move(e.globalPos() - self._drag)
        super().mouseMoveEvent(e)

    def mouseReleaseEvent(self, e):
        self._drag = None
        super().mouseReleaseEvent(e)

    def _build(self, s: dict, now: datetime = None):
        import qtawesome as qta
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 20, 24, 20)
        root.setSpacing(14)

        # ── 머리말: 오늘 날짜 (오른쪽 위 ✕) ──
        top = QHBoxLayout()
        head = QVBoxLayout()
        head.setSpacing(1)
        eyebrow = QLabel('오늘 한눈에 보기')
        eyebrow.setObjectName('Eyebrow')
        import re
        title = QLabel(re.sub(r'\s*\((.)\)$', r' \1요일', s['date_label']))     # '11월 7일 (토)' → '11월 7일 토요일'
        title.setObjectName('Title')
        head.addWidget(eyebrow)
        head.addWidget(title)
        top.addLayout(head, 1)
        self.btn_x = QPushButton()
        self.btn_x.setObjectName('Close')
        self.btn_x.setIcon(qta.icon('ph.x-bold', color=Y.WARM))
        self.btn_x.setFixedSize(px(26), px(26))
        self.btn_x.setCursor(Qt.PointingHandCursor)
        self.btn_x.setToolTip('닫기 (Esc)')
        self.btn_x.clicked.connect(self.close)
        top.addWidget(self.btn_x, 0, Qt.AlignTop)
        root.addLayout(top)

        # ── 유주 + 말풍선 (급한 업무가 없으면 큰 유주는 아래에, 여기는 말풍선만) ──
        st = self.yuju = yuju_state(s, now)
        dpr = self.devicePixelRatioF() or 1.0
        yrow = QHBoxLayout()
        yrow.setSpacing(4)
        self.yuju_label = None
        if st['kind'] != 'free':
            self.yuju_label = QLabel()
            self.yuju_label.setPixmap(yuju_pixmap(st['image'], px(104), dpr))
            self.yuju_label.setAlignment(Qt.AlignBottom | Qt.AlignHCenter)
            yrow.addWidget(self.yuju_label, 0, Qt.AlignBottom)
        self.bubble = _Bubble(st['greeting'], st['line'], tail=st['kind'] != 'free')
        yrow.addWidget(self.bubble, 1, Qt.AlignVCenter)
        root.addLayout(yrow)

        # ── 말랑한 숫자 세 칸 ──
        stats = QHBoxLayout()
        stats.setSpacing(10)
        for label, key, bg, fg, icon in TILES:
            tile = _JellyTile(label, len(s[key]), bg, fg, icon)
            self.tiles.append(tile)
            stats.addWidget(tile, 1)
        root.addLayout(stats)

        # ── 업무 목록 ──
        shown = [(name, s[key], color, icon) for name, key, color, icon in SECTIONS if s.get(key)]
        if shown:
            lst = QVBoxLayout()
            lst.setSpacing(6)
            for i, (name, items, color, icon) in enumerate(shown):
                if i:
                    lst.addSpacing(6)
                hdr = QHBoxLayout()
                hdr.setSpacing(5)
                ic = QLabel()
                ic.setPixmap(qta.icon(icon, color=color).pixmap(px(15), px(15)))
                hdr.addWidget(ic)
                sec = QLabel(name)
                sec.setObjectName('Section')
                cnt = QLabel(str(len(items)))
                cnt.setObjectName('Count')
                hdr.addWidget(sec)
                hdr.addWidget(cnt)
                hdr.addStretch()
                lst.addLayout(hdr)
                for t in items[:_MAX_ROWS]:
                    lst.addWidget(self._task_row(t, overdue=(name == '지난 마감')))
                if len(items) > _MAX_ROWS:
                    more = QLabel(f'외 {len(items) - _MAX_ROWS}건 더 — 메모 창이나 달력에서 볼 수 있어요')
                    more.setObjectName('Muted')
                    more.setContentsMargins(10, 2, 0, 0)
                    lst.addWidget(more)
            root.addLayout(lst)
        else:
            root.addWidget(self._empty_state())

        # ── 예산: 도넛 + 남은 돈 ──
        b = s.get('budget')
        if b:
            card = QFrame()
            card.setObjectName('Card')
            row = QHBoxLayout(card)
            row.setContentsMargins(18, 14, 18, 14)
            row.setSpacing(18)
            self.donut = _Donut(b['pct'])
            row.addWidget(self.donut)
            col = QVBoxLayout()
            col.setSpacing(2)
            k = QHBoxLayout()
            k.setSpacing(5)
            kic = QLabel()
            kic.setPixmap(qta.icon('ph.wallet-fill', color=Y.WARM).pixmap(px(15), px(15)))
            klb = QLabel('예산 남은 돈')
            klb.setObjectName('Section')
            k.addWidget(kic)
            k.addWidget(klb)
            k.addStretch()
            col.addLayout(k)
            over = b['remaining'] < 0
            val = QLabel(f"{dashboard.format_won(-b['remaining'])} 넘었어요" if over else dashboard.format_won(b['remaining']))
            val.setFont(_font(19, QFont.ExtraBold))
            val.setStyleSheet(f"color: {Y.RING_OVER if over else Y.TEXT};")
            col.addWidget(val)
            detail = QLabel(f"{dashboard.format_won(b['allocated'])} 중 {dashboard.format_won(b['spent'])} 썼어요")
            detail.setObjectName('Muted')
            col.addWidget(detail)
            col.addSpacing(4)
            btn_budget = QPushButton('예산 창 열기 ›')
            btn_budget.setObjectName('Link')
            btn_budget.setCursor(Qt.PointingHandCursor)
            btn_budget.clicked.connect(self.open_budget.emit)
            col.addWidget(btn_budget, 0, Qt.AlignLeft)
            row.addLayout(col, 1)
            self.budget_labels = (val, detail)
            root.addWidget(card)

        # ── 아래: 하루 한 번 보기 · 오늘도 화이팅! (닫기) ──
        foot = QHBoxLayout()
        self.chk_start = QCheckBox('하루 한 번, 앱을 켤 때 보기')
        self.chk_start.setChecked(get_setting(SHOW_ON_START_KEY, '1') != '0')
        self.chk_start.toggled.connect(lambda on: set_setting(SHOW_ON_START_KEY, '1' if on else '0'))
        foot.addWidget(self.chk_start)
        foot.addStretch()
        self.btn_close = QPushButton('오늘도 화이팅!')
        self.btn_close.setObjectName('Cheer')
        self.btn_close.setCursor(Qt.PointingHandCursor)
        self.btn_close.setDefault(True)
        self.btn_close.setToolTip('닫기')
        self.btn_close.clicked.connect(self.close)
        foot.addWidget(self.btn_close)
        root.addLayout(foot)

    def _empty_state(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(0, 4, 0, 8)
        lay.setSpacing(6)
        ic = QLabel()                                     # 큰 유주 (찰칵! / 반가워!)
        st = getattr(self, 'yuju', None) or {'image': 'snap'}
        ic.setPixmap(yuju_pixmap(st['image'], px(140), self.devicePixelRatioF() or 1.0))
        ic.setAlignment(Qt.AlignCenter)
        self.empty_yuju = ic
        t = QLabel('급한 업무가 없어요')
        t.setFont(_font(11, QFont.Bold))
        t.setAlignment(Qt.AlignCenter)
        sub = QLabel('메모 창에서 업무에 마감일을 넣으면 여기에 모여요.')
        sub.setObjectName('Muted')
        sub.setAlignment(Qt.AlignCenter)
        for x in (ic, t, sub):
            lay.addWidget(x)
        return w

    def _task_row(self, t: dict, overdue=False) -> QPushButton:
        """업무 한 줄 (흰 둥근 칸): ○ · ★ · 이름 · 오른쪽 D-day 알약(시각 함께). 누르면 메모 창에서 그 업무를 보여준다."""
        import qtawesome as qta
        btn = QPushButton()
        btn.setObjectName('TaskRow')
        btn.setCursor(Qt.PointingHandCursor)
        lay = QHBoxLayout(btn)
        lay.setContentsMargins(12, 7, 10, 7)
        lay.setSpacing(8)
        lay.addWidget(_check_circle())
        star = QLabel()                        # ★ 자리는 고정 (중요하지 않은 줄도 같은 폭 → 이름 줄이 맞음)
        star.setFixedWidth(px(14))
        star.setAttribute(Qt.WA_TransparentForMouseEvents)
        if t.get('priority'):
            star.setPixmap(qta.icon('ph.star-fill', color='#E8A317').pixmap(px(13), px(13)))
        lay.addWidget(star)
        name = QLabel(t.get('name') or '')
        name.setStyleSheet('font-size: 10.5pt;')
        name.setTextInteractionFlags(Qt.NoTextInteraction)
        name.setAttribute(Qt.WA_TransparentForMouseEvents)
        lay.addWidget(name, 1)
        dday = t.get('dday') or ''
        text = ' '.join(x for x in (dday, t.get('time') or '') if x)
        if text:
            if overdue:
                tone = 'overdue'
            elif dday in ('D-day', '오늘') or '시간' in dday:
                tone = 'today'
            elif dday.startswith('D-') and dday[2:].isdigit():
                n = int(dday[2:])
                tone = 'soon' if n <= 3 else ('week' if n <= 7 else 'later')
            else:
                tone = 'later'
            bg, fg = BADGE[tone]
            badge = QLabel(text)
            badge.setStyleSheet(f'background: {bg}; color: {fg}; border-radius: 10px; padding: 2px 9px;'
                                ' font-size: 8.5pt; font-weight: 800;')
            badge.setAttribute(Qt.WA_TransparentForMouseEvents)
            lay.addWidget(badge)
            btn.badge = badge
        btn.name_label = name
        self.rows.append(btn)
        btn.setMinimumHeight(px(40))
        btn.setToolTip('눌러서 메모 창에서 보기')
        btn.setAccessibleName(f"{dday} {t.get('name', '')}")
        btn.clicked.connect(lambda: self.jump_requested.emit(t))
        return btn
