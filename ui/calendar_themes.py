"""ui/calendar_themes.py — 달력의 달마다 다른 수채화 색표 · 배경 그림 · 번진 종이 칸 그리기.
그림은 assets/calendar/NN_main.jpg(달력 쪽) · NN_side.jpg(오른쪽 패널). 만드는 법은 docs/design/calendar."""
import math
import os
import random

from PyQt5.QtCore import QPointF, QRectF, Qt
from PyQt5.QtGui import QBrush, QColor, QImage, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap

from .common import _base_path, px

THEME_KEY = 'calendar_theme'                # 'auto'(보고 있는 달의 그림) 또는 '1'~'12'(하나로 고정)

_FIELDS = ('name', 'ink', 'line', 'weekend', 'sun', 'sat', 'today', 'today_line', 'blob', 'blob_text',
           'chip', 'dot', 'accent')
# 이름 · 글자 · 칸 선 · 주말 칸 · 일요일 · 토요일 · 오늘 칸 · 오늘 테두리 · 오늘 번짐 · 그 위 글자 · 업무 바탕 · 업무 점 · 강조
_ROWS = {
    1: ('눈 마을', '#2F3E5C', '#A9BFE2', '#E9F0FB', '#A5284A', '#24528F', '#FFF6DC',
        '#E3BD62', '#FFE6A3', '#5A4300', '#DFE9F8', '#7FA0D3', '#7FA0D3'),
    2: ('매화와 동박새', '#43373F', '#C9B3BD', '#F3ECEF', '#A5284A', '#24528F', '#FFECEF',
        '#DE8297', '#F6BCC8', '#6E1F38', '#ECE4EA', '#A08A99', '#A08A99'),
    3: ('새싹 언덕', '#3D4A2C', '#BFCF97', '#F2F6DF', '#A5284A', '#24528F', '#FFF5CC',
        '#E6B93E', '#FFE07A', '#5A4300', '#E6F1D2', '#85B45C', '#85B45C'),
    4: ('꽃비 연못', '#2F4A4C', '#9CCBC3', '#EAF6F1', '#A92B4C', '#3F78A6', '#FFEFF3',
        '#E79AB0', '#F7BFCD', '#6E1F38', '#DDF0EA', '#79B5AA', '#3E8C86'),
    5: ('초록 들판', '#28483F', '#9CCFBB', '#E8F6EE', '#A5284A', '#24528F', '#FFEDEF',
        '#EC8D9C', '#F9C0CA', '#6E1F38', '#DAF1E2', '#66B48B', '#66B48B'),
    6: ('수국과 개구리', '#333A5E', '#AEB4DE', '#ECEDF9', '#A5284A', '#24528F', '#FFF4D4',
        '#E5AF45', '#FBDB8C', '#5A4300', '#E0E4F6', '#8290D2', '#8290D2'),
    7: ('바닷속', '#1F4058', '#93C6DC', '#E3F3F8', '#A5284A', '#24528F', '#FFF0E2',
        '#F0A070', '#FFCBA6', '#6B2F0C', '#D6EDF5', '#58A9C9', '#58A9C9'),
    8: ('구름 섬', '#43405E', '#C3B5DE', '#F6EEF9', '#AE2C48', '#2C5C99', '#FFF3E4',
        '#F0A67C', '#FFC9A3', '#6B2F0C', '#EAE3F6', '#A493CE', '#7A6BB5'),
    9: ('달빛 산수', '#3A3654', '#A9A2CC', '#EDEAF8', '#A5304F', '#2F5794', '#FFF6D6',
        '#D9B65C', '#FFE9A6', '#5A4300', '#E3E0F3', '#8C84BC', '#6C63A8'),
    10: ('단풍 숲', '#4F3228', '#DDB594', '#FBF0E2', '#A5284A', '#24528F', '#FFEBDB',
        '#E07B46', '#FAB88C', '#6B2A0A', '#F6E5D3', '#BF8A62', '#BF8A62'),
    11: ('유자밭과 유주', '#46402F', '#CFC29A', '#F6F2E2', '#A5284A', '#24528F', '#FFF3C4',
        '#E3A928', '#FBD566', '#543D00', '#EEE9D4', '#A79A66', '#A79A66'),
    12: ('오로라와 북극곰', '#2D3560', '#A5B0E0', '#E8ECFA', '#A5284A', '#24528F', '#E6FAF1',
        '#5FC3A0', '#A9EBD0', '#0F4A38', '#E0E5F8', '#7F8FD6', '#7F8FD6'),
}
THEMES = {m: dict(zip(_FIELDS, row)) for m, row in _ROWS.items()}


def load_mode() -> str:
    try:
        from db import get_setting
        v = get_setting(THEME_KEY, 'auto')
    except Exception:
        v = 'auto'
    return v if v == 'auto' or v in {str(m) for m in THEMES} else 'auto'


def theme_month(mode: str, viewed_month: int) -> int:
    """지금 쓸 그림의 달: 매달 바뀌기면 보고 있는 달, 아니면 고정한 달."""
    return viewed_month if mode == 'auto' else int(mode)


def mix(a, b, k) -> str:
    """색 a를 b 쪽으로 k(0~1)만큼 섞는다."""
    a, b = QColor(a), QColor(b)
    return QColor(*(int(round(x + (y - x) * k)) for x, y in
                    ((a.red(), b.red()), (a.green(), b.green()), (a.blue(), b.blue())))).name()


# ── 배경 그림 ────────────────────────────────────────────────
_images = {}                                # (달, 'main' | 'side') → QImage (최근 것 몇 장만)
_scaled = {}                                # (달, 종류, 폭, 높이, 배율) → QPixmap


def art_path(month, kind):
    return os.path.join(_base_path(), 'assets', 'calendar', f'{month:02d}_{kind}.jpg')


def _image(month, kind):
    key = (month, kind)
    if key not in _images:
        while len(_images) >= 4:
            _images.pop(next(iter(_images)))
        _images[key] = QImage(art_path(month, kind))
    return _images[key]


def _paint_main(p, img, w, h):
    """달력 쪽: 찌그러뜨리지 않고 창을 덮는다. 창이 그림보다 납작하면 위쪽(하늘)은 위에, 아래쪽(산)은 아래에
    맞추고 겹치는 가운데를 부드럽게 섞는다. 좁으면 양옆을 잘라 낸다."""
    iw, ih = img.width(), img.height()
    k = max(w / iw, h / ih)
    if ih * k <= h + 1:
        cut = (iw - w / k) / 2
        p.drawImage(QRectF(0, 0, w, h), img, QRectF(cut, 0, w / k, ih))
        return
    src_h = h / k
    p.drawImage(QRectF(0, 0, w, h), img, QRectF(0, 0, iw, src_h))
    low = QImage(w, h, QImage.Format_ARGB32_Premultiplied)
    low.fill(Qt.transparent)
    q = QPainter(low)
    q.setRenderHint(QPainter.SmoothPixmapTransform)
    q.drawImage(QRectF(0, 0, w, h), img, QRectF(0, ih - src_h, iw, src_h))
    g = QLinearGradient(0, h * .3, 0, h * .72)
    g.setColorAt(0, QColor(0, 0, 0, 0))
    g.setColorAt(1, QColor(0, 0, 0, 255))
    q.setCompositionMode(QPainter.CompositionMode_DestinationIn)
    q.fillRect(0, 0, w, h, QBrush(g))
    q.end()
    p.drawImage(0, 0, low)


SIDE_SPLIT = 0.40                           # 패널 그림에서 위쪽 하늘(늘여도 되는 곳)이 차지하는 비율


def _paint_side(p, img, w, h):
    """패널 쪽: 그림(아래)은 폭에 맞춰 비율 그대로 바닥에 붙이고, 그 위 하늘만 남은 높이만큼 늘인다."""
    iw, ih = img.width(), img.height()
    split = int(ih * SIDE_SPLIT)
    low_h = int(round((ih - split) * w / iw))
    top_h = h - low_h
    if top_h <= 0:                                       # 아주 납작한 창: 아래쪽만
        p.drawImage(QRectF(0, 0, w, h), img, QRectF(0, ih - h * iw / w, iw, h * iw / w))
        return
    p.drawImage(QRectF(0, 0, w, top_h), img, QRectF(0, 0, iw, split))
    p.drawImage(QRectF(0, top_h, w, low_h), img, QRectF(0, split, iw, ih - split))


def paint_art(painter, widget, month, kind):
    """위젯을 그 달의 그림으로 채운다. 크기가 그대로면 만들어 둔 것을 다시 쓴다."""
    w, h, dpr = widget.width(), widget.height(), widget.devicePixelRatioF()
    if w <= 0 or h <= 0:
        return
    key = (month, kind, w, h, dpr)
    pm = _scaled.get(key)
    if pm is None:
        W, H = int(round(w * dpr)), int(round(h * dpr))
        pm = QPixmap(W, H)
        t = THEMES[month]
        pm.fill(QColor(t['weekend']))
        img = _image(month, kind)
        if not img.isNull():
            q = QPainter(pm)
            q.setRenderHint(QPainter.SmoothPixmapTransform)
            small = _pre_shrink(img, W, H)
            (_paint_main if kind == 'main' else _paint_side)(q, small, W, H)
            q.end()
        pm.setDevicePixelRatio(dpr)
        while len(_scaled) >= 4:
            _scaled.pop(next(iter(_scaled)))
        _scaled[key] = pm
    painter.drawPixmap(0, 0, pm)


def _pre_shrink(img, W, H):
    """절반보다 작게 줄일 때 계단이 생기지 않게 먼저 부드럽게 줄인다."""
    k = max(W / img.width(), H / img.height())
    if k >= .75:
        return img
    return img.scaledToWidth(max(1, int(img.width() * k + 1)), Qt.SmoothTransformation)


# ── 번진 종이 칸 ─────────────────────────────────────────────
def wash_path(r: QRectF, radius, seed, amp=None) -> QPainterPath:
    """가장자리가 살짝 울퉁불퉁한 둥근 네모. 같은 seed면 늘 같은 모양."""
    amp = px(10) / 10 * 1.15 if amp is None else amp
    base = QPainterPath()
    base.addRoundedRect(r, radius, radius)
    length = base.length()
    n = max(16, int(length / max(5, px(9))))
    rnd = random.Random(seed)
    k1, k2, a, b = rnd.randint(4, 7), rnd.randint(9, 14), rnd.random() * 6.28, rnd.random() * 6.28
    pts, c = [], r.center()
    for i in range(n):
        t = i / n
        q = base.pointAtPercent(t)
        d = amp * (.62 * math.sin(k1 * t * 6.2832 + a) + .38 * math.sin(k2 * t * 6.2832 + b)) - amp * .4
        vx, vy = q.x() - c.x(), q.y() - c.y()
        m = math.hypot(vx, vy) or 1
        pts.append(QPointF(q.x() + vx / m * d, q.y() + vy / m * d))
    path = QPainterPath((pts[-1] + pts[0]) / 2)
    for i, q in enumerate(pts):
        path.quadTo(q, (q + pts[(i + 1) % n]) / 2)
    path.closeSubpath()
    return path


def paint_wash(p, rect, fill, line, seed, radius=None, base=0, edge=1.0, border=None, border_w=0, amp=None):
    """물감이 번진 종이 한 장: 아래 두께(base) → 바탕 → 가장자리로 갈수록 짙은 물감 → (있으면) 또렷한 테두리."""
    p.save()
    p.setRenderHint(QPainter.Antialiasing)
    r = QRectF(rect).adjusted(px(1), px(1), -px(1), -px(1) - base)
    path = wash_path(r, px(12) if radius is None else radius, seed, amp)
    if base:
        p.setPen(Qt.NoPen)
        c = QColor(line)
        c.setAlpha(190)
        p.setBrush(c)
        p.drawPath(path.translated(0, base).subtracted(path))
    p.fillPath(path, fill if isinstance(fill, QColor) else QColor(fill))
    if edge:
        p.save()
        p.setClipPath(path)
        p.setBrush(Qt.NoBrush)
        for w, al in ((16, 14), (11, 18), (7, 24), (3.5, 34)):
            c = QColor(line)
            c.setAlpha(int(al * edge))
            p.setPen(QPen(c, px(10) / 10 * w))
            p.drawPath(path)
        p.restore()
    c = QColor(border or line)
    c.setAlpha(255 if border else 120)
    p.setPen(QPen(c, border_w or 1))
    p.setBrush(Qt.NoBrush)
    p.drawPath(path)
    p.restore()


def alpha(color, a) -> QColor:
    c = QColor(color)
    c.setAlpha(a)
    return c
