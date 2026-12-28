"""달력 그림: 달마다 바뀌는 수채화 · 하나로 고정 · 창 크기에 맞춰 그리기."""
import os
import sys
import unittest.mock as um
from datetime import date

import pytest

pytest.importorskip('PyQt5')
os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')


@pytest.fixture
def env(tmp_path, monkeypatch):
    import db
    if sys.platform != 'win32':
        monkeypatch.setitem(sys.modules, 'winreg', um.MagicMock())
    monkeypatch.setenv('APPDATA', str(tmp_path))
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'ssnnote.db'))
    db.init_db()
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    yield db, app


def _cal(app):
    from ui.calendar_view import NativeCalendarDialog
    cal = NativeCalendarDialog([], None)
    cal.show()
    app.processEvents()
    return cal


def _contrast(a, b):
    from PyQt5.QtGui import QColor

    def lum(c):
        c = QColor(c)
        v = [x / 12.92 if x <= .03928 else ((x + .055) / 1.055) ** 2.4 for x in (c.redF(), c.greenF(), c.blueF())]
        return .2126 * v[0] + .7152 * v[1] + .0722 * v[2]
    hi, lo = sorted((lum(a), lum(b)), reverse=True)
    return (hi + .05) / (lo + .05)


def test_twelve_months_have_art_and_readable_colors(env):
    from PyQt5.QtGui import QImage
    from ui import calendar_themes as ct
    assert sorted(ct.THEMES) == list(range(1, 13))
    for m, t in ct.THEMES.items():
        for kind in ('main', 'side'):
            assert not QImage(ct.art_path(m, kind)).isNull(), (m, kind)
        for fg, bg in (('ink', 'weekend'), ('ink', 'chip'), ('blob_text', 'blob'), ('sun', 'weekend'), ('blob_text', 'today')):
            assert _contrast(t[fg], t[bg]) >= 4.5, (m, fg, bg)
        assert _contrast(t['sat'], t['weekend']) >= 4, m


def test_art_is_bundled():
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    with open(os.path.join(root, 'SSNnote.spec'), encoding='utf-8') as f:
        assert "('assets/calendar', 'assets/calendar')" in f.read()


def test_theme_follows_viewed_month(env):
    db, app = env
    from ui.calendar_view import CR
    cal = _cal(app)
    assert cal._theme_mode == 'auto' and CR.MONTH == date.today().month
    for _ in range(12):
        cal._next_month()
        app.processEvents()
        assert CR.MONTH == cal._current_date.month
        cal.grab()
    cal._prev_month()
    assert CR.MONTH == cal._current_date.month
    cal.close()


def test_pin_one_theme_and_remember(env):
    db, app = env
    from ui import calendar_themes as ct
    from ui.calendar_view import CR
    cal = _cal(app)
    cal.set_theme_mode(11)
    assert CR.MONTH == 11 and db.get_setting(ct.THEME_KEY) == '11'
    cal._next_month()
    assert CR.MONTH == 11                                    # 달을 넘겨도 그대로
    cal.set_theme_mode('없는 그림')
    assert cal._theme_mode == '11'
    cal.close()
    cal2 = _cal(app)
    assert cal2._theme_mode == '11' and CR.MONTH == 11       # 다시 열어도 그대로
    cal2.set_theme_mode('auto')
    assert CR.MONTH == cal2._current_date.month
    cal2.close()
    db.set_setting(ct.THEME_KEY, '99')
    assert ct.load_mode() == 'auto'                          # 이상한 값이면 매달 바뀌기


def test_art_covers_any_size(env):
    """창이 넓든 좁든 그림이 빈 곳 없이 덮고, 패널 그림은 폭 비율 그대로 바닥에 붙는다."""
    from PyQt5.QtGui import QImage, QPainter, qAlpha
    from ui import calendar_themes as ct
    for kind, sizes in (('main', ((600, 600), (869, 760), (2100, 1100), (500, 1200))),
                        ('side', ((300, 600), (420, 1400), (300, 300)))):
        src = QImage(ct.art_path(9, kind))
        for w, h in sizes:
            im = QImage(w, h, QImage.Format_ARGB32_Premultiplied)
            im.fill(0)
            p = QPainter(im)
            (ct._paint_main if kind == 'main' else ct._paint_side)(p, src, w, h)
            p.end()
            for x in (0, w // 2, w - 1):
                for y in (0, h // 3, h // 2, h * 2 // 3, h - 1):
                    assert qAlpha(im.pixel(x, y)) >= 250, (kind, w, h, x, y)


def test_header_never_overlaps_and_panel_is_ratio(env):
    db, app = env
    from ui.calendar_view import PANEL_FRAC
    from ui.common import px
    cal = _cal(app)
    for w in (px(900), px(1180), px(1500)):
        cal.resize(w, px(700))
        app.processEvents()
        hd = cal._header
        assert hd._left.geometry().right() < hd._center.x()
        assert hd._center.geometry().right() < hd._right.x()
        assert cal._panel.width() == max(px(300), min(px(420), int(cal.width() * PANEL_FRAC)))
    cal.close()


def test_crowded_cell_shows_only_more_label(env):
    """글자를 아주 크게 해서 칸이 빠듯하면 업무와 「+N개 더」가 겹치지 않는다."""
    db, app = env
    from ui import calendar_view as cv
    wid = db.get_first_window_id()
    for i in range(3):
        db.add_task(wid, f'방과후 강사 계약서 품의 {i}', date.today().isoformat())
    cal = _cal(app)
    cal.set_task_scale(1.5)
    cal.set_text_scale(1.5)
    app.processEvents()
    cell = next(c for c in cal.findChildren(cv.DayCellWidget) if c.date_str == date.today().isoformat() and not c.isHidden())
    cell.setFixedSize(cv.px(90), cell.day_label.height() + cv.chip_height(1) + cv.px(18))
    app.processEvents()
    assert cell._plan() == [] and cell._hidden_count == 3
    cal.close()


def test_add_button_text_is_vertically_centered(env):
    """[＋ 이 날에 업무 추가]: 실제로 그려진 글자의 위 · 아래 여백이 같다 (글자 크기를 바꿔도)."""
    db, app = env
    cal = _cal(app)
    b = cal._panel._btn_add
    from PyQt5.QtGui import QFontInfo
    assert QFontInfo(b.font()).family().startswith('Pretendard')      # 작은 글자는 주아 대신 (ㄹ 받침 뭉개짐)
    for pt in (11, 14, 18):
        f = b.font()
        f.setPointSizeF(pt)
        b.setFont(f)
        app.processEvents()
        ink = b.ink_rect()
        top = b.baseline() + ink.top()
        assert abs(top - (b.height() - top - ink.height())) <= 1
        assert ink.height() < b.height()
    cal.close()
