"""캡처 화면: 놓은 뒤 크기 다듬기 · 지난 영역 미리 띄우기 · 메뉴 설정."""
import sys

import pytest

pytest.importorskip('PyQt5')


@pytest.fixture
def env(tmp_path, monkeypatch):
    from unittest.mock import MagicMock
    sys.modules.setdefault('winreg', MagicMock())
    import db
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'ssnnote.db'))
    db.init_db()
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    made = []
    yield app, made
    for w in made:
        w.close()


def _ev(kind, x, y):
    from PyQt5.QtCore import QPoint, Qt, QEvent
    from PyQt5.QtGui import QMouseEvent
    t = {'press': QEvent.MouseButtonPress, 'move': QEvent.MouseMove, 'release': QEvent.MouseButtonRelease,
         'dbl': QEvent.MouseButtonDblClick}[kind]
    return QMouseEvent(t, QPoint(x, y), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier)


def _drag(ov, a, b):
    ov.mousePressEvent(_ev('press', *a))
    ov.mouseMoveEvent(_ev('move', *b))
    ov.grab()                                              # 그리기 (안내 · 크기 · 손잡이 · 단추)
    ov.mouseReleaseEvent(_ev('release', *b))


def _overlay(env, **kw):
    from PyQt5.QtGui import QPixmap, QColor
    from capture import ScreenCaptureOverlay
    app, made = env
    shot = QPixmap(800, 600)
    shot.fill(QColor('white'))
    ov = ScreenCaptureOverlay(shot, **kw)
    got, cancel = [], []
    ov.region_captured.connect(got.append)
    ov.cancelled.connect(lambda: cancel.append(1))
    made.append(ov)
    return ov, got, cancel


def test_adjust_stops_then_resize_move_enter(env):
    from PyQt5.QtCore import Qt, QRect
    from PyQt5.QtGui import QKeyEvent
    from PyQt5.QtCore import QEvent
    ov, got, _c = _overlay(env, adjust=True)
    _drag(ov, (100, 100), (300, 200))
    assert got == [] and ov._sel == QRect(100, 100, 201, 101)           # 멈춤: 아직 캡처 안 함
    _drag(ov, (300, 200), (400, 250))                                   # 오른쪽 아래 손잡이로 크기
    assert ov._sel == QRect(100, 100, 301, 151)
    _drag(ov, (200, 150), (220, 160))                                   # 안쪽을 끌어 옮기기
    assert ov._sel == QRect(120, 110, 301, 151)
    ov.grab()
    ov.keyPressEvent(QKeyEvent(QEvent.KeyPress, Qt.Key_Return, Qt.NoModifier))
    assert len(got) == 1 and (got[0].width(), got[0].height()) == (301, 151)   # 보이는 네모 그대로 (여백 없음)
    assert ov.chosen_rect.getRect()[2:] == (301, 151)


def test_adjust_outside_drag_redraws_and_double_click(env):
    from PyQt5.QtCore import QRect
    ov, got, _c = _overlay(env, adjust=True)
    _drag(ov, (100, 100), (200, 150))
    _drag(ov, (500, 400), (600, 450))                                   # 바깥을 드래그: 새로 그리기
    assert ov._sel == QRect(500, 400, 101, 51) and got == []
    ov.mouseDoubleClickEvent(_ev('dbl', 550, 420))
    assert len(got) == 1


def test_adjust_buttons(env):
    ov, got, cancel = _overlay(env, adjust=True)
    _drag(ov, (100, 100), (300, 200))
    c, ok, _f = ov._button_rects(ov._sel)
    ov.mousePressEvent(_ev('press', ok.center().x(), ok.center().y()))
    assert len(got) == 1
    ov2, got2, cancel2 = _overlay(env, adjust=True)
    _drag(ov2, (100, 100), (300, 200))
    c, ok, _f = ov2._button_rects(ov2._sel)
    ov2.mousePressEvent(_ev('press', c.center().x(), c.center().y()))
    assert got2 == [] and cancel2 == [1]


def test_preset_and_instant_mode(env):
    from PyQt5.QtCore import QRect
    ov, got, _c = _overlay(env, adjust=True, preset=QRect(50, 60, 200, 100))
    assert ov._sel == QRect(50, 60, 200, 100)
    ov.grab()
    ov2, got2, _c2 = _overlay(env, adjust=False, preset=QRect(50, 60, 200, 100))
    assert ov2._sel is None                                             # 놓자마자 캡처: 미리 띄우지 않음
    _drag(ov2, (100, 100), (160, 130))
    assert (got2[0].width(), got2[0].height()) == (61, 31)              # 다듬기와 같게: 그린 네모 그대로


def test_open_overlay_remembers_per_kind(env):
    import capture_area as ca
    from capture import open_overlay
    app, made = env
    ov = open_overlay('doc')
    made.append(ov)
    assert ov._adjust and ov._sel is None
    _drag(ov, (40, 30), (200, 90))
    ov._finish(ov._sel)
    assert ca.load()['rects'] == {'doc': [40, 30, 161, 61]}
    ov = open_overlay('doc')                                            # 다음번: 지난 영역이 미리
    made.append(ov)
    assert ov._sel.getRect() == (40, 30, 161, 61)
    shot = open_overlay('shot')                                         # 다른 캡처는 따로
    made.append(shot)
    assert shot._sel is None
    ca.set_option('remember', False)
    ov = open_overlay('doc')
    made.append(ov)
    assert ov._sel is None
    ca.set_option('adjust', False)
    ov = open_overlay('doc')
    made.append(ov)
    assert not ov._adjust
    ca.clear_rects()
    assert ca.load()['rects'] == {}


def test_load_migrates_v388(env):
    import json
    import db
    import capture_area as ca
    db.set_setting(ca.SETTING_KEY, json.dumps({'mode': 'saved', 'rect': [1, 2, 300, 100]}))
    cfg = ca.load()
    assert cfg['adjust'] and cfg['remember'] and cfg['rects'] == {'doc': [1, 2, 300, 100]}
    assert ca.fits_screens([1, 2, 300, 100], [(0, 0, 800, 600)])
    assert not ca.fits_screens([700, 2, 300, 100], [(0, 0, 800, 600)])
