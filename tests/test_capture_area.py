"""공문 캡처 영역 기억하기 — 처음 한 번 드래그 · 다음부터 바로 캡처 · 메뉴에서 바꾸기."""
import sys

import pytest

pytest.importorskip('PyQt5')

import capture_area as ca

SCREENS = [(0, 0, 1920, 1080)]


def test_decide():
    assert ca.decide({'mode': 'saved', 'rect': None}, SCREENS) == 'first'
    assert ca.decide({'mode': 'saved', 'rect': [100, 100, 600, 200]}, SCREENS) == 'instant'
    assert ca.decide({'mode': 'saved', 'rect': [1800, 100, 600, 200]}, SCREENS) == 'moved'   # 화면 밖
    assert ca.decide({'mode': 'drag', 'rect': [100, 100, 600, 200]}, SCREENS) == 'drag'
    two = SCREENS + [(1920, 0, 1920, 1080)]
    assert ca.decide({'mode': 'saved', 'rect': [2000, 100, 600, 200]}, two) == 'instant'   # 둘째 화면


@pytest.fixture
def ed(tmp_path, monkeypatch):
    from unittest.mock import MagicMock
    sys.modules.setdefault('winreg', MagicMock())
    import db
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'ssnnote.db'))
    db.init_db()
    monkeypatch.setenv('APPDATA', str(tmp_path))
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    import ai_client
    monkeypatch.setattr(ai_client, 'load_ai_mode', lambda: 'none')
    import document_editor as de
    monkeypatch.setattr(de, 'load_ai_mode', lambda: 'none')
    monkeypatch.setattr(de.DocumentEditorWindow, '_STATE_FILE', str(tmp_path / 'st.json'))
    w = de.DocumentEditorWindow()
    w.show()
    app.processEvents()
    got = []
    monkeypatch.setattr(w, '_on_capture_complete', lambda pm: got.append(pm))
    yield w, got, app
    if getattr(w, '_overlay', None) is not None:
        w._overlay.close()
    if getattr(w, '_capture_flash', None) is not None:
        w._capture_flash.close()
    w.close()


def _drag(ov, a, b):
    from PyQt5.QtCore import QPoint, Qt, QEvent
    from PyQt5.QtGui import QMouseEvent
    ov.mousePressEvent(QMouseEvent(QEvent.MouseButtonPress, QPoint(*a), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
    ov.mouseMoveEvent(QMouseEvent(QEvent.MouseMove, QPoint(*b), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
    ov.grab()                                          # 안내 · 크기 글자 그리기
    ov.mouseReleaseEvent(QMouseEvent(QEvent.MouseButtonRelease, QPoint(*b), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))


def test_first_time_drag_saves_then_instant(ed):
    w, got, app = ed
    w._show_capture_overlay()
    assert w._capture_how == 'first' and w._overlay._banner[0].startswith('📌 처음 한 번만')
    _drag(w._overlay, (40, 30), (200, 90))
    assert len(got) == 1
    cfg = ca.load()
    assert cfg['rect'] == [35, 25, 171, 71] and cfg['mode'] == 'saved'
    w._show_capture_overlay()                          # 다음부터: 드래그 없이 바로
    assert w._capture_how == 'instant' and w._overlay is None
    assert len(got) == 2 and (got[1].width(), got[1].height()) == (171, 71)
    assert w._capture_flash is not None


def test_drag_mode_and_moved(ed):
    w, got, app = ed
    ca.save_rect((35, 25, 171, 71))
    ca.set_mode('drag')
    w._show_capture_overlay()
    assert w._capture_how == 'drag' and w._overlay._banner is None
    _drag(w._overlay, (10, 10), (60, 60))
    assert ca.load()['rect'] == [35, 25, 171, 71]          # 매번 드래그: 기억한 영역은 그대로
    ca.set_mode('saved')
    ca.save_rect((50000, 10, 100, 100))                     # 화면 밖 (모니터를 뺌)
    w._show_capture_overlay()
    assert w._capture_how == 'moved' and '화면 구성' in w._overlay._banner[0]


def test_define_only_saves(ed):
    w, got, app = ed
    w._start_capture(define=True)
    w._show_capture_overlay()
    assert w._capture_how == 'define'
    _drag(w._overlay, (20, 20), (120, 70))
    assert got == []                                        # 캡처(글자 읽기)는 하지 않음
    assert ca.load()['rect'] == [15, 15, 111, 61]
