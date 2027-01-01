"""공문 처리 소개 영상 — 업무 목록 위 한 줄로 묻기 · 다른 안내를 기다리기 · 다시 보기."""
import pytest

pytest.importorskip('PyQt5')
from PyQt5.QtCore import Qt
from PyQt5.QtTest import QTest

import db
from ui import intro_video as V
from ui import onboarding


@pytest.fixture
def win(tmp_path, monkeypatch):
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'm.db'))
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path), raising=False)
    db.init_db()
    video = tmp_path / 'v.mp4'
    video.write_bytes(b'x')
    monkeypatch.setattr(V, 'VIDEO', str(video))
    monkeypatch.setattr(onboarding, '_ACTIVE', [])
    from window import MemoWindow
    w = MemoWindow(db.get_first_window_id())
    w._open_windows = [w]
    w.resize(560, 500)
    w.show()
    w.opened = []
    monkeypatch.setattr(V.QDesktopServices, 'openUrl', lambda u: w.opened.append(u.toLocalFile()) or True)
    yield w
    w.close()


def _bar(win):
    V.ask_when_free(win, 1, 1)
    for _ in range(250):                                     # 첫 창이 늦게 뜨는 PC에서도 나올 때까지 (많아야 5초)
        QTest.qWait(20)
        if getattr(win, '_intro_bar', None) is not None:
            break
    QTest.qWait(40)
    return getattr(win, '_intro_bar', None)


@pytest.mark.parametrize('how, plays', [('btn_yes', 1), ('picture', 1), ('btn_no', 0)])
def test_asks_until_answered_then_never_again(win, how, plays):
    bar = _bar(win)
    assert bar.isVisible() and not V.is_asked()
    QTest.mouseClick(getattr(bar, how), Qt.LeftButton)
    assert len(win.opened) == plays and V.is_asked()
    assert win._intro_bar is None and not bar.isVisible()
    assert V.ask_when_free(win, 1, 1) is None


def test_sits_between_input_and_list_and_keeps_cursor(win):
    win.input_name.setFocus()
    bar = _bar(win)
    QTest.qWait(30)
    y = lambda w: w.mapTo(win, w.rect().topLeft()).y()
    assert y(win.task_input_row) < y(bar) < y(win.task_scroll)
    assert y(bar) + bar.height() <= y(win.task_scroll) + 1
    assert win.focusWidget() is win.input_name


def test_narrow_window_drops_picture_and_shows_whole_text(win):
    win.resize(200, 500)
    QTest.qWait(40)
    narrowest = win.width()                                  # 업무창이 가장 좁을 때
    win.resize(700, 500)
    bar = _bar(win)
    assert bar.picture.isVisible()
    win.resize(200, 500)
    QTest.qWait(60)
    assert win.width() == narrowest and not bar.picture.isVisible()
    for w in (bar.text, bar.btn_yes, bar.btn_no):
        assert w.geometry().right() <= bar.width() and w.height() <= bar.height()
    fm = bar.text.fontMetrics()
    need = fm.boundingRect(0, 0, bar.text.width(), 999, Qt.TextWordWrap, bar.text.text()).height()
    assert bar.text.height() >= need


def test_waits_for_tour_hidden_and_collapsed_window(win):
    onboarding._ACTIVE.append(object())
    assert _bar(win) is None
    onboarding._ACTIVE.clear()
    win.toggle_shade()
    QTest.qWait(40)
    assert getattr(win, '_intro_bar', None) is None
    win.toggle_shade()
    win.hide()
    QTest.qWait(40)
    assert getattr(win, '_intro_bar', None) is None
    win.show()
    QTest.qWait(800)
    assert win._intro_bar.isVisible()


def test_waits_for_dashboard(win):
    from ui.dashboard_dialog import DashboardDialog
    d = DashboardDialog()
    d.show()
    assert _bar(win) is None
    d.close()
    QTest.qWait(800)
    assert win._intro_bar.isVisible()


def test_missing_video_is_not_asked(win, monkeypatch):
    monkeypatch.setattr(V, 'VIDEO', 'nowhere.mp4')
    assert V.ask_when_free(win, 1, 1) is None
    said = []
    monkeypatch.setattr(V.QMessageBox, 'warning', lambda *a: said.append(a[2]))
    assert V.play(win) is False and said


def test_seen_from_help_menu_removes_the_bar(win):
    bar = _bar(win)
    win.play_intro_video()
    assert win.opened and V.is_asked() and not bar.isVisible()
