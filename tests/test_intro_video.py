"""공문 처리 소개 영상 — 한 번만 묻기 · 다른 안내를 기다리기 · 다시 보기."""
import pytest

pytest.importorskip('PyQt5')
from PyQt5.QtCore import Qt
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication, QWidget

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
    w = QWidget()
    w.resize(500, 500)
    w.show()
    w.opened = []
    monkeypatch.setattr(V.QDesktopServices, 'openUrl', lambda u: w.opened.append(u.toLocalFile()) or True)
    yield w
    w.close()


def _card(win):
    V.ask_when_free(win, 1, 1)
    QTest.qWait(60)
    return getattr(win, '_intro_card', None)


@pytest.mark.parametrize('how, plays', [('yes', 1), ('picture', 1), ('no', 0), ('esc', 0)])
def test_asks_once_whatever_the_answer(win, how, plays):
    c = _card(win)
    assert c.isVisible() and not V.is_asked()
    if how == 'esc':
        QTest.keyClick(c, Qt.Key_Escape)
    else:
        QTest.mouseClick({'yes': c.btn_yes, 'picture': c.picture, 'no': c.btn_no}[how], Qt.LeftButton)
    assert len(win.opened) == plays and V.is_asked()
    assert V.ask_when_free(win, 1, 1) is None


def test_waits_for_tour_and_hidden_window(win):
    onboarding._ACTIVE.append(object())
    assert _card(win) is None
    onboarding._ACTIVE.clear()
    win.hide()
    QTest.qWait(40)
    assert getattr(win, '_intro_card', None) is None
    win.show()
    QTest.qWait(60)
    assert win._intro_card.isVisible()


def test_waits_for_dashboard(win):
    from ui.dashboard_dialog import DashboardDialog
    d = DashboardDialog()
    d.show()
    assert _card(win) is None
    d.close()
    QTest.qWait(60)
    assert win._intro_card.isVisible()


def test_missing_video_is_not_asked(win, monkeypatch):
    monkeypatch.setattr(V, 'VIDEO', 'nowhere.mp4')
    assert V.ask_when_free(win, 1, 1) is None
    said = []
    monkeypatch.setattr(V.QMessageBox, 'warning', lambda *a: said.append(a[2]))
    assert V.play(win) is False and said


def test_seen_from_help_menu_is_not_asked_again(win):
    from window import MemoWindow
    m = MemoWindow(db.get_first_window_id())
    m.play_intro_video()
    assert win.opened and V.is_asked()
    m.close()


def test_card_stays_on_screen_and_picture_is_16_9(win):
    win.move(-400, -400)
    c = _card(win)
    scr = QApplication.primaryScreen().availableGeometry()
    assert scr.contains(c.geometry())
    assert abs(c.picture.width() * 9 / 16 - c.picture.height()) <= 1
