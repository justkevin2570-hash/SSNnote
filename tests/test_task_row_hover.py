"""업무 줄 — 고른 줄은 옅게 칠하고, 마우스를 올린 줄은 살짝 눌린 느낌(글자가 조금 내려감)."""
import pytest

pytest.importorskip('PyQt5')


@pytest.fixture
def win(tmp_path, monkeypatch):
    import sys
    from unittest.mock import MagicMock
    sys.modules.setdefault('winreg', MagicMock())
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    import db
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 't.db'))
    db.init_db()
    import window
    wid = db.get_first_window_id()
    for name in ('가 업무', '좁은 창에서는 두 줄로 나뉘어 보이는 아주 긴 이름의 업무를 하나 넣어 봄', '다 업무'):
        db.add_task(wid, name, '2099-01-08')
    w = window.MemoWindow(wid)
    w.resize(320, 400)
    w.show()
    app.processEvents()
    from PyQt5.QtCore import QEvent
    for row in _rows(w):                             # 진짜 마우스 포인터가 마침 창 위에 있어도(빌드 PC) 검사에 끼지 않게
        for name in ('enterEvent', 'leaveEvent'):
            monkeypatch.setattr(row, name, lambda e: None)
        type(row).leaveEvent(row, QEvent(QEvent.Leave))
    yield w
    w.close()


def _rows(w):
    from ui.task_row import TaskRow
    return sorted(w.task_list_widget.findChildren(TaskRow), key=lambda r: r.y())


def _state(w):
    from PyQt5.QtWidgets import QApplication
    QApplication.processEvents()
    return [(r.y(), r.height(), r.name_edit.mapTo(r, r.name_edit.rect().topLeft()).y(), r.name_edit.height(),
             r.btn_star.mapTo(r, r.btn_star.rect().topLeft()).y()) for r in _rows(w)]


def _hover(row, on):
    from PyQt5.QtCore import QEvent
    type(row).enterEvent(row, QEvent(QEvent.Enter)) if on else type(row).leaveEvent(row, QEvent(QEvent.Leave))


def test_hover_lowers_only_that_rows_text(win):
    before = _state(win)
    for i, row in enumerate(_rows(win)):
        _hover(row, True)
        now = _state(win)
        down = now[i][2] - before[i][2]
        assert 1 <= down <= 4 and now[i][4] - before[i][4] == down          # 글자와 별이 함께 조금
        assert now[i][:2] == before[i][:2] and now[i][3] == before[i][3]    # 줄 자리 · 높이는 그대로
        assert now[:i] + now[i + 1:] == before[:i] + before[i + 1:]
        assert 'qlineargradient' in row.styleSheet()
        _hover(row, False)
        assert _state(win) == before


def test_selected_row_stays_flat_under_the_mouse(win):
    before = _state(win)
    row = _rows(win)[0]
    _hover(row, True)
    win._select_task(row.task['id'])
    assert _state(win) == before
    assert '0.05)' in row.styleSheet() and 'qlineargradient' not in row.styleSheet()


def test_expanded_or_renaming_row_does_not_move(win):
    row = _rows(win)[2]
    base = _state(win)[2][2]
    _hover(row, True)
    row._expand_note()
    assert _state(win)[2][2] == base
    row._collapse_note()
    assert _state(win)[2][2] > base
    row.name_edit._begin_edit()
    row._apply_row_style()
    assert row.contentsMargins().top() == 0
