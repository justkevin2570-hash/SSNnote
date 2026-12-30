"""달력 창 점검에서 나온 문제들: 마감 시간 보존 · 저절로 새로고침 · 첫 클릭 · 자정 · 꺾쇠 이름 · 창 크기 기억."""
import sys
from datetime import date, timedelta

import pytest

pytest.importorskip('PyQt5')


@pytest.fixture
def cal(tmp_path, monkeypatch):
    from unittest.mock import MagicMock
    sys.modules.setdefault('winreg', MagicMock())
    import db
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'ssnnote.db'))
    db.init_db()
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from ui.calendar_view import NativeCalendarDialog
    c = NativeCalendarDialog([], None)
    c._watch_timer.stop()                    # 시간에 기대지 않게 _tick을 직접 부른다
    c.show()
    app.processEvents()
    yield c, app, db, db.get_first_window_id()
    c.close()
    c.deleteLater()


TODAY = date.today().isoformat()


def test_edit_keeps_deadline_time(cal):
    c, app, db, wid = cal
    from ui.calendar_view import TaskEditDialog
    from PyQt5.QtCore import QDate
    from PyQt5.QtWidgets import QLabel
    tid = db.add_task(wid, '회의', TODAY + ' 14:30')
    dlg = TaskEditDialog(task=db.get_task(tid), parent=c)
    assert any('14:30' in x.text() for x in dlg.findChildren(QLabel))
    dlg._date_edit.setDate(QDate(2027, 3, 2))
    dlg._on_save()
    assert db.get_task(tid)['deadline'] == '2027-03-02 14:30'
    tid = db.add_task(wid, '시간 없음', TODAY)
    dlg = TaskEditDialog(task=db.get_task(tid), parent=c)
    dlg._on_save()
    assert db.get_task(tid)['deadline'] == TODAY


def test_open_calendar_follows_changes_made_elsewhere(cal):
    c, app, db, wid = cal
    assert not c._task_data.get(TODAY)
    db.add_task(wid, '업무창에서 추가', TODAY)
    c._db_stamp = None                       # 파일 시각이 거친 디스크에서도
    c._tick()
    assert [t['name'] for t in c._task_data[TODAY]] == ['업무창에서 추가']


def test_no_rebuild_when_nothing_changed(cal):
    """그대로면 칸을 새로 만들지 않는다 → 뒤에 있던 달력도 첫 클릭이 먹는다."""
    c, app, db, wid = cal
    from ui.calendar_view import DayCellWidget
    before = set(map(id, c.findChildren(DayCellWidget)))
    c._db_stamp = None
    c._refresh_if_changed()
    c._tick()
    assert set(map(id, c.findChildren(DayCellWidget))) == before


@pytest.mark.parametrize('old, new, seen', [((2026, 12, 30), (2026, 12, 31), (2026, 12)),
                                            ((2026, 12, 31), (2027, 1, 1), (2027, 1))])
def test_midnight_moves_today_and_month(cal, monkeypatch, old, new, seen):
    c, app, db, wid = cal
    import ui.calendar_view as cv

    class Day(date):
        now = date(*old)

        @classmethod
        def today(cls):
            return cls.now
    monkeypatch.setattr(cv, 'date', Day)
    c._go_today()
    Day.now = date(*new)
    c._tick()
    assert (c._current_date.year, c._current_date.month) == seen and c._selected == date(*new).isoformat()
    app.processEvents()
    shown = [x.date_str for x in c.findChildren(cv.DayCellWidget) if x._today and not x.isHidden()]
    assert shown == [date(*new).isoformat()]


def test_midnight_leaves_other_month_alone(cal):
    c, app, db, wid = cal
    c._next_month()
    seen = c._current_date
    c._shown_day = date.today() - timedelta(days=1)
    c._selected = seen.isoformat()
    c._refresh_if_changed()
    assert c._current_date == seen and c._selected == seen.isoformat()


def test_angle_bracket_names_are_shown_as_typed(cal):
    c, app, db, wid = cal
    from PyQt5.QtCore import Qt
    from PyQt5.QtWidgets import QLabel
    from ui.calendar_view import DetailTaskRow
    row = DetailTaskRow({'id': 1, 'name': '<b>긴급</b> 보고', 'deadline': TODAY, 'notes': '<i>메모</i>'})
    row.resize(600, 60)
    row.show()
    app.processEvents()
    assert row._name_lbl.text() == '<b>긴급</b> 보고' and row._name_lbl.textFormat() == Qt.PlainText
    assert '&lt;b&gt;' in row._name_lbl.toolTip()
    assert [x.textFormat() for x in row.findChildren(QLabel) if '메모' in x.text()] == [Qt.PlainText]
    row.close()


def test_calendar_data_matches_per_day_query(cal):
    c, app, db, wid = cal
    for k in range(9):
        d = (date.today() - timedelta(days=k % 3)).isoformat()
        db.add_task(wid, f'업무{k}', d + (' 09:00' if k % 2 else ''), 0, k % 2)
        db.add_task_history(wid, f'지난{k}', d)
    assert db.get_calendar_data() == {d: db.get_calendar_items(d) for d in db.get_calendar_dates()}


def test_position_is_saved_while_open(cal, monkeypatch):
    c, app, db, wid = cal
    import ui.calendar_view as cv
    saved = []
    monkeypatch.setattr(cv.QSettings, 'setValue', lambda self, k, v: saved.append(k))
    c.resize(c.width() + 40, c.height() + 20)
    app.processEvents()
    c._tick()
    c._tick()
    assert saved == [cv.GEOMETRY_KEY]        # 바뀌었을 때 한 번만
