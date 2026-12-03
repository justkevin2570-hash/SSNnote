"""오늘 한눈에 보기 창: 상단 숫자 칸은 글자가 가로 가운데, 업무 줄은 이름이 같은 자리에서 시작."""
import os
from datetime import date, datetime, timedelta

import pytest

pytest.importorskip('PyQt5')
os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')


_APP = None      # 테스트가 끝나도 QApplication을 붙잡아 둔다 (움직임 시계(ui/motion)가 앱과 함께 지워지지 않게)


@pytest.fixture
def app(tmp_path, monkeypatch):
    global _APP
    import db
    monkeypatch.setenv('APPDATA', str(tmp_path))
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'ssnnote.db'))
    db.init_db()
    from PyQt5.QtWidgets import QApplication
    _APP = QApplication.instance() or QApplication([])
    return _APP


NOW = datetime(2026, 11, 9, 10, 0)


def dl(n, t=''):
    return (date(2026, 11, 9) + timedelta(days=n)).isoformat() + t


TASKS = [
    {'name': '교과협의회 계획서 제출', 'deadline': dl(-2), 'priority': 1},
    {'name': '수학경시대회 결과 보고', 'deadline': dl(0, ' 17:00'), 'related_no': '교무-12'},
    {'name': '교육과정 박람회 운영 계획', 'deadline': dl(2), 'priority': 1},
    {'name': '학생부 점검', 'deadline': '', 'priority': 1},
    {'name': '기한 없는 일반 업무 (목록에 안 나옴)', 'deadline': ''},
]


def make(app, tasks=TASKS, budget=None):
    import dashboard
    from ui.dashboard_dialog import DashboardDialog
    s = dashboard.build_summary(tasks, budget if budget is not None else [{'budget': 1000, 'spent': 560}], now=NOW)
    dlg = DashboardDialog(None, s)
    dlg.show()
    app.processEvents()
    return dlg


def test_stat_tiles_text_is_centered_in_each_tile(app):
    from PyQt5.QtCore import Qt
    dlg = make(app)
    assert [t.name_label.text() for t in dlg.tiles] == ['지난 마감', '오늘 마감', '이번 주']   # 공문 업무 칸은 없음
    for tile in dlg.tiles:
        for lb in (tile.value_label, tile.name_label):
            assert lb.alignment() & Qt.AlignHCenter                      # 가운데 정렬
            mid = lb.geometry().x() + lb.geometry().width() / 2
            assert abs(mid - tile.width() / 2) <= 1                       # 칸의 가로 가운데에 놓임
    dlg.close()


def test_rows_names_start_at_the_same_x(app):
    dlg = make(app)
    xs = {r.name_label.mapTo(dlg, r.name_label.rect().topLeft()).x() for r in dlg.rows}
    assert len(dlg.rows) == 4 and len(xs) == 1        # D-day·★이 있든 없든 이름 줄이 맞음
    dlg.close()


def test_budget_donut_and_ring_color(app):
    from ui.dashboard_dialog import ring_color, Y
    dlg = make(app)
    assert round(dlg.donut.pct) == 56 and dlg.budget_labels[0].text() == '440원'     # 남은 돈
    assert '1,000원 중 560원 썼어요' == dlg.budget_labels[1].text()
    dlg.close()
    assert ring_color(50) == Y.RING and ring_color(92) == Y.RING_WARN and ring_color(104) == Y.RING_OVER
    over = make(app, budget=[{'budget': 1000, 'spent': 1100}])
    assert over.budget_labels[0].text() == '100원 넘었어요'
    over.close()


def test_frameless_cute_window(app):
    from PyQt5.QtCore import Qt
    from ui import dashboard_dialog as dd
    dlg = make(app)
    assert dlg.windowFlags() & Qt.FramelessWindowHint            # 제목표시줄 없음
    assert dlg.btn_close.text() == '오늘도 화이팅!'
    dlg.btn_close.click()
    assert not dlg.isVisible()
    assert dd.sky_kind(datetime(2026, 12, 3, 8)) == 'morning' and dd.sky_kind(datetime(2026, 12, 3, 13)) == 'day'
    assert dd.sky_kind(datetime(2026, 12, 3, 18)) == 'sunset' and dd.sky_kind(datetime(2026, 12, 3, 23)) == 'night'
    x = make(app)
    x.btn_x.click()
    assert not x.isVisible()


def test_empty_day_and_no_budget(app):
    dlg = make(app, tasks=[], budget=[])
    assert [t.value_label.text() for t in dlg.tiles] == ['0', '0', '0']
    assert dlg.rows == [] and not hasattr(dlg, 'budget_labels')
    dlg.close()


# ── 유주 ─────────────────────────────────────────────────────────
def test_yuju_state_picks_face_and_line():
    from ui import dashboard_dialog as dd
    morning, evening = datetime(2026, 11, 9, 8, 0), datetime(2026, 11, 9, 19, 0)
    st = dd.yuju_state({'overdue': [1, 2], 'today': [1], 'week': [], 'important': []}, morning)
    assert st['kind'] == 'overdue' and st['image'] == 'teary' and '<b>2개</b>' in st['line']
    assert st['greeting'] == '좋은 아침이에요!'
    st = dd.yuju_state({'overdue': [], 'today': [1], 'week': [1], 'important': []}, evening)
    assert st['kind'] == 'today' and st['image'] == 'fighting' and st['greeting'] == '오늘도 수고 많았어요!'
    week = [dd.yuju_state({'week': [1, 2, 3]}, datetime(2026, 11, d, 13, 0)) for d in (9, 10)]
    assert {w['image'] for w in week} == {'analyze', 'go'} and week[0]['greeting'] == '오후도 힘내요!'   # 날마다 번갈아
    assert dd.yuju_state({}, morning)['kind'] == 'free'
    assert dd.yuju_state({'important': [1]}, morning)['kind'] == 'important'
    import os
    from ui.common import _base_path
    for imgs in dd.YUJU_IMAGES.values():
        for n in imgs:
            assert os.path.exists(os.path.join(_base_path(), 'assets', 'yuju', f'{n}.png'))


def test_yuju_in_dialog(app):
    dlg = make(app, budget=[{'budget': 1000, 'spent': 950}])
    assert dlg.yuju['kind'] == 'overdue' and dlg.yuju_label is not None
    assert not dlg.yuju_label.pixmap().isNull() and dlg.bubble.isVisible()
    assert '지난 마감' in dlg.bubble.lbl_line.text()
    dlg.close()
    empty = make(app, tasks=[], budget=[])
    assert empty.yuju['kind'] == 'free' and empty.yuju_label is None        # 위에는 말풍선만
    assert not empty.empty_yuju.pixmap().isNull()
    empty.close()
