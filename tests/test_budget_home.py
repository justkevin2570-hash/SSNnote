"""예산 창 전체 화면(카드 홈): 원 그래프 카드 · 확인이 필요해요 · 그룹 · 합계 제외 · 좁은 창."""
import os

import pytest

pytest.importorskip('PyQt5')
os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')


@pytest.fixture
def win(tmp_path, monkeypatch):
    import db
    monkeypatch.setenv('APPDATA', str(tmp_path))
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'ssnnote.db'))
    db.init_db()
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    import budget
    monkeypatch.setattr(budget, '_STATE_FILE', str(tmp_path / 'budget_state.json'))
    w = budget.BudgetWindow()
    yield w, db, budget, app
    w.close()
    budget.apply_text_size('base')


def _it(name, b, s, cost='운영수당'):
    return {'cost_type': cost, 'description': name, 'budget': b, 'spent': s}


CATS = [{'name': 'A', 'items': [_it('강사 수당', 1000, 500), _it('재료', 1000, 950)]},
        {'name': 'B', 'items': [_it('교구', 900, 945), _it('버스', 100, 100)]},
        {'name': 'C', 'items': [_it('연수', 700, 0)]}]


def _ids(w):
    return {c['name']: c['id'] for c in w.categories}


def _todo(w, budget):
    return [(r.lbl_name.text(), r.lbl_left.text()) for r in w.sections_container.findChildren(budget._TodoRow)
            if not r.isHidden() and r.parentWidget() is not None and r.parentWidget().parentWidget() is w.sections_container]


def test_cards_show_left_money_and_ring(win):
    w, db, budget, app = win
    w._apply_import(CATS, 'append')
    ids = _ids(w)
    a, b, c = (w._cards[ids[n]] for n in 'ABC')
    assert a.lbl_money.text() == '550원' and a.ring.text == '72%' and '거의 다 씀 1건' in a.lbl_info.text()
    assert b.lbl_money.text() == '-45원' and b.ring.text == '104%' and '초과 1건' in b.lbl_info.text()
    assert c.lbl_info.text() == '항목 1개' and c.ring.text == '0%'
    assert a.ring._color == budget.C.OK_BAR and b.ring._color == budget.C.OVER_BAR
    a.clicked.emit()                                               # 카드를 누르면 그 세부항목으로
    assert w.active_tab == ids['A'] and list(w._sec_refs) == [ids['A']]


def test_todo_lists_worst_first_and_opens_item(win):
    w, db, budget, app = win
    w._apply_import(CATS, 'append')
    assert _todo(w, budget) == [('교구', '45원 넘었어요'), ('버스', '다 썼어요'), ('재료', '50원 남았어요')]
    row = next(r for r in w.findChildren(budget._TodoRow) if r.lbl_name.text() == '재료')
    row.clicked.emit()
    assert w.active_tab == _ids(w)['A']
    iid = next(i['id'] for i in w.items if i['description'] == '재료')
    cell = w._row_refs[iid]['desc']
    assert cell._table._hover_row == cell._row                      # 찾아간 줄이 표시됨
    db.toggle_budget_item_completed(iid)
    w.refresh()
    w._set_tab('ALL')
    assert '재료' not in dict(_todo(w, budget))                      # 완료한 항목은 빠짐


def test_todo_shows_five_then_more(win):
    w, db, budget, app = win
    w._apply_import([{'name': 'A', 'items': [_it(f'항목{i}', 100, 95) for i in range(7)]}], 'append')
    assert len(_todo(w, budget)) == 5
    w._toggle_todo()
    assert len(_todo(w, budget)) == 7
    w._apply_import([{'name': 'A', 'items': [_it('하나', 100, 0)]}], 'replace')
    assert _todo(w, budget) == []                                   # 볼 것이 없으면 칸도 없음


def test_nav_click_clears_search_and_quick(win):
    w, db, budget, app = win
    w._apply_import(CATS, 'append')
    w.search.setText('수당')
    assert not w._home and w.lbl_found.text()
    w._nav_refs['ALL'].clicked.emit()                               # 전체를 다시 누르면 카드로
    assert w._home and w.search.text() == '' and w.lbl_found.text() == ''
    w._set_quick('over')
    w._nav_refs[_ids(w)['C']].clicked.emit()
    assert w._quick is None and len(w._row_refs) == 1 and not w.quick_btns['over'].isChecked()


def test_quick_works_inside_a_category(win):
    w, db, budget, app = win
    w._apply_import(CATS, 'append')
    b = _ids(w)['B']
    w._set_tab(b)
    w.quick_btns['over'].click()
    t = w._sec_refs[b]['tables'][0]
    assert w.active_tab == b and [t.isRowHidden(0), t.isRowHidden(2)] == [False, True]


def test_groups_and_excluded_on_home(win):
    w, db, budget, app = win
    w._apply_import(CATS, 'append')
    ids = _ids(w)
    gid = db.add_budget_group('묶음')
    db.set_budget_category_group(ids['B'], gid)
    w._set_excluded([ids['C']], True)
    grids = [w.sections_layout.itemAt(i).widget() for i in range(w.sections_layout.count())]
    grids = [[c.lbl_name.text() for c in g.cards] for g in grids if isinstance(g, budget._CardGrid)]
    assert grids == [['B'], ['A', 'C']]                              # 그룹끼리 모이고, 나머지는 아래에
    c = w._cards[ids['C']]
    assert '합계 제외' in c.lbl_info.text() and budget.C.FAINT in c.lbl_money.styleSheet()
    assert w.stat['budget'].text() == '3,000원'


def test_card_columns_follow_width(win):
    w, db, budget, app = win
    w._apply_import(CATS, 'append')
    # 창이 아니라 카드 칸의 폭을 바로 바꿔 본다 (Windows는 창을 화면보다 넓게 만들지 못해 작은 화면에서는 3장이 안 나옴)
    grid = budget._CardGrid([budget._CatCard(c, []) for c in w.categories])
    seen = []
    for width in (500, 700, 1100, 700):
        grid.resize(budget.px(width), budget.px(400))
        grid.show()
        app.processEvents()
        seen.append(grid.columns)
    grid.close()
    assert seen == [1, 2, 3, 2]
    w.show()
    db.set_budget_item_spent(w.items[0]['id'], 0)
    w._apply_import([{'name': 'D', 'items': [_it('큰 금액', 912345678, 0)]}], 'append')
    w.set_text_size('huge')
    w.resize(budget.px(1000), budget.px(760))
    app.processEvents()
    grid = next(g for g in w.sections_container.findChildren(budget._CardGrid) if g.isVisible())
    assert grid.columns == 1 and w.head._below                       # 글자가 크면 한 장씩, 단추는 아래 줄로


def test_empty_category_and_add_button(win, monkeypatch):
    w, db, budget, app = win
    cid = db.add_budget_category('새로 만든 것')
    w.refresh()
    assert w._cards[cid].lbl_info.text() == '아직 항목이 없어요'
    assert w.btn_add.isHidden() and not w.btn_leftover.isHidden()
    w._set_tab(cid)
    assert not w.btn_add.isHidden() and w.btn_leftover.isHidden()
    seen = []
    monkeypatch.setattr(budget._ItemDialog, 'exec_', lambda self: seen.append(self.windowTitle()) or 0)
    w.btn_add.click()
    assert len(seen) == 1


def test_category_menu_can_delete(win, monkeypatch):
    """세부항목 옆 휴지통 대신 왼쪽 목록 · 카드 우클릭."""
    w, db, budget, app = win
    w._apply_import(CATS, 'append')
    shown = []
    monkeypatch.setattr(budget.QMenu, 'exec_', lambda self, *a: shown.extend(x.text() for x in self.actions()))
    w._cards[_ids(w)['A']].menuRequested.emit(budget.QPoint(0, 0))
    assert '세부항목 지우기…' in shown and '항목 추가…' in shown and '전체 합계에서 빼기' in shown


def test_clicking_any_part_of_card_opens_it(win):
    from PyQt5.QtCore import Qt
    from PyQt5.QtTest import QTest
    w, db, budget, app = win
    w._apply_import(CATS, 'append')
    w.show()
    cid = _ids(w)['B']
    for part in ('ring', 'lbl_name', 'lbl_money', 'lbl_info'):
        w._set_tab('ALL')
        QTest.qWait(30)                                   # 카드 배치 · 스크롤 자리 되돌리기가 끝날 때까지
        lb = getattr(w._cards[cid], part)
        w.scroll.ensureWidgetVisible(lb)                  # 작은 화면에서는 카드가 스크롤 아래에 있을 수 있다
        QTest.qWait(10)
        assert lb.visibleRegion().contains(lb.rect().center())
        QTest.mouseClick(w.windowHandle(), Qt.LeftButton, Qt.NoModifier, lb.mapTo(w, lb.rect().center()))
        app.processEvents()
        assert w.active_tab == cid, part


def test_group_menu_is_short(win, monkeypatch):
    w, db, budget, app = win
    w._apply_import(CATS, 'append')
    gid = db.add_budget_group('묶음')
    db.set_budget_category_group(_ids(w)['A'], gid)
    w.refresh()
    shown = []
    monkeypatch.setattr(budget.QMenu, 'exec_', lambda self, *a: shown.extend(x.text() for x in self.actions()))
    w._nav_menu(('G', gid), budget.QPoint(0, 0))
    assert shown == ['그룹 이름 바꾸기…', '그룹 풀기']


def test_cream_game_design(win):
    """크림 게임 디자인: 둥근 글꼴 이름, 흰 목록 카드, 도톰한 막대, 창 끝까지 닿는 머리줄."""
    from PyQt5.QtWidgets import QFrame
    w, db, budget, app = win
    cid = db.add_budget_category('방과후')
    db.add_budget_item(cid, '운영수당', '강사 수당', 1000, 500)
    w.refresh()
    w._set_tab(cid)
    w.show()
    app.processEvents()
    assert w.findChild(QFrame, 'ListCard') is not None
    bar = w.findChild(budget._Bar)
    assert bar.value() == 50
    assert bar.color == budget.C.OK_BAR
    assert "'Jua'" in budget.STYLE and 'QComboBox::down-arrow' in budget.STYLE
    assert w._header.width() == w.centralWidget().width()


@pytest.mark.parametrize('size', ['base', 'large', 'huge'])
def test_expense_date_not_clipped(win, size):
    """사용 내역 날짜의 끝 숫자가 잘리지 않는다 (글자 크기 · Windows 배율이 달라도 실제 글자 폭으로)."""
    from PyQt5.QtWidgets import QLabel
    w, db, budget, app = win
    cid = db.add_budget_category('방과후')
    db.add_budget_item(cid, '운영수당', '강사 수당', 100000, 0)
    w.refresh()
    iid = w.items[0]['id']
    for day in ('2026-12-26', '2026-08-08', '2044-04-04'):
        db.add_budget_expense(iid, 1000, '강사비', day)
    w.set_text_size(size)
    w._expense_ui[iid] = {'open': True}
    w._set_tab(cid)
    w.refresh()
    w.show()
    app.processEvents()
    dates = [lb for lb in w.findChildren(QLabel) if lb.text().startswith('20') and lb.text().count('-') == 2]
    assert len(dates) == 3
    for lb in dates:
        assert lb.contentsRect().width() >= lb.fontMetrics().horizontalAdvance(lb.text()) + 1


def test_sizes_follow_screen_scale(win, monkeypatch):
    """화면 배율이 바뀌면 여백 · 모서리 · 단추 크기도 글자와 같은 비율로 커진다 (1px 선과 그림 주소는 그대로)."""
    w, db, budget, app = win
    import ui.common
    css = 'padding: 4px 14px; border: 1px solid red; image: url(C:/t/a_24px.png);'
    monkeypatch.setattr(ui.common, 'ui_scale', lambda: 1.5)
    assert budget._scale_qss(css) == 'padding: 6px 21px; border: 1px solid red; image: url(C:/t/a_24px.png);'
    assert budget._sz(20) == 30
    budget.apply_text_size('huge')
    assert budget._sz(20) == 48                     # 화면 배율 × 글자 크기


def test_min_size_fits_screen(win):
    """글자를 아무리 키워도 창 최소 크기가 화면보다 커지지 않는다."""
    w, db, budget, app = win
    w.set_text_size('huge')
    ag = app.primaryScreen().availableGeometry()
    assert w.minimumWidth() <= ag.width() and w.minimumHeight() <= ag.height()
