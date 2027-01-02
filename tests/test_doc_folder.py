"""공문 폴더: 묶기 · 옮기기 · [공문 처리] 버튼. 내용은 모두 지어낸 것."""
import json
import os

import pytest

import doc_folder as F
from tests.test_doc_intake import DOC, _drop, make_odt, win  # noqa: F401

S = '○○고등학교'
RECV = '접수 ○○고등학교-{} (2026. 12. 30.)'


def put(d, name, data=b'x'):
    p = d / name
    p.write_bytes(data)
    return str(p)


def official(d, no, tail='_본문_자료 제출.odt', lines=None, received=None):
    n = no if received is None else received
    ls = [l.replace('학교교육과-1234', f'학교교육과-{no}').replace('접수 비밀고등학교-5678 (2026. 12. 30.)', RECV.format(n)) for l in (lines or DOC)]
    return make_odt(d / f'{S}-{no}{tail}', ls)


GUIDE = [l.replace('[제출] 2027년 정보공시 자료 제출 안내', '교원 연수 자료 안내') for l in DOC if '제출' not in l or '제목' in l]
GUIDE = [l for l in GUIDE if '권한 신청' not in l]


@pytest.mark.parametrize('name, pre', [
    ('○○고등학교-7554_본문_안내.odt', '○○고등학교-7554'), ('○○고등학교-7554 (붙임1) 계획.hwp', '○○고등학교-7554'),
    ('○○중학교 - 12.pdf', '○○중학교-12'), ('○○고등학교-N1_결과.odt', '○○고등학교-N1'),
    ('2027-1학기 계획.hwp', ''), ('회의 메모.txt', ''), ('붙임 서식.odt', ''), ('○○고등학교_계획.hwp', '')])
def test_prefix(name, pre):
    assert F.prefix_of(name) == pre


def test_scan_groups_and_leaves_the_rest(tmp_path):
    for n in ('-7554_본문.odt', '-7554_붙임1.hwp', '-7561_본문.odt', '-7561_붙임.hwp.crdownload', '-80_붙임.hwp', '-755_본문.odt', '-90.zip'):
        put(tmp_path, S + n)
    for n in ('회의 메모.txt', '그냥.odt', '~$잠금.odt', 'desktop.ini'):
        put(tmp_path, n)
    (tmp_path / F.DONE).mkdir()
    put(tmp_path / F.DONE, S + '-1_본문.odt')
    good, left = F.scan(str(tmp_path))
    assert {g.prefix: len(g.files) for g in good} == {S + '-7554': 2, S + '-755': 1}
    assert {n for n, _ in left} == {S + '-7561', S + '-80', S + '-90', '그냥.odt'}
    assert F.scan(str(tmp_path / '없는 폴더')) == ([], [])


def test_group_dropped_files(tmp_path):
    a, b, plain, other = (put(tmp_path, n) for n in (S + '-1_본문.odt', S + '-2_본문.odt', '서식.hwp', '다른 공문.odt'))
    g, left = F.group([a, plain])
    assert len(g) == 1 and set(g[0].files) == {a, plain} and not left
    g, left = F.group([a, b, plain])                                 # 어느 공문의 붙임인지 모름
    assert len(g) == 2 and [n for n, _ in left] == ['서식.hwp']
    g, left = F.group([other, plain])
    assert len(g) == 1 and g[0].prefix == '' and len(g[0].files) == 2
    assert F.group([plain])[0] == []
    assert len(F.group([str(tmp_path)])[0]) == 3                      # 폴더째


def test_load_checks_number_and_own(tmp_path):
    ok, bad = official(tmp_path, 10), official(tmp_path, 11, received=99)
    form = make_odt(tmp_path / f'{S}-10_붙임 서식.odt', ['P:신청서'])
    none = lambda fs: {}
    e, = F.load(F.Group(S + '-10', [form, ok]), none)
    assert e.path == ok and e.files == [form] and e.doc.received and not e.own
    e, = F.load(F.Group(S + '-11', [bad]), none)
    assert e.doc.received and not e.own and '99' not in repr(e.doc)      # 번호가 달라도 괜찮고, 접수번호 자체는 남기지 않는다
    mine = make_odt(tmp_path / f'{S}-12_본문.odt', [l.replace('학교교육과-1234', f'{S}-12').split(' 접수 ')[0] for l in DOC])
    e, = F.load(F.Group(S + '-12', [mine]), none)
    assert e.own and not e.doc.received
    e, = F.load(F.Group(S + '-13', [put(tmp_path, S + '-13.odt')]), none)
    assert e.error


def test_finish_moves_all_or_nothing(tmp_path, monkeypatch):
    a, b = put(tmp_path, S + '-1_본문.odt'), put(tmp_path, S + '-1_붙임.hwp')
    out = tmp_path / '다운로드'
    out.mkdir()
    c = put(out, '서식.hwp')
    done = tmp_path / F.DONE
    done.mkdir()
    put(done, S + '-1_붙임.hwp', b'old')
    m = F.finish([a, b, c], str(tmp_path), S + '-1')
    assert not os.path.exists(a) and not os.path.exists(b) and os.path.exists(c)      # 밖의 파일은 복사
    assert (done / f'{S}-1_붙임.hwp').read_bytes() == b'old'                             # 덮어쓰지 않음
    assert os.path.basename(m.paths[b]) == f'{S}-1_붙임 (2).hwp' and os.path.basename(m.paths[c]) == f'{S}-1_서식.hwp'
    m.undo()
    assert os.path.exists(a) and os.path.exists(b) and len(os.listdir(done)) == 1
    real = os.rename

    def locked(x, y):
        if x == b:
            raise PermissionError
        real(x, y)
    monkeypatch.setattr(os, 'rename', locked)
    with pytest.raises(F.CantMove, match='열려'):
        F.finish([a, b], str(tmp_path), S + '-1')
    assert os.path.exists(a) and os.path.exists(b) and len(os.listdir(done)) == 1


def _wait(w, app):
    from PyQt5.QtTest import QTest
    for _ in range(200):
        QTest.qWait(20)
        d = w._intake_drop.dialog
        if d is not None and w._intake_drop._reader is None:
            return d
    raise AssertionError('창이 안 뜸')


def _click(d, skip=False):
    d._ready_at = 0                                                   # 잇달아 두 번 누르는 것을 막는 짧은 시간을 건너뛴다
    (d.btn_skip if skip else d.btn_add).click()


def _press(w, app):
    w._intake_drop.dialog = None
    w.btn_intake.main.click()
    return _wait(w, app)


def test_button_processes_many(win, tmp_path):  # noqa: F811
    from ui.intake_folder import refresh_buttons, _Toast
    w, app, db = win
    root = tmp_path / '공문'
    official(root, 1)
    put(root, f'{S}-1_붙임1. 서식.hwp')
    official(root, 2, lines=[l.replace('나. 제출기한: 2027. 1. 8.(금) 10:00까지', '나. 2차 신청: 2027. 1. 8.(금)까지') for l in DOC])
    official(root, 3, lines=GUIDE)
    put(root, '회의 메모.txt')
    refresh_buttons()
    assert w.btn_intake.count == 3
    d = _press(w, app)
    assert len(d.panes) == 3 and not d.side.isHidden() and d.lbl_count.text() == '남은 공문 3건'
    ask, sub, info = d.panes                                          # 골라야 할 것 → 바로 넣을 것 → 안내
    assert [p.entry.prefix[-1] for p in d.panes] == ['2', '1', '3']
    assert d.pane is ask and not d.btn_add.isEnabled()
    assert info.info and len(info.chosen()) == 1
    from PyQt5.QtWidgets import QLabel                                    # 왼쪽 목록에는 제목만, 두 줄까지
    assert all([x.text() for x in p.row.findChildren(QLabel)] == [p.title] for p in d.panes)
    t = ask.row.title
    t.setFixedWidth(t.fontMetrics().horizontalAdvance('2026년 겸임·복식수업교사 수당 및 여비 재'))
    t.setText('2026년 겸임·복식수업교사 수당 및 여비 재배정(교부) 신청서 제출')
    assert len(t.lines()) == 2 and ' '.join(t.lines()) == t.text()
    t.setText('아주 긴 제목 ' * 20)
    assert len(t.lines()) == 2 and t.lines()[1].endswith('…')
    d.show_pane(sub)
    d.btn_add.click()
    assert d.panes == [ask, info] and d.pane is info                  # 한 건만 넣고, 그 자리로 올라온 공문을 보여 준다
    assert d.btn_add.text() == '업무 넣기' and d.btn_skip.text() == '업무로 넣지 않기'     # 안내 공문도 버튼은 같다
    d.btn_add.click()
    assert d.panes == [ask, info]                                     # 두 번 눌러도 다음 공문까지 처리하지 않는다
    done = sorted(os.listdir(root / F.DONE))
    assert len(done) == 2 and os.path.exists(root / '회의 메모.txt')
    ts = db.get_tasks(w.window_id)
    assert ts and all('-1(' in t['related_no'] for t in ts)
    assert all(json.loads(t['attachments']) == [] for t in ts)          # 받은 파일은 업무에 늘어놓지 않는다
    assert w.btn_intake.count == 2
    _click(d, skip=True)
    assert len(db.get_tasks(w.window_id)) == len(ts) and d.pane is ask
    d.reject()                                                        # 중간에 닫으면 남은 것은 폴더에
    assert w.btn_intake.count == 1 and '1건은 남겨' in w.findChildren(_Toast)[-1].text()
    assert [n for n in os.listdir(root) if n.startswith(S)] == [f'{S}-2_본문_자료 제출.odt']
    d = _press(w, app)                                                # 남은 것은 「업무로 넣지 않기」로도 정리
    assert not d.btn_add.isEnabled() and d.btn_skip.text() == '업무로 넣지 않기'
    _click(d, skip=True)
    assert d.result() == 1 and w.btn_intake.count == 0 and len(os.listdir(root / F.DONE)) == 4


def test_seventh_slides_in(win, tmp_path):  # noqa: F811
    from PyQt5.QtTest import QTest
    w, app, db = win
    root = tmp_path / '공문'
    for i in range(41, 49):
        official(root, i)
    d = _press(w, app)
    QTest.qWait(20)
    q = d.queue
    seen = lambda: [r for r in q.rows if not r.isHidden()]
    n = len(seen())
    assert 1 < n <= q.MOST and q.more.text() == f'외 {8 - n}건'
    second, late = q.rows[1], q.rows[n]
    d.show_pane(d.panes[0])
    _click(d)
    assert late in seen() and len(seen()) == n and d.pane.row is second
    QTest.qWait(700)
    assert second.y() == 0 and late.y() == (n - 1) * q.step()
    for _ in range(7):
        _click(d)
    assert d.pane is None and d.isVisible() and d.btn_add.text() == '닫기' and w.btn_intake.count == 0
    d.btn_add.click()
    assert d.result() == 1


def test_info_can_become_task(win, tmp_path):  # noqa: F811
    """안내 공문: 그대로 넣으면 「기한 없음」, 행사 날짜를 체크하면 그 날짜 하나만."""
    w, app, db = win
    root = tmp_path / '공문'
    official(root, 51, lines=GUIDE)
    d = _press(w, app)
    assert d.pane.info and d.btn_add.isEnabled() and '기한 없음' in d.pane.rows[0].lbl.text()
    d.btn_add.click()
    t, = db.get_tasks(w.window_id)
    assert t['deadline'] == '' and t['notes'].startswith('보낸 곳: ') and not t['draft']
    db.delete_task(t['id'])
    at = next(i for i, l in enumerate(GUIDE) if '관련' in l) + 1
    lines = GUIDE[:at] + ['P:2. 교원 연수를 다음과 같이 안내하오니 많이 참여하여 주시기 바랍니다.', 'P:  가. 연수 일시: 2027. 1. 20.(수) 14:00', 'P:  나. 장소: 연수원  끝.'] + GUIDE[-1:]
    official(root, 52, lines=lines)
    d = _press(w, app)
    ev, = [r for r in d.pane.rows if r.item.event]
    app.processEvents()
    cell = ev.cb.parentWidget()
    assert cell.height() <= max(x.sizeHint().height() for x in (ev.when, ev.name.parentWidget().parentWidget())) + 30     # 줄이 벌어지지 않는다
    assert d.pane.info and len(d.pane.chosen()) == 1
    ev.cb.click()
    assert d.pane.chosen() == [ev] and d.btn_add.text() == '업무 넣기'
    d.btn_add.click()
    t, = db.get_tasks(w.window_id)
    assert t['deadline'] == '2027-01-20 14:00' and '할 일: 많이 참여' in t['notes'] and '장소: 연수원' in t['notes']


def test_already_done_is_told(win, tmp_path):  # noqa: F811
    w, app, db = win
    root = tmp_path / '공문'
    put(root / F.DONE, f'{S}-5_본문.odt')
    official(root, 5)
    d = _press(w, app)
    assert d.pane.dup and d.btn_add.text() == '파일만 정리하기' and d.btn_skip.text().startswith('그래도')
    d.reject()
    assert w.btn_intake.count == 1


def test_locked_file_keeps_document(win, tmp_path, monkeypatch):  # noqa: F811
    from PyQt5.QtTest import QTest
    from PyQt5.QtWidgets import QMessageBox
    w, app, db = win
    root = tmp_path / '공문'
    p = official(root, 6)
    said = []
    monkeypatch.setattr(QMessageBox, 'warning', lambda *a: said.append(a[2]))
    monkeypatch.setattr(os, 'rename', lambda *a: (_ for _ in ()).throw(PermissionError()))
    d = _press(w, app)
    d.btn_add.click()
    QTest.qWait(20)
    assert os.path.exists(p) and not db.get_tasks(w.window_id) and '열려' in said[0]
    assert d.isVisible() and d.pane                                    # 닫고 다시 누를 수 있게 그대로 둔다
    d.reject()


def test_drop_goes_to_same_place(win, tmp_path):  # noqa: F811
    w, app, db = win
    root, src = tmp_path / '공문', tmp_path / '다운로드'
    src.mkdir()
    a = official(src, 7)
    b = official(src, 8, lines=[l.replace('나. 제출기한: 2027. 1. 8.(금) 10:00까지', '나. 2차 신청: 2027. 1. 8.(금)까지') for l in DOC])
    _, d = _drop(w, app, [a, b])
    assert os.listdir(root) == [F.DONE]                               # 취소하면 아무것도 복사하지 않게, 아직은 그대로
    d.show_pane(d.panes[1])
    d.btn_add.click()
    d.reject()
    assert os.path.exists(a) and os.path.exists(b)                    # 원래 파일은 그대로
    assert os.listdir(root / F.DONE) == [os.path.basename(a)] and os.path.exists(root / os.path.basename(b))
    assert w.btn_intake.count == 1
    w._intake_drop.dialog = None
    _, d = _drop(w, app, [b])                                         # 남겨 둔 것을 다시 끌어다 놓아도 두 벌이 되지 않는다
    _click(d, skip=True)
    assert w.btn_intake.count == 0 and len(os.listdir(root / F.DONE)) == 2


def test_folder_setup_and_menu(win, tmp_path, monkeypatch):  # noqa: F811
    from PyQt5.QtGui import QDesktopServices
    from PyQt5.QtWidgets import QFileDialog
    from ui import intake_folder as U
    w, app, db = win
    opened = []
    monkeypatch.setattr(QDesktopServices, 'openUrl', lambda u: opened.append(u.toLocalFile()))
    w.btn_intake.main.click()                                         # 새 공문이 없으면 폴더를 연다
    assert os.path.normpath(opened[0]) == str(tmp_path / '공문')
    w.btn_intake.show_menu()
    assert [a.text() for a in w.btn_intake._menu.actions()] == ['공문 폴더 열기', '공문 폴더 바꾸기']
    w.btn_intake._menu.close()
    pick = lambda path: monkeypatch.setattr(QFileDialog, 'getExistingDirectory', lambda *a: path)
    d = U.FolderDialog(w)                                             # 버튼 하나만, 누르면 폴더 고르기
    assert d.btn.text().strip() == '공문을 저장할 폴더 고르기'
    pick('')
    d.btn.click()
    assert d.result() == 0 and F.folder() == str(tmp_path / '공문')
    new = tmp_path / '새 폴더'
    new.mkdir()
    pick(str(new))
    d.btn.click()
    assert d.result() == 1 and F.folder() == str(new) and (new / F.DONE).is_dir()
    pick(str(tmp_path / '공문' / F.DONE))
    w.btn_intake.change_folder()                                      # 메뉴의 「바꾸기」는 바로 고르기
    assert F.folder() == str(tmp_path / '공문')                        # 「처리된 공문」을 고르면 그 위 폴더


def test_files_to_submit(win, tmp_path, monkeypatch):  # noqa: F811
    from PyQt5.QtWidgets import QFileDialog, QLabel, QPushButton
    from ui.task_row import TaskRow
    w, app, db = win
    root = tmp_path / '공문'
    lines = DOC[:8] + ['P:  다. 제출 자료', 'P:    1) 정보공시 신청서[붙임2]', 'P:    2) 학교 교육과정 편성표', 'P:붙임  1. 운영 계획 1부.',
                       'P:      2. 정보공시 신청서(서식) 1부.  끝.'] + DOC[10:]
    official(root, 21, lines=lines)
    put(root, f'{S}-21_붙임1. 운영 계획.hwp')
    form = put(root, f'{S}-21_붙임2. 정보공시 신청서.xlsx')
    d = _press(w, app)
    row = next(r for r in d.pane.rows if r.item.main)
    assert [(x.name, x.path) for x in row.submits] == [('정보공시 신청서', form), ('학교 교육과정 편성표', '')]
    d.btn_add.click()
    t = next(t for t in db.get_tasks(w.window_id) if t['deadline'].startswith('2027-01-08'))
    got = json.loads(t['submits'])
    assert F.DONE in got[0]['path'] and os.path.isfile(got[0]['path']) and got[1]['path'] == ''
    r = next(x for x in w.task_list_widget.findChildren(TaskRow) if x.task['id'] == t['id'])
    r.btn_attach.click()                                              # 붙임 아이콘도 ▼처럼 전체를 펼친다
    assert r._expanded and r._attach_expanded and not r.note_editor.isHidden()
    r.btn_attach.click()
    assert not r._expanded and not r._attach_expanded
    r.btn_attach.click()
    assert len(r._submits) == 2 and r._received() == [] and r._attach_area_height() > 0
    opened = []
    monkeypatch.setattr(r, '_open_attachment', opened.append)
    shown = []
    monkeypatch.setattr(r, '_show_in_folder', shown.append)
    has, none = (r._make_submit_row(x) for x in r._submits)
    b = {x.text(): x for x in has.findChildren(QPushButton)}
    b['정보공시 신청서'].click()                                        # 이름 → 파일 열기
    assert opened == [got[0]['path']] and shown == []
    b['붙임 파일'].click()                                              # 붙임 파일 → 저장된 폴더
    assert shown == [got[0]['path']] and len(opened) == 1
    monkeypatch.setattr(QFileDialog, 'getOpenFileName', lambda *a: pytest.fail('파일 고르기가 뜨면 안 된다'))
    b = {x.text(): x for x in none.findChildren(QPushButton)}
    assert '붙임 파일' not in b and '직접 준비' in [x.text() for x in none.findChildren(QLabel)]
    b['학교 교육과정 편성표'].click()                                    # 받은 서식이 없는 줄은 아무 일도 없다
    assert len(opened) == 1 and len(shown) == 1
    new = db.restore_task(db.get_tasks(w.window_id)[0] | {'submits': json.dumps(got)})
    assert json.loads(db.get_task_submits(new)) == got


def test_button_makes_room_for_long_names(win):  # noqa: F811
    w, app, db = win
    w.resize(w.minimumWidth(), 400)
    app.processEvents()
    assert w.btn_intake.isVisible() and w.input_name.width() > w.btn_intake.width()
    w.input_name.setText('2027학년도 학교 교육과정 운영 계획 제출 준비')
    assert w.btn_intake.isHidden()
    w.input_name.clear()
    assert not w.btn_intake.isHidden()


def test_background_check_never_raises(win, monkeypatch):  # noqa: F811
    """타이머에서 예외가 나가면 앱이 꺼진다."""
    from ui.intake_folder import watch
    monkeypatch.setattr(F, 'folder', lambda: (_ for _ in ()).throw(RuntimeError('db')))
    n = watch().count
    watch().refresh()
    assert watch().count == n


def test_task_name_without_year(win, tmp_path):  # noqa: F811
    from intake_items import without_year
    for a, b in (('2027학년도 동아리 신청', '동아리 신청'), ('2027년 동아리 신청', '동아리 신청'), ('2027. 동아리 신청', '동아리 신청'),
                 ('2027년 1월 급식비 보고', '1월 급식비 보고'), ('2020.3.1.자 교원명부', '2020.3.1.자 교원명부'),
                 ('2027. 3. 1.자 명부', '2027. 3. 1.자 명부'), ('2027년 3월 1일자 명부', '2027년 3월 1일자 명부'),
                 ('2027~2028학년도 계획', '2027~2028학년도 계획'), ('2027학년도', '2027학년도'), ('동아리 2027년 신청', '동아리 2027년 신청')):
        assert without_year(a) == b, a
    w, app, db = win
    root = tmp_path / '공문'
    for no, name in ((31, '2027학년도 정보공시 제출'), (32, '2027년 안전점검 제출')):
        official(root, no, lines=[l.replace('2027년 정보공시 자료 제출 안내', name) for l in DOC])
    d = _press(w, app)
    a, b = d.panes
    ra, rb = (next(r for r in p.rows if r.item.main) for p in d.panes)
    assert not d.cb_no_year.isChecked() and '2027' in ra.name.text()      # 처음에는 꺼져 있다
    b.rows[0].name.setPlainText('2027년 내가 쓴 이름')
    d.cb_no_year.click()                                                 # 한 번에 모두
    assert not ra.name.text().startswith('2027') and not a.row.title.text().startswith('2027')
    assert b.rows[0].name.text() == '2027년 내가 쓴 이름'                 # 직접 고친 것은 그대로
    _click(d)
    _click(d)
    d.btn_add.click()
    ts = [t for t in db.get_tasks(w.window_id) if t['name'].startswith('정보공시')]
    assert ts and '2027학년도' in json.loads(ts[0]['draft'])['title']      # 회신 공문 제목에는 연도
    official(root, 33, lines=[l.replace('2027년 정보공시 자료 제출 안내', '2027년 급식 제출') for l in DOC])
    d = _press(w, app)
    assert d.cb_no_year.isChecked() and not d.pane.rows[0].name.text().startswith('2027')   # 기억한다
    d.cb_no_year.click()
    assert d.pane.rows[0].name.text().startswith('2027년')
    d.reject()


def test_single_doubtful_date_can_be_accepted(win, tmp_path):  # noqa: F811
    """날짜가 하나뿐이고 확실하지 않아도 체크해서 넣을 수 있다."""
    w, app, db = win
    root = tmp_path / '공문'
    official(root, 61, lines=[l.replace('나. 제출기한: 2027. 1. 8.(금) 10:00까지', '나. 제출기한: 2026. 12. 21.(월)까지') for l in DOC if '권한 신청' not in l])
    d = _press(w, app)
    row, = [r for r in d.pane.rows if not r.item.event]
    assert row.solo and row.item.when and not d.btn_add.isEnabled() and not row.cb.isHidden()
    assert '체크' in d.lbl_wait.text()
    row.cb.click()
    d.btn_add.click()
    assert [t['deadline'] for t in db.get_tasks(w.window_id)] == ['2026-12-21']


def test_click_date_opens_calendar(win, tmp_path):  # noqa: F811
    """날짜를 누르면 달력이 뜨고, [확인]을 눌러야 바뀐다. 휠 · Esc로는 바뀌지 않는다."""
    from PyQt5.QtCore import QPoint, QPointF, Qt
    from PyQt5.QtGui import QWheelEvent
    from PyQt5.QtTest import QTest
    w, app, db = win
    official(tmp_path / '공문', 62, lines=[l for l in DOC if '제출기한' not in l and '권한 신청' not in l])
    d = _press(w, app)
    row = d.pane.rows[0]
    assert row.item.when == '' and row.lbl.text() == '날짜 고르기' and row.left.isHidden() and not d.btn_add.isEnabled()
    row.lbl.click()
    pop = row.pop
    pop.cb_time.setChecked(True)
    t = pop.ed_time
    app.sendEvent(t, QWheelEvent(QPointF(5, 5), QPointF(t.mapToGlobal(QPoint(5, 5))), QPoint(), QPoint(0, -120), Qt.NoButton, Qt.NoModifier, Qt.NoScrollPhase, False))
    assert t.time().toString('HH:mm') == '17:00'
    QTest.keyClick(pop, Qt.Key_Escape)
    app.processEvents()
    assert d.isVisible() and row.item.when == '' and not d.btn_add.isEnabled()
    row.lbl.click()
    today = row.pop.cal.selectedDate().toString('yyyy-MM-dd')             # 처음 보이던 오늘을 그대로 고름
    row.pop.btn_ok.click()
    assert row.item.when == today and row.left.text() == '오늘까지' and d.btn_add.isEnabled()
    d.reject()


@pytest.mark.parametrize('days,text,near', [(20, '20일 남음', False), (7, '7일 남음', True), (0, '오늘까지', True), (-3, '이미 3일 지났어요', True)])
def test_days_left_under_date(win, days, text, near):  # noqa: F811
    from datetime import date, timedelta
    from intake_items import Item
    from ui.intake_design import P
    from ui.intake_dialog import ItemRow
    d = date.today() + timedelta(days)
    row = ItemRow(Item('점검표 제출', d.isoformat() + ' 14:00'), lambda: None)
    assert row.left.text() == text and (P.ASK in row.left.styleSheet()) == near
    assert row.lbl.text().endswith(f"{d.month}. {d.day}.({'월화수목금토일'[d.weekday()]}) 14:00")


def test_design_menu_changes_colour_and_is_remembered(win, tmp_path):  # noqa: F811
    from ui import intake_design as D
    from PyQt5.QtCore import QTimer
    w, app, db = win
    for n in (31, 32):
        official(tmp_path / '공문', n)
    d = _press(w, app)
    assert D.P.NAME == 'cream' and D.P.SIDE in d.styleSheet()
    name = d.pane.rows[0].name
    name.setPlainText('고친 이름')
    QTimer.singleShot(0, lambda: d._menu.close())
    d.btn_menu.click()                                                    # ⋯ → 디자인
    assert [a.text().split('  (')[0].strip('✓ ') for a in d._design_actions.values()] == list(D.LABELS.values())
    assert d._design_actions['cream'].text().startswith('✓')
    old = d.btn_add.styleSheet()
    for key in D.LABELS:
        d._design_actions[key].trigger()
        assert D.P.NAME == key and D.P.SIDE in d.styleSheet() and D.P.GO in d.btn_add.styleSheet()
    assert d.btn_add.styleSheet() != old and name.text() == '고친 이름'
    d._design_actions['navy'].trigger()
    d.reject()
    D.load('cream')
    d = _press(w, app)
    assert D.P.NAME == 'navy'
    d.reject()
    D.load('cream')


def _contrast(a, b):
    def lum(c):
        v = [int(c[i:i + 2], 16) / 255 for i in (1, 3, 5)]
        v = [x / 12.92 if x <= .03928 else ((x + .055) / 1.055) ** 2.4 for x in v]
        return .2126 * v[0] + .7152 * v[1] + .0722 * v[2]
    x, y = sorted((lum(a), lum(b)), reverse=True)
    return (x + .05) / (y + .05)


@pytest.mark.parametrize('dark', [False, True])
def test_every_design_is_readable(monkeypatch, dark):
    """다섯 디자인 모두 글씨와 바탕의 밝기 차이가 4.5 : 1 이상."""
    from ui import intake_design as D
    monkeypatch.setattr(D, '_DARK', dark)
    P = D.P
    for key in D.LABELS:
        D.load(key)
        for fg, bg in [('TEXT', 'PAPER'), ('MUTED', 'PAPER'), ('LINK', 'PAPER'), ('ASK', 'PAPER'), ('TEXT', 'HEAD'), ('TEXT', 'SIDE'), ('MUTED', 'SIDE'),
                       ('ASK', 'SIDE'), ('LINK', 'SIDE'), ('MUTED', 'HOVER'), ('ASK', 'HOVER'), ('TEXT', 'HV'), ('ASK', 'HV'), ('MUTED', 'BG'), ('GO_TEXT', 'GO'), ('GO_TEXT', 'GO_HOVER'), ('DK', 'PAPER')]:
            assert _contrast(getattr(P, fg), getattr(P, bg)) >= 4.5, (key, fg, bg, round(_contrast(getattr(P, fg), getattr(P, bg)), 2))
    monkeypatch.setattr(D, '_DARK', False)
    D.load(D.DEFAULT)


TWO = [l.replace('나. 제출기한: 2027. 1. 8.(금) 10:00까지', '나. 1차 점검: 2027. 1. 12.(화)까지') for l in DOC if '권한 신청' not in l]
TWO.insert(next(i for i, l in enumerate(TWO) if '1차 점검' in l) + 1, 'P:  다. 2차 점검: 2027. 1. 15.(금)까지')


def test_two_dates_get_different_names_and_all_or_nothing(win, tmp_path, monkeypatch):  # noqa: F811
    from PyQt5.QtWidgets import QMessageBox
    w, app, db = win
    root = tmp_path / '공문'
    p = official(root, 71, lines=TWO)
    d = _press(w, app)
    rows = [r for r in d.pane.rows if not r.item.event]
    assert [r.name.text()[-4:] for r in rows] == ['(1차)', '(2차)']
    for r in rows:
        r.cb.setChecked(True)
    real, said, n = db.add_task, [], []

    def fails_second(*a, **k):
        n.append(1)
        if len(n) == 2:
            raise RuntimeError
        return real(*a, **k)
    monkeypatch.setattr(QMessageBox, 'warning', lambda *a: said.append(a[2]))
    monkeypatch.setattr(db, 'add_task', fails_second)
    _click(d)
    assert said and not db.get_tasks(w.window_id) and os.path.exists(p)      # 하나도 넣지 않고 파일도 제자리
    _click(d)
    assert len(db.get_tasks(w.window_id)) == 2


def test_twin_becomes_done(win, tmp_path):  # noqa: F811
    import shutil
    w, app, db = win
    root = tmp_path / '공문'
    a = official(root, 81)
    shutil.copy(a, str(a).replace('-81_', '-82_'))
    official(root, 83)
    d = _press(w, app)
    _click(d)
    twin = next(p for p in d.panes if p.entry.prefix.endswith('82'))
    other = next(p for p in d.panes if p.entry.prefix.endswith('83'))
    assert twin.dup and not other.dup
    d.show_pane(twin)
    assert d.btn_add.text() == '파일만 정리하기'
    d.reject()


def test_escape_ends_editing_first(win, tmp_path):  # noqa: F811
    from PyQt5.QtCore import Qt
    from PyQt5.QtTest import QTest
    w, app, db = win
    official(tmp_path / '공문', 91, lines=GUIDE)
    d = _press(w, app)
    name = d.pane.rows[0].name
    name.setFocus()
    name.setPlainText('고친 이름')
    QTest.keyClick(name, Qt.Key_Escape)
    assert d.isVisible() and name.text() == '고친 이름' and d.focusWidget() is not name
    QTest.keyClick(d.focusWidget(), Qt.Key_Escape)
    assert not d.isVisible()


def test_gist_goes_to_memo_and_shows_source(win, tmp_path):  # noqa: F811
    w, app, db = win
    official(tmp_path / '공문', 95)
    d = _press(w, app)
    box = d.pane.gist_proof
    assert dict(d.pane.gist)['할 일'].endswith('제출')
    box.btn.click()
    assert '제출하고자' in box.snip.body.text() or '제출' in box.snip.body.text()
    d.btn_add.click()
    notes = db.get_tasks(w.window_id)[0]['notes']
    assert '할 일: ' in notes and '제출할 곳: ' in notes and '바랍니다' not in notes


def test_long_file_name_does_not_push_window_sideways(win, tmp_path):  # noqa: F811
    w, app, db = win
    root = tmp_path / '공문'
    official(root, 96)
    (root / f'{S}-96_첨부_{"아주긴기관이름_" * 8}계획.pdf').write_bytes(b'%PDF')
    d = _press(w, app)
    assert d.pane._plan.unread
    app.processEvents()
    assert d.pane._scroll.horizontalScrollBar().maximum() == 0 and d.pane._inner.minimumSizeHint().width() <= d.pane._scroll.viewport().width()


def test_no_needless_words(win, tmp_path):  # noqa: F811
    """값을 되풀이하는 글은 없고, [원문]을 눌러야 근거가 나온다."""
    from PyQt5.QtWidgets import QLabel
    from ui.intake_dialog import _Proof
    w, app, db = win
    official(tmp_path / '공문', 97)
    d = _press(w, app)
    app.processEvents()
    seen = ' '.join(x.text() for x in d.pane.findChildren(QLabel) if x.isVisible())
    for t in ('보낸 곳을 넣었어요', '이 PC 안에서만', '정해진 서식을', '파일 1개', f'{S}-97'):
        assert t not in seen
    proof = d.pane.rows[0].proof
    assert isinstance(proof, _Proof) and proof.isHidden() and proof.btn.isVisible()
    proof.btn.click()
    assert proof.isVisible() and proof.snip.body.text()
    proof.btn.click()
    assert proof.isHidden()


def _texts(d):
    from PyQt5.QtWidgets import QLabel, QLineEdit, QPushButton
    from ui.intake_dialog import _NameEdit
    return [x.text() for t in (QLabel, QLineEdit, QPushButton, _NameEdit) for x in d.pane.findChildren(t) if x.isVisible()]


def _with(lines):
    at = next(i for i, l in enumerate(DOC) if l.startswith('P:2. '))
    end = next(i for i, l in enumerate(DOC) if '교육지원청교육장' in l)
    return DOC[:at] + lines + DOC[end:]


def test_each_work_shows_its_own_place_once(win, tmp_path):  # noqa: F811
    """업무마다 내는 곳이 다르면 업무 줄의 오른쪽 칸에 하나씩."""
    w, app, db = win
    official(tmp_path / '공문', 98, lines=_with([
        'P:2. 다음과 같이 제출하여 주시기 바랍니다.', 'P:  가. 참석자 명단 제출', 'P:    1) 제출 기한: 2027. 1. 5.(화)', 'P:    2) 제출 방법: 아래 링크 접속 후 신청', 'P:  나. 편성표 제출',
        'R:구분|제출 대상 (→ 제출처)|제출 내용|제출방법|제출 기한', 'R:2차 제출|고등학교 (→담당 컨설턴트)|◦ 편성표 수정본|업무메일 제출|2027. 1. 8.(금)',
        'R:최종 제출|고등학교 (→학교교육과)|◦ 편성표 최종본|공문 제출|2027. 1. 29.(금)', 'P:끝.']))
    d = _press(w, app)
    app.processEvents()
    seen = _texts(d)
    assert seen.count('제출할 곳') == 1 and '링크로 신청' in seen and '업무메일' in seen and '공문' in seen
    a, b, c = d.pane.rows
    assert a.dest is None and b.dest.text() == '담당 컨설턴트' and c.dest.text() == '○○교육지원청 학교교육과'
    b.dest.setText('장학사')
    d.btn_add.click()
    app.processEvents()
    notes = {t['name']: t['notes'] for t in db.get_tasks(w.window_id)}
    pick = lambda k: next(v for n, v in notes.items() if k in n)
    assert '제출할 곳' not in pick('명단') and '제출할 곳: 장학사\n제출방법: 업무메일' in pick('수정본') and '제출할 곳: ○○교육지원청 학교교육과' in pick('최종본')


def test_choose_between_two_departments(win, tmp_path):  # noqa: F811
    """고르기 전에는 버튼만, 고른 뒤에는 고른 곳만. [바꾸기]로 다시 고른다. 고른 것을 기억하지 않는다."""
    from PyQt5.QtWidgets import QPushButton
    w, app, db = win
    for n in (98, 99):
        official(tmp_path / '공문', n, lines=_with([
            'P:2. 현황을 제출하여 주시기 바랍니다.', 'P:  나. 제출 기한 및 제출처', 'P:    1) 공립 고등학교 → 교육과정과: 2027. 1. 8.(금)까지', 'P:    2) 사립 고등학교 → 행정과: 2027. 1. 8.(금)까지  끝.']))
    d = _press(w, app)
    app.processEvents()
    btn = lambda t: next(b for b in d.pane.findChildren(QPushButton) if b.text() == t)
    seen = _texts(d)
    assert '공립 → 교육과정과' in seen and '사립 → 행정과' in seen and not any('○○교육지원청 교육과정과' in t for t in seen) and not d.btn_add.isEnabled()
    btn('공립 → 교육과정과').click()
    app.processEvents()
    seen = _texts(d)
    assert '○○교육지원청 교육과정과' in seen and not any('→' in t for t in seen) and d.btn_add.isEnabled()
    btn('바꾸기').click()
    assert not d.btn_add.isEnabled() and btn('사립 → 행정과').isVisible()
    btn('사립 → 행정과').click()
    first = d.pane
    d.btn_add.click()
    for _ in range(60):
        app.processEvents()
        if d.pane is not first:
            break
        import time
        time.sleep(.02)
    assert any('제출할 곳: ○○교육지원청 행정과' in t['notes'] for t in db.get_tasks(w.window_id))
    assert d.pane is not first and not d.btn_add.isEnabled()


@pytest.mark.parametrize('own_bar', [False, True])                          # True: Windows처럼 창 안의 머리줄이 제목 줄을 대신할 때
def test_title_bar_stays_on_screen_and_window_can_be_dragged(win, tmp_path, monkeypatch, own_bar):  # noqa: F811
    """업무창이 화면 맨 위에 있어도 제목 줄이 화면 밖으로 나가지 않고, 빈 곳을 끌어도 움직인다."""
    from PyQt5.QtCore import QEvent, QPoint, Qt
    from PyQt5.QtGui import QMouseEvent
    from PyQt5.QtWidgets import QApplication
    w, app, db = win
    for n in (98, 99):
        official(tmp_path / '공문', n)
    from ui import intake_dialog as I
    if own_bar != I.CAPTION_HIDDEN:
        if not own_bar:
            pytest.skip('Windows에서는 늘 창 안의 머리줄을 쓴다')
        monkeypatch.setattr(I, 'CAPTION_HIDDEN', True)
        monkeypatch.setattr('ui.native_frame.setup_native_frame', lambda win: None)
    w.move(40, 0)
    d = _press(w, app)
    app.processEvents()
    a = QApplication.primaryScreen().availableGeometry()
    assert d.btn_close.isVisible() == own_bar and d.btn_menu.isVisible()
    assert d.geometry().top() >= a.top() + (0 if own_bar else 20) and d.geometry().bottom() <= a.bottom() + 1
    d.move(40, -60)
    d._keep_bar()
    assert d.frameGeometry().top() >= a.top()

    def send(kind, at, buttons):
        p = d.lbl_count.mapFromGlobal(at)
        QApplication.sendEvent(d.lbl_count, QMouseEvent(kind, p, d.windowHandle().mapFromGlobal(at), at, Qt.LeftButton if kind != QEvent.MouseMove else Qt.NoButton, buttons, Qt.NoModifier))
    old, at = d.pos(), d.lbl_count.mapToGlobal(QPoint(3, 3))
    send(QEvent.MouseButtonPress, at, Qt.LeftButton)
    send(QEvent.MouseMove, at + QPoint(50, 30), Qt.LeftButton)
    send(QEvent.MouseButtonRelease, at + QPoint(50, 30), Qt.NoButton)
    assert d.pos() == old + QPoint(50, 30)


def test_only_if_you_want_is_told_under_title(win, tmp_path):  # noqa: F811
    """꼭 내지 않아도 되는 공문: 제목 아래에 붉은 글씨, 누르면 원문. 체크는 그대로 둔다."""
    at = next(i for i, l in enumerate(DOC) if l.startswith('P:2. '))
    wish = DOC[:at + 1] + ['P:  ※ 지원을 희망하는 학교에서는 기한 내에 제출하여 주시기 바랍니다.'] + DOC[at + 1:]
    _, d = _drop(*win[:2], [official(tmp_path, 1, lines=wish)])
    p = d.pane
    assert p.btn_only.text() == '희망하는 학교만' and p.btn_only.isVisible()
    assert all(r.cb.isChecked() for r in p.rows if not r.item.event) and d.btn_add.isEnabled()
    assert p._only.isHidden()
    p.btn_only.click()
    assert p._only.isVisible() and '희망하는 학교에서는' in p._only.snip.body.text()
    p.btn_only.click()
    assert p._only.isHidden()
    d.close()


def test_ordinary_document_has_no_such_words(win, tmp_path):  # noqa: F811
    _, d = _drop(*win[:2], [official(tmp_path, 1)])
    assert d.pane.btn_only is None
    d.close()


def test_look_table(win, tmp_path):  # noqa: F811
    """「직접 볼 것」: 안 나온 날짜를 업무로 더하면 그 줄이 사라지고, 못 읽은 붙임은 남는다. 알릴 것이 없으면 표도 없다."""
    w, app, db = win
    root = tmp_path / '공문'
    at = next(i for i, l in enumerate(DOC) if '제출기한' in l) + 1
    official(root, 61, lines=DOC[:at] + ['P:  ※ 변동사항은 1. 22.(금) 오전까지 담당자에게 연락 바람'] + DOC[at:])
    (root / f'{S}-61_붙임1. 일정.png').write_bytes(b'x')
    d = _press(w, app)
    p = d.pane
    assert p._look.isVisible() and [x.when[:10] for x in p._plan.missed] == ['2027-01-22']
    n, k = len(p.chosen()), len(p.look)
    add = next(b for b in p._look.findChildren(type(d.btn_add)) if b.text() == '업무로 추가')
    add.click()
    assert len(p.chosen()) == n + 1 and p.look[0] is None and add.isHidden() is False and not add.isVisible() and p._look.isVisible() == (k > 1)
    d.btn_add.click()
    assert '2027-01-22' in [t['deadline'][:10] for t in db.get_tasks(w.window_id)]
    official(root, 62)
    assert not [x for x in _press(w, app).pane._plan.missed]
