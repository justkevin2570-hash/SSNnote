"""공문 정리: 필요한 것만 읽기(개인정보가 남지 않는지) · 기한 · 제출할 곳 · 붙임 · 업무로 넣기."""
import json
import sys
import zipfile
from datetime import date
from xml.sax.saxutils import escape

import pytest

import doc_intake as I

NS = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
      'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"')
SECRET = ('홍비밀', '김비밀', '비밀고등학교', '비밀시', '123-4567', 'secret@', '5678')
DOC = ['P:○○교육지원청', 'R:수신|비밀고등학교장', 'P:(경유)', 'R:제목|[제출] 2027년 정보공시 자료 제출 안내',
       'P:1. 관련: 학교교육과-987(2026. 12. 1.)', 'P:2. 다음과 같이 제출하여 주시기 바랍니다.',
       'P:  가. 담당자 지정 및 입력 권한 신청: 2027. 1. 4.(월)까지', 'P:  나. 제출기한: 2027. 1. 8.(금) 10:00까지',
       'P:붙임  1. 제출 서식 1부.', 'P:      2. 작성 요령 1부.  끝.', 'P:○○교육지원청교육장', 'P:수신자  비밀고등학교장',
       'R:주무관|홍비밀|과장|전결 2026. 12. 29. 김비밀', 'P:협조자', 'P:시행 학교교육과-1234 (2026. 12. 29.) 접수 비밀고등학교-5678 (2026. 12. 30.)',
       'P:우 12345 비밀시 비밀로 1', 'P:전화 (02)123-4567 / secret@example.com / 대국민공개']


def _p(t):
    return '<text:p>' + escape(t).replace('  ', '<text:s text:c="2"/>') + '</text:p>'


def _content(lines):
    out = []
    for l in lines:
        kind, t = l.split(':', 1)
        if kind == 'P':
            out.append(_p(t))
        else:
            out.append('<table:table><table:table-row>' + ''.join(f'<table:table-cell>{_p(c)}</table:table-cell>' for c in t.split('|'))
                       + '</table:table-row></table:table>')
    return ''.join(out)


def make_odt(path, lines=DOC, wrap='{}', styles='', head='', manifest=''):
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('mimetype', 'application/vnd.oasis.opendocument.text')
        z.writestr('content.xml', f'<?xml version="1.0"?>{head}<office:document-content {NS}><office:body><office:text>'
                   + wrap.format(_content(lines)) + '</office:text></office:body></office:document-content>')
        z.writestr('meta.xml', '<m>작성자 홍비밀</m>')
        if styles:
            z.writestr('styles.xml', f'<s {NS}><footer>{styles}</footer></s>')
        if manifest:
            z.writestr('META-INF/manifest.xml', manifest)
    return str(path)


BOX = '<table:table><table:table-row><table:table-cell>{}</table:table-cell></table:table-row></table:table>'
FRAME = '<text:p><draw:frame><draw:text-box>{}</draw:text-box></draw:frame></text:p>'


@pytest.mark.parametrize('wrap', ['{}', BOX, FRAME])
def test_reads_only_allowed_parts(tmp_path, wrap):
    d = I.read_official(make_odt(tmp_path / 'a.odt', wrap=wrap))
    assert (d.title, d.doc_no, d.org) == ('[제출] 2027년 정보공시 자료 제출 안내', '학교교육과-1234(2026. 12. 29.)', '○○교육지원청')
    assert d.body.startswith('1. 관련') and d.body.endswith('끝.') and d.end_found
    r = I.analyze(d, ['붙임1. 제출 서식.hwpx', '붙임2. 작성 요령.pdf'])
    assert not [s for s in SECRET if s in repr(d) + repr(r)]
    assert r.sure and r.deadline.when == '2027-01-08 10:00' and r.attach_ok
    assert r.dest == '○○교육지원청 학교교육과' and r.dest_sure
    assert [(t.name, t.when, t.checked) for t in r.tasks] == [('2027년 정보공시 자료 제출', '2027-01-08 10:00', True),
                                                              ('담당자 지정 및 입력 권한 신청', '2027-01-04', True)]


def test_no_end_mark_still_drops_signatures(tmp_path):
    """「끝.」을 빠뜨린 공문이어도 결재자 · 연락처는 남지 않는다."""
    lines = [l.replace('  끝.', '') for l in DOC]
    d = I.read_official(make_odt(tmp_path / 'a.odt', lines))
    assert not d.end_found and '작성 요령' in d.body and '교육장' not in d.body
    assert not [s for s in SECRET if s in repr(d)]
    d = I.read_official(make_odt(tmp_path / 'b.odt', [l for l in lines if '시행' not in l]))      # 시행 줄까지 없으면
    assert not [s for s in SECRET if s in repr(d)] and d.doc_no == ''


def test_number_in_page_footer(tmp_path):
    d = I.read_official(make_odt(tmp_path / 'a.odt', DOC[:10], styles=_p('홍비밀 시행 학교교육과-1234 (2026. 12. 29.) 전화 123-4567')))
    assert d.doc_no == '학교교육과-1234(2026. 12. 29.)' and '비밀' not in repr(d)


def test_bad_files_give_plain_reasons(tmp_path):
    (tmp_path / 'x.odt').write_bytes(b'locked by DRM')
    for path, word in ((tmp_path / 'x.odt', '깨졌거나'),
                       (make_odt(tmp_path / 'p.odt', manifest='<encryption-data/>'), '암호'),
                       (make_odt(tmp_path / 'e.odt', head='<!DOCTYPE a [<!ENTITY x SYSTEM "file:///etc/passwd">]>'), '다른 파일')):
        with pytest.raises(I.IntakeError) as e:
            I.read_official(str(path))
        assert word in str(e.value)
    with pytest.raises(I.NotOfficial):
        I.read_official(make_odt(tmp_path / 'n.odt', ['P:그냥 메모', 'P:홍비밀']))


def test_huge_xml_is_refused(tmp_path, monkeypatch):
    monkeypatch.setattr(I, 'MAX_XML', 500)
    with pytest.raises(I.IntakeError):
        I.read_official(make_odt(tmp_path / 'a.odt'))


def test_split_files(tmp_path):
    a = make_odt(tmp_path / 'a.odt')
    form = make_odt(tmp_path / '붙임 서식.odt', ['P:신청서'])
    pdf = tmp_path / 'b.pdf'
    pdf.write_bytes(b'')
    path, doc, rest = I.split_files([str(pdf), form, a])
    assert path == a and set(rest) == {str(pdf), form}
    assert I.split_files([str(tmp_path)])[0] == a                                 # 폴더째
    for paths, word in (([str(pdf)], '.odt'), ([], '없어요')):
        with pytest.raises(I.IntakeError, match=word):
            I.split_files(paths)
    b = make_odt(tmp_path / 'c.odt')
    with pytest.raises(I.IntakeError, match='하나씩'):
        I.split_files([a, b])


ISSUED = date(2026, 12, 29)
SURE = [
    ('가. 제출기한: 2027. 1. 8.(금) 17:00', '2027-01-08 17:00'),
    ('제출기한: 1. 8.(금)까지', '2027-01-08'),                                   # 12월 공문의 1월 = 이듬해
    ('제출기한 : ’27. 1. 8.(금) 오후 5시까지', '2027-01-08 17:00'),
    ('2027년 1월 8일(금) 18시까지 공문으로 제출하여 주시기 바랍니다.', '2027-01-08 18:00'),
    ('제출기간: 2026.12.30.(수)~1.8.(금) 16:00까지', '2027-01-08 16:00'),
    ('제출기한\t2027-01-08(금)', '2027-01-08'),
    ('제출기한\n2027. 1. 8.(금)', '2027-01-08'),                                  # 표의 이름 칸이 윗줄
    ('제출마감: 2027. 1. 8. 정오', '2027-01-08 12:00'),
    ('제출: 2027. 1. 8.(금) 15시 30분까지', '2027-01-08 15:30'),
    ('접수기간: 2027.1.4.(월)~ 1. 8.(금) 10:00 ~ 17:00', '2027-01-08 17:00'),      # 끝 시각
    ('신청기간: 2027. 1. 4.(월)부터 1. 8.(금)까지', '2027-01-08'),
    ('2027. 1. 8.(금)한 제출하여 주시기 바랍니다.', '2027-01-08'),
    ('가. 일시: 2027. 1. 15.(금) 14:30(14:20까지 등록)\n나. 신청 기간: 2027. 1. 4.(월)~1. 8.(금) 15:00까지', '2027-01-08 15:00'),
]
ASK = ['제출기한: 2027. 1. 8.(목)까지',                                          # 요일이 틀림
       '제출기한: 회의 종료 후 3일 이내 제출하여 주시기 바랍니다.',
       '1차 제출: 2027. 1. 5.(화)까지, 2차 제출: 2027. 1. 8.(금)까지',
       '신청기간: 2027. 1. 4.(월)부터 선착순',
       '신청기간: 2027. 1. 14.(목) 09:00~교육일 전일 정오',
       '제출기한: 2026. 1. 8.(목)까지',                                          # 보낸 날보다 앞섬
       '붙임 서식을 작성하여 제출하여 주시기 바랍니다.']
NONE = ['1. 관련: 총무과-123(2027. 1. 8.)', '「초·중등교육법」(2027. 1. 8. 시행)을 안내합니다.', '예산은 3.5% 늘고 10.5명이 참여',
        '일시: 2027. 1. 8.(금) 14:00, 장소: 대강당']


def _an(body):
    return I.analyze(I.Official('자료 안내', body, '중등교육과-1(2026. 12. 29.)', '△△교육청', ISSUED))


@pytest.mark.parametrize('body, when', SURE)
def test_deadline_found(body, when):
    r = _an(body)
    assert r.deadline and r.deadline.when == when and r.sure, r.ask


@pytest.mark.parametrize('body', ASK)
def test_unclear_deadline_is_asked(body):
    r = _an(body)
    assert not r.sure and r.ask


@pytest.mark.parametrize('body', NONE)
def test_other_dates_are_not_deadlines(body):
    r = _an(body)
    assert r.deadline is None and r.sure and not any(t.checked for t in r.tasks)


def test_sender_is_checked_in_two_places():
    assert I.sender_of('가나도교육청 학교정책과-1(2026. 1. 2.)', '가나도교육청')[:2] == ('가나도교육청 학교정책과', True)
    assert I.sender_of('학교정책과-1', '가나도교육청')[:2] == ('가나도교육청 학교정책과', True)
    assert I.sender_of('가나도교육청 학교정책과-1', '')[:2] == ('가나도교육청 학교정책과', True)
    name, ok, _, opts = I.sender_of('가나교육지원청 학무과-1', '다라교육지원청')
    assert not ok and len(opts) == 2
    assert I.sender_of('학무과-1', '')[1] is False


@pytest.mark.parametrize('body, dest', [
    ('기한 내에 ○○교육지원청 학교교육과로 제출하여 주시기 바랍니다.', '○○교육지원청 학교교육과'),
    ('학교교육과로 회신하여 주시기 바랍니다.', '△△교육청 학교교육과'),
    ('제출처: 한국교육개발원 통계센터', '한국교육개발원 통계센터'),
    ('우리 교육청으로 제출하여 주시기 바랍니다.', '△△교육청 중등교육과'),
    ('서식에 따라 결과로 제출', '△△교육청 중등교육과')])
def test_destination(body, dest):
    assert I.find_dest(body, '중등교육과-1(2026. 1. 2.)', '△△교육청')[0] == dest


def test_attachments_are_compared_by_name_only():
    names = I.attachment_names('붙임  1. 제출 서식 1부.\n      2. 작성 요령 1부.\n      3. 신청서 양식 1부.  끝.')
    assert names == ['제출 서식', '작성 요령', '신청서 양식']
    ok, note = I.check_attachments(names, ['붙임1. 제출 서식.hwpx', '붙임2. 작성 요령.pdf'])
    assert not ok and '신청서 양식' in note
    assert I.attachment_names('붙임  계획 1부.  끝.') == ['계획']


# ── 화면 ─────────────────────────────────────────────────────
@pytest.fixture
def win(tmp_path, monkeypatch):
    pytest.importorskip('PyQt5')
    from unittest.mock import MagicMock
    sys.modules.setdefault('winreg', MagicMock())
    import db
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path / 'db'))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'db' / 't.db'))
    db.init_db()
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    import window
    w = window.MemoWindow(db.get_first_window_id())
    w._open_windows = [w]
    w.show()
    app.processEvents()
    yield w, app, db
    w.close()


def _drop(w, app, paths):
    from PyQt5.QtCore import QMimeData, QPoint, QPointF, Qt, QUrl
    from PyQt5.QtGui import QDragEnterEvent, QDropEvent
    from PyQt5.QtTest import QTest
    m = QMimeData()
    m.setUrls([QUrl.fromLocalFile(p) for p in paths])
    a = (Qt.CopyAction | Qt.MoveAction, m, Qt.LeftButton, Qt.NoModifier)
    e = QDragEnterEvent(QPoint(100, 100), *a)
    app.sendEvent(w, e)
    shown = w._intake_drop.overlay.isVisible()
    d = QDropEvent(QPointF(100, 100), *a)
    app.sendEvent(w, d)
    assert d.dropAction() == Qt.CopyAction                       # 원본 파일은 옮기지 않는다
    for _ in range(200):                                         # 붙임은 뒤에서 읽는다
        QTest.qWait(30)
        if w._intake_drop.dialog is not None:
            break
    return shown, w._intake_drop.dialog


def test_drop_review_and_add(win, tmp_path):
    w, app, db = win
    odt = make_odt(tmp_path / '공문.odt')
    pdf = tmp_path / '붙임2. 작성 요령.pdf'
    pdf.write_bytes(b'%PDF')
    shown, dlg = _drop(w, app, [odt, str(pdf)])
    assert shown and w._intake_drop.overlay.isHidden() and dlg.isVisible()
    assert dlg._plan.unread and dlg._plan.unread[0][0] == '붙임2. 작성 요령.pdf'      # 못 읽은 붙임은 알려 준다
    assert dlg.btn_add.isEnabled() and dlg.btn_add.text().startswith('업무 2개')
    dlg.btn_add.click()
    ts = {t['name']: t for t in db.get_tasks(w.window_id)}
    t = ts['2027년 정보공시 자료 제출']
    assert t['deadline'] == '2027-01-08 10:00' and t['related_no'] == '학교교육과-1234(2026. 12. 29.)'
    assert '○○교육지원청 학교교육과' in t['notes'] and len(json.loads(t['attachments'])) == 2
    assert '정보공시 자료를 붙임과 같이 제출하고자' in json.loads(t['draft'])['body']
    raw = open(db.DB_PATH, 'rb').read()
    assert not [s for s in SECRET if s.encode() in raw] and '다음과 같이'.encode() not in raw     # 개인정보 · 본문은 저장 안 함
    assert db.tasks_with_related_no(t['related_no'])
    app.processEvents()
    w._intake_drop.dialog = None
    _, dlg = _drop(w, app, [odt])
    assert dlg.dup                                               # 같은 공문을 또 놓으면 알려 준다
    dlg.reject()


def test_unclear_must_be_chosen_first(win, tmp_path):
    w, app, db = win
    lines = [l.replace('나. 제출기한: 2027. 1. 8.(금) 10:00까지', '나. 2차 신청: 2027. 1. 8.(금)까지') for l in DOC]
    _, dlg = _drop(w, app, [make_odt(tmp_path / 'a.odt', lines)])
    assert not dlg.btn_add.isEnabled() and dlg.lbl_wait.text()
    row = next(r for r in dlg.rows if r.item.when == '2027-01-08')
    row.cb.setChecked(True)
    assert dlg.btn_add.isEnabled() and [r.item.when for r in dlg.chosen()] == ['2027-01-08']
    row._toggle_editor()
    row.btn_none.click()
    assert dlg.chosen()[0].item.when == ''
    n = len(dlg.rows)
    dlg.btn_more.click()                                         # 날짜 직접 추가
    assert len(dlg.rows) == n + 1 and len(dlg.chosen()) == 2
    dlg.reject()


def test_row_leaves_official_to_window(win, tmp_path):
    w, app, db = win
    from PyQt5.QtCore import QMimeData, QPoint, Qt, QUrl
    from PyQt5.QtGui import QDragEnterEvent
    from ui.task_row import TaskRow
    db.add_task(w.window_id, '업무', '')
    w._refresh_tasks()
    row = w.task_list_widget.findChildren(TaskRow)[-1]
    for name, mine in (('a.odt', False), ('a.pdf', True)):
        f = tmp_path / name
        f.write_bytes(b'')
        m = QMimeData()
        m.setUrls([QUrl.fromLocalFile(str(f))])
        assert row._drag_has_files(QDragEnterEvent(QPoint(5, 5), Qt.CopyAction, m, Qt.LeftButton, Qt.NoModifier)) is mine


# ── 실제 에듀파인 파일에서 나온 모양 (내용은 지어낸 것) ──────────
def _cell(*ps):
    return '<table:table-cell>' + ''.join(_p(p) for p in ps) + '</table:table-cell>'


def test_deadline_column_in_merged_table(tmp_path):
    cov = '<table:covered-table-cell/>'
    rows = [_cell('순서') + _cell('처리 학교') + _cell('제출처') + _cell('제출기한') + _cell('비고'),
            _cell('1') + _cell('소속', '학교') + _cell() + _cell('2027. 1. 5.(화)') + _cell('\U000f0802공문 제출', '\U000f0802서식1'),
            _cell('2') + _cell('받는', '학교') + cov + _cell('2027. 1. 7.(목)') + cov]
    table = '<table:table>' + ''.join(f'<table:table-row>{r}</table:table-row>' for r in rows) + '</table:table>'
    f = make_odt(tmp_path / 'a.odt', ['R:제목|겸임교사 신청 안내', 'P:1. 다음과 같이 신청하여 주시기 바랍니다.', 'P:@@', 'P:붙임  서식 1부.  끝.',
                                      'P:시행 인사과-12 ( 2026. 12. 29. )'])
    with zipfile.ZipFile(f) as z:
        xml = z.read('content.xml').decode().replace(_p('@@'), table)
    with zipfile.ZipFile(f, 'w') as z:
        z.writestr('content.xml', xml)
    d = I.read_official(f)
    r = I.analyze(d)
    assert [(o.when, o.label) for o in r.options] == [('2027-01-05', '제출기한'), ('2027-01-07', '제출기한')]
    assert not r.sure and '\U000f0802' not in d.body                 # 학교마다 기한이 달라서 물어본다


def test_own_draft_is_recognised(tmp_path):
    lines = ['P:○○학교', 'R:제목|교원명부 수정 제출', 'P:1. 교원명부를 붙임과 같이 제출합니다.', 'P:붙임  명부 1부.  끝.', 'R:시행|○○학교-15|(|)|접수|(|)']
    r = I.analyze(I.read_official(make_odt(tmp_path / 'a.odt', lines)))
    assert r.draft and r.doc_no == '○○학교-15' and r.sure and r.deadline is None
    assert not I.analyze(I.read_official(make_odt(tmp_path / 'b.odt'))).draft


def test_attachment_names_starting_with_year():
    body = '붙임  1.  2027. 운영 지침  1부.\n          2.  2027. 명단 <서식1> 1부\n   3. 2027. 3. 1.자 동의서 1부.  끝.'
    assert I.attachment_names(body) == ['2027. 운영 지침', '2027. 명단 <서식1>', '2027. 3. 1.자 동의서']
    assert I.attachment_names('붙임  2027. 3. 1.자 명부 1부.  끝.') == ['2027. 3. 1.자 명부']


def test_nameless_office_is_asked():
    d = I.find_dest('지역 교육지원청으로 공문 제출', '인사과-1(2026. 1. 2.)', '△△교육청')
    assert d[0] == '교육지원청' and not d[1] and '△△교육청 인사과' in d[3]
    assert I.find_dest('기한 내 도교육청에 제출', '인사과-1(2026. 1. 2.)', '△△교육청')[:2] == ('△△교육청 인사과', True)


@pytest.mark.parametrize('title, name', [
    ('[안내, 제출] 2027학년도 동아리 강사 지원 계획 안내 및 신청 안내', '2027학년도 동아리 강사 지원 신청'),
    ('연수 운영 안내 및 참가 신청 요청', '연수 운영 참가 신청'),
    ('[제출] 2027년 정보공시 자료 제출 안내', '2027년 정보공시 자료 제출'),
    ('인정번호 알림', '인정번호 알림')])
def test_task_name_keeps_the_action(title, name):
    assert I.task_name(title) == name
