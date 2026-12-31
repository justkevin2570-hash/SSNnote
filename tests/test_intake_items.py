"""붙임 읽기(attach_read) · 낼 것 목록과 원문 조각(intake_items) · 업무의 [공문 작성]. 내용은 모두 지어낸 것."""
import datetime
import json
import os
import sys
from datetime import date

import pytest

import attach_read as A
import doc_intake as I
import intake_items as M

FIX = os.path.join(os.path.dirname(__file__), 'fixtures')
ROW = '2\t학교\t운영 결과 보고\t2027년 6월 말~7월 말'


@pytest.mark.parametrize('name', ['plan.hwp', 'plan.hwpx'])
def test_hangul_files_keep_table_columns(name):
    L = A.read(os.path.join(FIX, name))
    assert '제출기한: 2027. 5. 14.(금)까지' in L and '연번\t주체\t내용\t시기' in L and ROW in L


def test_pdf_text_and_reasons(tmp_path):
    assert '제출기한: 2027. 5. 14.(금)까지' in A.read(os.path.join(FIX, 'plan.pdf'))
    (tmp_path / 'a.hwp').write_bytes(b'broken')
    (tmp_path / 'a.pdf').write_bytes(b'%PDF')
    (tmp_path / 'a.exe').write_bytes(b'MZ')
    for f, why in ((os.path.join(FIX, 'scan.pdf'), '글자가 없는'), (os.path.join(FIX, 'locked.hwp'), '암호'), (tmp_path / 'a.hwp', '깨졌'),
                   (tmp_path / 'a.pdf', '읽을 수 없'), (tmp_path / 'a.exe', '읽지 않는')):
        with pytest.raises(A.CantRead, match=why):
            A.read(str(f))


def test_html_and_excel(tmp_path, monkeypatch):
    import mimetypes
    monkeypatch.delitem(sys.modules, 'winreg', raising=False)
    monkeypatch.setattr(mimetypes, '_winreg', None, raising=False)  # 다른 시험이 넣은 가짜 winreg가 openpyxl을 막지 않게
    f = tmp_path / 'a.html'
    f.write_bytes('<html><head><meta charset="euc-kr"><style>x{}</style></head><body><p>계획</p><table><tr><th>내용</th><th>시기</th></tr>'
                  '<tr><td>보고서<br>제출</td><td>2027. 5. 14.</td></tr></table></body></html>'.encode('cp949'))
    assert A.read(str(f)) == ['계획', '내용\t시기', '보고서 제출\t2027. 5. 14.']
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active.append(['내용', '제출기한'])
    wb.active.append(['보고서 제출', datetime.date(2027, 5, 14)])
    wb.save(tmp_path / 'a.xlsx')
    assert A.read(str(tmp_path / 'a.xlsx'))[:2] == ['내용\t제출기한', '보고서 제출\t2027. 5. 14.']


# ── 낼 것 ──────────────────────────────────────────────────────
def plan(title, body, att=None, path='2027_본문_○○교육청_체육과_x.odt', no='체육과-1(2027. 4. 1.)'):
    d = I.Official(title, body, no, '○○교육청', date(2027, 4, 1), no_quote='시행 체육과-1 (2027. 4. 1.)')
    return M.build(d, I.analyze(d), path, att or {})


def rows(p):
    return [(x.name, x.when, x.checked, x.sure) for x in p.items if not x.event]


def test_school_rows_in_attached_plan():
    p = plan('동아리 운영 신청 안내', '1. 안내합니다.\n  가. 제출기한: 2027. 4. 23.(금)까지\n  나. 제출 자료\n    1) 신청서[붙임2]\n    2) 운영 계획서 1부\n  다. 제출처: 체육과\n끝.',
             {'계획.hwp': ['추진 일정', '연번\t주체\t내용\t시기', '1\t교육청\t선정 결과 보고\t2027년 5월 초', ROW, '3\t학교\t사업 정산서 제출\t추후 별도 안내',
                         '4\t학교\t신청서 제출\t2027년 4월 말']})
    assert rows(p) == [('동아리 운영 신청', '2027-04-23', True, True), ('동아리 운영 결과 보고', '2027-07-30', True, False)]
    ev = p.items[1].ev
    assert ev.table == [['주체', '내용', '시기'], ['학교', '운영 결과 보고', '2027년 6월 말~7월 말']] and '계획.hwp' in ev.src
    assert p.notes[0][0].startswith('사업 정산서 제출') and p.materials == ['신청서', '운영 계획서']
    ev = p.items[0].ev
    assert [t for t, hot in ev.lines if hot] == ['가. 제출기한: 2027. 4. 23.(금)까지'] and ev.marks == ['제출기한: 2027. 4. 23.(금)까지']
    assert p.no_sure and p.no_ev.marks == ['체육과-1 (2027. 4. 1.)'] and p.dest_state == 'sure' and p.dest_ev.marks == ['제출처: 체육과']


def test_deadline_only_in_attachment():
    p = plan('동아리 운영 신청 안내', '1. 붙임을 참고하여 제출하여 주시기 바랍니다.  끝.', {'계획.hwpx': ['제출기한: 2027. 4. 23.(금)까지']})
    assert rows(p) == [('동아리 운영 신청', '2027-04-23', True, True)] and not p.ask and p.dest_state == 'sender'


def test_attachment_disagrees():
    p = plan('동아리 운영 신청 안내', '1. 제출기한: 2027. 4. 23.(금)까지\n끝.', {'계획.hwp': ['제출기한: 2027. 4. 30.(금)까지']})
    assert [r[1:] for r in rows(p)] == [('2027-04-23', True, False), ('2027-04-30', False, False)] and '4월 30일' in p.items[0].why


def test_rounds_monthly_and_other_schools():
    p = plan('운영 결과 제출 안내', '1. 제출하여 주시기 바랍니다.\n 가. 1차 제출: 2027. 5. 14.(금)까지\n 나. 2차 제출: 2027. 7. 16.(금)까지\n끝.')
    assert rows(p) == [('운영 결과 제출 (1차)', '2027-05-14', True, True), ('운영 결과 제출 (2차)', '2027-07-16', True, True)]
    p = plan('운영 결과 제출 안내', '1. 제출하여 주시기 바랍니다.\n 가. 제출기한\n  1) 초등학교: 2027. 5. 14.(금)까지\n  2) 고등학교: 2027. 5. 21.(금)까지\n끝.')
    assert [(x.name, x.checked, x.pick) for x in p.items] == [('운영 결과 제출 (초등학교)', False, True), ('운영 결과 제출 (고등학교)', False, True)]
    p = plan('안전점검 결과 제출', '1. 매월 5일까지 안전점검 결과를 공문으로 제출하여 주시기 바랍니다.  끝.')
    assert p.items[0].recurrence == 'monthly' and p.items[0].when[8:] == '05'


def test_pdf_is_never_sure_and_unread_is_told():
    p = plan('운영 안내', '1. 붙임을 참고하여 제출하여 주시기 바랍니다.  끝.', {'a.pdf': ['제출기한: 2027. 4. 23.(금)까지'], 'b.pdf': '암호가 걸린 파일이에요'})
    assert p.items[0].when == '2027-04-23' and not p.items[0].sure and p.unread == [('b.pdf', '암호가 걸린 파일이에요')]


def test_number_needs_second_source():
    p = plan('운영 안내', '1. 안내합니다.  끝.', path='이름 바꾼 파일.odt')
    assert not p.no_sure and p.no_ev.lines


def test_vague_dates():
    f = lambda t, b=date(2026, 12, 23): M.read_vague(t, b)[:2]
    assert f('2027년 1월 말~ 2월 말') == (date(2027, 1, 21), date(2027, 2, 26))
    assert f('2월 초') == (date(2027, 2, 1), date(2027, 2, 10)) and f('12월 중순')[1] == date(2026, 12, 18)
    assert M.read_vague('추후 안내', date(2027, 1, 1)) is None


def test_mask_contacts():
    t = M.mask('담당: 장학사 홍비밀 (061)260-1234, a.b@example.com')
    assert '홍비밀' not in t and '1234' not in t and '@' not in t


def test_draft_text():
    import doc_format
    d = M.make_draft('2027년 동아리 운영 신청', '체육과-1(2027. 4. 1.)', ['신청서', '계획서'])
    assert d['body'] == ('1. 관련: 체육과-1(2027. 4. 1.)\n2. 2027년 동아리 운영을 붙임과 같이 신청하고자 합니다.\n\n'
                         '붙임  1. 신청서 1부.\n      2. 계획서 1부.  끝.') and not doc_format.check(d['body'])
    assert M.make_draft('강사 채용 및 채용 결과 보고')['body'].count('채용 결과를 붙임과 같이 보고하고자') == 1
    assert M.make_draft('교원 현황 (1차)')['title'] == '교원 현황 제출 (1차)'


# ── 업무의 공문 ────────────────────────────────────────────────
@pytest.fixture
def win(tmp_path, monkeypatch):
    pytest.importorskip('PyQt5')
    from unittest.mock import MagicMock
    sys.modules.setdefault('winreg', MagicMock())
    monkeypatch.setenv('APPDATA', str(tmp_path))
    import db
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path / 'db'))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'db' / 't.db'))
    db.init_db()
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    import document_editor
    import window
    monkeypatch.setattr(document_editor, 'load_ai_mode', lambda: 'none')
    document_editor.DocumentEditorWindow._instance = None
    w = window.MemoWindow(db.get_first_window_id())
    w._open_windows = [w]
    w.show()
    app.processEvents()
    yield w, app, db
    if document_editor.DocumentEditorWindow._instance:
        document_editor.DocumentEditorWindow._instance.close()
    w.close()


def test_task_document_stays_in_task(win):
    w, app, db = win
    t = db.add_task(w.window_id, '교원 현황 제출', '2027-05-14', related_no='교원과-3(2027. 4. 1.)')
    w._refresh_tasks()
    from ui.task_row import TaskRow
    row = next(r for r in w.task_list_widget.findChildren(TaskRow) if r.task['id'] == t)
    assert not hasattr(row.note_editor, 'btn_copy') and not hasattr(row.note_editor, 'btn_shot')
    row.note_editor.btn_doc.click()
    e = w._doc_editor
    assert e.isVisible() and e.title_input.text() == '교원 현황 제출' and '교원 현황을 붙임과 같이' in e.editor.toPlainText()
    assert db.get_task_draft(t) == ''                            # 열어 보기만 하면 남기지 않음
    e.editor.setPlainText('고친 본문  끝.')
    e.close()                                                    # 묻지 않고 업무에 남는다
    assert json.loads(db.get_task_draft(t))['body'] == '고친 본문  끝.' and not db.get_official_documents()
    w._open_task_document(t)
    e = w._doc_editor
    assert e.editor.toPlainText() == '고친 본문  끝.'
    e.save_document()
    e.editor.setPlainText('두 번째 본문  끝.')
    e.save_document()
    docs = db.get_official_documents()
    assert [d['content'] for d in docs] == ['두 번째 본문  끝.']      # 같은 업무의 공문은 하나로
    t2 = db.add_task(w.window_id, '회의 준비', '')
    w._open_task_document(t2)                                    # 다른 업무로 넘어가도 앞의 것은 그 업무에
    assert w._doc_editor is e and '회의 준비' in e.editor.toPlainText()
    assert json.loads(db.get_task_draft(t))['body'] == '두 번째 본문  끝.'
    e._new_document()
    e.title_input.setText('업무와 상관없는 공문')
    e.editor.setPlainText('새 글')
    e.close()
    assert '새 글' not in db.get_task_draft(t2)


def test_other_document_is_asked_first(win, monkeypatch):
    w, app, db = win
    from PyQt5.QtWidgets import QMessageBox
    t = db.add_task(w.window_id, '교원 현황 제출', '')
    e = w._ensure_doc_editor()
    e.show()
    e._enter_edit(generate=False)
    e.title_input.setText('쓰던 공문')
    e.editor.setPlainText('쓰던 본문')
    asked = []
    monkeypatch.setattr(QMessageBox, 'exec_', lambda self: asked.append(self.text()))     # 아무것도 안 누름 = 취소
    w._open_task_document(t)
    assert asked and e.editor.toPlainText() == '쓰던 본문' and db.get_task_draft(t) == ''


def test_highlight_survives_list_refresh(win):
    w, app, db = win
    from PyQt5 import sip
    from PyQt5.QtTest import QTest
    from ui.task_row import TaskRow
    t = db.add_task(w.window_id, '업무', '')
    w._refresh_tasks()
    w._highlight_task(t)
    row = next(r for r in w.task_list_widget.findChildren(TaskRow) if r.task['id'] == t)
    sip.delete(row)                                              # 강조가 풀리기 전에 줄이 없어져도
    QTest.qWait(1700)                                            # 앱이 멈추지 않는다


def test_draft_follows_delete_and_restore(win):
    w, app, db = win
    t = db.add_task(w.window_id, '교원 현황 제출', '')
    db.set_task_draft(t, '{"body": "초안"}')
    w._delete_task(db.get_task(t))
    h = db.get_task_history(w.window_id)[0]
    assert h['draft'] == '{"body": "초안"}' and not db.get_official_documents()
    db.restore_task(dict(h))
    assert db.get_tasks(w.window_id)[-1]['draft'] == h['draft']


def test_forms_inside_a_plan_go_to_matching_task():
    """계획 문서 뒤에 붙은 서식: 차례는 무시하고, 신청에는 신청서 · 결과 보고에는 보고서."""
    got = ['차례', '[서식 1] 운영 신청서 ······ 5', '1. 신청 후 [서식 1]을 제출합니다.', '주체\t내용\t시기', '학교\t운영 결과 보고\t2027년 7월 말',
           '[서식 1]', '', '동아리 운영 신청서', '<서식 2> 동아리 운영 결과 보고서', '[서식 3] 작성 예시']
    p = plan('2027년 동아리 운영 신청 안내', '제출기한: 2027. 5. 7.(금)까지 제출하여 주시기 바랍니다.', {'/a/○○고-1_붙임1. 운영 계획.hwp': got})
    assert [(f.name, f.where) for f in p.forms] == [('동아리 운영 신청서', '서식 1'), ('동아리 운영 결과 보고서', '서식 2')]
    first = next(i for i in p.items if i.main)
    later = next(i for i in p.items if '결과' in i.name)
    assert [f.name for f in M.submits_for(first, p)] == ['동아리 운영 신청서']
    assert [f.name for f in M.submits_for(later, p)] == ['동아리 운영 결과 보고서']
    assert '결과 보고서 1부' in json.loads(M.draft_for(later, p, ''))['body']


@pytest.mark.parametrize('line, said', [
    ('2. 지원 계획을 안내하니, 지원을 희망하는 학교에서는 관련 자료를 기한 내에 제출하여 주시기 바랍니다.', M.WISH_SCHOOL),
    ('  - 신청을 원하는 학교는 서식을 작성하여 제출', M.WISH_SCHOOL), ('  가. 신청 대상: 희망 학교', M.WISH_SCHOOL),
    ('2. 희망교에서는 붙임을 작성하여 신청하시기 바랍니다.', M.WISH_SCHOOL),
    ('2. 각 학교에서는 희망 연구회가 기한 내 신청할 수 있도록 안내하여 주시기 바랍니다.', M.WISH),
    ('  - 참여를 희망하는 교사는 링크로 신청', M.WISH), ('  ※ 희망 시 1. 8.까지 신청', M.WISH),
    ('  ※ 기한 내 미제출 시 “해당 없음”으로 간주', M.IF_NONE), ('  ※ 해당없는 경우 제출 생략', M.IF_NONE),
    ('  ※ 해당 사항이 없으면 제출하지 않음', M.IF_NONE),
    ('2. 참여를 희망하는 기관, 법인 및 단체에서는 신청하여 주시기 바랍니다.', M.WISH),
    ('[※ 2026. 9. 1.자 현황과 변동 없을 시 제출 생략]', M.IF_SAME), (' * 3식 학교에 해당하지 않는 학교는 제출 불필요', M.IF_NONE),
    # 꼭 내야 하거나 뜻이 다른 말
    ('  ※ 변동 사항이 없어도 반드시 제출', ''), ('  ※ 변경 없음으로 표시하여 제출', ''),
    ('  ※ 해당 없는 경우에도 반드시 제출', ''), ('  ※ 해당 없음으로 제출', ''), ('  ※ 해당자가 없더라도 공문으로 회신', ''),
    ('2. 장래 희망 조사 결과를 제출하여 주시기 바랍니다.', ''), ('  - 수강 희망 학생 명단을 제출', ''),
    ('2. 희망하는 과목을 조사하여 제출하여 주시기 바랍니다.', ''), ('  - 희망교실 운영 결과 제출', ''),
    ('2. 해당 학교에서는 다음과 같이 제출하여 주시기 바랍니다.', ''), ('  - 희망 교사 명단을 제출', '')])
def test_only_if(line, said):
    assert M.only_if(line)[0] == said
