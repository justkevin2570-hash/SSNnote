"""공문 처리 100가지 상황에서 찾은 것들 (지어낸 공문으로): 한 줄에 섞인 기한 · 오후 · 담당자 이름 · 붙임과 다른 날짜 · 그사이 바뀐 파일."""
import errno
import os
import shutil

import pytest

import doc_folder as F
import doc_intake as I
import intake_items as T
from tests.test_doc_intake import win  # noqa: F401

S = '○○고등학교-77'


def read(lines, title='[제출] 현황 조사 결과 제출 안내', school=S, attached=None):
    d = I.cut_official(['○○교육청', '제목 ' + title, '1. 관련: 학교교육과-900(2026. 12. 1.)', *lines, '붙임  서식 1부.  끝.',
                        '시행 학교교육과-1234 (2026. 12. 30.) 접수 ○○고등학교-5678 (2026. 12. 30.)'])
    r = I.analyze(d, list(attached or {}), school)
    return r, T.build(d, r, 'a.odt', attached or {})


def due(line, **k):
    r, p = read(['2. 아래와 같이 제출하여 주시기 바랍니다.', '  가. 제출기한: ' + line], **k)
    return [i.when for i in p.items if i.checked and i.sure and not i.event]


@pytest.mark.parametrize('line', [
    '(초) 2027. 1. 8.(금), (중) 2027. 1. 12.(화), (고) 2027. 1. 15.(금)',
    '초등학교 1. 8.(금), 중학교 1. 12.(화), 고등학교 1. 15.(금)까지',
    '초·중학교 2027. 1. 8.(금) / 고등학교 2027. 1. 15.(금)',
    '2027. 1. 8.(금)(초), 2027. 1. 12.(화)(중), 2027. 1. 15.(금)(고)',
    '2027. 1. 8.(금)까지 (단, 고등학교는 2027. 1. 15.(금)까지)',
    '(당초) 2027. 1. 8.(금) → (변경) 2027. 1. 15.(금)',
    '당초 2027. 1. 8.(금), 변경 2027. 1. 15.(금)',
    '2027. 1. 8.(금)에서 2027. 1. 15.(금)로 변경',
    '2027. 1. 15.(금)까지(당초 2027. 1. 8.(금))',
    '기존 2027. 1. 8.(금) -> 연장 2027. 1. 15.(금)',
])
def test_our_date_among_several_in_one_line(line):
    assert due(line) == ['2027-01-15']


def test_other_levels_and_unknown_split():
    line = '(초) 2027. 1. 8.(금), (중) 2027. 1. 12.(화), (고) 2027. 1. 15.(금)'
    assert due(line, school='○○중학교-1') == ['2027-01-12'] and due(line, school='○○초등학교-1') == ['2027-01-08']
    for line in ('공립 2027. 1. 8.(금), 사립 2027. 1. 15.(금)', '초 2027. 1. 8.(금), 중 2027. 1. 15.(금)'):      # 우리 것을 모르면 물어본다
        assert due(line) == []
        r, p = read(['  가. 제출기한: ' + line])
        assert p.ask and {i.when for i in p.items} == {'2027-01-08', '2027-01-15'}


@pytest.mark.parametrize('lines, want', [
    (['2. 기한을 연장하오니 제출하여 주시기 바랍니다.', '  가. 당초: 2027. 1. 8.(금)까지', '  나. 변경: 2027. 1. 15.(금)까지'], '2027-01-15'),
    (['2. 제출하여 주시기 바랍니다.', '구분\t당초\t변경', '제출기한\t2027. 1. 8.(금)\t2027. 1. 15.(금)'], '2027-01-15'),
    (['2. 서식을 작성하여 2027. 1.', '8.(금)까지 제출하여 주시기 바랍니다.'], '2027-01-08'),
    (['  가. 제출기한: 20270108까지'], '2027-01-08'),
    (['2. 제출 안내', '    1) 학교→교육지원청: 2027. 1. 8.(금)에서 2027. 1. 15.(금)로 변경하여 공문 제출'], '2027-01-15'),
    (['2. 각급학교에서는 2027. 1. 8.(금)까지 (단, 고등학교는 2027. 1. 15.(금)까지) 제출하여 주시기 바랍니다.'], '2027-01-15'),
    # 건드리지 말아야 하는 것
    (['  가. 제출기한: 2027. 1. 8.(금)까지 (고등학교 포함)', '  나. 당초 계획은 2027. 3. 2.(화)에 안내'], '2027-01-08'),
    (['  가. 제출기간: 2027. 1. 4.(월) ~ 1. 8.(금)'], '2027-01-08'),
    (['  가. 대상: 고등학교, 제출기한 2027. 1. 8.(금), 결과 발표 2027. 1. 20.(수)'], '2027-01-08'),
])
def test_changed_split_and_solid_dates(lines, want):
    r, p = read(lines)
    assert [i.when for i in p.items if i.checked and i.sure and not i.event] == [want]


@pytest.mark.parametrize('t, want', [
    ('5시까지', '17:00'), ('4:30까지', '16:30'), ('오후 5시', '17:00'), ('pm 5시', '17:00'), ('오전 6시', '06:00'), ('AM 10시', '10:00'), ('9시까지', '09:00'), ('12시', '12:00'),
    ('05:00', '05:00'), ('오전 9시 ~ 11시', '11:00'), ('오전 9시 ~ 3시', '15:00'), ('17:00', '17:00'), ('오전 4시 ~ 5시', '05:00')])
def test_afternoon_without_the_word(t, want):
    assert due('2027. 1. 8.(금) ' + t) == ['2027-01-08 ' + want]


def test_date_only_in_title():
    for title in ('현황 조사 결과 제출(~1. 8.) 안내', '현황 조사 결과 제출(2027. 1. 8.(금)까지)'):
        r, p = read(['2. 기한 내 제출하여 주시기 바랍니다.'], title)
        assert [(i.name, i.when, i.sure) for i in p.items] == [('현황 조사 결과 제출', '2027-01-08', True)]
        assert p.items[0].ev.src == '공문 제목'
    r, p = read(['2. 기한 내 제출하여 주시기 바랍니다.'], '현황 조사(2027. 1. 8. 기준) 결과 제출')
    assert not p.items[0].when


def test_two_due_dates_in_body_are_asked():
    r, p = read(['2. 2027. 1. 8.(금)까지 제출하여 주시기 바랍니다.', '  가. 제출기한: 2027. 1. 11.(월)까지'])
    assert not r.sure and {i.when for i in p.items} == {'2027-01-08', '2027-01-11'}
    r, p = read(['2. 담당자 지정 결과는 2027. 1. 5.(화)까지 회신하고', '  가. 제출기한: 2027. 1. 11.(월)까지'])      # 다른 일이면 묻지 않는다
    assert r.sure and r.deadline.when == '2027-01-11'


@pytest.mark.parametrize('t, dest, how', [
    ('학교교육과 담당자 홍길동', '○○교육청 학교교육과', ''), ('학교교육과 홍길동 주무관(061-123-4567)', '○○교육청 학교교육과', ''),
    ('학교교육과 홍길동', '○○교육청 학교교육과', ''), ('학교교육과 장학사 홍길동 전자우편', '○○교육청 학교교육과', '전자우편'),
    ('○○교육지원청 학교지원센터', '○○교육지원청 학교지원센터', ''), ('○○교육지원청 교무실', '○○교육지원청 교무실', ''),
    ('K-에듀파인 자료집계시스템', '○○교육청 학교교육과', 'K-에듀파인 자료집계시스템'), ('방문 또는 우편 제출', '○○교육청 학교교육과', '방문 또는 우편')])
def test_dest_keeps_no_person_and_gives_method(t, dest, how):
    r, p = read(['  가. 제출기한: 2027. 1. 8.(금)까지', '  나. 제출처: ' + t])
    assert (r.dest, r.method) == (dest, how) and '홍길동' not in r.dest + ''.join(r.dest_options)


@pytest.mark.parametrize('top', ['학교폭력 예방교육 실적', '안전점검 결과', '진로체험 수요'])
def test_attachment_date_differs(top):
    r, p = read(['  가. 제출기한: 2027. 1. 28.(목)까지'], f'[제출] 2027년 {top} 제출 안내',
                attached={'붙임1. 계획.xlsx': ['구분\t제출기한\t대상', f'{top}\t2027. 1. 25.(월)\t고등학교']})
    assert [(i.when, i.checked) for i in p.items] == [('2027-01-28', True), ('2027-01-25', False)] and '1월 25일' in p.items[0].why


# ── 파일 ──
@pytest.fixture
def box(tmp_path):
    files = [tmp_path / f'{S}_본문.odt', tmp_path / f'{S}_붙임.hwp']
    for f in files:
        f.write_bytes(b'x')
    return tmp_path, [str(f) for f in files]


def test_gone_and_late_files(box):
    root, files = box
    os.remove(files[1])
    (root / f'{S}_늦은 붙임.hwp').write_bytes(b'y')
    more = F.late(files, str(root), S)
    assert [os.path.basename(x) for x in more] == [f'{S}_늦은 붙임.hwp']
    F.finish(files + more, str(root), S)
    assert sorted(os.listdir(root / F.DONE)) == sorted([f'{S}_본문.odt', f'{S}_늦은 붙임.hwp'])
    with pytest.raises(F.CantMove, match='없어졌어요'):
        F.finish(files, str(root), S)
    assert not F.finish(files, str(root), S, need=False).paths


def test_still_downloading(box):
    root, files = box
    (root / f'{S}_붙임2.hwp.crdownload').write_bytes(b'')
    with pytest.raises(F.CantMove, match='내려받는 중'):
        F.late(files, str(root), S)


def test_reasons(box, monkeypatch):
    root, files = box

    def fails(err):
        def f(*a, **k):
            raise err
        monkeypatch.setattr(os, 'rename', f)
        with pytest.raises(F.CantMove) as e:
            F.finish(files, str(root), S)
        return str(e.value)
    assert '열려 있어요' in fails(PermissionError(errno.EACCES, 'x'))
    assert '공간이 없어요' in fails(OSError(errno.ENOSPC, 'x'))
    assert '너무 길어요' in fails(OSError(errno.ENAMETOOLONG, 'x'))

    def no(*a, **k):
        raise PermissionError(errno.EACCES, 'x')
    monkeypatch.setattr(F.tempfile, 'TemporaryFile', no)
    assert '권한이 없어요' in fails(PermissionError(errno.EACCES, 'x'))
    monkeypatch.undo()
    shutil.rmtree(root / F.DONE)
    (root / F.DONE).write_text('')
    with pytest.raises(F.CantMove, match='폴더를 만들 수 없어요'):
        F.finish(files, str(root), S)


def test_same_number_of_another_year_is_new(tmp_path):
    from tests.test_doc_intake import DOC, make_odt
    from ui.intake_drop import _read_all
    done = tmp_path / F.DONE
    done.mkdir()
    make_odt(tmp_path / f'{S}_본문.odt')
    old = make_odt(done / f'{S}_본문.odt', [l.replace('2026. 12. 29.', '2025. 12. 29.') for l in DOC])
    load = lambda: F.load(F.scan(str(tmp_path))[0][0], _read_all, str(done))[0].done_before
    assert not load()
    os.remove(old)
    make_odt(done / f'{S}_본문 (2).odt')
    assert load()


def test_late_file_goes_along_and_is_told(win, tmp_path):  # noqa: F811
    from tests.test_doc_intake import _drop, make_odt
    root = tmp_path / '공문'
    F.set_folder(str(root))
    f = make_odt(root / f'{S}_본문.odt')
    w, app = win[:2]
    _drop(w, app, [f])
    d = w._intake_drop.dialog
    (root / f'{S}_붙임.hwp').write_bytes(b'x')
    d._ready_at = 0
    d.btn_add.click()
    assert sorted(os.listdir(root)) == [F.DONE] and len(os.listdir(root / F.DONE)) == 2
    assert '늦게 받은 붙임 1개' in d.result_text


@pytest.mark.parametrize('line, want', [
    ('학교에서는 편성표 수정본을 대상으로 2027. 1. 8.(금)까지 담당 컨설턴트의 온라인 등을 통한 후속 점검을 거친 후 최종본을 제출하여 주시기 바랍니다.', '후속 점검 받기'),
    ('각 학교에서는 2027. 1. 8.(금)까지 시설 안전 점검을 완료하여 주시기 바랍니다.', '시설 안전 점검 완료'),
    ('해당 학교는 2027. 1. 8.(금)까지 자체 연수를 실시하고 결과를 제출하여 주시기 바랍니다.', '자체 연수 실시'),
    ('교육청에서는 2027. 1. 8.(금)까지 자료 점검을 완료할 예정입니다.', ''),             # 학교가 할 일이 아님
    ('학교에서는 2027. 1. 8.(금)까지 컨설팅을 받은 경우 참고하시기 바랍니다.', ''),
    ('희망하는 학교에서는 2027. 1. 8.(금)까지 컨설팅을 받고 제출하여 주시기 바랍니다.', ''),
])
def test_step_before_the_deadline_is_checked(line, want):
    r, p = read(['  가. 제출기한: 2027. 1. 15.(금)까지', '3. 안내', '  - ' + line])
    assert p.items[0].when == '2027-01-15' and p.items[0].checked and p.items[0].sure
    got = [(i.name, i.sure, i.doc) for i in p.items[1:] if i.checked]
    assert got == ([(want, True, False)] if want else [])


def test_table_whose_doer_is_a_team():
    """「담당 기관」이 '연구회 → 도교육청'이면 내는 쪽은 화살표 앞이다. '도교육청 → 학교'는 교육청이 할 일."""
    plan = ['연번\t추진 내용\t추진 일정\t담당 기관', '1\t지원 계획 안내\t2026. 12. 31.(목)\t도교육청 → 학교', '2\t[연구회] 운영계획서 제출\t2027. 1. 15.(금) 17:00\t연구회 → 도교육청',
            '3\t선정 결과 제출 안내\t2027. 1. 27.(수)\t도교육청 → 학교', '4\t심사 결과 보고\t2027. 2. 3.(수)\t도교육청', '5\t[연구회] 결과보고서 및 정산서 제출\t2027. 12. 30.(목) 17:00\t연구회 ➡ 도교육청']
    r, p = read(['  가. 제출기한: 2027. 1. 15.(금) 17:00까지'], '연구회 지원 계획 및 신청 안내', attached={'계획.hwp': plan})
    assert [(i.name, i.when, i.checked, i.why) for i in p.items] == [('연구회 지원 계획 및 신청', '2027-01-15 17:00', True, ''),
                                                                    ('결과보고서 및 정산서 제출', '2027-12-30 17:00', True, '연구회가 낼 것이에요')]
