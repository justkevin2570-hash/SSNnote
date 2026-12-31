"""기관마다 기한이 다른 공문에서 우리 학교 줄 고르기, 기준일 · 설문 기간 읽기. 공문은 모두 지어낸 것."""
from datetime import date

import pytest

import doc_intake as I
import intake_items as M

ISSUED = date(2026, 12, 18)
HIGH, MID, ELEM = '○○고등학교-31', '○○중학교-31', '○○초등학교-31'


def run(body, school=HIGH, att=None, issued=ISSUED, title='[제출] 현황 조사 결과 제출 안내'):
    d = I.Official(title, body, '교육과정과-77(2026. 12. 18.)', '△△교육청', issued)
    r = I.analyze(d, list(att or {}), school)
    return r, M.build(d, r, f'{school} 현황.odt', att or {})


def got(plan):
    return [(i.when, i.sure) for i in plan.items if i.checked and i.when]


MERGED = '\n'.join(['1. 관련: 교육과정과-1', '2. 결과를 기한 내에 제출하여 주시기 바랍니다.', '작성기관\t제출처\t제출기한\t제출서식',
                    '초(국립 포함)·중학교(사립포함)\t교육지원청\t2026. 12. 24.(목)\t[붙임1]', '고등학교(사립포함)\t학교지원과\t\t[붙임1]',
                    '대안학교, 각종학교\t민주교육과\t\t[붙임2]', '교육지원청\t학교지원과\t2026. 12. 29.(화)\t[붙임3]',
                    '', '붙임  1~3. 결과 보고(서식) 각 1부.  끝.'])


def test_merged_cells_pick_our_row():
    att = {f'/x/{HIGH}_첨부_붙임{i}_{n}_결과_보고.xlsx': ['가\t나'] for i, n in ((1, '초중고'), (2, '대안학교'), (3, '교육지원청'))}
    r, p = run(MERGED, att=att)
    assert got(p) == [('2026-12-24', True)] and not p.ask and len(p.items) == 1
    assert r.dest == '△△교육청 학교지원과' and r.dest_sure
    assert p.items[0].ev.table[-1][:3] == ['고등학교(사립포함)', '학교지원과', '2026. 12. 24.(목)']
    assert [s.path.count('붙임1') for s in p.main_submits] == [1] and [f.path.count('붙임1') for f in p.forms] == [1]
    assert len(r.attach_names) == 3 and r.body == MERGED                       # 원문은 그대로
    r, p = run(MERGED, MID)
    assert got(p) == [('2026-12-24', True)] and '교육지원청' in r.dest and not r.dest_sure
    r, p = run(MERGED, '교무부-31')                                            # 어느 학교인지 모르면 고르게 한다
    assert got(p) == [] and p.ask


@pytest.mark.parametrize('school, when', [(HIGH, '2027-01-08'), (MID, '2027-01-06'), (ELEM, '2027-01-04')])
def test_list_picks_our_line(school, when):
    _, p = run('2. 자료를 제출하여 주시기 바랍니다.\n  가. 제출 기한\n    1) 초등학교: 2027. 1. 4.(월)까지\n    2) 중학교: 2027. 1. 6.(수)까지\n'
               '    3) 고등학교: 2027. 1. 8.(금)까지  끝.', school)
    assert got(p) == [(when, True)]


@pytest.mark.parametrize('text, level, ok', [
    ('공·사립 고등(특수) 학교', '고', True), ('초·중·고', '중', True), ('중ㆍ고등학교', '중', True), ('각급학교', '초', True), ('일반고', '고', True),
    ('유·초등학교', '초', True), ('공·사립 중학교', '고', False), ('교육지원청', '고', False), ('대안학교, 각종학교', '고', False), ('고등학교', '중', False),
    ('각급 학교(고등학교 제외)', '고', True), ('전 기관', '고', True), ('2차 제출', '고', None), ('결과 보고', '고', None)])
def test_fits(text, level, ok):
    assert I._fits(text, level) is ok


def test_same_rows_are_all_kept():
    """기관이 갈리지 않는 표는 건드리지 않는다."""
    b = '구분\t제출 대상\t제출 기한\n1차 제출\t고등학교\t2027. 1. 8.(금)\n2차 제출\t고등학교\t2027. 2. 5.(금)'
    assert I.our_rows(b, '고')[0] == b and I.our_rows(MERGED, '')[0] == MERGED


def test_cutoff_date_is_not_a_deadline():
    """'결석 기준일 11. 30.'을 이듬해 제출기한으로 넣지 않는다."""
    qa = ['질문1\t\t보고 대상은 누구인가요?', '답변\t\t▪ 이번 점검은 7월 1일 ~ 11월 30일 기간의 학생입니다. ▪ 결석 시작 기준일은 7월 1일, 보고대상 산입 마감일은 11월 30일입니다. 즉, 7월 1일부터 11월 30일까지입니다.']
    _, p = run('2. 결과를 제출하여 주시기 바랍니다.\n  가. 제출기한: 2026. 12. 24.(목)\n  나. 점검기간 중(7. 1.∼11. 30.) 자퇴한 학생은 대상에 포함  끝.', att={f'/x/{HIGH}_붙임1. 문답.hwpx': qa})
    assert [i.when for i in p.items] == ['2026-12-24'] and got(p) == [('2026-12-24', True)]


def test_far_date_without_year_is_not_checked():
    _, p = run('2. 자료를 제출하여 주시기 바랍니다.\n  가. 제출기한: 2026. 12. 24.(목)  끝.', att={f'/x/{HIGH}_붙임1. 계획.hwpx': ['결과 보고서 제출기한: 10월 20일까지']})
    assert got(p) == [('2026-12-24', True)]


@pytest.mark.parametrize('line, when', [('설문 기간: 2026. 12. 21.(월)~30.(수)', '2026-12-30'), ('설문 기간: 2026. 12. 21.(월) ~ 2027. 1. 8.(금)', '2027-01-08'),
                                        ('설문조사 기간: 2026. 12. 21. ~ 31.', '2026-12-31'), ('응답 기간: 12. 21.(월) ~ 12. 28.(월)', '2026-12-28')])
def test_survey_period_is_a_deadline(line, when):
    _, p = run(f'2. 설문조사를 진행하오니 참여를 부탁드립니다.\n  가. 설문 대상: 고등학교 교사\n  나. {line}\n  다. 참여 방법: 온라인  끝.', title='연구 설문조사 협조 요청')
    assert got(p) == [(when, True)]


def test_two_departments_are_asked():
    r, p = run('2. 현황을 제출하여 주시기 바랍니다.\n  나. 제출 기한 및 제출처\n    1) 공립 고등학교 → 교육과정과: 2027. 1. 8.(금)까지\n    2) 사립 고등학교 → 행정과: 2027. 1. 8.(금)까지  끝.')
    assert got(p) == [('2027-01-08', True)] and p.dest_state == 'ask' and '사립 고등학교 → 행정과' in p.dest_why
    assert len(r.dest_options) == 2


@pytest.mark.parametrize('text, days', [('12. 7.(월)~16.(수)', '2026-12-16'), ('1. 18.(월) ~ 1. 22.(금)', '2027-01-22'), ('2027. 1. 5.', '2027-01-05'), ('7월 1일 ~ 11월 30일', '2026-11-30'),
                                        ('1. 8.(금)까지', '2027-01-08')])
def test_years_and_short_ranges(text, days):
    assert [w.iso for w in I.read_dates(text, ISSUED)] == [days]


# ── 업무 이름 · 제출할 파일 ─────────────────────────────────────
MANY = '\n'.join(['2. 컨설팅을 실시하니 참석하여 주시기 바랍니다.', '3. 행정 사항', '  가. 참석자 명단 제출', '    1) 제출 기한: 2026. 12. 22.(화) 17:00', '    2) 제출 방법: 아래 링크 접속 후 신청',
                  '  나. 편성표 제출', '구분\t제출 대상 (→ 제출처)\t제출 내용\t제출방법\t제출 기한',
                  '2차 제출\t고등학교 (→담당 컨설턴트)\t◦ 교육과정 편성표 수정본\t업무메일 제출\t2027. 1. 8.(금)',
                  '최종 제출\t고등학교 (→교육과정과)\t◦ 교육과정 편성표 최종본 및 컨설팅 결과 반영 현황\t공문 제출\t2027. 1. 29.(금)', '끝.'])


def test_each_due_gets_its_own_name():
    r, p = run(MANY, title='[출장, 제출] 교육과정 컨설팅 참석 안내')
    assert not p.ask and [(i.name, i.when, i.checked) for i in p.items] == [
        ('참석자 명단 제출', '2026-12-22 17:00', True), ('교육과정 편성표 수정본 제출', '2027-01-08', True), ('교육과정 편성표 최종본 등 제출', '2027-01-29', True)]
    a, b, c = p.items
    assert (b.dest, b.how, b.doc) == ('담당 컨설턴트', '업무메일', False) and (c.dest, c.how, c.doc) == ('', '공문', True) and not a.doc
    assert [x.name for x in M.submits_for(c, p)] == ['교육과정 편성표 최종본', '컨설팅 결과 반영 현황'] and M.submits_for(a, p) == []
    assert '컨설팅 결과 반영 현황 1부' in M.draft_for(c, p, 'x-1')
    _, p = run(MANY, '교무부-31', title='[출장, 제출] 교육과정 컨설팅 참석 안내')     # 어느 학교인지 모르면 고르게 한다
    assert p.ask and got(p) == []


def test_name_comes_from_parent_when_title_is_a_notice():
    body = ('2. 수강 대상자를 확정 안내하니 참여할 수 있도록 안내해 주시기 바랍니다.\n3. 관리교사 업무\n  가. 수강 대상자의 인적정보 확인(성별 기재)\n'
            '     ※ 2026. 12. 24.(목)까지 업무메일로 제출\n  나. 취소 학생 발생 시 수강취소원[붙임2]을 작성하여 제출\n붙임  1. 강좌 목록 및 대상자 명단 1부.\n      2. 수강취소원(서식) 1부.  끝.')
    att = {f'/x/{HIGH}_붙임1. 강좌 목록 및 대상자 명단.xlsx': ['가'], f'/x/{HIGH}_붙임2. 수강취소원(서식).hwp': ['가']}
    _, p = run(body, att=att, title='[안내] 겨울방학 강좌 및 수강 대상자 알림')
    it = p.items[0]
    assert (it.name, it.when, it.how, it.doc) == ('수강 대상자의 인적정보 제출', '2026-12-24', '업무메일', False)
    assert [x.name for x in p.if_needed] == ['수강취소원'] and p.if_needed[0].path and M.submits_for(it, p) == []


@pytest.mark.parametrize('text, names', [
    ('  다. 제출 내용: 교육과정 편성안', ['교육과정 편성안']), ('  다. 제출 내용: 시간강사 운영 현황[붙임1]', ['시간강사 운영 현황']),
    ('  다. 제출 내용\n    - 편성표 최종본\n    - 반영 현황[붙임 1]\n      ※ 서명 후 PDF로 제출\n  라. 제출 방법: 공문 제출', ['편성표 최종본', '반영 현황']),
    ('  다. 제출 내용: 붙임 서식을 작성하여 제출', ['운영 현황 조사'])])
def test_submit_contents_become_files(text, names):
    f = f'/x/{HIGH}_붙임1. 운영 현황(서식).xlsx'
    _, p = run(f'2. 제출하여 주시기 바랍니다.\n  나. 제출기한: 2027. 1. 8.(금)\n{text}\n붙임  운영 현황 조사(서식) 1부.  끝.', att={f: ['가']})
    assert [x.name for x in p.main_submits][:len(names)] == names
    assert ('편성안' in names[0]) or any(x.path == f for x in p.main_submits)


def test_sentence_piece_is_not_a_task_name():
    _, p = run('2. 제출하여 주시기 바랍니다.\n  가. 제출기한: 2027. 1. 29.(금)\n3. 후속 점검 안내\n  - 학교에서는 수정본을 대상으로 2027. 1. 15.(금)까지 점검을 거친 후 제출하여 주시기 바랍니다.  끝.')
    assert p.items[1].name == '후속 점검 (1월 15일)'


@pytest.mark.parametrize('text, out', [('담당 장학사(260-0001) 통화 후', '담당 장학사(전화번호) 통화 후'), ('업무메일로 제출(교육과정과 홍길동)', '업무메일로 제출(교육과정과 ○○○)'),
                                       ('2026-2027 계획, 교육과정과-17242(2026. 11. 18.)', '2026-2027 계획, 교육과정과-17242(2026. 11. 18.)')])
def test_names_and_phones_are_hidden(text, out):
    assert M.mask(text) == out
