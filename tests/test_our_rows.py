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
    assert got(p) == [('2026-12-24', True)] and '교육지원청' in r.dest and r.dest_sure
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
    assert (p.items[1].name, p.items[1].checked) == ('후속 점검 받기', True)


@pytest.mark.parametrize('text, out', [('담당 장학사(260-0001) 통화 후', '담당 장학사(전화번호) 통화 후'), ('업무메일로 제출(교육과정과 홍길동)', '업무메일로 제출(교육과정과 ○○○)'),
                                       ('2026-2027 계획, 교육과정과-17242(2026. 11. 18.)', '2026-2027 계획, 교육과정과-17242(2026. 11. 18.)')])
def test_names_and_phones_are_hidden(text, out):
    assert M.mask(text) == out


# ── 행사: 시작하는 때 · 우리 지역 ───────────────────────────────
AREA = ('2. 컨설팅을 다음과 같이 실시하니 참석할 수 있도록 협조해 주시기 바랍니다.\n  가. 일시 및 장소\n구분\t[동쪽권 5교]\t[서쪽권 4교]\n'
        '일시\t2026. 12. 21.(월) 14:00\t2026. 12. 22.(화) 14:00\n장소\t가온회관(1층)\t나래회관\n끝.')
BYROW = ('2. 컨설팅을 다음과 같이 실시하니 참석할 수 있도록 협조해 주시기 바랍니다.\n지역\t일시\t장소\n동쪽권\t2026. 12. 21.(월) 14:00\t가온회관(1층)\n'
         '서쪽권\t2026. 12. 22.(화) 14:00\t나래회관\n끝.')
AREAS = ['\t[동쪽권 5교] 가람, 나루, 다솔\t[서쪽권 4교] 라온, 마루, 바다']


@pytest.mark.parametrize('body', [AREA, BYROW])
@pytest.mark.parametrize('school, day, hall', [('라온고등학교-7', '2026-12-22 14:00', '나래회관'), ('가람고등학교-7', '2026-12-21 14:00', '가온회관(1층)')])
def test_only_our_area_event(body, school, day, hall):
    _, p = run(body, school, att={'/x/1. 계획.hwpx': AREAS}, title='[출장] 컨설팅 참석 안내')
    ev, = p.items                              # 꼭 가야 하는 출장: 우리 지역의 날짜가 업무로 체크된다
    assert ev.when == day and '쪽권' in ev.name and not ev.why and ev.checked and ev.attend
    assert hall in dict(p.gist)['일시']


@pytest.mark.parametrize('body', [AREA, BYROW])
@pytest.mark.parametrize('school, att', [('사슴고등학교-7', AREAS), ('라온고등학교-7', ['없음']), ('라온고등학교-7', AREAS + ['[동쪽권] 라온']), ('', AREAS)])
def test_unknown_area_shows_every_date(body, school, att):
    _, p = run(body, school, att={'/x/1. 계획.hwpx': att}, title='[출장] 컨설팅 참석 안내')
    assert [(i.when, i.checked) for i in p.items if i.event] == [('2026-12-21 14:00', False), ('2026-12-22 14:00', False)]
    assert all('우리 지역이면' in i.why for i in p.items if i.event)


@pytest.mark.parametrize('text, when, why', [('일시: 2027. 1. 14.(목) 14:00 ~ 16:30', '2027-01-14 14:00', '16:30에 끝나요'), ('운영 기간: 2027. 1. 18.(월) ~ 1. 22.(금)', '2027-01-18', '1월 22일까지'),
                                             ('운영 기간: 2027. 1. 18.(월)~22.(금)', '2027-01-18', '1월 22일까지'), ('사업 기간: 2026. 3. 2.(월) ~ 2027. 1. 29.(금)', '2027-01-29', ''),
                                             ('일시: 2027. 1. 14.(목) 14:00', '2027-01-14 14:00', '')])
def test_event_starts_at_its_start(text, when, why):
    _, p = run(f'2. 행사를 안내하오니 참고하시기 바랍니다.\n  가. {text}\n끝.', title='행사 안내')
    ev, = [i for i in p.items if i.event]
    assert ev.when == when and ev.why == why and ev.ev.marks


def test_deadline_still_uses_the_end():
    assert run('2. 신청하여 주시기 바랍니다.\n  가. 신청 기간: 2027. 1. 4.(월) ~ 1. 8.(금) 17:00\n끝.')[0].deadline.when == '2027-01-08 17:00'


@pytest.mark.parametrize('title, name', [('[가나대] 진로 전형 연구 설문조사 협조 요청(고교)', '진로 전형 연구 설문조사 참여'), ('급식 만족도 설문조사 결과 제출 안내', '급식 만족도 설문조사 결과 제출'),
                                         ('2026년 대학 지원사업 (공동연구) 「선택과목 확대에 따른 교과 평가 도구 개선 방안 연구」 설문조사 협조 요청(동쪽·서쪽)', '「선택과목 확대에 따른 교과 평가 도구 개선 방안 연구」 설문조사 참여')])
def test_survey_names(title, name):
    r, p = run('2. 참여하여 주시기 바랍니다.\n  가. 설문 기간: 2027. 1. 4.(월) ~ 1. 8.(금)\n끝.', title=title)
    assert r.tasks[0].name == name and p.items[0].doc == ('제출' in name)


# ── 「학교→교육지원청」 · 합쳐진 칸 · 공립과 사립 ─────────────────
def test_arrow_list_gives_our_date_and_place():
    """'1) 학교→교육지원청 / 2) 교육지원청→○○과': 우리 줄의 기한과 내는 곳. 붙임에 적힌 모두 모으는 날짜는 묻지 않는다."""
    body = ('2. 연수를 다음과 같이 운영하니 대상자가 참석할 수 있도록 협조하여 주시기 바랍니다.\n  가. 세부 내용: [붙임] 참고\n3. 행정 사항\n  가. 참석자 명단 제출: [붙임2] 서식 활용\n'
            '    1) 학교→교육지원청: 2027. 1. 5.(화)까지 공문 제출\n    2) 교육지원청→교육과정과: 2027. 1. 7.(목) 17:00까지 수합본 공문 제출  끝.')
    plan = ['  가. 제출기한: 2027. 1. 7.(목) 17:00까지', '  나. 제출방법', '    ∘ 학교→교육지원청: 2027. 1. 5.(화)까지 공문 제출', '    ∘ 교육지원청→교육과정과: 2027. 1. 7.(목)까지 수합본 공문 제출',
            '1차 (교감)\t(동쪽) 1. 11.(월) 14:00~16:00 가온회관 (서쪽) 1. 12.(화) 10:00~12:00 나래회관',
            '2차 (초·중·고 담당 교원)\t초\t(동쪽) 1. 13.(수) 10:00~12:00 가온회관', '\t중·고\t(동쪽) 1. 13.(수) 14:00~16:00 가온회관 (서쪽) 1. 14.(목) 14:00~16:00 나래회관']
    r, p = run(body, att={'/x/1. 운영 계획.hwp': plan}, title='[안내, 제출] 2027. 마음 연수 안내')
    assert got(p) == [('2027-01-05', True)] and not p.ask and (r.dest, r.dest_sure) == ('교육지원청', True)
    assert p.items[0].name == '2027. 마음 연수 참석자 명단 제출'
    assert [(i.name, i.when, i.checked, i.why) for i in p.items if i.event] == [
        ('2027. 마음 연수 (1차 동쪽)', '2027-01-11 14:00', False, '16:00에 끝나요'), ('2027. 마음 연수 (1차 서쪽)', '2027-01-12 10:00', False, '12:00에 끝나요'),
        ('2027. 마음 연수 (2차 동쪽)', '2027-01-13 14:00', False, '16:00에 끝나요'), ('2027. 마음 연수 (2차 서쪽)', '2027-01-14 14:00', False, '16:00에 끝나요')]
    assert len([i for i in p.items if not i.event]) == 1


def test_arrow_in_merged_table():
    body = ('2. 운영 계획을 제출하여 주시기 바랍니다.\n연번\t기관\t제출일\t제출자료\n1\t유·초·중학교→교육지원청\t2027. 1. 5.(화)\t[붙임2]\n2\t고등학교·특수학교→학교지원과\n3\t각종학교→민주교육과\n'
            '4\t교육지원청→학교지원과, 민주교육과\t2027. 1. 8.(금)\t[붙임3]\n5\t본청 소관과 자료제출 →민주교육과\t2027. 1. 12.(화)\t[붙임3]\n\n'
            '붙임  1. 운영 계획 1부.\n      2. 제출 서식(학교용) 1부.\n      3. 제출 서식(교육지원청용) 1부.  끝.')
    att = {f'/x/{HIGH}_첨부_붙임{i}_{n}.xlsx': ['가'] for i, n in ((1, '운영_계획'), (2, '제출_서식학교용'), (3, '제출_서식교육지원청용'))}
    r, p = run(body, att=att)
    assert got(p) == [('2027-01-05', True)] and not p.ask and (r.dest, r.dest_sure) == ('△△교육청 학교지원과', True)
    assert ['붙임2' in s.path for s in p.main_submits] == [True]
    r, p = run(body, MID, att=att)
    assert got(p) == [('2027-01-05', True)] and r.dest == '교육지원청'


def test_public_or_private_is_asked():
    body = ('2. 현황을 작성하여 기한 내에 제출 바랍니다.\n작성기관\t제출기한\t제출처\t\t\t제출내용\n2·3식교\t2026. 12. 31.(목)\t공립학교\t→\t지원센터 /행정지원과(공립)\t[붙임1]\n'
            '\t\t사립학교\t\t교육지원과(사립)\n교육지원청\t2027. 1. 6.(수)\t지원센터 /행정지원과(공립)\t→\t체육과\n * 2, 3식 학교에 해당하지 않는 학교는 제출 불필요\n\n붙임  현황 서식 1부.  끝.')
    r, p = run(body)
    assert got(p) == [('2026-12-31', True)] and p.dest_state == 'ask' and p.only == M.IF_NONE
    assert r.dest_options == ['교육지원청 지원센터/행정지원과', '교육지원청 교육지원과'] and r.dest_labels[1] == '사립 → 교육지원청 교육지원과'


def test_doubtful_sender_is_marked():
    """본문의 화살표가 보낸 곳이 아닌 데를 가리키면 짐작한 곳을 확인하게 한다. 메뉴 경로는 아니다."""
    r, _ = run('2. 결과를 제출하여 주시기 바랍니다.\n  가. 제출기한: 2027. 1. 8.(금)\n  나. 제출: 담당자 → 행정지원과  끝.')
    assert not r.dest_sure and r.dest_note
    r, _ = run('2. 결과를 제출하여 주시기 바랍니다.\n  가. 제출기한: 2027. 1. 8.(금)\n  나. 입력: 업무포털 → 행정지원과 → 자료  끝.')
    assert r.dest_sure


def test_number_code_is_not_a_department():
    assert I.sender_of('M00012-084900(2026. 12. 30.)', '(사)가온장학회')[0] == '(사)가온장학회'


def test_forms_found_by_shared_words():
    """파일 이름에 「서식」이 없거나 본문과 조금 달라도 잇는다. 헷갈리면 잇지 않는다."""
    _, p = run('2. 제출하여 주시기 바랍니다.\n  가. 제출기한: 2027. 1. 8.(금)\n붙임  칠판 현황 및 낡은 칠판 수(서식) 1부.  끝.', att={f'/x/{HIGH}_첨부_△△교육청_예산과_칠판_현황_및_낡은_칠판_수.xlsx': ['가']})
    assert [bool(x.path) for x in p.main_submits] == [True]
    a, b = f'/x/{HIGH}_첨부_가온장학회_2학기_고등학생_성적우수_장학금_선정_명단.hwpx', f'/x/{HIGH}_첨부_가온장학회_2학기_장학생_학부모_연락처_서식.xlsx'
    names = ['성적우수 장학생 선정 명단', '학부모 연락처 제출 서식']
    assert [M._file_of(i, names, [b, a]) for i in (1, 2)] == [a, b]
    assert M._file_of(1, ['운영 결과', '운영 계획'], ['/x/가.hwp', '/x/나.hwp']) == ''


@pytest.mark.parametrize('body, first', [('2027. 1. 1.자 학교 현황을 파악하고자 하오니 붙임 파일을 작성하여 제출하여 주시기 바랍니다.', '2027. 1. 1.자 학교 현황 파악'),
                                         ('1. 귀 교의 무궁한 발전을 기원합니다.\n1.(사)가온장학회의 장학생 선정 결과를 붙임과 같이 알려드립니다.\n2.연락처를 제출하여 주시기 바랍니다.', '(사)가온장학회의 장학생 선정 결과'),
                                         ('2. 올해부터 모든 학년에서 전면 시행됩니다. 이에 「마음 연수」를 다음과 같이 운영하니 참석할 수 있도록 협조하여 주시기 바랍니다.', '「마음 연수」 운영')])
def test_gist_reads_the_right_sentence(body, first):
    import doc_gist
    assert first in dict(doc_gist.gist(body, True)[1])['내용']


ARROWS = ('2. 명단을 제출하여 주시기 바랍니다.\n  가. 참석자 명단 제출\n    1) 학교{0}교육지원청: 2027. 1. 5.(화) 17{1}00까지{2}\n    2) 교육지원청{0}교육과정과: 2027. 1. 7.(목)까지  끝.')


@pytest.mark.parametrize('arrow', ['→', '➡', '➡️', '⇒', '->', ' -> ', '=>', '--> '])
@pytest.mark.parametrize('colon, gap', [(':', ''), ('：', '\n')])
def test_other_arrows_colons_and_blank_lines(arrow, colon, gap):
    r, p = run(ARROWS.format(arrow, colon, gap))
    assert got(p) == [('2027-01-05 17:00', True)] and r.dest == '교육지원청' and not p.ask


@pytest.mark.parametrize('text', ['2026-2027 계획 - 초안', '<-> 양방향', '가 - 나', '비율 2：1', 'a <b> c'])
def test_tidy_leaves_the_rest(text):
    assert I.tidy(text) == text


def test_place_is_doubted_when_our_row_is_unknown():
    r, p = run(MERGED, '교무부-31')
    assert p.ask and not r.dest_sure and p.dest_state == 'ask' and '기관마다' in p.dest_why


def test_tidy_keeps_table_cells():
    assert I.tidy('공립학교\t->\t행정지원과') == '공립학교\t→\t행정지원과'


# ── 학교 · 교육지원청 · 다른 부서의 기한이 함께 적힌 공문 ─────────
CELL = '2. 현황을 제출하여 주시기 바랍니다.\n제출서류\t제출기한\t비고\n추진현황(붙임1)집행현황(붙임2)\t%s\n붙임  1. 추진현황 1부.\n      2. 집행현황 1부.  끝.'


@pytest.mark.parametrize('body, day, dest', [
    ('제출방법\t제출기한\t비고\n각급학교/기관→교육지원청\t2027. 1. 7.(목)\t\n교육지원청→시설과\t2027. 1. 11.(월)', '2027-01-07', '교육지원청'),
    ('  가. 학      교 → 교육지원청: 2027. 1. 15.(금)까지\n  나. 교육지원청 → 도교육청: 2027. 1. 29.(금)까지', '2027-01-15', '교육지원청'),
    ('제출 대상\t제출 기한\n해당 학교\t＊학교(유치원) → 교육지원청: 2027. 1. 12.(화) ＊교육지원청 → 도교육청: 2027. 1. 14.(목)', '2027-01-12', '교육지원청'),
    ('  1) 본청 각과 → 재무과 제출: 2027. 1. 13.(수)까지\n  2) 초·중·고·특·각종학교 → 관할 교육지원청 제출: 2027. 1. 13.(수)까지\n  3) 교육지원청 → 재무과 제출: 2027. 1. 19.(화)까지', '2027-01-13', '교육지원청'),
    ('제출기관\t제출처\t제출기한\n각급학교 (유·초·중·고)\t교육지원청 지원센터\t2027. 1. 14.(목)\n교육지원청(관내 각급학교 포함) 및 직속기관\t도교육청 노무과\t2027. 1. 15.(금)', '2027-01-14', '교육지원청 지원센터')])
def test_school_row_among_offices(body, day, dest):
    r, p = run('2. 현황을 제출하여 주시기 바랍니다.\n' + body + '\n끝.')
    assert got(p) == [(day, True)] and not p.ask and (r.dest, r.dest_sure) == (dest, True)


def test_public_and_private_in_one_cell():
    att = {f'/x/{HIGH}_첨부_붙임{i}_{n}.xlsx': ['가\t나'] for i, n in ((1, '추진현황'), (2, '집행현황'))}
    r, p = run(CELL % '공립학교(유치원) → 해당지역청: 2027. 1. 8.(금)까지 사립학교(유치원) → 기획과: 2027. 1. 8.(금)까지 해당지역청, 기획과 → 2027. 1. 12.(화)까지', att=att)
    assert got(p) == [('2027-01-08', True)] and not p.ask
    assert r.dest_options == ['교육지원청', '△△교육청 기획과'] and [x[:2] for x in r.dest_labels] == ['공립', '사립'] and not r.dest_sure
    assert [s.name for s in M.submits_for(p.items[0], p)] == ['추진현황', '집행현황']
    r, p = run('2. 결과를 제출하여 주시기 바랍니다.\n구분\t제출처\t제출기한\n유·초·중\t교육지원청\t2027. 1. 20.(수)\n(공립)고·특\t가람과\n(사립)고·특\t나래과\n교육지원청\t다솔과\t2027. 1. 27.(수)\n끝.')
    assert got(p) == [('2027-01-20', True)] and r.dest_options == ['△△교육청 가람과', '△△교육청 나래과'] and p.dest_state == 'ask'


def test_public_and_private_in_a_list():
    r, p = run('2. 제출하여 주시기 바랍니다.\n  가. 공립학교 → 교육지원청: 2027. 1. 19.(화)까지\n  나. 사립학교 → 기획과: 2027. 1. 19.(화)까지\n  다. 교육지원청 → 시설과: 2027. 1. 21.(목)까지  끝.')
    assert got(p) == [('2027-01-19', True)] and r.dest_options == ['교육지원청', '△△교육청 기획과'] and p.dest_state == 'ask'


@pytest.mark.parametrize('title, name', [('학교계획 작성 매뉴얼 및 제출 기한 안내', '학교계획 제출'), ('계약현황 제출 안내(수정)', '계약현황 제출')])
def test_title_leftovers(title, name):
    assert I.task_name(title) == name


def test_notice_date_beside_the_deadline_is_not_the_deadline():
    r, p = run('2. 다음과 같이 제출하여 주시기 바랍니다.\n제출 대상\t제출 기한 및 방법\n- 고등학교로 내신서를 제출한 교사\t-고등학교 배정 발표 예정 일시: 2027. 1. 15.(금) 14:00 -발표 확인 후 도교육청 중등과로 공문 제출 - 제출 기한: 2027. 1. 19.(화) 12:00\n끝.')
    assert got(p) == [('2027-01-19 12:00', True)] and not p.ask and r.dest == '도교육청 중등과'


def test_other_office_and_basis_dates():
    r, p = run('2. 각 기관(학교)에서는 발주계획을 2027. 1. 20.(수)까지 나라장터에 등록하여 주시기 바랍니다.\n3. 시설과는 발주계획을 작성하여 2027. 1. 15.(금)까지 재무과로 통보하여 주시기 바랍니다.  끝.')
    assert got(p) == [('2027-01-20', True)] and not p.ask and r.dest == '나라장터' and not p.items[0].doc
    r, p = run('2. 붙임 서식에 따라 2027. 1. 15.(금)까지 제출하여 주시기 바랍니다.\n  - 제출 대상: 2026. 12. 31.(기준일) 현재 겸직 중인 교원  끝.')
    assert got(p) == [('2027-01-15', True)] and not p.ask and len(p.items) == 1


# ── 꼭 가야 하는 출장 · 참석 · 연수 ─────────────────────────────
WHEN = '\n  가. 일    시: 2027. 1. 14.(목) 13:20 ~\n  나. 장    소: 대회의실'


@pytest.mark.parametrize('title, text, rows', [
    ('담당자 협의회 안내', '2. 협의회를 개최하오니 해당 교사가 출장 참석할 수 있도록 협조하여 주시기 바랍니다.' + WHEN, [('담당자 협의회 참석', '2027-01-14 13:20', True)]),
    ('겨울 캠프 운영 안내', '2. 선정된 학생이 참가할 수 있도록 지도하여 주시기 바랍니다.\n  가. 기간: 2027. 1. 20.(수) ~ 1. 22.(금)', [('겨울 캠프 참석', '2027-01-20', True)]),
    ('학생연합회 명단 제출 및 및 임시회 참석 안내', '2. 명단을 제출하여 주시기 바랍니다.\n  가. 제출기한: 2027. 1. 6.(수)까지\n3. 학생대표가 참석할 수 있도록 협조하여 주시기 바랍니다.' + WHEN,
     [('학생연합회 명단 제출', '2027-01-06', True), ('학생연합회 임시회 참석', '2027-01-14 13:20', True)])])
def test_must_go_is_a_task(title, text, rows):
    _, p = run(text + '\n끝.', title=title)
    assert [(i.name, i.when, i.checked) for i in p.items] == rows and p.items[-1].attend and M.submits_for(p.items[-1], p) == []


@pytest.mark.parametrize('text', ['2. 희망하는 교사는 참석하여 주시기 바랍니다.', '2. 많은 분들이 참여할 수 있도록 안내바랍니다.', '2. 참고하시기 바랍니다.',
                                  '2. 참석하여 주시기 바랍니다.\n  가. 참석자 명단 제출기한: 2027. 1. 6.(수)까지'])
def test_optional_events_stay_unchecked(text):
    _, p = run(text + WHEN + '\n끝.', title='설명회 안내')
    assert [i.checked for i in p.items if i.when.startswith('2027-01-14')] == [False]


# ── 낼 파일 · 이름 ──────────────────────────────────────────────
def files(names):
    return {f'/x/{HIGH}_첨부_붙임{i}_{n.replace(" ", "_")}.xlsx': ['가\t나'] for i, n in enumerate(names, 1)}


@pytest.mark.parametrize('body, names, want', [
    ('제출자료\t조사 기준일\n서식1. 보조금\t2026. 1. 1. ~ 2026. 12. 31. 기준', ['작성요령', '지원현황(서식1~3)'], ['지원현황']),
    ('  가. 제출 자료: (붙임) 수당 산출 기초자료 서식', ['수당 산출 기초자료'], ['수당 산출 기초자료']),
    ('제출 서식\t- [붙임2] 엑셀 서식(시트 1,2,3) (※ 가람고: 시트 1,4)', ['지원 계획', '정산서 및 소요액 신청서'], ['정산서 및 소요액 신청서']),
    ('  가. 제출대상: [붙임 1, 2]', ['담당자 정비 서식', '보안서약서', '활용 매뉴얼'], ['담당자 정비', '보안서약서']),
    ('  가. 제출 방법: 시스템', ['수요 조사표(제출서식)', '데이터 취합 제출 메뉴얼'], ['수요 조사표']),
    ('  가. 붙임 양식에 따라 작성하여 제출', ['무허가 건물 현황'], ['무허가 건물 현황']),
    ('  가. 학교별 전경 사진(이미지 파일)을 참석자 명단과 함께 제출', ['추진 계획', '참석자 명단(서식)'], ['참석자 명단', '학교별 전경 사진'])])
def test_files_to_hand_in(body, names, want):
    b = '2. 다음과 같이 제출하여 주시기 바랍니다.\n  가. 제출기한: 2027. 1. 15.(금)\n' + body + '\n붙임  ' + '\n      '.join(f'{i}. {n} 1부.' for i, n in enumerate(names, 1)) + '  끝.'
    _, p = run(b if len(names) > 1 else b.replace('붙임  1. ', '붙임  '), att=files(names))
    assert [s.name for s in M.submits_for(p.items[0], p)] == want


def test_names_come_from_the_right_line():
    _, p = run('1. 관련\n  가. 법 제11조\n  나. 교육부 가람과-77(2026. 12. 3.)\n2. 의견이 있는 경우 2027. 1. 13.(수)까지 공문으로 회신하여 주시기 바랍니다.  끝.', title='특별법 제정안 의견 조회')
    assert p.items[0].name == '특별법 제정안 의견 조회'
    _, p = run('2. 선포식을 실시합니다.\n3. 행정사항\n  가. 참석자 명단 제출 방법 및 기한\n    - 제출방법: 공문 제출\n    - 제출기한: 2027. 1. 20.(수)  끝.', title='비전선포식 참석 안내')
    assert p.items[0].name == '비전선포식 참석자 명단 제출'
    _, p = run('2. 계획을 안내하오니 제출하여 주시기 바랍니다.\n해당기관\t제출기한\t제출서식\n초, 중, 고 → 교육지원청\t2027. 3. 17.(수)\t【붙임2】위촉 결과 【붙임3】운영 현황\n교육지원청 → 도교육청\t2027. 3. 19.(금)\n'
               '붙임  1. 지킴이 운영 계획 1부.\n      2. 지킴이 위촉 결과 1부.\n      3. 지킴이실 운영 현황 1부.  끝.', att=files(['지킴이 운영 계획', '지킴이 위촉 결과', '지킴이실 운영 현황']), title='지킴이 운영 계획 안내')
    assert p.items[0].name == '지킴이 위촉 결과 등 제출' and [s.name for s in M.submits_for(p.items[0], p)] == ['지킴이 위촉 결과', '지킴이실 운영 현황']


def test_system_hand_in_and_no_change():
    r, p = run('2. 실적을 제출하여 주시기 바랍니다.\n  가. 제출기한: 2027. 1. 22.(금)\n    ※ 별도 공문 제출 없음(교데통-데이터 취합에서 결재상신)  끝.')
    assert p.items[0].how == '교데통-데이터 취합' and not p.items[0].doc
    assert M.only_if('* 기 제출 기관 및 담당자 미변경 기관은 제출 불요')[0] == M.IF_SAME
