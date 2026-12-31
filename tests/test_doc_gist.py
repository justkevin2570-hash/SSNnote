"""공문 핵심 요약: 본문의 말만 골라 다듬는다. 자신 없으면 비운다. 문장은 모두 지어낸 것."""
import pytest

from doc_gist import gist


def rows(text, more=''):
    return dict(gist(f'1. 관련: 총무과-1(2026. 12. 1.)\n2. {text}\n{more}')[1])


@pytest.mark.parametrize('text, what, todo', [
    ('동아리 운영 계획을 붙임과 같이 안내하오니, 희망하는 학교에서는 관련 자료를 기한 내에 제출하여 주시기 바랍니다.', '동아리 운영 계획', '희망하는 학교: 관련 자료를 기한 내에 제출'),
    ('탐구대회 개최 계획을 알려드리오니 학생들이 참가할 수 있도록 홍보하여 주시기 바랍니다.', '탐구대회 개최 계획', '학생들이 참가하도록 홍보'),
    ('시설 개방 현황을 파악하고자 하니 붙임 서식을 작성하여 제출해 주시기 바랍니다.', '시설 개방 현황 파악', '붙임 서식을 작성하여 제출'),
    ('전기안전 점검을 아래와 같이 실시함을 알려드리니 협조하여 주시기 바랍니다.', '전기안전 점검 실시 안내', '협조'),
    ('채용 시험 최종 합격자를 붙임과 같이 알려드립니다.', '채용 시험 최종 합격자 안내', None),
    ('안전점검 결과를 작성하여 제출하여 주시기 바랍니다.', None, '안전점검 결과를 작성하여 제출')])
def test_main_sentence(text, what, todo):
    r = rows(text)
    assert (r.get('내용'), r.get('할 일')) == (what, todo)


@pytest.mark.parametrize('text', ['인사자문위원회를 다음과 같이 구성하고자 합니다.', '교원명부를 붙임과 같이 제출합니다.', '귀 기관의 무궁한 발전을 기원합니다.'])
def test_unsure_is_empty(text):
    assert gist(f'1. 관련: 총무과-1\n2. {text}\n  가. 대상: 전 교직원  끝.') == ('', [], [])


def test_labels_and_length():
    r = rows('연수를 안내하오니 참고하시기 바랍니다.', '  가. 대상: 전 교직원\n  나. 연수 기간: 2027. 3. 2.(화) ~ 4. 30.(금)\n  다. 장소: ' + '가나다 ' * 40 + ' 끝.')
    assert r['대상'] == '전 교직원' and r['일시'] == '2027. 3. 2.(화) ~ 4. 30.(금)' and '할 일' in r and len(r) <= 4
    assert all(len(v) <= 73 and '끝' not in v for v in r.values())
    assert gist('') == ('', [], [])
