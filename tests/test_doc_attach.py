"""붙임 줄을 붙임 개수에 맞추기."""
import doc_attach as d

BODY = '1. 관련: \n2. 다음과 같이 보고합니다.\n  가. 일시: \n\n'


def test_build_forms():
    assert d.build(['계획 1부']) == '붙임  계획 1부.  끝.'
    assert d.build(['계획 1부', '']) == '붙임  1. 계획 1부.\n      2. 1부.  끝.'


def test_grow_and_force_shrink():
    t = BODY + '붙임  결과 1부.  끝.'
    t3, _ = d.set_count(t, 3)
    assert t3.endswith('붙임  1. 결과 1부.\n      2. 1부.\n      3. 1부.  끝.')
    assert d.count(t3) == 3
    assert d.set_count(t3, 1, keep_filled=False)[0] == t
    no, _ = d.set_count(t3, 0, keep_filled=False)
    assert '붙임' not in no and no.endswith('  가. 일시:  끝.')


def test_shrink_keeps_filled_items():
    t = BODY + '붙임  1. 결과 1부.\n      2. 사진 1부.\n      3. 1부.  끝.'
    new, kept = d.set_count(t, 1)
    assert kept == 1 and new.endswith('붙임  1. 결과 1부.\n      2. 사진 1부.  끝.')


def test_adds_block_only_to_finished_body():
    assert d.set_count('  바. 예상금액: 원.  끝.', 1)[0] == '  바. 예상금액: 원.\n\n붙임  1부.  끝.'
    assert d.set_count('쓰는 중인 글', 2)[0] == '쓰는 중인 글'


def test_body_mention_is_not_a_block():
    t = '2. 붙임과 같이 제출합니다.  끝.'
    assert d.count(t) == 0


def test_prompt_rule_mentions_count():
    assert '정확히 3개' in d.prompt_rule(3) and '없습니다' in d.prompt_rule(0)
