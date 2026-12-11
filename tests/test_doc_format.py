"""공문 서식 검사 (doc_format) — 확실한 것만 고치고, 애매하면 그대로."""
import doc_format as f


def fixed(text):
    return f.apply(text, f.check(text))


def kinds(text):
    return [i.kind for i in f.check(text)]


def test_good_document_has_no_issues():
    t = ('1. 관련: 2026. 학교교육계획\n'
         '2. 2026. 교육과정 박람회를 다음과 같이 운영하고자 합니다.\n'
         '  가. 일시: 2026. 5. 13.(수) 13:00 ~ 16:30\n'
         '  나. 장소: 본교 체육관\n'
         '    1) 예산: 350,000원\n'
         '    2) 내용: 체험\n'
         '붙임  1. 계획서 1부.\n'
         '      2. 명단 1부.  끝.')
    assert f.check(t) == []


def test_dates():
    assert fixed('일시: 2026.12.10(목)  끝.') == '일시: 2026. 12. 10.(목)  끝.'
    assert fixed('2026-12-10  끝.') == '2026. 12. 10.  끝.'
    assert fixed('2026년 12월 10일 (목요일)  끝.') == '2026. 12. 10.(목)  끝.'
    iss = f.check('2026. 12. 10.(월)  끝.')[0]
    assert iss.after == '2026. 12. 10.(목)' and '목요일' in iss.why
    assert f.check('2026. 교육과정  끝.') == []          # 연도만
    assert f.check('일시: 12. 10.(목)  끝.') == []            # 연도 없는 날짜는 그대로
    assert f.check('2026.13.40  끝.') == []             # 없는 날짜


def test_times():
    assert fixed('오후 1시~4시 30분  끝.') == '13:00 ~ 16:30  끝.'
    assert fixed('13시30분  끝.') == '13:30  끝.'
    assert fixed('13:00~16:30  끝.') == '13:00 ~ 16:30  끝.'
    assert fixed('오전 9시 반  끝.') == '09:30  끝.'
    assert f.check('2시간 수업, 3교시  끝.') == []
    assert f.check('10시까지  끝.') == []               # 오전·오후 모름


def test_spacing_and_money():
    assert fixed('협조하여주시기바랍니다.  끝.') == '협조하여 주시기 바랍니다.  끝.'
    assert fixed('아래와같이 붙임과같이 위호와  끝.') == '아래와 같이 붙임과 같이 위 호와  끝.'
    assert fixed('300000원, 30만원, 5천원, 1만 2천원  끝.') == '300,000원, 300,000원, 5,000원, 12,000원  끝.'
    assert f.check('2,000원  끝.') == []


def test_items_sequence_grouped():
    t = '1. 가\n  가. 하나\n  다. 둘\n  라. 셋\n2. 나  끝.'
    issues = f.check(t)
    assert len(issues) == 1 and issues[0].kind == '항목 기호'
    assert issues[0].before == '다.' and issues[0].after == '나.'
    assert '라.→다.' in issues[0].note
    assert fixed(t) == '1. 가\n  가. 하나\n  나. 둘\n  다. 셋\n2. 나  끝.'


def test_items_restart_under_new_parent_and_indent():
    t = '1. 가\n  가. 하나\n2. 나\n  가. 하나\n  나. 둘  끝.'
    assert f.check(t) == []
    t2 = '1. 가\n가. 하나\n      1) 셋  끝.'
    assert kinds(t2) == ['들여쓰기', '들여쓰기']
    assert fixed(t2) == '1. 가\n  가. 하나\n    1) 셋  끝.'


def test_attach_block_skipped_for_items():
    t = '1. 가\n붙임  1. 계획서 1부.\n      2. 명단 1부.  끝.'
    assert f.check(t) == []


def test_attach_and_end():
    assert fixed('붙임 계획서 1부.끝.') == '붙임  계획서 1부.  끝.'
    assert fixed('붙임   계획서 1부.   끝.') == '붙임  계획서 1부.  끝.'
    assert fixed('바랍니다.\n\n') == '바랍니다.  끝.\n\n'
    dup = [i for i in f.check('하나.  끝.\n둘.  끝.') if i.kind == '끝']
    assert len(dup) == 1 and not dup[0].fixable
    assert f.check('붙임과 같이 제출  끝.') == []
    assert f.check('') == []


def test_apply_selected_only():
    t = '다음과같이 하고자합니다.  끝.'
    issues = f.check(t)
    assert f.apply(t, issues[:1]) == '다음과 같이 하고자합니다.  끝.'
