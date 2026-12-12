"""에듀파인 맞춤 복사: 띄어쓰기 유지 · 항목 내어쓰기 HTML, [본문 복사]는 글자+서식 둘 다."""
from doc_clipboard import to_html, _hang


def test_leading_and_double_spaces_kept():
    h = to_html('  가. 계획  수립\n')
    assert '&nbsp;&nbsp;가. 계획&nbsp;&nbsp;수립' in h


def test_hanging_indent_for_items():
    assert _hang('1. 관련: 교육부') == 1.5            # 「1. 」 = 숫자 · 점 · 공백 반 글자씩
    assert _hang('  가. 목적') == 1 + 1 + 1.5 - 0.5   # 앞 공백 2 + 「가」 + 「. 」
    assert _hang('붙임  계획서 1부.') == 3.0         # 「붙임」 2글자 + 공백 2
    assert _hang('위 호와 관련하여') == 0
    h = to_html('1. 관련: 교육부')
    assert 'margin:0 0 0 1.5em;text-indent:-1.5em' in h


def test_escape_and_blank_lines():
    h = to_html('a<b & c\n\n끝.')
    assert 'a&lt;b &amp; c' in h and '<p style="margin:0">&nbsp;</p>' in h

