"""공문 본문을 에듀파인(업무관리시스템 기안기) · 한글에 붙였을 때 그대로 보이게 하는 복사용 HTML.

- 앞쪽 띄어쓰기와 겹친 띄어쓰기는 줄어들지 않게 &nbsp;로 바꾼다.
- 항목(1. 가. 1) 가) (1) (가))과 「붙임」 줄은 내어쓰기: 길어서 다음 줄로 넘어가면
  둘째 줄이 첫 줄 글자(기호 다음)와 줄이 맞는다.
글꼴 · 크기는 정하지 않는다 — 붙여 넣는 곳의 기본 글꼴을 따른다.
"""
import html
import re

from doc_format import _parse_marker

_ATTACH = re.compile(r'붙\s*임\s+')


def _em(s: str) -> float:
    """글자 폭 어림: 한글 · 전각은 1글자 폭, 영문 · 숫자 · 기호 · 공백은 반 글자 폭."""
    return sum(1.0 if ord(c) > 0x2E7F else 0.5 for c in s)


def _keep_spaces(s: str) -> str:
    """이어진 공백이 하나로 줄어들지 않게: 공백 두 개 이상은 &nbsp;로, 앞 공백도 &nbsp;로."""
    s = html.escape(s, quote=False)
    s = re.sub(r'^ +', lambda m: '&nbsp;' * len(m.group()), s)
    return re.sub(r' {2,}', lambda m: '&nbsp;' * len(m.group()), s)


def _hang(line: str) -> float:
    """내어쓰기 폭(글자 단위): 둘째 줄이 시작할 위치. 항목 · 붙임 줄이 아니면 0."""
    lead = len(line) - len(line.lstrip(' '))
    body = line[lead:]
    m = _ATTACH.match(body)
    if m:
        return _em(line[:lead + m.end()])
    p = _parse_marker(body)
    if p:
        end = p[2]
        end += len(body[end:]) - len(body[end:].lstrip(' '))
        return _em(line[:lead + end])
    return 0.0


def to_html(text: str) -> str:
    """본문 → 줄마다 문단인 HTML 조각."""
    out = []
    for line in text.replace('\r\n', '\n').replace('\t', '    ').split('\n'):
        if not line.strip():
            out.append('<p style="margin:0">&nbsp;</p>')
            continue
        h = _hang(line)
        style = 'margin:0' if not h else f'margin:0 0 0 {h:g}em;text-indent:-{h:g}em'
        out.append(f'<p style="{style}">{_keep_spaces(line.rstrip())}</p>')
    return '<html><body>\n' + '\n'.join(out) + '\n</body></html>'
