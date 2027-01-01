"""doc_polish.py — 공문 선택 부분 다듬기의 순수 로직 (UI 없음).

  · 프롬프트: 공문 문체 유지, 의미·수치·날짜 바꾸지 않기, 작성 규칙·예시 함께, 다듬은 글만 출력.
  · 개인정보 가리기 되살리기: 가린 글을 AI에 보내고, 가리기 전·후 단어를 1:1로 맞춰
    AI 답에 남은 가린 표시(○○·****)를 원래 값으로 바꾼다. 맞출 수 없으면 적용을 막는다.
  · 비교: 원문과 다듬은 글에서 바뀐 단어의 위치(글자 범위)를 구한다.
"""

import difflib
import re

POLISH_SYSTEM = (
    "당신은 한국 학교 행정 공문 문장을 다듬는 교정 전문가입니다.\n"
    "- 주어진 글을 공문 문체(개조식, '~함', '~바람', '~합니다')로 자연스럽게 고칩니다.\n"
    "- '~하고자 합니다' · '~고자 함'은 '~합니다' · '~함'으로 짧게 고칩니다.\n"
    "- 의미·수치·날짜·시간·금액·장소·인원·공문번호는 절대 바꾸지 않습니다. 없는 내용을 덧붙이거나 빼지 않습니다.\n"
    "- 가나다·1)·가. 같은 항목 번호, 들여쓰기, 줄바꿈 구조, <table> 태그는 그대로 둡니다.\n"
    "- ○○, **** 처럼 가려진 부분은 글자 그대로 두고 바꾸지 않습니다.\n"
    "- 다듬은 글만 출력합니다. 설명·머리말·따옴표·마크다운(**, ##) 사용 금지."
)

_TOKEN = re.compile(r'\s+|[^\s]+')
_MASK_MARK = re.compile(r'○|\*\*\*')


def build_polish_prompt(text: str, notes: str = '', examples: str = '') -> str:
    """다듬을 글 → AI에 보낼 질문. notes·examples는 doc_style이 만든 글(없으면 빈 문자열)."""
    return f"{notes}{examples}\n[다듬을 글]\n{text}\n\n다듬은 글만 출력하세요."


def _tokens(text: str) -> list:
    return _TOKEN.findall(text or '')


def _spans(tokens: list, indexes) -> list:
    """토큰 목록에서 주어진 토큰 번호들의 글자 범위 [(start, end)] (공백만 있는 토큰은 뺌)."""
    offsets, pos = [], 0
    for t in tokens:
        offsets.append((pos, pos + len(t)))
        pos += len(t)
    out = []
    for i in indexes:
        s, e = offsets[i]
        if tokens[i].strip():
            out.append((s, e))
    return out


def diff_spans(original: str, polished: str):
    """바뀐 단어의 글자 범위. 반환: (원문에서 빠진 부분, 다듬은 글에서 새로 들어간 부분)."""
    a, b = _tokens(original), _tokens(polished)
    left, right = [], []
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag in ('delete', 'replace'):
            left += _spans(a, range(i1, i2))
        if tag in ('insert', 'replace'):
            right += _spans(b, range(j1, j2))
    return left, right


def restore_masked(polished: str, original: str, masked: str):
    """AI 답의 가린 표시를 원래 값으로 바꾼다. 반환: (글, 되살렸는지).
    가리기 전(original)과 후(masked)의 단어 수가 같을 때만 되살린다 (단어 1:1 대응)."""
    if original == masked:
        return polished, True
    ot, mt = _tokens(original), _tokens(masked)
    if len(ot) != len(mt):
        return polished, False
    pairs = {m: o for m, o in zip(mt, ot) if m != o and m.strip()}
    text = polished
    for m in sorted(pairs, key=len, reverse=True):
        text = text.replace(m, pairs[m])
    return text, True


def leftover_masks(text: str) -> bool:
    """되살린 뒤에도 가린 표시가 남아 있는지 (AI가 새로 가린 경우)."""
    return bool(_MASK_MARK.search(text or ''))


# ── 값이 달라졌는지 (날짜 · 시간 · 관련번호 · 금액 · 수 · 붙임 이름) ──
_DATE = re.compile(r'(?<!\d)(\d{4})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})(?!\d)\s*(?:\.|일)?'
                   r'|(?<!\d)(\d{1,2})월\s*(\d{1,2})일'
                   r'|(?<![\d.])(\d{1,2})\.\s*(\d{1,2})\.(?!\d)')
_CLOCK = re.compile(r'(?:(오전|오후)\s*)?(?<!\d)(\d{1,2})\s*(?::\s*(\d{2})(?!\d)|시(?!간)(?:\s*(\d{1,2})분|\s*(반))?)')
_DOC_NO = re.compile(r'[가-힣][가-힣·()]*\s*-\s*\d+')
_MONEY = re.compile(r'(\d[\d,]*)\s*(억|만|천)?\s*원')
_COUNT = re.compile(r'(\d[\d,]*)\s*(명|부|종|교|개|건|회|매|학급)(?![가-힣]*월)')
_UNIT = {'억': 10 ** 8, '만': 10 ** 4, '천': 1000, None: 1}


def _dates(text):
    out = []
    for m in _DATE.finditer(text):
        g = m.groups()
        y, mo, d = (g[0], g[1], g[2]) if g[0] else (None, g[3], g[4]) if g[3] else (None, g[5], g[6])
        if 1 <= int(mo) <= 12 and 1 <= int(d) <= 31:
            out.append(((int(y) if y else None, int(mo), int(d)), m.start(), m.end()))
    return out


def _clocks(text):
    out = []
    for m in _CLOCK.finditer(text):
        h, mi = int(m.group(2)), int(m.group(3) or m.group(4) or (30 if m.group(5) else 0))
        if h > 24 or mi > 59:
            continue
        known = bool(m.group(1) or m.group(3) or h > 12)            # 오전 · 오후를 아는 시각인지
        if m.group(1) == '오후' and h < 12:
            h += 12
        elif m.group(1) == '오전' and h == 12:
            h = 0
        out.append(((h, mi, known), m.start(), m.end()))
    return out


def _attach_names(text):
    import doc_attach
    out, pos = [], 0
    for name in doc_attach.items(text):
        at = text.find(name, pos if out else max(text.rfind('\n붙임'), 0)) if doc_attach.is_filled(name) else -1
        if at >= 0:
            pos = at + len(name)
            out.append((re.sub(r'\s', '', name), at, pos))
    return out


def _same_date(a, b):
    return a[1:] == b[1:] and (a[0] is None or b[0] is None or a[0] == b[0])


def _same_clock(a, b):
    return a[1] == b[1] and (a[0] == b[0] or (not (a[2] and b[2]) and a[0] % 12 == b[0] % 12))


def _equal(a, b):
    return a == b


_FACTS = (
    ('날짜', '가', _dates, _same_date),
    ('시각', '이', _clocks, _same_clock),
    ('공문번호', '가', lambda t: [(re.sub(r'\s', '', m.group()), m.start(), m.end()) for m in _DOC_NO.finditer(t)], _equal),
    ('금액', '이', lambda t: [(int(m.group(1).replace(',', '') or 0) * _UNIT[m.group(2)], m.start(), m.end())
                           for m in _MONEY.finditer(t)], _equal),
    ('붙임 이름', '이', _attach_names, _equal),
    ('수', '가', lambda t: [((int(m.group(1).replace(',', '')), m.group(2)), m.start(), m.end()) for m in _COUNT.finditer(t)], _equal),
)


def changed_facts(original: str, polished: str):
    """다듬으면서 달라진 값. 쓰는 모양만 바뀐 것(1월 8일 → 2027. 1. 8.)은 뺀다.
    반환: [(안내 글, 원문 범위 또는 None, 다듬은 글 범위 또는 None)]."""
    out = []
    for label, josa, find, same in _FACTS:
        left, right = find(original), []
        for r in find(polished):
            hit = next((x for x in left if same(x[0], r[0])), None)
            if hit:
                left.remove(hit)
            else:
                right.append(r)
        for i in range(max(len(left), len(right))):
            a = left[i][1:] if i < len(left) else None
            b = right[i][1:] if i < len(right) else None
            covers = [x for x in out if (a and x[1] and x[1][0] <= a[0] and a[1] <= x[1][1])
                      or (b and x[2] and x[2][0] <= b[0] and b[1] <= x[2][1])]
            if covers:
                continue                                 # 이미 알린 값 속의 수
            old, new = original[slice(*a)].strip() if a else '', polished[slice(*b)].strip() if b else ''
            out.append((f'{label}{josa} 달라졌어요: {old} → {new}' if a and b else f'{label}{josa} 빠졌어요: {old}' if a
                        else f'없던 {label}{josa} 들어갔어요: {new}', a, b))
    return out
