"""공문 서식 검사 — 화면 없이 글만 본다.

check(text) → 고칠 곳 목록(Issue). apply(text, issues) → 고친 글.
확실한 것만 잡는다: 애매하면 그대로 둔다 (잘못 고치는 것보다 놓치는 게 낫다).
"""
import datetime
import re
from dataclasses import dataclass, field

WEEKDAYS = '월화수목금토일'
HANGUL_SEQ = '가나다라마바사아자차카타파하'

# 항목 기호 단계: 1. → 가. → 1) → 가) → (1) → (가), 들여쓰기 0 · 2 · 4 · 6 · 8 · 10칸
_MARKERS = (
    (re.compile(r'(\d{1,2})\.(?=\s+\S)'), 'num', '{}.'),
    (re.compile(r'([%s])\.(?=\s+\S)' % HANGUL_SEQ), 'han', '{}.'),
    (re.compile(r'(\d{1,2})\)(?=\s*\S)'), 'num', '{})'),
    (re.compile(r'([%s])\)(?=\s*\S)' % HANGUL_SEQ), 'han', '{})'),
    (re.compile(r'\((\d{1,2})\)(?=\s*\S)'), 'num', '({})'),
    (re.compile(r'\(([%s])\)(?=\s*\S)' % HANGUL_SEQ), 'han', '({})'),
)

# 자동 입력(doc_items)은 번호만 있는 빈 항목(「나. 」)도 항목으로 본다
_MARKERS_LOOSE = tuple((re.compile(rx.pattern.replace(r'(?=\s+\S)', r'(?=\s|$)').replace(r'(?=\s*\S)', '')),
                        kind, fmt) for rx, kind, fmt in _MARKERS)

_SPACING = (
    ('하고자합니다', '하고자 합니다'),
    ('하고자하오니', '하고자 하오니'),
    ('하고자하며', '하고자 하며'),
    ('기바랍니다', '기 바랍니다'),
    ('하여주시기', '하여 주시기'),
    ('다음과같이', '다음과 같이'),
    ('아래와같이', '아래와 같이'),
    ('붙임과같이', '붙임과 같이'),
    ('위호와', '위 호와'),
)


@dataclass
class Issue:
    kind: str                     # 날짜 · 시간 · 띄어쓰기 · 항목 기호 · 들여쓰기 · 금액 · 붙임 · 끝
    line: int                     # 1부터
    before: str
    after: str
    why: str = ''
    edits: list = field(default_factory=list)   # [(start, end, 바꿀 글)] — 비면 알려 주기만
    note: str = ''                # 덧붙임 (예: 뒤 항목도 함께)
    span: tuple = None            # 본문에서 칠할 곳 (start, end)

    @property
    def fixable(self):
        return bool(self.edits)

    @property
    def start(self):
        return self.where[0]

    @property
    def where(self):
        if self.span:
            return self.span
        return (min(e[0] for e in self.edits), max(e[1] for e in self.edits))


def _line_of(text, pos):
    return text.count('\n', 0, pos) + 1


def _issue(text, kind, start, end, after, why=''):
    return Issue(kind, _line_of(text, start), text[start:end], after, why, [(start, end, after)], span=(start, end))


# ── 날짜 ──
_DATE_DOT = re.compile(
    r'(?<![\d.])(\d{4})\s*[.\-/]\s*(\d{1,2})\s*[.\-/]\s*(\d{1,2})(?![\d])\.?'
    r'(?:\s*\(\s*([월화수목금토일])(?:요일)?\s*\))?')
_DATE_KO = re.compile(
    r'(?<!\d)(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일'
    r'(?:\s*\(\s*([월화수목금토일])(?:요일)?\s*\))?')


def _check_dates(text):
    out = []
    for rx in (_DATE_DOT, _DATE_KO):
        for m in rx.finditer(text):
            y, mo, d, wd = int(m.group(1)), int(m.group(2)), int(m.group(3)), m.group(4)
            try:
                real = WEEKDAYS[datetime.date(y, mo, d).weekday()]
            except ValueError:
                continue
            after = f'{y}. {mo}. {d}.'
            why = '날짜는 「2026. 12. 10.」처럼 써요'
            if wd:
                after += f'({real})'
                if wd != real:
                    why = f'{y}. {mo}. {d}.은 {real}요일이에요'
            if m.group(0) != after:
                out.append(_issue(text, '날짜', m.start(), m.end(), after, why))
    return out


# ── 시간 ──
_T = (r'(?:(오전|오후)\s*)?(?:(\d{1,2})\s*시(?![간각])(?:\s*(\d{1,2})\s*분|\s*(반))?'
      r'|(\d{1,2}):(\d{2})(?![\d:]))')
_TIME = re.compile(r'(?<![\d:])' + _T + r'(?:(\s*[~～∼]\s*)' + _T + r')?')


def _time_value(ap, h, mi, half, h2, m2, inherit=None):
    """(시, 분, 확실한지) — 확실하지 않으면 None."""
    korean = h is not None
    hour = int(h if korean else h2)
    minute = int(mi) if mi else (30 if half else (0 if korean else int(m2)))
    ap = ap or inherit
    if ap == '오후' and hour < 12:
        hour += 12
    elif ap == '오전' and hour == 12:
        hour = 0
    if hour > 24 or minute > 59:
        return None
    sure = (not korean) or bool(ap) or bool(mi or half) or hour >= 13
    return hour, minute, sure


def _check_times(text):
    out = []
    for m in _TIME.finditer(text):
        g = m.groups()
        first, sep, second = g[:6], g[6], g[7:]
        if first[1] is None and first[4] is None:
            continue
        v1 = _time_value(*first)
        if not v1 or not v1[2]:
            continue
        after = f'{v1[0]:02d}:{v1[1]:02d}'
        if sep is not None:
            v2 = _time_value(*second, inherit=first[0])
            if not v2 or not v2[2]:
                continue
            after += f' ~ {v2[0]:02d}:{v2[1]:02d}'
        end = m.end()
        before = text[m.start():end]
        if before != after:
            why = '시간은 「13:00 ~ 16:30」처럼 써요'
            out.append(_issue(text, '시간', m.start(), end, after, why))
    return out


# ── 띄어쓰기 ──
def _check_spacing(text):
    out = []
    for wrong, right in _SPACING:
        for m in re.finditer(re.escape(wrong), text):
            cut = next(k for k, (a, b) in enumerate(zip(wrong, right)) if a != b)   # 띄울 자리
            at = m.start() + cut
            out.append(Issue('띄어쓰기', _line_of(text, at), wrong, right, f'「{right}」로 띄어 써요',
                             [(at, at, ' ')], span=(m.start(), m.end())))
    return out


# ── 금액 ──
_WON_PLAIN = re.compile(r'(?<![\d,.])(\d{4,})\s*원')
_WON_KO = re.compile(r'(?<![\d,.])(?:(\d+)\s*만\s*(?:(\d+)\s*천\s*)?|(\d+)\s*천\s*)원')


def _check_money(text):
    out = []
    for m in _WON_PLAIN.finditer(text):
        after = f'{int(m.group(1)):,}원'
        if m.group(0) != after:
            out.append(_issue(text, '금액', m.start(), m.end(), after, '금액은 쉼표를 넣어 「300,000원」처럼 써요'))
    for m in _WON_KO.finditer(text):
        man, cheon, only_cheon = m.group(1), m.group(2), m.group(3)
        value = int(man) * 10000 + int(cheon or 0) * 1000 if man else int(only_cheon) * 1000
        out.append(_issue(text, '금액', m.start(), m.end(), f'{value:,}원', '금액은 숫자로 「300,000원」처럼 써요'))
    return out


# ── 붙임 · 끝 ──
_ATTACH = re.compile(r'^([ \t]*)붙임([ \t]*)(?=\S)', re.M)
_END = re.compile(r'(?:(\S)|^)([ \t]*)끝\.[ \t]*$', re.M)


def attach_line_index(lines):
    """본문에서 붙임 줄이 시작하는 줄 번호(0부터) — 없으면 None."""
    for i, line in enumerate(lines):
        if re.match(r'[ \t]*붙임(?:[ \t]|\d|$)', line):
            return i
    return None


def _check_attach_end(text):
    out = []
    for m in _ATTACH.finditer(text):
        sp = m.group(2)
        nxt = text[m.end():m.end() + 1]
        if not sp and re.match(r'[가-힣]', nxt):
            continue                                   # 붙임과 · 붙임에 … (낱말)
        if sp != '  ':
            out.append(_issue(text, '붙임', m.start(2), m.end(2), '  ', '「붙임」 뒤는 두 칸 띄어요'))
            out[-1].span = (m.end(2) - len(sp) - 2, m.end(2))
            out[-1].before = '붙임' + sp + nxt
            out[-1].after = '붙임  ' + nxt
    ends = [m for m in _END.finditer(text)                          # 「마지막끝.」 같은 낱말은 빼고
            if not (m.group(1) and not m.group(2) and re.match(r'[가-힣]', m.group(1)))]
    if len(ends) > 1:
        e0 = ends[-1].end(2)                           # 「끝.」 자리
        iss = Issue('끝', _line_of(text, e0), '끝.', '', '「끝.」이 여러 번 있어요 — 하나만 남겨 주세요',
                    span=(e0, e0 + 2))
        out.append(iss)
    if ends:
        m = ends[-1]
        if m.group(1) is not None and m.group(2) != '  ':
            out.append(_issue(text, '끝', m.start(2), m.end(2), '  ', '「끝.」 앞은 두 칸 띄어요'))
            out[-1].span = (m.start(2), m.end(2) + 2)
            out[-1].before = m.group(1) + m.group(2) + '끝.'
            out[-1].after = m.group(1) + '  끝.'
    elif text.strip():
        stripped = text.rstrip()
        last_line = stripped.rsplit('\n', 1)[-1].strip()
        iss = Issue('끝', _line_of(text, len(stripped)), last_line[-12:], last_line[-12:] + '  끝.',
                    '마지막 줄에 「끝.」을 붙여요', [(len(stripped), len(stripped), '  끝.')],
                    span=(stripped.rfind('\n') + 1, len(stripped)))
        out.append(iss)
    return out


# ── 항목 기호 · 들여쓰기 ──
def _parse_marker(body, loose=False):
    """줄(앞 공백을 뺀 글)의 항목 기호 → (단계 0~5, 순번 1~, 기호 길이) 또는 None."""
    for level, (rx, kind, _fmt) in enumerate(_MARKERS_LOOSE if loose else _MARKERS):
        m = rx.match(body)
        if not m:
            continue
        v = m.group(1)
        n = int(v) if kind == 'num' else HANGUL_SEQ.index(v) + 1
        if n == 0:
            return None
        return level, n, m.end()
    return None


def _marker_text(level, n):
    _rx, kind, fmt = _MARKERS[level]
    if kind == 'han':
        if n > len(HANGUL_SEQ):
            return None
        return fmt.format(HANGUL_SEQ[n - 1])
    return fmt.format(n)


def _check_items(text):
    out = []
    lines = text.split('\n')
    stop = attach_line_index(lines)
    if stop is None:
        stop = len(lines)
    items = []                                         # (줄 번호, 단계, 순번, 기호 시작, 기호 끝, 앞 공백)
    pos = 0
    for i, line in enumerate(lines):
        if i >= stop:
            break
        body = line.lstrip(' \t　')
        indent = line[:len(line) - len(body)]
        mk = _parse_marker(body)
        if mk:
            level, n, mlen = mk
            s = pos + len(indent)
            items.append((i, level, n, s, s + mlen, indent, pos))
        pos += len(line) + 1
    # 들여쓰기
    for (i, level, n, s, e, indent, lstart) in items:
        want = ' ' * (2 * level)
        if indent != want:
            iss = Issue('들여쓰기', i + 1, f'{len(indent)}칸 {text[s:e]}', f'{len(want)}칸 {text[s:e]}',
                        f'「{_marker_text(level, 1)}」 항목은 {len(want)}칸 들여 써요', [(lstart, s, want)],
                        span=(lstart, e))
            out.append(iss)
    # 순번: 같은 부모 아래 같은 단계끼리 1, 2, 3 …
    runs = {}
    run_id = [0] * len(_MARKERS)
    counter = 0
    for idx, (i, level, n, s, e, indent, lstart) in enumerate(items):
        for deeper in range(level + 1, len(_MARKERS)):
            counter += 1
            run_id[deeper] = counter
        runs.setdefault((level, run_id[level]), []).append(idx)
    for (level, _rid), members in runs.items():
        wrong = []
        for k, idx in enumerate(members, start=1):
            i, _lv, n, s, e, _ind, _ls = items[idx]
            if n != k:
                want = _marker_text(level, k)
                if want is None:
                    break
                wrong.append((idx, want))
        if not wrong:
            continue
        idx0, want0 = wrong[0]
        i, _lv, n, s, e, _ind, _ls = items[idx0]
        iss = Issue('항목 기호', i + 1, text[s:e], want0, '항목 순서가 맞지 않아요',
                    [(items[x][3], items[x][4], w) for x, w in wrong], span=(s, e))
        if len(wrong) > 1:
            iss.note = '뒤 항목도 ' + ' · '.join(f'{text[items[x][3]:items[x][4]]}→{w}' for x, w in wrong[1:4])
            if len(wrong) > 4:
                iss.note += ' …'
        out.append(iss)
    return out


def check(text):
    """서식에 안 맞는 곳 목록 — 본문 앞쪽부터. 겹치는 곳은 먼저 찾은 것만."""
    found = []
    for fn in (_check_dates, _check_times, _check_spacing, _check_money, _check_items, _check_attach_end):
        found.extend(fn(text))
    taken, out = [], []
    for iss in found:
        spans = [(a, b) for a, b, _t in iss.edits]
        if any((a < tb and ta < b) or (a == ta and (a == b or ta == tb)) for a, b in spans for ta, tb in taken):
            continue
        taken.extend(spans)
        out.append(iss)
    out.sort(key=lambda x: (x.start, x.line))
    return out


def apply(text, issues):
    """issues의 고칠 곳을 한꺼번에 반영한 글. 겹치는 곳은 건너뛴다."""
    edits = sorted({e for iss in issues for e in iss.edits}, key=lambda e: (e[0], e[1]), reverse=True)
    last = None
    for start, end, after in edits:
        if last is not None and end > last:
            continue
        text = text[:start] + after + text[end:]
        last = start
    return text


def fix_range(text, start=0, end=None):
    """본문 [start, end)만 서식에 맞춘다. 반환: (고친 부분, 앱이 고칠 수 없어 알려 줄 말 목록)."""
    end = len(text) if end is None else end
    tail = len(text) - end

    def inside():
        stop = len(text) - tail
        return [i for i in check(text) if start <= i.where[0] and i.where[1] <= stop
                and all(start <= a and b <= stop for a, b, _t in i.edits)]
    for _ in range(3):                                   # 하나를 고치면 드러나는 것까지
        todo = [i for i in inside() if i.fixable]
        if not todo:
            break
        text = apply(text, todo)
    return text[start:len(text) - tail], [i.why for i in inside() if not i.fixable and i.why]
