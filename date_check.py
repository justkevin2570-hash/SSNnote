"""공문에 적힌 날짜를 빠짐없이 대조한다: 화면에 나오지 않은 날짜는 까닭이 분명할 때만 넘어가고, 나머지는 사람이 보게 알린다."""
import os
import re
from dataclasses import dataclass
from datetime import date

import doc_intake as I
from intake_items import _TIME_COL, Evidence, _block, evidence, mask

_SAMPLE = re.compile(r'예\s*시|\(예\)|작성\s*(?:예|요령)|○○|ㅇㅇ|oo[가-힣]|▲▲|☆☆|홍길동')
_ASK = re.compile(r'제\s*출|회\s*신|보\s*고(?!회)|신\s*청|접\s*수|입\s*력|등\s*록|응\s*답|연\s*락|납\s*부|이\s*수|정\s*산|반\s*납|송\s*부|통\s*보|참\s*석|마\s*감|기\s*한')
_TILL = re.compile(r'^[\s)）\]]*(?:오전|오후|중)?\s*(?:까지|이내|한\b|마감)')
_BASE_AFTER = re.compile(r'^\s*[(（]?\s*(?:기준|현재|자(?![가-힣])|자로|부터|이후|이전|적용|시행|발령|임용|개교|개학)')
_BASE_BEFORE = re.compile(r'(?:기준\s*일?|시행\s*일?|적용|임\s*기|발령\s*(?:예정)?\s*일?|개학일?|이후|부터)\s*[(（]?\s*[:：]?\s*$')
_LONG = re.compile(r'(?:기\s*간|교과\s*운영|임\s*기|학\s*기|방\s*학|연\s*도|대\s*상|현\s*황|실\s*적)[^:：\t]{0,8}[:：\t(（]?\s*(?:20\d\d\s*)?$')
_SHORT = re.compile(r'설\s*문|참\s*여|응\s*모|일\s*시')
_NOT_OURS = re.compile(r'교육지원청|도?교육청|본청|소관\s*과|직속\s*기관|지원단|위원회|업체')
_US = re.compile(r'학교(?!\s*(?:종합|지원|교육과))|고등|각급|담당\s*(?:교사|자)|교원|교사')
_WORDS = re.compile(r'(?:시행일?|접수일?|통보일?|받은\s*날|공문)[^.\n]{0,8}(?:로)?부터\s*\d+\s*일\s*(?:이내|안)|금일\s*(?:중|까지|내|오전|오후|\d)|당일\s*중|오늘\s*중|지체\s*없이|'
                    r'(?:이번|다음|금|차)\s*주\s*(?:중|내|[월화수목금]요일)|(?:첫|둘|셋|넷|마지막)째?\s*주\s*[월화수목금]요일?|익월\s*\d|매월\s*(?:말|\d)')
_MUST = re.compile(r'(?:제\s*출|회\s*신|보\s*고|신\s*청|입\s*력|등\s*록|연\s*락|납\s*부|송\s*부)[^.]{0,24}(?:바랍|바람|요망|주십|주세|하시기|할\s*것)|(?:제\s*출|회\s*신)\s*(?:기\s*한|기\s*간|시\s*기|마\s*감)')


@dataclass
class Missed:
    head: str                                  # '1. 22.(금)' · '다음 주 금요일까지'
    text: str                                  # 그 줄의 앞부분
    ev: Evidence
    when: str = ''                             # 업무로 추가할 때의 날짜 (말로 적힌 것은 빈 글)
    name: str = ''                             # 업무로 추가할 때의 이름


def why(line, w):
    """이 날짜를 알리지 않아도 되는 까닭. 모르면 ''."""
    pre, post = line[:w.first], line[w.end:]
    if _SAMPLE.search(line):
        return '작성 예시'
    till = _TILL.match(post)
    if not till and (_BASE_AFTER.match(post) or _BASE_BEFORE.search(pre)):
        return '기준일 · 적용일'
    days = (w.day - date.fromisoformat(w.begin[:10])).days if w.begin else 0
    if days and not till and not _ASK.search(line) and (days > 31 or _LONG.search(pre) and not _SHORT.search(line)):
        return '긴 기간'
    if w.open_end and not w.time:
        return '시작하는 날'
    return ''


def missed(r, doc, plan, attached) -> list:
    """화면에 나오지 않는데 까닭도 모르는 날짜들 [Missed]."""
    issued, out, seen = doc.issued, [], set()
    shown = {i.when[:10] for i in plan.items if i.when} | {x[:10] for f in r.options for x in (f.when, f.until) if x}
    lines = lambda t: t.split('\n')
    others = {w.iso[:10] for a, b in zip(lines(r.body), lines(r.view or r.body)) if a != b for w in I.read_dates(a, issued)} if r.ours else set()       # 본문에서 다른 기관의 것으로 뺀 날짜
    main = next((i.name for i in plan.items if i.main), r.tasks[0].name)
    src = [('공문 본문', '', (r.view or r.body).split('\n'), True)]
    for p, got in (attached or {}).items():
        if isinstance(got, str):
            continue
        got = [I.tidy(x) for x in got]
        if r.level:
            v = I.our_rows('\n'.join(got), r.level, doc.org)[0].split('\n')
            got = v if len(v) == len(got) else got
        src.append((os.path.basename(p), p, got, False))
    for name, path, L, body in src:
        for i, line in enumerate(L):
            s = I._LAW.sub(I._blank, I._DOCREF.sub(I._blank, line))
            dates = I.read_dates(s, issued)
            if I._their_line(s) or re.match(r'\s*(?:\d{1,2}[.)]\s*)?관\s*련\s*[:：]', s):
                continue
            for w in dates:
                day = w.day.isoformat()
                if day in shown or w.begin[:10] in shown or day in seen or issued and w.day < issued or why(s, w):
                    continue
                if not body and (day in others or not _asks_us(L, i, s, w)):
                    continue
                seen.add(day)
                out.append(_row(L, i, s[w.first:w.end].strip(), line, name, path, w.iso, main))
            if body and not dates and (m := _WORDS.search(s)) and _MUST.search(s) and not _SAMPLE.search(s):
                out.append(_row(L, i, m.group(), line, name, path, '', main))
    return out


def _asks_us(L, i, s, w):
    """붙임의 날짜는 학교에 무엇을 그날까지 하라는 것일 때만."""
    cells = s.split('\t')
    if len(cells) > 6:
        return False
    if len(cells) > 1 and re.search(r'제\s*출(?!처)|회\s*신|정\s*산', s) and not any(_NOT_OURS.search(c.split('→')[0]) for c in cells if len(c) < 30):
        top, col = _block(L, i), s[:w.first].count('\t')
        head = L[top].split('\t')
        if top != i and col < len(head) and _TIME_COL.match(head[col].strip()):       # 추진 일정표에서 내는 일
            return True
    if _NOT_OURS.search(s) and not _US.search(s):
        return False
    a = s[:w.first].rsplit('. ', 1)[-1] + s[w.end:w.end + 40]
    return bool(_ASK.search(a) and (_TILL.match(s[w.end:]) or re.search(r'(?:기\s*한|마\s*감)[^\t]{0,6}[:：\t]\s*$', s[:w.first])))


def _row(L, i, head, line, name, path, when, main):
    text = re.sub(r'\s+', ' ', I._MARK.sub('', line, count=1)).strip()
    verb = _ASK.search(line[line.find(head) + len(head):]) or _ASK.search(line)
    day = f'{int(when[5:7])}월 {int(when[8:10])}일' if when else ''
    tail = ' '.join(x for x in (day, re.sub(r'\s', '', verb.group()) if verb and verb.group() not in ('마감', '기한') else '') if x)
    return Missed(re.sub(r'^20\d\d\s*[.년]\s*', '', head), mask(text)[:160], evidence(L, i, [head], name, path, around=False), when,
                  f'{main[:60]} ({tail})' if tail else main)
