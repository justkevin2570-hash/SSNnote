"""intake_items.py — 읽은 공문과 붙임에서 「낼 것」 목록을 만들고, 하나하나에 근거가 된 원문 조각을 붙인다 (UI · DB 없음).

    r = doc_intake.analyze(doc, files)
    plan = build(doc, r, path, {붙임경로: 줄목록 또는 '못 읽은 까닭'})
    plan.items → [Item(name, when, checked, sure, why, ev, ...)]
붙임의 글은 여기서 「낼 것」 줄만 남고 버려진다.
"""
import calendar
import difflib
import json
import os
import re
from dataclasses import dataclass, field
from datetime import date, timedelta

import doc_gist
import doc_intake as I


@dataclass
class Evidence:
    """원문 조각. table이 있으면 표(제목 줄 · 해당 줄), 없으면 lines [(글, 근거 줄인지)]."""
    src: str                                   # '공문 본문', '붙임1. 계획.hwp · 표'
    path: str = ''
    lines: list = field(default_factory=list)
    table: list = field(default_factory=list)
    marks: list = field(default_factory=list)  # 노랗게 칠할 글자


@dataclass
class Item:
    name: str
    when: str = ''
    checked: bool = True
    sure: bool = True
    why: str = ''
    ev: Evidence = None
    doc: bool = True                           # 회신 공문 초안을 만들지
    pick: bool = False                         # 이 가운데 하나는 골라야 넣을 수 있음
    event: bool = False
    attend: bool = False                       # 내는 것이 아니라 그날 꼭 가야 하는 것 (출장 · 참석 · 연수)
    recurrence: str = ''
    main: bool = False
    dest: str = ''                             # 이것만 따로 내는 곳 (비면 공문의 제출할 곳)
    how: str = ''                              # 이것의 제출방법
    submits: list = None                       # 이것에만 딸린 파일 [Submit]. None이면 공문의 것


@dataclass
class Plan:
    items: list
    ask: str = ''                              # 골라야 할 때 물어볼 말
    notes: list = field(default_factory=list)  # 날짜가 없어 업무로 넣지 않는 것 [(글, Evidence)]
    unread: list = field(default_factory=list)  # 못 읽은 붙임 [(파일 이름, 까닭)]
    missed: list = field(default_factory=list)  # 화면에 안 나온 날짜 [date_check.Missed]
    no_sure: bool = False
    no_why: str = ''
    no_ev: Evidence = None
    dest_state: str = 'ask'                    # 'sure' · 'sender'(보낸 곳을 넣음) · 'ask'
    dest_why: str = ''
    dest_ev: Evidence = None
    materials: list = field(default_factory=list)
    forms: list = field(default_factory=list)  # 받은 붙임에 있는 서식들 [Submit]
    main_submits: list = field(default_factory=list)  # 본문의 「제출 자료」 [Submit]
    if_needed: list = field(default_factory=list)     # 해당할 때만 내는 서식 (취소원 등) [Submit]
    gist: list = field(default_factory=list)   # 핵심 요약 [(내용 · 할 일 · 대상 …, 글)]. 자신 없으면 빈 목록
    gist_ev: Evidence = None
    only: str = ''                             # 꼭 내지 않아도 되는 공문이면 '희망하는 학교만' 등
    only_ev: Evidence = None


@dataclass
class Submit:
    """제출할 때 붙일 파일 하나. path가 비어 있으면 받은 서식이 없어 직접 준비할 것."""
    name: str
    path: str = ''
    where: str = ''                            # 다른 문서 안에 든 서식이면 '서식 1'

    def as_dict(self):
        return {'name': self.name, 'path': self.path, 'where': self.where}


# ── 원문 조각 ──────────────────────────────────────────────────
def mask(t):
    t = re.sub(r'\(?0\d{1,2}\)?\s*[-.)]?\s*\d{3,4}\s*-\s*\d{4}', '(전화번호)', t)
    t = re.sub(r'(?<![\d-])(?!20\d\d\s*-\s*20\d\d)\d{3,4}-\d{4}(?![\d-])', '(전화번호)', t)
    t = t.replace('((전화번호))', '(전화번호)')
    t = re.sub(r'((?:과|팀|센터|실)\s+)[가-힣]{3}(?=\s*[)）])', r'\1○○○', t)                 # '(중등교육과 홍길동)'
    t = re.sub(r'[\w.+-]+@[\w-]+\.[\w.]+', '(전자우편)', t)
    return re.sub(r'(주무관|장학사|장학관|연구사)\s*[:：]?\s*[가-힣]{3}(?=[\s,)(/☎]|$)', r'\1 ○○○', t)


def _trim(t, marks, n=130):
    if len(t) <= n:
        return t
    at = min((t.find(m) for m in marks if m and m in t), default=0)
    s = max(0, min(at - n // 3, len(t) - n))
    return ('…' if s else '') + t[s:s + n] + ('…' if s + n < len(t) else '')


def _block(L, i):
    """표 줄 i가 속한 표의 첫 줄 번호."""
    while i > 0 and '\t' in L[i - 1]:
        i -= 1
    return i


def evidence(L, i, marks, src, path='', header=None, cols=None, around=True):
    marks = [m for m in dict.fromkeys(x.strip() for x in marks) if m]
    if '\t' in L[i]:
        row = L[i].split('\t')
        if header is None:
            top = _block(L, i)
            cand = L[top].split('\t')
            header = top if top != i and len(row) > 2 and len(cand) > 2 and not re.search(r'20\d\d\s*[.년]\s*\d', L[top]) else -1
        rows = ([L[header].split('\t')] if header >= 0 else []) + [row]
        width = max(map(len, rows))
        rows = [r + [''] * (width - len(r)) for r in rows]
        keep = cols if cols is not None else [c for c in range(width) if rows[-1][c].strip()]
        if len(keep) > 4:                      # 칸이 많으면 근거 칸과 앞쪽 칸만
            hot = [c for c in keep if any(m in rows[-1][c] for m in marks)]
            keep = sorted((hot + [c for c in keep if c not in hot])[:4])
        return Evidence(src, path, marks=marks, table=[[_trim(mask(r[c]), marks) for c in keep] for r in rows])
    out = []
    if around:
        k = next((k for k in range(i - 1, -1, -1) if L[k].strip()), None)
        if k is not None and '\t' not in L[k] and not re.match(r'\s*끝\s*\.?$', L[k]):
            out.append((_trim(mask(L[k].strip()), [], 70), False))
    out.append((_trim(mask(L[i].strip()), marks), True))
    if around:
        k = next((k for k in range(i + 1, len(L)) if L[k].strip()), None)
        if k is not None and '\t' not in L[k] and not re.match(r'\s*끝\s*\.?$', L[k]):
            out.append((_trim(mask(L[k].strip()), [], 70), False))
    return Evidence(src, path, lines=out, marks=marks)


def _date_marks(line, when, issued=None):
    """줄에서 이 날짜를 적은 글자 (앞의 이름표까지)."""
    out = []
    for w in I.read_dates(line, issued):
        if when[:10] in (w.day.isoformat(), w.begin[:10]):
            s = w.first
            m = re.search(r'(?:^\s*(?:\d{1,2}[.)]|[가-하][.)]|[(（][\d가-하][)）]|[①-⑳○❍●•·*▪□■◦※–\-])\s*|[\t,;]\s*|\.\s{1,}|^\s*)([^\t,;]{0,40}?)$', line[:s])
            a = s - len(m.group(1)) if m else s
            tail = re.match(r'\s*까지', line[w.end:])
            out.append(line[a:w.end + (tail.end() if tail else 0)])
    return out


# ── 흐릿한 날짜 (2월 말 · 3월 초 · 6월) ─────────────────────────
_VAGUE = re.compile(r"(?:(20\d\d|['’]\d\d)\s*(?:학년도|년|\.)?\s*)?(?<!\d)(1[0-2]|0?[1-9])\s*월\s*(초순|초|상순|중순|중|하순|말일|말경|말)?(?!\s*\d{1,2}\s*일)")
_LATER = re.compile(r'추후|별도|미정|추진\s*상황에\s*따라')


def last_weekday(d):
    while d.weekday() > 4:
        d -= timedelta(1)
    return d


def read_vague(text, base=None):
    """'2027년 1월 말 ~ 2월 말' → (시작, 끝, '2월 말') 또는 None. 끝은 그때의 마지막 평일."""
    base = base or date.today()
    y, prev, got = base.year, None, []
    for m in _VAGUE.finditer(text):
        mo, w = int(m.group(2)), m.group(3) or ''
        if m.group(1):
            y = int(m.group(1)[-2:]) + 2000
        elif prev and mo < prev:
            y += 1
        elif not prev and mo < base.month - 2:
            y = base.year + 1
        prev, end = mo, calendar.monthrange(y, mo)[1]
        a, b = {'초': (1, 10), '상': (1, 10), '하': (21, end), '말': (21, end)}.get(w[:1], (1, end))
        if w == '중순':
            a, b = 11, 20
        got.append((date(y, mo, a), date(y, mo, b), f'{mo}월' + (f' {w}' if w else ''), bool(m.group(1))))
    if not got:
        return None
    return got[0][0], last_weekday(got[-1][1]), got[-1][2]


# ── 붙임에서 낼 것 찾기 ────────────────────────────────────────
_TIME_COL = re.compile(r'^(?:(?:추진|제출|보고|신청|회신|세부|운영|마감)?\s*(?:시\s*기|일\s*정|기\s*한|기\s*간|일\s*시|일\s*자|날\s*짜|마\s*감\s*일?))$')
_DUE_COL = re.compile(r'^(?:제출|보고|신청|회신|마감)\s*(?:시\s*기|일\s*정|기\s*한|기\s*간|일\s*시|일\s*자|일)$|^기\s*한$')
_WHO_COL = re.compile(r'^(?:추진\s*|수행\s*|담당\s*)?(?:주\s*체|담\s*당|기\s*관|대\s*상|소\s*관|담당자)$')
_OUT = re.compile(r'제\s*출(?!처|\s*받)|회\s*신|보\s*고(?!회|\s*받)|정\s*산|송\s*부')
_ASKED = re.compile(r'신\s*청(?!\s*(?:접수|자|학교|수요|서\s*(?:접수|심사)))')
_SCHOOL = re.compile(r'(?<!초등)(?<!초)(?<!중)학교|단위학교|고등학교|교내|전체\s*기관|각\s*급|^고$')
_TEAM = re.compile(r'연구회|동아리|공동체|(?<![가-힣])팀|신청(?:자|팀|교)|참[가여](?:자|팀|교)|지원자|대상자|(?:운영|선정|거점|시범)교(?![가-힣])|교사|교원')     # 학교 안에서 내는 쪽
_NOT_US = re.compile(r'교육지원청|초등학교|중학교|유치원|대학')
_AFTER = re.compile(r'결과|정산|실적|만족도|이수|최종|완료')
_TIMES = re.compile(r'(?:제?\s*[1-9]\s*차|[1-4]\s*/?\s*분기|상반기|하반기|[12]\s*학기|중간|최종|(?:3|4|5|6|7|8|9|10|11|12|1|2)월분)')


@dataclass
class _Cand:
    name: str
    when: str
    ev: Evidence
    checked: bool = True
    sure: bool = True
    why: str = ''
    due_label: bool = False                    # 「제출기한」처럼 이 공문 자체의 기한
    span: tuple = None                         # 흐릿한 날짜의 (시작, 끝)


def _short(t, n=60):
    t = re.sub(r'^\s*\[[^\]]{1,12}\]\s*(?=\S.{3})', '', t)            # '[연구회] 결과보고서 제출'
    t = re.sub(r'^\s*(?:\d{1,2}[.)]|[가-하][.)]|[①-⑳○❍●•·*▪□■◦※–\-]|[ㅇo](?=\s))\s*', '', t).strip(' .')
    if len(t) <= n:
        return t
    part = next((p.strip() for p in re.split(r'[,;/·]|\s-\s', t) if _OUT.search(p) and 4 < len(p.strip()) <= n), None)
    return part or t[:n]


def _scan(L, src, path, issued, level=''):
    """붙임 한 개 → ([_Cand], [(날짜 없는 할 일, Evidence)])."""
    cands, notes, done, i = [], [], set(), 0
    while i < len(L):
        if '\t' not in L[i]:
            i += 1
            continue
        end = i
        while end < len(L) and '\t' in L[end]:
            end += 1
        head = next((k for k in range(i, min(i + 3, end)) if len(L[k].split('\t')) > 1
                     and any(_TIME_COL.match(c.strip()) for c in L[k].split('\t'))
                     and sum(bool(c.strip()) for c in L[k].split('\t')) > 1 and not re.search(r'\d{4}|\d\s*월', L[k])), None)
        if head is not None:
            H = [c.strip() for c in L[head].split('\t')]
            tc = next(c for c, h in enumerate(H) if _TIME_COL.match(h))
            wc = next((c for c, h in enumerate(H) if _WHO_COL.match(h)), None)
            who = ''
            for k in range(head + 1, end):
                R = [c.strip() for c in L[k].split('\t')]
                R += [''] * (len(H) - len(R))
                if wc is not None:
                    who = R[wc] or who         # 합쳐진 칸은 윗줄의 주체를 잇는다
                when_s = R[tc]
                texts = [(c, R[c]) for c in range(len(R)) if c not in (tc, wc) and len(R[c]) > 1 and re.search('[가-힣]', R[c])
                         and not re.match(r'비\s*고$', H[c] if c < len(H) else '')]
                due_col = bool(_DUE_COL.match(H[tc]))
                doer = re.split(r'\s*→\s*', I.tidy(who))[0].strip()      # '연구회 → 도교육청'에서 내는 쪽은 앞
                team = None if wc is None or _SCHOOL.search(doer) else _TEAM.search(doer)
                ours = team or _SCHOOL.search(doer) if wc is not None else None
                if wc is not None and who and not ours:
                    done.add(k)                # 교육청이 할 일
                    continue
                hit = next(((c, t) for c, t in texts if _OUT.search(t)), None) \
                    or (next(((c, t) for c, t in texts if _ASKED.search(t)), None) if ours or due_col else None) \
                    or (texts[0] if due_col and texts else None)
                if not hit or not when_s:
                    continue
                done.add(k)
                c0, text = hit
                cols = sorted({c for c in (wc, c0, tc) if c is not None})
                verb = _OUT.search(text) or _ASKED.search(text)
                marks = [who if ours else '', when_s] + ([_tail(text)] if verb else [text])
                ev = evidence(L, k, marks, src + ' · 표', path, header=head, cols=cols)
                if wc is not None and who and not R[wc]:
                    ev.table[-1][cols.index(wc)] = mask(who)
                exact = I.read_dates(I.one_of(when_s, level, issued)[0], issued)
                clear = bool(ours or due_col) and not (_NOT_US.search(text) and not re.search('고등학교', text))
                if exact and not (exact[-1].open_end):
                    w = exact[-1]
                    if issued and w.day < issued:
                        continue
                    cands.append(_Cand(_short(text), w.iso, ev, clear, clear and not w.bad_weekday and not team,
                                       '적힌 요일이 달력과 달라요' if w.bad_weekday else f'{I.josa(team.group(), "이", "가")} 낼 것이에요' if team and clear else '' if clear else '우리 학교가 낼 것인지 봐 주세요'))
                    continue
                v = read_vague(when_s, issued)
                if v:
                    if issued and v[1] < issued:
                        continue
                    cands.append(_Cand(_short(text), v[1].isoformat(), ev, clear, False, f'「{v[2]}」의 마지막 평일', span=v[:2]))
                elif _LATER.search(when_s) or not re.search(r'\d', when_s):
                    if clear and _OUT.search(text):
                        notes.append((f'{_short(text)} · 「{when_s[:40]}」', ev))
        i = end
    # 표가 아닌 글: '제출기한: 2027. 5. 14.(금)까지'
    found, _ = I.find_dates('\n'.join(L), issued, level)
    for f in found:
        if f.line in done or f.event or f.score < 4 or (issued and f.when[:10] < issued.isoformat()):
            continue
        line = L[f.line]
        other = bool(_NOT_US.search(line)) and not re.search('고등학교|각급', line)
        label = f.label if len(f.label) <= 60 else ''
        cands.append(_Cand(label, f.when, evidence(L, f.line, _date_marks(line, f.when, issued), src, path), not other and '연도가' not in f.warn,
                           not other and not f.warn, f.warn or ('다른 기관의 기한 같아요' if other else ''),
                           due_label=bool(I._SUBMIT.search(label + '\t') or I._PERIOD.search(label)) and not _AFTER.search(line)))
    for k, line in enumerate(L):               # '결과 보고서 제출: 2027년 12월 말까지'
        if k in done or '\t' in line or len(line) > 160:
            continue
        m = re.search(r'(' + I._DO + r'[^:：]{0,12})[:：]\s*(.*)$', line)
        if not m or not _OUT.search(line) or I.read_dates(m.group(2), issued) or (_NOT_US.search(line)):
            continue
        v = read_vague(m.group(2), issued)
        if v and not (issued and v[1] < issued) and len(m.group(2)) < 40:
            cands.append(_Cand(_short(line[:m.end(1)]), v[1].isoformat(), evidence(L, k, [line.strip()[-len(m.group(2)):]], src, path),
                               True, False, f'「{v[2]}」의 마지막 평일', span=v[:2]))
    return cands, notes


def _tail(text):
    """'○○ 채용 및 채용 결과 보고' → '채용 결과 보고' (칠할 글자)."""
    m = re.search(r'(?:및|,|·)\s*([^,·]*(?:제출|보고|회신|신청|정산|송부)\S*)\s*$', text)
    return m.group(1) if m else text


# ── 모으기 ─────────────────────────────────────────────────────
def _similar(a, b):
    f = lambda s: re.sub(r'[^가-힣A-Za-z0-9]', '', re.sub(r'20\d\d\s*(?:학년도|년도?|\.)?', '', s))
    a, b = f(a), f(b)
    return bool(a and b) and (a in b or b in a or difflib.SequenceMatcher(None, a, b).ratio() > .7)


def topic(name):
    return re.sub(r'\s*(?:신청|제출|보고|회신|안내|계획)+\s*$', '', name).strip() or name


_NO_PAPER = re.compile(r'자료\s*집계|구글|네이버|설문|온라인|누리집|홈페이지|시스템|나라장터|교데통|데이터\s*취합|URL|QR|링크|전자\s*우편|이메일|메일')
_SYSTEM = re.compile(r'시스템|교데통|데이터\s*취합')


def build(doc, r, path='', attached=None) -> Plan:
    L, issued = (r.view or r.body).split('\n'), doc.issued
    base = os.path.basename(path)
    paper = not (_NO_PAPER.search(r.method) and '공문' not in r.method) and not re.search(r'설문\s*(?:조사)?\s*참여$', r.tasks[0].name)

    def bev(line, when=''):
        if line < 0 and when and I._TITLE_DUE.search(doc.title):       # 기한이 제목에만 적힌 공문
            return evidence([doc.title], 0, _date_marks(doc.title, when, issued), '공문 제목', path)
        if not 0 <= line < len(L):
            return None
        who = [r.ours[line]] if line in r.ours and '\t' in L[line] else []
        return evidence(L, line, who + (_date_marks(L[line], when, issued) if when else []), '공문 본문', path)

    cands, notes, unread = [], [], []
    for p, got in (attached or {}).items():
        name = os.path.basename(p)
        if isinstance(got, str):
            unread.append((name, got))
            continue
        if getattr(got, 'note', ''):           # 일부만 읽은 파일
            unread.append((name, got.note))
        got = [I.tidy(x) for x in got]
        if r.ours:                             # 본문처럼 붙임에서도 다른 기관의 줄은 뺀다
            mine = I.our_rows('\n'.join(got), r.level)
            got = mine[0].split('\n') if len(mine[0].split('\n')) == len(got) else got
        else:
            mine = ()
        c, n = _scan(got, name, p, issued, r.level)
        if mine and r.deadline and any(w.iso[:10] == r.deadline.when[:10] for k in mine[1] for w in I.read_dates(got[k], issued)):
            c = [x for x in c if not x.due_label or x.when[:10] == r.deadline.when[:10]]      # 우리 줄의 기한이 본문과 같으면 모두 모으는 날짜는 묻지 않는다
        if p.lower().endswith('.pdf'):         # PDF는 글자 차례가 섞일 수 있어 늘 확인을 부탁한다
            for x in c:
                x.sure = False
                x.why = x.why or 'PDF에서 읽었어요. 맞는지 봐 주세요'
        cands += c
        notes += n

    main_name = r.tasks[0].name
    items, ask = [], ''
    due = [f for f in r.options if not f.event]
    apart = _each(L, due, r) if len(due) > 1 and not r.sure else []
    if r.sure and r.deadline:
        name, how = _own_name(L, r.deadline.line, r.title, main_name)
        if name == main_name and not _ASKS.search(main_name):         # 제목은 '○○ 운영 계획 안내'인데 표에서 「붙임2 · 붙임3」를 내라고 함
            what = _named_files(L, r, list(attached or {}))
            if what and '\t' in (L[r.deadline.line] if r.deadline.line >= 0 else '') and not any(_similar(x.name, main_name) for x in what):
                name = (what[0].name[:66] + (' 등' if len(what) > 1 else '') + ' 제출')
        both = _SUBMIT_AND_GO.match(name)
        name = f'{both[1]} {both[2]}' if both else name                # '○○ 명단 제출 및 임시회 참석' → '○○ 명단 제출'
        if not how and _SYSTEM.search(r.method) and r.method not in r.dest and '공문' not in r.method and len(r.method) <= 30:
            how = r.method
        items.append(Item(name, r.deadline.when, ev=bev(r.deadline.line, r.deadline.when), doc=paper and not _NO_PAPER.search(how), main=True, how=how))
        for t in r.tasks[1:]:
            f = next((o for o in r.options if o.when == t.when), None)
            items.append(Item(t.name, t.when, t.checked, t.checked, ev=bev(t.line, t.when), event=bool(f and f.event),
                              why='' if t.checked or f and f.event else '그럴 일이 있을 때만 내요' if I._UNDO.search(t.name) else '낼 것인지 봐 주세요',
                              doc=paper and bool(re.search('제출|회신|보고', t.name + L[t.line] if t.line >= 0 else t.name)) and not (f and (f.event or f.step))))
    elif apart:                                # 낼 것마다 이름이 따로 있으면 저마다 업무 하나
        for f, a in zip(due, apart):
            items.append(Item(a['name'], f.when, True, not f.warn, f.warn, bev(f.line, f.when), ('공문' in a['how'] or not _NO_PAPER.search(a['how'])) if a['how'] else paper,
                              main=f is due[0], dest=a['dest'], how=a['how'], submits=[Submit(n) for n in a['mats']]))
    elif not r.sure and due:
        rounds = len(due) > 1 and all(f.score >= 3 and not f.warn and _TIMES.search(_round_text(L, f.line)) for f in due)
        many = len(due) > 1
        for f in due:
            m = _TIMES.search(_round_text(L, f.line)) if rounds else None
            label = m.group(0).strip() if m else _who(L, f.line) if many and '\t' not in L[f.line] else ''
            items.append(Item(f'{main_name} ({label[:24]})' if label else main_name, f.when, rounds, rounds, '' if rounds else f.warn,
                              bev(f.line, f.when), paper, pick=not rounds, main=f is due[0]))
        _tell_apart(items, [_TIMES.search(_round_text(L, f.line)) for f in due])
        ask = '' if rounds else r.ask if not many or '시각' in r.ask else '우리 학교가 낼 날짜에 체크해 주세요. 여러 개여도 돼요.'

    # 매월 내는 것
    if not items:
        for i, line in enumerate(L):
            m = re.search(r'매\s*월\s*(말일?|(?:다음\s*달\s*)?(\d{1,2})\s*일)', line)
            if m and re.search('제출|보고|회신', line):
                items.append(Item(main_name, _next_monthly(int(m.group(2) or 31), issued), sure=False, why='매월 반복되는 업무로 넣어요', ev=evidence(L, i, [m.group(0)], '공문 본문', path),
                                  doc=paper, recurrence='monthly', main=True))
                break

    # 붙임에서 찾은 것 합치기
    base_due = items[0] if len(items) and items[0].checked and items[0].when else None
    fresh = []
    known = set(re.findall(_AFTER, base_due.name)) if base_due else set()
    later = lambda name: bool(set(re.findall(_AFTER, name)) - known)       # 이 공문이 낼 것과 다른, 끝난 뒤에 내는 것 (결과 · 정산 …)
    for c in cands:
        if r.ours and not c.checked and I._fits(c.name, r.level) is False:
            continue                           # 본문 표에서 우리 줄을 찾았으면 붙임의 다른 기관 기한은 묻지 않는다
        same = next((x for x in items if x.when and x.when[:10] == c.when[:10] and not c.span), None)
        if same:
            continue
        if base_due and c.span and c.span[0].isoformat() <= base_due.when[:10] <= c.span[1].isoformat() and not later(c.name):
            continue                           # 본문의 기한을 흐릿하게 적은 줄
        if base_due and (c.due_label or _similar(c.name, base_due.name)) and not later(c.name):
            base_due.sure = False              # 같은 일인데 날짜가 다르다
            d = date.fromisoformat(c.when[:10])
            base_due.why = f'붙임에는 {d.month}월 {d.day}일로 적혀 있어요. 어느 쪽인지 봐 주세요'
            fresh.append(Item(f'{main_name} (붙임에 적힌 날짜)', c.when, False, False, '본문과 날짜가 달라요', c.ev, False))
            continue
        old = next((x for x in fresh if x.when[:10] == c.when[:10] and (_similar(x.name, c.name) or c.due_label)), None)
        if old:
            continue
        name = c.name
        if c.due_label or len(re.sub(r'\s', '', name)) <= 3:
            name = main_name
        elif len(re.sub(r'\s', '', name)) <= 10 and not _similar(name, main_name):
            name = re.sub(r'(\S+) \1(?=\s)', r'\1', f'{topic(main_name)} {name}')
        fresh.append(Item(name[:80], c.when, c.checked, c.sure, c.why, c.ev, paper and bool(re.search('제출|보고|회신|신청|정산', name))))
    fresh.sort(key=lambda x: (not x.checked, x.when))
    if len(fresh) > 8:
        notes.append((f'붙임에 날짜가 {len(fresh) - 8}개 더 있어요. 붙임을 열어 봐 주세요', None))
        fresh = fresh[:8]
    names = {}
    for x in fresh:                            # 이름이 같은 줄은 날짜로 가른다
        names.setdefault(x.name, []).append(x)
    for xs in names.values():
        if len(xs) > 1:
            for x in xs:
                m = _TIMES.search(' '.join(t for t, hot in x.ev.lines if hot) or ' '.join(x.ev.table[-1] if x.ev.table else []))
                x.name = f"{x.name} ({m.group(0).strip() if m else str(int(x.when[5:7])) + '월'})"
    if fresh and not any(x.main for x in items):
        fresh[0].main = True
    items += fresh
    events = [Item(f'{main_name} ({_short(f.label, 24)})', f.when, False, True, '', bev(f.line, f.when), False, event=True)
              for f in r.options if f.event and not any(x.when[:10] == f.when[:10] for x in items)]
    if not any(not x.event for x in items):
        if r.sure:                             # 기한이 없는 안내 공문
            items.insert(0, Item(main_name, '', True, True, '', None, False, main=True))
        else:
            ask = '기한이 날짜로 적혀 있지 않아요. 날짜를 정해 주세요.' if '날짜로' in r.ask else '낼 것이 있는 공문 같은데 기한이 안 보여요. 날짜를 정해 주세요.'
            items.insert(0, Item(main_name, '', False, False, '', _hint(L, path), paper, pick=True, main=True))
    items += events
    region = _events(items, r, main_name, attached or {})
    if not events and not any(i.event for i in items):
        items += _attached_events(r, main_name, attached or {}, issued)
    _must_go(items, L, r, main_name)

    plan = Plan(items, ask, notes, unread, materials=materials(r.body, r.attach_names))
    plan.forms = find_forms(attached or {}, r.attach_names)
    plan.main_submits = [_match_form(n, r.body, r.attach_names, plan.forms, list(attached or {})) for n in plan.materials]
    by_name = materials('', r.attach_names)
    if plan.materials != by_name and _FROM_CONTENT.search(r.body):      # 「제출 내용」으로 적은 것: 받은 서식과 이어 본다
        old = [_match_form(n, r.body, r.attach_names, plan.forms, list(attached or {})) for n in by_name]
        old = [x for x in old if x.path and x.path not in {y.path for y in plan.main_submits}]
        if len(old) == 1 and len(plan.main_submits) == 1 and not plan.main_submits[0].path:
            plan.main_submits = [Submit(plan.main_submits[0].name, old[0].path, old[0].where)]
        else:
            plan.main_submits += old
        plan.materials = [x.name for x in plan.main_submits]
    if any(_MARKED.search(n) for n in r.attach_names) and attached:       # 「(서식)」을 표시한 공문이면 표시 없는 명단 · 계획서는 읽을거리
        names = {f: n for i, n in enumerate(r.attach_names, 1) if (f := _file_of(i, r.attach_names, list(attached)))}
        plan.forms = [x for x in plan.forms if x.where or _MARKED.search(names.get(x.path, '(서식)'))]
    if not _ONLY_IF.search(r.title):           # '수강취소원'은 취소할 때만 낸다
        extra = [x for x in plan.main_submits + plan.forms if _ONLY_IF.search(x.name)]
        plan.if_needed = list({(x.path, x.where, '' if x.path else x.name): x for x in extra}.values())
        plan.main_submits = [x for x in plan.main_submits if not _ONLY_IF.search(x.name)]
        plan.forms = [x for x in plan.forms if not _ONLY_IF.search(x.name)]
        plan.materials = [n for n in plan.materials if not _ONLY_IF.search(n)]
    files = list(attached or {})
    for it in items:                           # 낼 것마다 딸린 파일도 받은 서식과 잇는다
        if it.submits:
            it.submits = [_match_form(x.name, r.body, r.attach_names, plan.forms, files) for x in it.submits]
    named = _named_files(L, r, files) if files else []
    if named and not r.form_drop and {x.path for x in named} != {x.path for x in plan.main_submits if x.path}:
        plan.main_submits = named
    elif not plan.main_submits and not plan.forms and len(files) == 1 and _FILL.search(r.body) and not _NOT_FORM.search(_stem(files[0])):
        plan.main_submits = [Submit(_form_name(r.attach_names[0]) if len(r.attach_names) == 1 else _stem(files[0]), files[0])]       # 하나뿐인 붙임이 서식
    for l in L:                                # '- 학교별 전경 사진을 참석자 명단과 함께 제출'
        m = _TOGETHER.search(l)
        if m and (plan.main_submits or plan.forms) and '\t' not in l and not any(_alike(m[1], x.name) > .7 for x in plan.main_submits + plan.forms):
            plan.main_submits = (plan.main_submits or list(plan.forms)) + [Submit(m[1].strip())]
    plan.materials = [x.name for x in plan.main_submits] if plan.main_submits else plan.materials
    if r.form_drop and attached is not None:   # 표의 우리 학교 줄이 「붙임 2」를 가리키면 그 서식만
        files = list(attached)
        no = lambda f: next((n for n in r.form_nos | r.form_drop if _file_of(n, r.attach_names, files) == f), 0)
        plan.forms = [x for x in plan.forms if no(x.path) not in r.form_drop]
        own = [Submit(_form_name(r.attach_names[n - 1]) if n <= len(r.attach_names) else _stem(f), f)
               for n in sorted(r.form_nos) for f in [_file_of(n, r.attach_names, files)] if f]
        if own:
            plan.main_submits, plan.materials = own, [x.name for x in own]
    if not doc.draft and any(it.when or it.pick for it in items if not it.event):
        for i, line in enumerate(L):
            said, mark = only_if(line)
            if said and (not plan.only or said == WISH_SCHOOL != plan.only or plan.only in (IF_NONE, IF_SAME) and said in (WISH_SCHOOL, WISH)):     # 희망이 해당 없음보다 먼저
                plan.only, plan.only_ev = said, evidence(L, i, [mark], '공문 본문', path, around=False)
    _, rows, lines = doc_gist.gist(r.body, doc.received)
    if rows and region and len(rows) < 4 and not any(k == '일시' for k, _ in rows):      # 표에서 고른 우리 지역의 일시 · 장소
        rows.append(('일시', f"{region.group} {region.cell}{', ' + region.place if region.place else ''}"))
        lines.append(f"{region.label}  {region.cell}{'  ' + region.place if region.place else ''}")
    if rows and not doc.draft:
        plan.gist = [(k, mask(v)) for k, v in rows]
        lines = [mask(x) for x in lines]
        plan.gist_ev = Evidence('공문 본문', path, [(x, True) for x in lines], marks=[re.sub(r'^(?:\d+|[가-하])[.)]\s*', '', x) for x in lines])
    # 관련번호: 시행 줄의 번호 · 날짜 + 파일 이름(또는 맨 위 기관 이름)
    if r.doc_no:
        dept = r.doc_no.rsplit('-', 1)[0].strip().split(' ')[-1]
        flat = re.sub(r'\s', '', base)
        by_name = len(dept) > 1 and dept in flat
        org = I.sender_of(r.doc_no, '')[0] if re.search(I._ORG, r.doc_no.rsplit('-', 1)[0]) else ''
        by_org = bool(org and doc.org) and I.sender_of(r.doc_no, doc.org)[1]
        plan.no_sure = bool(issued) and (by_name or by_org)
        plan.no_why = ('파일 이름의 부서와 같아요' if by_name else '맨 위 기관 이름과 맞아요') if plan.no_sure \
            else '시행일이 비어 있어요' if not issued else '번호가 한 군데에만 있어서, 원문과 같은지 봐 주세요'
        q = doc.no_quote or r.doc_no
        plan.no_ev = Evidence('공문 맨 아래 시행 줄 (접수번호 · 이름은 빼고)', path, [(q, True)], marks=[re.sub(r'^시\s*행(?:\s*일\s*자)?\s*[:：]?\s*', '', q)])
    else:
        plan.no_why = '시행 번호를 찾지 못했어요. 필요하면 적어 주세요'
    # 제출할 곳
    if r.dest_line >= 0:
        plan.dest_state, plan.dest_why = ('sure' if r.dest_sure else 'ask'), r.dest_note
        line = L[r.dest_line]
        m = I._DEST_LABEL.search(line)
        plan.dest_ev = evidence(L, r.dest_line, [line[m.start():m.end()] if m else next((w for w in _dest_words(line)), '')], '공문 본문', path, around=False)
    elif r.dest:
        plan.dest_state = 'sender' if r.dest_sure else 'ask'
        plan.dest_why = '' if r.dest_sure else r.dest_note
    else:
        plan.dest_why = '찾지 못했어요. 필요하면 적어 주세요'
    return plan


# ── 꼭 내지 않아도 되는 공문 ──
WISH_SCHOOL, WISH, IF_NONE, IF_SAME = '희망하는 학교만', '희망하는 경우만', '해당 없으면 내지 않아도 돼요', '바뀐 것이 없으면 내지 않아도 돼요'
_SKIP = r'(?:생략|제출\s*(?:불\s*(?:필\s*)?요|(?:하지|안)\s*(?:않|아니|함|해)|안\s*함)|미\s*제출(?!\s*시))'
_DO = r'(?:신청|제출|지원|참여|참가|응모|등록|회신|보고)'
_WANT = r'(?:희망\s*(?:하는|하시는)?|원하(?:는|시는))'
_WISH_WHO = re.compile(_WANT + r'\s*(?P<who>학교|(?:[가-힣]{2,6})?기관(?:\s*,\s*법인)?(?:\s*(?:및|·|,)\s*단체)?|교(?=에서|는|에\s*한)|(?:단위\s*)?(?:연구회|동아리|교직원|교원|교사|선생님|팀|분|자))'
                       r'(?:\([^)]*\))?\s*(?:에서는|에서|께서는|에\s*한해|에\s*한하여|만|는|은|가|이)(?=[\s,])[^\t]{0,60}?' + _DO)
_WISH_TO = re.compile(r'(?:대\s*상|제\s*출\s*기\s*관)\s*(?:[:：]|\t)[^\t]{0,30}?' + _WANT + r'\s*(?P<who>학교|기관|교(?![가-힣]))')
_WISH_IF = re.compile(r'(?:희망\s*(?:시(?=[\s,에])|할\s*경우|하는\s*경우|하면)|원하(?:면|는\s*경우|실\s*경우))[^\t]{0,40}?' + _DO)
_NONE = re.compile(r'해당\s*(?:사항|자|학생|교사)?\s*(?:이|가)?\s*없[^\t]{0,14}?(?:간주|생략|제출\s*(?:하지|안)\s*(?:않|아니|함|해)|미\s*제출(?!\s*시))')
_NOT_OURS = re.compile(r'해당(?:하지|되지)\s*(?:않|아니)[^\t]{0,16}?' + _SKIP)
_SAME = re.compile(r'(?:변동|변경)\s*(?:사항|내용)?\s*(?:이|가)?\s*없[^\t]{0,12}?' + _SKIP)
_SAME_WHO = re.compile(r'(?:미\s*변경|변경(?:이)?\s*없는|변동(?:이)?\s*없는)\s*(?:기관|학교|경우)\s*(?:에서는|은|는|에는)?\s*' + _SKIP)
_NONE_TOO = re.compile(r'없[^\t]{0,10}?(?:에도|라도|더라도|도)\s*[^\t]{0,12}?(?:제출|회신|보고)(?!\s*(?:생략|하지|안))')


def only_if(line):
    """줄에서 「희망하는 곳만」 · 「해당 없으면 안 냄」을 찾는다 → (보일 말, 근거 글자). 없으면 ('', '')."""
    for pat in (_WISH_WHO, _WISH_TO):
        if m := pat.search(line):
            return (WISH_SCHOOL if m['who'] in ('학교', '교') else WISH), m.group()
    if m := _WISH_IF.search(line):
        return WISH, m.group()
    if (m := _NONE.search(line) or _NOT_OURS.search(line)) and not _NONE_TOO.search(line):
        return IF_NONE, m.group()
    if m := _SAME.search(line) or _SAME_WHO.search(line):
        return IF_SAME, m.group()
    return '', ''


_ONLY_IF = re.compile(r'취소|포기|철회|이의\s*신청|정정\s*(?:신청|요청)')
_MARKED = re.compile(r'서식|양식|신청서|작성용|제출용')
_FROM_CONTENT = re.compile(r'제\s*출\s*내\s*용\s*(?:[:：]|\t[^\t\n]*$|$)', re.M)
_BY = re.compile(r'(업무\s*메일|전자\s*우편|이메일|메일|팩스|온라인|구글\s*(?:폼|설문)|링크)\s*(?:로|으로)?\s*(?:제출|회신|송부)')
_MAT_COL = re.compile(r'^(?:제출\s*)?(?:내\s*용|자\s*료|서\s*류|물|목\s*록)(?:명)?$')
_HOW_COL = re.compile(r'^(?:제출\s*)?방\s*법$')


def _events(items, r, main_name, attached):
    """행사 줄에 끝나는 때를 적고, 지역마다 날짜가 다르면 우리 지역 것만 남긴다 → 고른 Found 또는 None."""
    pairs = [(it, f) for it in items if it.event for f in [next((o for o in r.options if o.event and o.when == it.when), None)] if f]
    for it, f in pairs:
        if f.until[:10] == f.when[:10] and len(f.until) > 10:
            it.why = f'{f.until[11:]}에 끝나요'
        elif f.until:
            it.why = f'{int(f.until[5:7])}월 {int(f.until[8:10])}일까지'
    pairs = [(it, f) for it, f in pairs if f.group]
    groups = list(dict.fromkeys(f.group for _, f in pairs))
    if len(groups) < 2:
        return None
    src = [('본문', r.body.split('\n'))] + [('붙임', got) for got in attached.values() if not isinstance(got, str)]
    found = [(s, g) for s, lines in src for g in [I.region_of(r.school, groups, lines)] if g]
    mine = found[0][1] if len({g for _, g in found}) == 1 else ''
    for it, f in pairs:
        it.name = f'{main_name} ({f.group})'[:80]
        if not mine:
            it.why = f'{f.group} 날짜예요. 우리 지역이면 체크해 주세요'
        if mine and f.group != mine:
            items.remove(it)
    f = next((f for _, f in pairs if f.group == mine), None)
    if f:
        f.cell = next((c for c in map(str.strip, (r.view or r.body).split('\n')[f.line].split('\t'))
                       if any(w.begin == f.when or w.iso == f.when for w in I.read_dates(c))), f.when)
    return f


_ASKS = re.compile(r'제출|신청|회신|보고|조사|설문|응답|등록|추천|모집|공모|참가|참석|현황|자료|정비|실적|결과|의견|수요|정산|명단')
_SUBMIT_AND_GO = re.compile(r'(.{2,}?)\s(\S+\s*제출)\s*(?:및|,|·)\s*(.{2,}(?:참석|참가|이수|출장))$')
_GO = re.compile(r'(?:참\s*석|출\s*장|참\s*가|참\s*여|이\s*수|수\s*강)(?:을|를)?\s*(?:할\s*수\s*있도록|하도록|하여\s*주시|해\s*주시|하시기|바랍|요망|조치)')
_GO_IF = re.compile(r'희망|원하는|원할|많은|많이|적극|관심|홍보|신청|독려|권장|가능한\s*(?:경우|학교)|필요\s*시')
_GO_LIST = re.compile(r'신청|희망|수강|참[석가여]\s*(?:대상)?자|참[석가]\s*(?:교사|교원|학생|인원|여부|명단)')


def _must_go(items, L, r, main_name):
    """꼭 가야 하는 출장 · 참석 · 연수면 그 날짜를 업무로 체크한다. 신청이나 참석자 명단부터 내는 공문은 그것만 체크하고 행사는 참고로 둔다."""
    events = [it for it in items if it.event]
    if len(events) != 1 or events[0].checked:
        return
    said = [s for l in L if '\t' not in l for s in re.split(r'(?<=다)\.\s*', l) if _GO.search(s)]
    if not any(not _GO_IF.search(s) and (not re.search(r'안내\s*(?:하여|해|바랍)', s) or re.search(r'반드시|필히|필수|꼭', s)) for s in said):
        return
    ev, due = events[0], [it for it in items if not it.event and it.when]
    both = _SUBMIT_AND_GO.match(main_name)
    if due:
        if _GO_LIST.search(' '.join([it.name for it in due] + [L[r.deadline.line]] if r.deadline and r.deadline.line >= 0 else [it.name for it in due])) :
            return
        ev.name = (f'{both[1]} {both[3]}' if both else _go_name(ev.name))[:80]
        ev.checked = ev.attend = ev.sure = True
        return
    if any(it.pick for it in items):           # 낼 것이 있는데 기한을 못 찾은 공문
        return
    items[:] = [it for it in items if it.event or not it.main]
    ev.name, ev.checked, ev.attend, ev.event, ev.main = _go_name(ev.name), True, True, False, True


def _go_name(name):
    name = re.sub(r'\s*[(（](?:\S+\s*)?(?:일\s*시|기\s*간|일\s*정|일\s*자)[)）]$', '', name)
    return name if re.search(r'참석|참가|참여|이수|출장|수강', name) else re.sub(r'\s*(?:운영|개최|실시)$', '', name) + ' 참석'


_MEET = re.compile(r'연수|설명회|협의회|회의|컨설팅|워크숍|워크샵|간담회|세미나|포럼|출장')


def _attached_events(r, main_name, attached, issued):
    """연수 · 회의의 날짜가 붙임 표에만 있으면 참고 일정으로: '2차 | 중·고 | (동부) 1. 13.(수) 14:00~16:00 …'. 다른 학교급의 줄은 뺀다. 넷이 넘으면 넣지 않는다."""
    if not _MEET.search(r.title):
        return []
    for p, got in attached.items():
        if isinstance(got, str) or p.lower().endswith('.pdf'):
            continue
        out, first = {}, ''
        for i, line in enumerate(got):
            if '\t' not in line:
                first = ''
                continue
            cells = [c.strip() for c in line.split('\t')]
            first = cells[0] or first
            c = next((c for c in cells if any(len(w.begin or w.iso) > 10 for w in I.read_dates(c, issued))), '')
            if not c or I._SUBMIT.search(line) or re.search(r'제출|신청|까지', line):
                continue
            if r.level and any(I._fits(x, r.level) is False for x in cells if x and x != c and x != first):
                continue
            head, end = re.sub(r'\s*[(（].*$', '', first), 0
            for w in I.read_dates(c, issued):
                at = re.search(r'[(（\[]([가-힣]{2,5})[)）\]]\s*$', c[end:w.first])
                end = w.end
                when = w.begin or w.iso
                if len(when) <= 10 or issued and when[:10] < issued.isoformat():
                    continue
                label = ' '.join(x for x in (head if len(head) <= 12 and head != c else '', at.group(1) if at else '') if x)
                why = f'{w.iso[11:]}에 끝나요' if w.begin and w.iso[:10] == when[:10] and len(w.iso) > 10 else ''
                out.setdefault(when, Item(f'{main_name} ({label})' if label else main_name, when, False, True, why,
                                          evidence(got, i, _date_marks(line, when, issued), os.path.basename(p) + ' · 표', p), False, event=True))
        if 0 < len(out) <= 4:
            return [out[k] for k in sorted(out)]
    return []


def _with_verb(t):
    return t if re.search(r'(?:제출|신청|회신|보고|응답|등록|입력)$', t) else f'{t} 제출'


def _own_name(L, i, title, main_name):
    """제목이 '강좌 및 대상자 알림'인데 '※ 11. 24.까지 업무메일로 제출'이 딸렸으면 윗항목으로 업무 이름을 짓는다 → (이름, 제출방법)."""
    if i < 0:
        return main_name, ''
    m = _BY.search(L[i])
    how = re.sub(r'\s+', ' ', m.group(1)) if m else ''
    if re.search(r'제출|신청|회신|보고|조사|설문|응답|등록|추천|모집|공모|참가', re.sub(r'^\s*[\[(【〔][^\])】〕]*[\])】〕]', '', title)):
        return main_name, how
    up = I.above(L, i)
    kind = I._mark_kind(L[i])
    if not up and kind and '\t' not in L[i]:      # '가. 참석자 명단 제출: [붙임2] 서식 활용' 아래의 '1) 학교→교육지원청: 1. 5.까지'
        k = next((k for k in range(i - 1, max(-1, i - 8), -1) if I._mark_kind(L[k]) not in ('', None, kind)), None)
        m = re.match(r'(.{3,30}?(?:제출|신청|회신))\s*[:：]', I._MARK.sub('', L[k], count=1).strip()) if k is not None else None
        if m and not re.search(r'기한|방법', m.group(1)):
            return f'{topic(main_name)} {m.group(1)}'[:80], how
    what = re.match(r'(.{2,24}?(?:제출|신청|회신))\s*(?:방법|기한|기간|서식|[·,]|\s|및)+$', up)
    if what:                                   # '가. 참석자 명단 제출 방법 및 기한' 아래의 '- 제출기한: 3. 9.'
        return f"{re.sub(r'\s*(?:참석|참가|참여)$', '', topic(main_name))} {what.group(1)}"[:80], how
    up = re.sub(r'(?:을|를)?\s*(?:확인|작성|기재|입력|제출)$', '', up).strip()
    return (_with_verb(up)[:80] if len(up) > 3 and not re.search(r'기한|방법|사항|업무$|안내$', up) else main_name), how


def _split_mats(t):
    t = re.split(r'\s*[◦○❍●•▪·](?=\s)\s*|(?:(?<=본)|(?<=서)|(?<=표)|(?<=안)|(?<=단)|(?<=황))\s+및\s+', ' ' + t)
    return [c for c in map(_clean_material, t) if len(c) > 1]


def _each(L, due, r):
    """기한이 여럿인데 저마다 낼 것이 적혀 있으면 → [{'name','dest','how','mats'}]. 하나라도 모르거나 이름이 겹치면 []."""
    out = []
    if not r.level or len({f.when for f in due}) < len(due):
        return []
    for f in due:
        i, a = f.line, {'name': '', 'dest': '', 'how': '', 'mats': []}
        if f.score < 3:
            return []
        if '\t' in L[i]:
            H = [c.strip() for c in L[_block(L, i)].split('\t')]
            R = [c.strip() for c in L[i].split('\t')] + [''] * len(H)
            if any(I._fits(R[c], r.level) is False for c, h in enumerate(H) if _WHO_COL.match(h) or re.search(r'대\s*상|기\s*관|구\s*분', h)):
                return []
            cell = next((R[c] for c, h in enumerate(H) if _MAT_COL.match(h)), '')
            a['mats'] = _split_mats(cell)
            a['how'] = next((R[c] for c, h in enumerate(H) if _HOW_COL.match(h)), '')
            m = re.search(r'→\s*([가-힣○ ]{2,20}?)\s*[)）]', L[i])
            a['dest'] = next((R[c] for c, h in enumerate(H) if I._DEST_COL.search(h) and '대상' not in h), '') or (m.group(1) if m else '')
            if a['mats']:
                a['name'] = _with_verb(a['mats'][0] + (' 등' if len(a['mats']) > 1 else ''))
        else:
            up = I.above(L, i)
            if re.search(I._DO, up):
                a['name'] = _with_verb(up)
                a['mats'] = _split_mats(re.sub(r'\s*(?:제출|회신|보고)$', '', up)) if re.search(r'(?:제출|회신|보고)$', up) else []
            for k in range(i + 1, min(i + 4, len(L))):
                m = re.search(r'제\s*출\s*방\s*법\s*[:：]\s*(.{2,60})$', L[k])
                if m and I._mark_kind(L[k]) == I._mark_kind(L[i]):
                    a['how'] = m.group(1).strip()
        a['how'] = re.sub(r'\s*제출$', '', a['how'])
        if re.search(r'링크|QR|온라인|구글|설문', a['how']) and '공문' not in a['how']:
            a['mats'] = []                     # 화면에서 바로 적어 내는 것
        if not a['name'] or len(a['name']) > 80:
            return []
        if a['dest'] and a['dest'] in r.dest:
            a['dest'] = ''
        out.append(a)
    return out if len({a['name'] for a in out}) == len(out) else []


def _tell_apart(items, rounds):
    """이름이 같은 줄은 「1차」 같은 말로, 없으면 날짜로 가른다. rounds: 줄마다 찾은 차수 또는 None."""
    same = {}
    for x, m in zip(items, rounds):
        same.setdefault(x.name, []).append((x, m))
    for xs in same.values():
        if len(xs) < 2:
            continue
        labels = [m.group(0).strip() if m else '' for _, m in xs]
        if not all(labels) or len(set(labels)) < len(labels):
            labels = [f'{int(x.when[5:7])}월 {int(x.when[8:10])}일' for x, _ in xs]
        for (x, _), t in zip(xs, labels):
            x.name = f'{x.name} ({t})'


def _next_monthly(day, issued):
    base = max(date.today(), issued or date.today())
    y, m = base.year, base.month
    for _ in range(2):
        d = date(y, m, min(day, calendar.monthrange(y, m)[1]))
        if d >= base:
            return d.isoformat()
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return d.isoformat()


def _round_text(L, i):
    return re.sub(r'\([^)]*\)', '', L[i].replace('\t', ' '))


def _who(L, i):
    """'초등학교: 5. 1.까지' → '초등학교' (대상마다 기한이 다를 때 이름에 붙임)."""
    m = re.search(r'(유치원|초등학교|초등|중학교|고등학교|특수학교|[가-힣]+교육지원청|[가-힣]{2,6}\s*학교)', L[i])
    return m.group(1) if m else ''


def _dest_words(line):
    for m in I._DEST.finditer(line):
        yield m.group(0)


def _hint(L, path):
    """기한은 없지만 「제출」이 적힌 줄."""
    i = next((i for i, l in enumerate(L) if I._WANTS.search(l)), None)
    return evidence(L, i, [I._WANTS.search(L[i]).group(0)], '공문 본문', path) if i is not None else None


# ── 회신 공문 초안 (AI 없이) ───────────────────────────────────
def _clean_material(t):
    t = re.sub(r'^\s*(?:\d{1,2}[.)]|[가-하][.)]|[(（][\d가-하][)）]|[①-⑳○❍●•·*▪□■◦※–\-])\s*', '', t)
    t = re.sub(r'\s*[\[(<（【][^\])>）】]*(?:붙\s*임|서식|별첨|양식)[^\])>）】]*[\])>）】]', '', t)
    return re.sub(r'\s*(?:각\s*)?\d+\s*부\s*\.?\s*$', '', re.sub(r'\s+', ' ', t)).strip(' .,')


def materials(body, attach_names=()):
    """본문의 「제출 자료」에 적힌 것들. 없으면 서식처럼 보이는 붙임 이름."""
    L = body.split('\n')
    mark = lambda l: re.sub(r'\d+', '1', re.sub(r'[가-하](?=[.)])', '가', (re.match(r'\s*([(（]?(?:\d{1,2}|[가-하])[.)）]|[①-⑳]|[○❍●•·*▪□■◦※–\-])', l) or [''])[0].strip()))
    out = []
    for i, l in enumerate(L):
        m = re.search(r'제\s*출\s*(?:할\s*)?(자\s*료|서\s*류|물|서\s*식|내\s*용)\s*(?:[:：\t]\s*(.*))?$', l)
        if not m or l.count('\t') > 1:
            continue
        if '\t' in l and i + 1 < len(L) and '\t' in L[i + 1] and re.search(r'기준일|기\s*한|비\s*고|방\s*법|제출처', m.group(2) or ''):
            continue                           # 표의 제목 줄 ('제출자료 | 조사 기준일')
        if (m.group(2) or '').strip():
            out = [m.group(2)] if '용' in m.group(1) else re.split(r',|\s\d\)\s*|(?<=부)\s*[.및]\s*', m.group(2))
        else:
            for k in L[i + 1:]:
                if not k.strip() or mark(k) == mark(l) or re.match(r'\s*붙\s*임', k) or not mark(k):
                    break
                if not re.match(r'\s*※', k):
                    out.append(k)
        break
    out = [c for c in map(_clean_material, out) if 1 < len(c) <= 70 and not re.match(r'붙\s*임|별첨|서식\s*\d*$|공문|파일$', c) and not re.search('참조|참고|(?:다|요|제출|작성|입력)$', c)]
    if not out:
        out = [c for c in (re.sub(r'\s*[(（<]?(?:서식|양식|작성\s*서식)\s*\d*[)）>]?\s*$', '', _clean_material(n)).strip() for n in attach_names
                           if re.search(r'서식|양식|신청서|보고서|제출', n) and not _NOT_FORM.search(n)) if c]
    return list(dict.fromkeys(out))[:9]


_REF = re.compile(r'붙\s*임\s*_?(\d{1,2})(?:\s*([~∼～])\s*(\d{1,2})|((?:\s*[,·및]\s*(?:붙\s*임\s*)?\d{1,2}(?!\s*부))+))?\s*[\])）】>]*(?=(?P<then>.{0,14}))')


def refs(text):
    """'[붙임 1, 2]' → [1, 2]. '붙임3을 참고하여'처럼 읽기만 하는 것은 뺀다."""
    out = []
    for m in _REF.finditer(text):
        if re.match(r'.{0,8}참\s*[조고]|.{0,10}(?:매뉴얼|요령|예시)', m['then'].split('붙')[0]):
            continue
        out += range(int(m[1]), int(m[3]) + 1) if m[3] and int(m[3]) - int(m[1]) < 20 else [int(m[1])] + [int(x) for x in re.findall(r'\d+', m[4] or '')]
    return list(dict.fromkeys(out))


_SAYS_WHAT = re.compile(r'제\s*출\s*(?:할\s*)?(?:자\s*료|서\s*류|물|서\s*식|대\s*상|내\s*용)\s*[:：\t](.+)$')


def _named_files(L, r, files):
    """본문이 「붙임 n」으로 콕 집어 낸 파일들: 표의 우리 줄 → '제출대상: [붙임 1, 2]'. 못 찾으면 []."""
    at = r.deadline.line if r.deadline else -1
    row = L[at] if 0 <= at < len(L) and '\t' in L[at] else ''
    k = at + 1
    while row and k < len(L) and '\t' in L[k] and refs(L[k]) and not I.read_dates(L[k]):       # 기한 칸이 합쳐진 아래 줄도 함께 낸다
        row, k = row + '\t' + L[k], k + 1
    told = [row] + [m.group(1) for l in L if l.count('\t') < 2 for m in [_SAYS_WHAT.search(l)] if m]
    for t in told:
        nos = refs(t)
        got = [(n, f) for n in nos for f in [_file_of(n, r.attach_names, files)] if f and not _NOT_FORM.search(_stem(f))]
        if nos and len(got) == len(nos):
            name = lambda n, f: _form_name(r.attach_names[n - 1]) if n <= len(r.attach_names) else _stem(f)
            return [Submit(re.sub(r'(?<=..)\s*(?:서식|양식)$', '', name(n, f)), f) for n, f in got]
    return []


_FILL = re.compile(r'붙\s*임\s*\d*\s*[\])）】>]?\s*(?:의\s*)?(?:서\s*식|양\s*식)|(?:서\s*식|양\s*식)\s*[(（\[]?\s*붙\s*임|붙\s*임\S*\s*[^.\n]{0,12}?작성(?:하여|하시어|후)')
_TOGETHER = re.compile(r'(?:^|[-·○◦※)]|\s)\s*([가-힣A-Za-z· ]{2,24}?(?:사진|파일|영상|동의서|증빙\s*자료|사본|원본))\s*(?:[(（][^)）]{0,16}[)）])?\s*(?:을|를)\s*([^.\n]{2,20}?)(?:과|와)\s*함께\s*(?:제출|송부|회신)')


_LEAD_YEAR = re.compile(r'^\s*20\d\d\s*(?:학년도|년도|년(?!\s*\d+\s*월\s*\d+\s*일)|\.(?!\s*\d))\s*')


def without_year(name) -> str:
    """업무 이름 맨 앞의 「2027학년도」 · 「2027년」 · 「2027.」을 뺀다. 날짜(2027. 3. 1.자)와 기간은 그대로."""
    return _LEAD_YEAR.sub('', name) or name


# ── 제출할 파일 찾기 ───────────────────────────────────────────
_FORM = re.compile(r'서식|양식|신청서|보고서|정산서|계획서|추천서|확인서|동의서|서약서|명단|명렬|조사표|점검표|현황표|작성용|제출용')
_NOT_FORM = re.compile(r'요령|예시|방법|[매메]뉴얼|안내서|길라잡이|가이드')
_FORM_HEAD = re.compile(r'^\s*[\[(<（【〈≪「]?\s*((?:제출\s*)?(?:서\s*식|양\s*식|별\s*지|붙\s*임)\s*(?:제\s*)?\d{0,2}(?:\s*-\s*\d+)?(?:\s*호)?)\s*[\])>）】〉≫」]?\s*[.:：]?\s*(.{0,60})$')


def _flat(t):
    return re.sub(r'[^가-힣A-Za-z0-9]', '', t).lower()


_NO = re.compile(r'붙\s*임\s*_?(\d{1,2})(?!\d)[.)_]?|(?<![\d.])(?<!\. )([1-9]|1\d)[.)](?!\d)')


def _no_and_name(path):
    """'○○고등학교-7554_체육과_붙임2. 신청서.hwp' → (2, '신청서'). 번호가 없으면 0."""
    t = os.path.splitext(os.path.basename(path))[0]
    t = re.sub(r'^\s*[^-/]{1,39}-\s*[A-Za-z]?\d{1,7}(?!\d)', '', t) if re.match(r'\s*[^-/\d]{2,39}-', t) else t
    m = _NO.search(t)
    rest = (t[m.end():] if m else t).strip(' _()')
    return int(m.group(1) or m.group(2)) if m else 0, rest if len(_flat(rest)) > 1 else t.strip(' _') or t


def _stem(path):
    return _no_and_name(path)[1]


def file_label(path):
    """'○○고등학교-7_첨부_…_붙임2. 일정.pdf' → '붙임2. 일정.pdf'."""
    n, name = _no_and_name(path)
    name = re.sub(r'^첨부_(?:[^_]*(?:청|원|부|센터)_)?(?:[^_]*(?:과|팀|센터|담당관)_)?(?=.)', '', name)
    return (f'붙임{n}. ' if n else '') + name + os.path.splitext(path)[1]


def _alike(a, b):
    a, b = _flat(a), _flat(b)
    if not a or not b:
        return 0
    return 1 if a in b or b in a and len(b) > 5 else difflib.SequenceMatcher(None, a, b).ratio()


def _tail(name):
    """'2027학년도 동아리 운영 신청서' → '신청서' (무엇을 내는 파일인지)."""
    words = re.sub(r'\s*[(（\[].*$', '', name).split()
    return _flat(words[-1])[-3:] if words else ''


def _cover(name, path):
    """본문에 적힌 붙임 이름의 낱말 가운데 파일 이름에도 있는 비율."""
    words = [w for w in (_flat(x) for x in re.split(r'[\s()（）「」]+', name)) if len(w) > 1]
    stem = _flat(_stem(path))
    return sum(w in stem for w in words) / len(words) if words else 0


def _file_of(n, names, files):
    """본문 「붙임 n.」이 어느 파일인지."""
    by_no = [f for f in files if _no_and_name(f)[0] == n]
    if len(by_no) == 1:
        return by_no[0]
    if 0 < n <= len(names):
        best = max(files, key=lambda f: _alike(names[n - 1], _stem(f)), default='')
        if best and _alike(names[n - 1], _stem(best)) > .7:
            return best
        if len(names) == len(files) == 1:
            return files[0]
        got = [_cover(names[n - 1], f) for f in files]           # 이름이 조금 달라도 낱말이 가장 많이 겹치는 파일
        top = max(got, default=0)
        if top >= .6 and got.count(top) == 1:
            f = files[got.index(top)]
            if all(_cover(x, f) < top for i, x in enumerate(names) if i != n - 1):
                return f
    return ''


def find_forms(attached, names):
    """받은 붙임 가운데 써서 낼 서식: 파일 전체가 서식인 것 + 계획서 등의 뒤에 붙은 「서식 1」."""
    files, out = list(attached), []
    title = {}
    for i, n in enumerate(names, 1):
        f = _file_of(i, names, files)
        if f:
            title.setdefault(f, n)
    for f, got in attached.items():
        name = title.get(f, '') or _stem(f)
        both = name + ' ' + _stem(f)
        if _FORM.search(both) and not _NOT_FORM.search(both) and not re.search(r'계획(?!서)\s*$', name):
            out.append(Submit(_form_name(name), f))
            continue
        if isinstance(got, str):
            continue
        inside = {}                            # {'서식 1': Submit} — 차례에도 적혀 있으면 뒤에 나온 것이 진짜 서식
        for i, line in enumerate(got):
            m = _FORM_HEAD.match(line.replace('\t', ' ').strip())
            if not m or not re.search(r'\d', m.group(1)) and not re.match(r'\s*[\[(<（【〈≪「]', line):
                continue
            what = m.group(2).strip()
            if not what:                       # 제목이 다음 줄에 있음
                what = next((k.replace('\t', ' ').strip() for k in got[i + 1:i + 4] if k.strip()), '')
            what = _form_name(re.sub(r'\s*[.·…]{3,}\s*\d*$', '', what))     # 차례의 '······ 12'
            where = re.sub(r'\s+', ' ', m.group(1)).strip()
            if 2 < len(what) <= 50 and _FORM.search(what) and not _NOT_FORM.search(what) \
                    and not re.search(r'(?:다|요|음|함)\.?$|참[조고]|제출', what):
                inside[_flat(where)] = Submit(what, f, where)
        out += inside.values()
    return out[:20]


def _form_name(t):
    return re.sub(r'\s*[(（\[<]\s*(?:작성\s*)?(?:서식|양식)\s*\d*\s*[)）\]>]', '', _clean_material(t)).strip() or t


def _match_form(name, body, names, forms, files):
    """「제출 자료」의 이름 하나 → 받은 서식. 못 찾으면 path가 빈 Submit (직접 준비할 것)."""
    m = re.search(r'\s+'.join(map(re.escape, name.split())) + r'\s*[\[(<（【]\s*붙\s*임\s*(\d{1,2})', body)
    if m:
        f = _file_of(int(m.group(1)), names, files)
        if f:
            hit = next((x for x in forms if x.path == f and (not x.where or _alike(name, x.name) > .7)), None)
            return Submit(name, f, hit.where if hit else '')
    bare = _flat(re.sub(r'\s*(?:작성\s*)?(?:서식|양식)$', '', name))
    if len(bare) > 5 and bare != _flat(name):       # '… 기초자료 서식' = 「붙임 … 기초자료」
        hit = [f for i, n in enumerate(names, 1) if _flat(n) == bare for f in [_file_of(i, names, files)] if f]
        if len(hit) == 1:
            return Submit(re.sub(r'\s*(?:작성\s*)?(?:서식|양식)$', '', name), hit[0])
    same = [x for x in forms if _tail(name) and _tail(name) in _flat(x.name)]
    best = max(same, key=lambda x: _alike(name, x.name), default=None)
    if best and _alike(name, best.name) > .6:
        return Submit(name, best.path, best.where)
    return Submit(name)


_STAGE = re.compile('결과|정산|중간|최종|변경|만족도')


def submits_for(item, plan):
    """이 업무로 낼 파일들 [Submit]. 첫 제출은 본문의 「제출 자료」, 나중 것은 이름이 맞는 서식."""
    if item.event or item.attend or not (item.when or item.pick):
        return []
    if item.submits is not None:
        return list(item.submits)
    stage = set(_STAGE.findall(item.name))
    if _is_first(item):
        if plan.main_submits:
            return list(plan.main_submits)
        other = {w for i in plan.items if i is not item and not i.event and not _is_first(i) for w in _STAGE.findall(i.name)} - stage
        return [f for f in plan.forms if not other & set(_STAGE.findall(f.name))]
    return [f for f in plan.forms if stage & set(_STAGE.findall(f.name))]


def _is_first(item):
    return bool(item.main or item.pick or _TIMES.search(item.name))


def _josa(w):
    k = ord(w[-1]) - 0xAC00 if w else -1
    return ('을' if k % 28 else '를') if 0 <= k < 11172 else '을(를)'


def make_draft(name, doc_no='', mats=()) -> dict:
    """업무 하나의 회신 공문 {'title','ref','body','type'}."""
    title = re.sub(r'\s*\(붙임에 적힌 날짜\)$', '', name).strip()
    core = re.sub(r'\s*[(（][^)）]*[)）]\s*$', '', title)
    m = re.search(r'\s*(신청|보고|회신|제출)$', core)
    verb = m.group(1) if m else '제출'
    what = core[:m.start()].strip() if m else core
    if not m:
        title = f'{core} 제출' + title[len(core):]
    what = re.sub(r'\s*(?:신청서|보고서)?$', lambda x: x.group(0), what) or core
    mats = list(mats) or [what if verb != '신청' else f'{what} 신청서']
    rows = [f'붙임  {mats[0]} 1부.'] if len(mats) == 1 else [f'붙임  1. {mats[0]} 1부.'] + [f'      {i}. {x} 1부.' for i, x in enumerate(mats[1:], 2)]
    body = f'1. 관련: {doc_no}\n2. {what}{_josa(what)} 붙임과 같이 {verb}합니다.\n\n' + '\n'.join(rows) + '  끝.'
    return {'title': title, 'ref': doc_no, 'body': body, 'type': 'submit'}


def draft_for(item, plan, doc_no) -> str:
    """업무에 함께 저장할 초안 (JSON). 「제출 자료」는 이 공문이 처음 내라는 것에만 붙인다."""
    if not item.doc:
        return ''
    mats = [x.name for x in item.submits] if item.submits else plan.materials if _is_first(item) else ()
    return json.dumps(make_draft(item.name, doc_no, mats or [x.name for x in submits_for(item, plan)]), ensure_ascii=False)
