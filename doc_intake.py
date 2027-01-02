"""doc_intake.py — 받은 공문(.odt)에서 필요한 것만 읽어 업무로 정리한다 (UI · DB · 인터넷 없음).

  읽는 것  : 제목, 본문(「끝.」까지), 시행 번호(회신할 때 쓰는 관련번호), 맨 위 기관 이름
  버리는 것: 수신자, 발신명의, 결재 · 협조자 이름, 접수 번호(적혀 있는지만 봄), 주소, 전화, 전자우편, 문서 속성(작성자 등)
            → read_official()이 끝나는 순간 사라진다. 돌려주는 값 · 오류 글 · 기록 어디에도 넣지 않는다.
  붙임의 글은 attach_read.py가 읽고 intake_items.py가 「낼 것」 줄만 남긴 뒤 버린다.

    doc = read_official('공문.odt')            # Official(title, body, doc_no, org)
    r = analyze(doc, ['붙임1. 서식.hwpx'])      # Result(deadline, tasks, dest, ...)
"""
import difflib
import os
import re
import zipfile
from dataclasses import dataclass, field, replace
from datetime import date

MAX_XML = 20 * 1024 * 1024                     # 풀었을 때 이보다 크면 공문이 아니다 (압축 폭탄 막기)


class IntakeError(Exception):
    """공문을 읽을 수 없는 까닭 (그대로 화면에 보여 줄 글. 문서 내용은 넣지 않는다)."""


class NotOfficial(IntakeError):
    """열리기는 하지만 공문 모양(「제목」 줄)이 아니다 → 붙임으로 본다."""


# ── 1. 읽고 자르기 ─────────────────────────────────────────────
@dataclass(frozen=True)
class Official:
    title: str
    body: str
    doc_no: str = ''                           # '학교교육과-1234(2026. 12. 29.)'
    org: str = ''                              # 맨 위 기관 이름
    issued: date = None                        # 시행일
    end_found: bool = True                     # 본문 끝(「끝.」 또는 시행 줄)을 찾았는지
    no_quote: str = ''                         # 관련번호의 근거: 시행 줄에서 번호 · 날짜까지만 (접수번호 앞에서 끊음)
    draft: bool = False                        # 시행일이 비어 있음 = 받은 공문이 아니라 우리 학교 기안
    received: bool = False                     # 접수번호가 적혀 있는지 (받은 공문). 번호 자체는 버린다


_SKIP = {'annotation', 'annotation-end', 'tracked-changes', 'note', 'sequence-decls', 'forms', 'title', 'desc'}


def _local(el):
    return el.tag.rsplit('}', 1)[-1] if isinstance(el.tag, str) else ''


def _attr(el, name):
    for k, v in el.attrib.items():
        if k.rsplit('}', 1)[-1] == name:
            return v
    return None


def _para_text(el, boxes):
    """문단 한 개의 글자. 문단에 매달린 글상자는 boxes에 모아 따로 줄로 만든다."""
    out = [el.text or '']
    for ch in el:
        n = _local(ch)
        if n == 's':
            try:
                out.append(' ' * min(int(_attr(ch, 'c') or 1), 100))
            except ValueError:
                out.append(' ')
        elif n == 'tab':
            out.append(' ')
        elif n == 'line-break':
            out.append('\n')
        elif n in ('frame', 'custom-shape', 'text-box'):
            boxes.append(ch)
        elif n not in _SKIP:
            out.append(_para_text(ch, boxes))
        out.append(ch.tail or '')
    return ''.join(out)


def _lines(el, out):
    """문서를 위에서 아래로 훑어 줄 목록으로. 표는 한 줄(행)의 칸들을 탭으로 이어 붙인다."""
    for ch in el:
        n = _local(ch)
        if n in _SKIP:
            continue
        if n in ('p', 'h'):
            boxes = []
            text = _para_text(ch, boxes).replace('\xa0', ' ').replace('\u3000', '  ')
            text = re.sub(r'[\ue000-\uf8ff\U000f0000-\U0010ffff]', '·', text)       # 한컴 전용 글머리표
            out.extend(re.sub(r'[\u200b\ufeff\r]', '', l).rstrip() for l in text.split('\n'))
            for b in boxes:
                _lines(b, out)
        elif n == 'table-row':
            cells = []
            for c in ch:                       # 빈 칸 · 합쳐진 칸도 자리를 지켜야 이름 칸과 줄이 맞는다
                if _local(c) in ('table-cell', 'covered-table-cell'):
                    part = []
                    if _local(c) == 'table-cell':
                        _lines(c, part)
                    try:
                        n_rep = min(int(_attr(c, 'number-columns-repeated') or 1), 50)
                    except ValueError:
                        n_rep = 1
                    cells += [[l for l in part if l.strip()]] * n_rep
            rows = [' '.join(re.sub(r'\s+', ' ', l).strip() for l in c) for c in cells]
            if sum(map(bool, rows)) > 1 and max(map(len, rows)) <= 200:
                out.append('\t'.join(rows).rstrip('\t'))
            else:                              # 본문 전체가 표 한 칸에 들어 있는 서식 등
                for c in cells:
                    out.extend(c)
        else:
            _lines(ch, out)


def _xml(z, name):
    import xml.etree.ElementTree as ET
    try:
        info = z.getinfo(name)
    except KeyError:
        return None
    if info.file_size > MAX_XML:
        raise IntakeError('파일이 너무 커서 열지 않았어요.')
    with z.open(info) as f:
        data = f.read(MAX_XML + 1)
    if len(data) > MAX_XML:
        raise IntakeError('파일이 너무 커서 열지 않았어요.')
    if b'<!DOCTYPE' in data[:4096] or b'<!ENTITY' in data:
        raise IntakeError('보통 공문과 다른 파일이라 열지 않았어요.')     # 바깥 자료를 끌어오는 XML 막기
    return ET.fromstring(data)


def _odt_lines(path):
    """(본문 줄들, 머리글 · 바닥글 줄들)."""
    import xml.etree.ElementTree as ET
    try:
        with zipfile.ZipFile(path) as z:
            names = set(z.namelist())
            if 'content.xml' not in names:
                raise NotOfficial('공문 본문 파일(.odt)이 아니에요.')
            if 'META-INF/manifest.xml' in names and z.getinfo('META-INF/manifest.xml').file_size < MAX_XML \
                    and b'encryption-data' in z.read('META-INF/manifest.xml'):
                raise IntakeError('암호가 걸린 파일이라 읽을 수 없어요.')
            content, styles = _xml(z, 'content.xml'), _xml(z, 'styles.xml')
    except zipfile.BadZipFile:
        raise IntakeError('파일이 깨졌거나 보안 프로그램이 잠가 둔 파일이에요.') from None
    except (ET.ParseError, RuntimeError, NotImplementedError, ValueError):
        raise IntakeError('파일 내용을 읽을 수 없어요.') from None
    except OSError:
        raise IntakeError('파일을 열 수 없어요. 다른 프로그램에서 열려 있으면 닫고 다시 놓아 주세요.') from None
    main, extra = [], []
    try:
        for el in content.iter():
            if _local(el) == 'body':
                _lines(el, main)
                break
        if styles is not None:
            for el in styles.iter():
                if _local(el) in ('header', 'footer', 'header-first', 'footer-first'):
                    _lines(el, extra)
    except RecursionError:
        raise IntakeError('파일 내용을 읽을 수 없어요.') from None
    return main, extra


_TITLE = re.compile(r'^\s*제\s*목(?:\s*[:：]\s*|\s+|$)(.*)$')
_END = re.compile(r'(?:^|[\s.)\]」])끝\s*\.?\s*$')
_YMD = r'(20\d\d)\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})\s*[.일]?'
_ISSUE = re.compile(r'시\s*행(?:\s*일\s*자)?\s*[:：]?\s*(?P<name>[^\n\-–—\d][^\n\-–—]{0,48}?)\s*[-–—]\s*(?P<num>\d{1,8})'
                    r'\s*(?:[(（]?\s*' + _YMD + r'\s*[)）]?)?')
_FOOT = re.compile(r'^\s*(?:수신자(?:\s|$)|협\s*조\s*자|접\s*수\s+\S|우\s*[(（]?\s*\d{5}|전\s*화\s*[(（:]?\s*\d|'
                   r'(?:주무관|장학사|교사|부장|교감|교장|과장|국장)\s+\S)')
_ITEM_MARK = re.compile(r'^\s*(?:\d{1,2}[.)]|[가-하][.)]|[(（](?:\d{1,2}|[가-하])[)）]|[①-⑳㉮-㉻]|[-–※○●•·*▪□■◦](?![○\-–*])|붙\s*임|별\s*첨)')
_ORG_LINE = re.compile(r'(?:청|원|부|처|교|회|센터|도|시|군|구|단|공사|대학|본부|관|소|은행|협의체)$')


def cut_official(lines, extra=()) -> Official:
    """줄 목록에서 허락된 네 가지만 골라 Official로. 나머지 줄은 여기서 버려진다."""
    lines = [l for l in lines]
    ti = title = None
    for i, l in enumerate(lines):
        m = _TITLE.match(l.replace('\t', ' '))
        if m:
            ti, title = i, m.group(1).strip()
            if not title:                      # 「제목」 칸과 내용 칸이 다른 줄
                j = next((k for k in range(i + 1, min(i + 4, len(lines))) if lines[k].strip()), None)
                if j is None:
                    continue
                ti, title = j, lines[j].strip()
            break
    if ti is None or not title:
        raise NotOfficial('공문의 「제목」 줄을 찾지 못했어요.')

    rest = lines[ti + 1:]
    end = next((i for i, l in enumerate(rest) if _END.search(l.rstrip('\t '))), None)
    issue = next((i for i, l in enumerate(rest) if _ISSUE.match(l.strip().replace('\t', ' '))), None)
    found = True
    if end is not None and (issue is None or end < issue):
        body, tail = rest[:end + 1], rest[end + 1:]
    else:
        # 「끝.」이 없는 공문: 시행 줄 · 결재 줄 앞에서 자르고, 그 앞의 발신명의도 남지 않게 본문다운 마지막 줄까지만
        stop = min([i for i in (issue, next((i for i, l in enumerate(rest) if _FOOT.match(l)), None))
                    if i is not None], default=len(rest))
        last = max((i for i in range(stop) if _ITEM_MARK.match(rest[i]) or '\t' in rest[i]
                    or re.search(r'(?:다|요|함|음|시오|바람)\.?\s*$', rest[i])), default=-1)
        body, tail, found = rest[:last + 1], rest[last + 1:], False

    doc_no, issued, quote = '', None, ''
    for part in ('\n'.join(tail), '\n'.join(extra)):
        m = _ISSUE.search(part.replace('\t', ' ')) or _ISSUE.search(re.sub(r'\s+', ' ', part))
        if m:
            name = re.sub(r'\s+', ' ', m.group('name')).strip(' :：')
            doc_no = f"{name}-{m.group('num')}"
            quote = re.sub(r'\s+', ' ', m.group(0)).strip()
            if m.group(3):
                try:
                    issued = date(int(m.group(3)), int(m.group(4)), int(m.group(5)))
                    doc_no += f'({issued.year}. {issued.month}. {issued.day}.)'
                except ValueError:
                    pass
            break

    org = ''
    for l in list(lines[:ti]) + list(extra):
        t = re.sub(r'\s+', ' ', l.replace('\t', ' ')).strip()
        if re.match(r'^(?:수\s*신|[(（]?\s*경\s*유|참\s*조)', t):
            continue
        t = t.replace(' ', '') if re.fullmatch(r'(?:\S ){3,}\S', t) else t      # '○ ○ 교 육 청'처럼 벌려 쓴 이름
        if 2 < len(t) <= 30 and _ORG_LINE.search(t) and not re.search(r'[.,!?"“”\d]', t):
            org = t
            break
    while body and not body[0].strip():
        body = body[1:]
    return Official(title=re.sub(r'\s+', ' ', title), body='\n'.join(body).rstrip(), doc_no=doc_no, org=org,
                    issued=issued, end_found=found, no_quote=quote,
                    draft=issued is None and any(re.match(r'\s*시\s*행\s.*-', l) for l in tail))


def _received(lines):
    """접수번호가 적혀 있는지 (받은 공문). 파일 이름의 번호와는 견주지 않는다."""
    return bool(re.search(r'접\s*수\s+[^\n\d(]{2,40}?\s*-\s*[A-Za-z]?\d', '\n'.join(lines).replace('\t', ' ')))


def read_official(path) -> Official:
    lines, extra = _odt_lines(path)
    return replace(cut_official(lines, extra), received=_received(list(lines) + list(extra)))


# ── 2. 날짜 읽기 ───────────────────────────────────────────────
_W = '월화수목금토일'
_DATE = re.compile(
    r"(?<![\d.\-/:])(?:(?P<y>20\d\d|['’‘]\d\d)\s*(?:[.년]|[\-/](?=\s*\d{1,2}\s*[\-/]))\s*)?"
    r"(?P<m>1[0-2]|0?[1-9])\s*(?P<sep>[.월/\-])\s*(?P<d>3[01]|[12]\d|0?[1-9])(?!\d)\s*(?P<tail>[.일](?!\d))?"
    r"\s*(?:[(（\[]\s*(?P<w>[월화수목금토일])(?:요일)?\s*[)）\]]?)?"
    r"|(?<![\d\-])(?P<y8>20\d\d)(?P<m8>0[1-9]|1[0-2])(?P<d8>0[1-9]|[12]\d|3[01])(?![\d\-])\s*(?:[(（\[]\s*(?P<w8>[월화수목금토일])(?:요일)?\s*[)）\]])?")     # '20270108까지'
_TIME = re.compile(r"^\s*,?\s*(?:(?P<ap>오전|오후|낮|밤|[AaPp]\.?\s?[Mm]\.?)\s*)?(?:(?P<H>2[0-4]|[01]?\d)\s*(?::\s*(?P<M>[0-5]\d)|시(?!간)(?:\s*(?P<M2>[0-5]?\d)\s*분)?)"
                   r"|(?P<noon>정오)|(?P<mid>자정))")
_TO_DAY = re.compile(r'^\s*[~∼〜～–]\s*(?P<d>3[01]|[12]\d|[1-9])\s*(?:일|\.(?!\s*\d))\s*(?:[(（]\s*(?P<w>[월화수목금토일])(?:요일)?\s*[)）])?')   # '12. 7.(월) ~ 16.(수)'
_TILDE = re.compile(r'^\s*(?:[~∼〜～–—\-]|부터)\s*')


@dataclass
class When:
    day: date
    time: str
    start: int
    end: int
    year_given: bool
    bad_weekday: str = ''                      # 공문에 적힌 요일이 달력과 다르면 그 요일
    open_end: bool = False                     # '1. 14.(수)~' 처럼 끝나는 날짜가 없음
    first: int = 0                             # 기간이면 시작 날짜가 시작하는 자리
    begin: str = ''                            # 기간이면 시작하는 날짜 · 시각 (행사는 이때로 넣는다)

    @property
    def iso(self):
        return self.day.isoformat() + (f' {self.time}' if self.time else '')


def _clock(m, before=''):
    """before: '오전 10시 ~ 11시'처럼 앞 시각에만 오전 · 오후가 있을 때 그 말."""
    if m.group('noon'):
        return '12:00'
    if m.group('mid'):
        return '23:59'
    h, mi = int(m.group('H')), int(m.group('M') or m.group('M2') or 0)
    ap = (m.group('ap') or before).upper()
    if ap[:1] in ('오', 'A', 'P') and ap != '오후':
        ap = '오전' if ap[0] in '오A' else '오후'
    if ap in ('오후', '밤') and h < 12:
        h += 12
    elif ap == '오전' and h == 12:
        h = 0
    elif ap in ('', '낮') and 1 <= h <= 6 and m.group('H')[0] != '0':
        h += 12                                # '5시까지'는 새벽이 아니라 오후 5시
    return '23:59' if h >= 24 else f'{h:02d}:{mi:02d}'


def _pick_year(y, given, mo, d, w, base):
    """연도가 안 적힌 날짜: 요일이 맞는 해 → 시행일보다 두 달 넘게 앞서지 않는 해 (12월 공문의 '1. 8.'은 이듬해)."""
    def make(yy):
        try:
            return date(yy, mo, d)
        except ValueError:
            return None
    if given:
        return make(y)
    cands = [c for c in (make(y), make(y + 1)) if c]
    if not cands:
        return None
    ok = [c for c in cands if not base or (c - base).days >= -60] or cands
    if base and not w and len(cands) > 1 and ok[0] == cands[1] and (base - cands[0]).days < (cands[1] - base).days:
        ok = cands                             # 이듬해보다 올해가 더 가까우면 올해 (12월 공문의 '7. 1. ~ 11. 30.'은 지난 기간)
    if w:
        same = [c for c in ok if _W[c.weekday()] == w]
        if same:
            return same[0]
    return ok[0]


def read_dates(line, base=None, year=None):
    """한 줄의 날짜들. 「시작 ~ 끝」은 끝 날짜 하나로 합친다."""
    y = year or (base.year if base else date.today().year)
    raw, prev = [], None
    for m in _DATE.finditer(line):
        solid = bool(m.group('y8'))            # 점 없이 붙여 쓴 여덟 자리
        given = solid or bool(m.group('y'))
        after = line[m.end():]
        if not given:                          # '3.5', '2-3' 같은 숫자를 날짜로 읽지 않게
            strong = m.group('w') or (m.group('sep') == '월' and m.group('tail') == '일') \
                or (m.group('sep') == '.' and m.group('tail') == '.')
            if not strong and not re.match(r'\s*(?:까지|[~∼～]\s*\d)', after) \
                    and not (raw and _TILDE.fullmatch(line[raw[-1].end:m.start()])):
                continue
        elif solid:
            y = int(m.group('y8'))
        elif m.group('y')[0] in "'’‘":
            y = 2000 + int(m.group('y')[1:])
        else:
            y = int(m.group('y'))
        mo, d, w = (int(m.group('m8')), int(m.group('d8')), m.group('w8')) if solid else (int(m.group('m')), int(m.group('d')), m.group('w'))
        day = _pick_year(y, given, mo, d, w, None if given else (prev or base))
        if day is None:
            continue
        if not given and prev and day < prev and raw and _TILDE.fullmatch(line[raw[-1].end:m.start()]):
            try:
                day = day.replace(year=prev.year + (0 if (mo, d) >= (prev.month, prev.day) else 1))
            except ValueError:
                pass
        end, t, day0, t0 = m.end(), '', day, ''
        short = _TO_DAY.match(line[end:])
        if short and int(short.group('d')) > day.day:
            try:
                day, end, w = day.replace(day=int(short.group('d'))), end + short.end(), short.group('w') or ''
            except ValueError:
                pass
        given = given or any(x.year_given for x in raw)
        tm = _TIME.match(line[end:])
        if tm:
            t, end = _clock(tm), end + tm.end()
            t0 = t
            t2 = re.match(r'\s*[~∼〜～–—\-]\s*', line[end:])        # '10:00 ~ 17:00' → 끝 시각
            tm2 = _TIME.match(line[end + t2.end():]) if t2 else None
            if tm2:
                same = tm.group('ap') if tm.group('H') and tm2.group('H') and int(tm2.group('H')) > int(tm.group('H')) else ''
                t, end = _clock(tm2, same or ''), end + t2.end() + tm2.end()
        raw.append(When(day, t, m.start(), end, given, w if w and _W[day.weekday()] != w else '', first=m.start(),
                        begin=day0.isoformat() + (f' {t0}' if t0 and day0 == day else '')))
        y, prev = day.year, day
    out, i = [], 0
    while i < len(raw):
        cur = raw[i]
        if i + 1 < len(raw) and _TILDE.fullmatch(line[cur.end:raw[i + 1].start]):
            nxt = raw[i + 1]
            nxt.first, nxt.begin = cur.first, cur.begin
            nxt.bad_weekday = nxt.bad_weekday or cur.bad_weekday
            out.append(nxt)
            i += 2
            continue
        cur.open_end = bool(re.match(r'\s*(?:[~∼〜～]|부터)', line[cur.end:]))
        out.append(cur)
        i += 1
    return out


# ── 3. 기한 · 할 일 찾기 ───────────────────────────────────────
_DO = r'(?:제출|회신|보고|신청|접수|입력|등록|응답|참여|추천|납부|공모|응모|조사|작성|반납|송부|통보|정산|예약)'
_SUBMIT = re.compile(r'(?:제\s*출|회\s*신|보\s*고|송\s*부)[^:：\t]{0,6}?(?:기\s*한|기\s*간|마\s*감|일\s*시|일\s*자)|(?:제출|회신)\s?일\s*[:：\t]|(?:^|[\s.)])마\s*감\s*(?:일|기한)?\s*[:：\t]'
                     r'|(?:^|[\s.)·-])기\s*한\s*[:：\t]')
_PERIOD = re.compile(r'(?:설문|' + _DO[3:] + r'[^:：\t]{0,6}?(?:기\s*한|기\s*간|마\s*감|일\s*정|일\s*시|일\s*자)')
_DO_LABEL = re.compile(_DO + r'[^:：\t]{0,8}[:：\t]')
_EVENT = re.compile(r'(?:^|[\s.)\t(])(?:일\s*시|일\s*자|개최|행사|교육\s*(?:일|기간|일정)|연수\s*(?:일|기간)|운영\s*기간|시험|회의|발표|심사|면접|설명회|시행일|적용|사업\s*기간|점검\s*기간|기준일)')
_DOCREF = re.compile(r'[가-힣A-Za-z○)]\s*[-–—]\s*\d{1,8}\s*[(（][^)）]{4,24}[)）]?')       # 관련 공문 번호의 날짜는 기한이 아니다
_LAW = re.compile(r'[「『][^」』]*[」』](?:\s*[(（][^)）]*[)）])?')


@dataclass
class Found:
    when: str                                  # 'YYYY-MM-DD' 또는 'YYYY-MM-DD HH:MM'
    label: str                                 # '제출기한', '담당자 지정 및 입력 권한 신청'
    quote: str                                 # 근거가 된 본문 줄
    line: int
    score: int
    event: bool = False                        # 행사 날짜 같은 것
    warn: str = ''
    until: str = ''                            # 행사가 끝나는 때 (when은 시작)
    group: str = ''                            # 표에서 지역 · 조마다 날짜가 다를 때 그 이름 ('동부권')
    place: str = ''
    cell: str = ''                             # 표의 그 칸에 적힌 글자
    step: str = ''                             # 내는 것은 아니지만 그날까지 학교가 마칠 일 ('후속 점검 받기')


def _blank(m):
    return ' ' * len(m.group(0))


def _label(pre):
    s = re.sub(r'^[\s\W]*(?:\d{1,2}[.)]|[가-하][.)]|[(（][\d가-하][)）])?\s*', '', pre.replace('\t', ' '))
    s = re.sub(r'^\s*(?:까지|까지는)?\s*[,·;/및]?\s*', '', re.split(r'[:：]', s)[0])
    return re.sub(r'\s+', ' ', s).strip(' -·~(（')


_BASIS_PRE = re.compile(r'산입[^.]{0,10}$|기준\s*일?\s*(?:은|는|[:：])?\s*$')    # '결석 시작 기준일은 7월 1일' → 기한이 아니다
_BASIS_POST = re.compile(r'^\s*[(（]?\s*(?:기준|현재)(?![가-힣]*까지)')
_MARK = re.compile(r'\s*([(（]?(?:\d{1,2}|[가-하])[.)）]|[①-⑳]|[○❍●•·*▪□■◦∘※–\-])')


def _mark_kind(line):
    m = _MARK.match(line)
    return re.sub(r'\d+', '1', re.sub('[가-하]', '가', m.group(1))) if m else ''


def _up(L, i):
    """항목 i의 윗항목 줄 번호. '나.'의 윗항목을 찾을 때 앞 형제 '가.'에 딸린 줄은 건너뛴다. 없으면 -1."""
    kind = _mark_kind(L[i])
    if not kind or '\t' in L[i]:
        return -1
    first = not re.search(r'[1가]', kind) or bool(re.match(r'\D*(?:1|가)\D', _MARK.match(L[i]).group(1)))       # 첫째 항목 (1. · 가. · -)
    for k in range(i - 1, max(-1, i - (8 if first else 14)), -1):
        if '\t' in L[k]:
            return -1
        up = _mark_kind(L[k])
        if up == kind:
            first = first or bool(re.match(r'\D*(?:1|가)\D', _MARK.match(L[k]).group(1)))
        elif up and first and not re.match(r'\s*※', L[k]):
            return k
    return -1


def above(L, i):
    """항목 i의 윗항목 글 ('1) 제출 기한: …' → '참석자 명단 제출'). 없거나 문장이면 ''."""
    k = _up(L, i)
    if k < 0:
        return ''
    t = re.sub(r'\s*[(（][^)）]*[)）]\s*$', '', _MARK.sub('', L[k], count=1).strip()).strip(' :：')
    return re.sub(r'\s+', ' ', t) if 3 < len(t) <= 45 and not re.search(r'[:：]|다\.?$', t) and not read_dates(t) else ''


def _parent(L, i):
    """'1) 공립 고등학교 → ○○과: 11. 18.까지'의 윗항목이 「나. 제출 기한 및 제출처」면 그 글."""
    k = _up(L, i)
    t = L[k].strip() if k >= 0 else ''
    return t if 0 < len(t) <= 40 and not read_dates(t) and (_SUBMIT.search(t) or _PERIOD.search(t)) else ''


def _column_name(L, i, pos):
    """표 안의 날짜: 같은 칸 위쪽에 있는 이름 (「제출기한」 등)."""
    if '\t' not in L[i]:
        return ''
    col = L[i][:pos].count('\t')
    for k in range(i - 1, -1, -1):
        cells = L[k].split('\t')
        if len(cells) < 2:
            break
        c = cells[col].strip() if col < len(cells) else ''
        if c and len(c) <= 16 and not re.search(r'\d{2}', c) and (_SUBMIT.search(c + '\t') or _PERIOD.search(c) or _EVENT.search(' ' + c)):
            return c
    return ''


_OWN_LABEL = re.compile(r'(?:^|[\t·※＊*•○◦▪□-]|\s-)\s*([^\t:：·※＊*•○◦▪□-]{2,40})[:：]\s*$')


def _cells(L, i):
    return [c.strip() for c in L[i].split('\t')] if 0 <= i < len(L) and '\t' in L[i] else []


def _group(L, i, pos):
    """지역 · 조마다 날짜가 다른 표의 칸 → (줄 이름, 지역 이름, 장소). 그런 표가 아니면 ('', '', '')."""
    row = _cells(L, i)
    if not row:
        return '', '', ''
    col, top = L[i][:pos].count('\t'), i
    while top and '\t' in L[top - 1]:
        top -= 1
    head = _cells(L, top)
    if top == i or col >= len(head) or not col:
        return '', '', ''
    name = lambda t: t if 1 < len(t) <= 24 and not read_dates(t) else ''
    if _EVENT.search(' ' + row[0]) and len(row[0]) <= 8:        # 일시 | 서부권 날짜 | 동부권 날짜
        place = ''
        for k in range(top + 1, len(L)):
            r = _cells(L, k)
            if not r:
                break
            if re.match(r'장\s*소', r[0]) and col < len(r):
                place = r[col]
        return row[0], name(head[col]), place
    if _EVENT.search(' ' + head[col]):                          # 지역 | 일시 | 장소
        at = next((c for c, h in enumerate(head) if re.match(r'장\s*소', h)), -1)
        return head[col], name(row[0]), row[at] if 0 <= at < len(row) else ''
    return '', '', ''


def josa(t, a, b):
    """받침이 있으면 a, 없으면 b: ('팀', '이', '가') → '팀이'."""
    return t + (a if (ord(t[-1]) - 0xAC00) % 28 else b)


def group_name(t):
    """'[동부권 44교]' → '동부권'."""
    return re.sub(r'\s+', ' ', re.sub(r'[(（][^)）]*[)）]|\d+\s*(?:개\s*)?(?:교|명|개)|[\[\]<>〈〉【】]', ' ', t)).strip()


def region_of(school, groups, texts):
    """'동부권(44교): ○○, △△ …' 같은 목록에서 우리 학교가 든 묶음 하나. 없거나 여럿이면 ''."""
    name = re.sub(r'\s', '', school.rsplit('-', 1)[0])
    if len(name) < 4 or len(set(groups)) < 2:
        return ''
    short = re.sub(r'(고|중)등?학교$|초등학교$', lambda m: m.group(1) or '초', name)
    hits = set()
    for line in texts:
        at = sorted((m.start(), m.end(), g) for g in set(groups) for m in re.finditer(re.escape(g), line))
        for k, (_, b, g) in enumerate(at):
            seg = line[b:at[k + 1][0] if k + 1 < len(at) else len(line)]
            for w in re.split(r'[\s,·ㆍ・/:：()\[\]]+', seg):
                w = re.sub(r'(?<=[가-힣]{2})(?:군|시|교육지원청)$', '', w)
                if len(w) > 1 and (w in (short, name) or name.startswith(w) and not re.search(r'고등|학교$', w)):
                    hits.add(g)
    return hits.pop() if len(hits) == 1 else ''


_OLD = r'(?:당\s*초|기\s*존|종\s*전|변경\s*전|연장\s*전)'
_NEW = r'(?:변경(?!\s*전)|연장(?!\s*전)|수정|정정)'
_OLD_PRE = re.compile(_OLD + r'(?:\s*(?:제출|회신|신청|접수)?\s*(?:기한|기간|마감일?|일정))?\s*[:：]?[\s(（\[)）\]]*$')
_TURNED = re.compile(r'^(?:[\s,()（）\[\]:：~]|까지|제출|기한|' + _OLD + '|' + _NEW + r')*→(?:[\s,()（）\[\]:：~]|제출|기한|' + _NEW + r')*$')     # '1. 8.(금) → (변경) 1. 15.(금)'
_FROM_TO = re.compile(r'^\s*(?:까지)?\s*에서\s*$')
_SECTOR = re.compile(r'공립|사립|국립')
_CUT_DATE = re.compile(r'(?<![\d.])\d{1,2}\s*\.\s*$')
_CUT_REST = re.compile(r'^\s*(?:3[01]|[12]\d|[1-9])\s*\.\s*(?:[(（]\s*[월화수목금토일]|까지)')


def one_of(text, level='', base=None):
    """한 줄(표면 한 칸)에 바뀌기 전 · 후나 학교급마다 다른 날짜가 함께 있으면 우리 것만 남기고 빈칸으로 바꾼다 → (글, 못 골랐는지)."""
    out, split, at = text, False, 0
    for cell in text.split('\t'):
        ds = read_dates(cell, base)
        if len(ds) > 1:
            between = [cell[(ds[k - 1].end if k else 0):d.first] for k, d in enumerate(ds)]
            drop = set()
            for k, d in enumerate(ds):
                after = between[k + 1] if k + 1 < len(ds) else ''
                if _OLD_PRE.search(between[k]) or after and (_TURNED.match(after) or _FROM_TO.match(after) and re.match(
                        r'\s*(?:까지)?\s*(?:으로|로)?\s*[^.]{0,8}' + _NEW, cell[ds[k + 1].end:])):
                    drop.add(k)
            if len(drop) == len(ds):
                drop = set()
            if not drop:
                pre = [re.split(r'[:：]', b)[-1] if k == 0 and not _fit(re.split(r'[:：]', b)[-1], level) is None else b for k, b in enumerate(between)]
                for k in range(1, len(pre)):   # '… 도교육청으로 공문 제출 - 제출 기한: 3. 9.'은 바로 앞 이름표만 본다
                    own = _OWN_LABEL.search(pre[k])
                    pre[k] = own.group(1) if own and _SUBMIT.search(own.group(1) + ':') else pre[k]
                fits = [_fit(b, level) for b in pre]
                behind = [re.match(r'\s*(?:까지)?\s*[(（\[]([^)）\]]{1,16})[)）\]]', cell[d.end:]) for d in ds]
                if fits[0] is None and all(behind) and _fit(behind[0].group(1), level) is not None:       # '1. 8.(금)(초), 1. 15.(금)(고)'
                    fits = [_fit(m.group(1), level) for m in behind]
                for k in range(1, len(fits)):  # 이름이 안 적힌 날짜는 앞의 이름을 잇는다
                    fits[k] = fits[k - 1] if fits[k] is None else fits[k]
                but = next((k for k in range(1, len(ds)) if level and re.search(r'단\s*[,，]|다만', between[k]) and re.search(_LEVELS[level], between[k])), None)
                if but is not None:            # '각급학교는 1. 8.까지 (단, 고등학교는 1. 15.까지)'
                    drop = set(range(len(ds))) - {but}
                elif True in fits and False in fits:
                    drop = {k for k, f in enumerate(fits) if f is not True}
                elif False in fits and True not in fits or sum(bool(_SECTOR.search(b)) for b in between) > 1:
                    split = True
            for k in drop:
                a = at + (ds[k].first if k == 0 else ds[k - 1].end)
                b = at + ds[k].end
                out = out[:a] + ' ' * (b - a) + out[b:]
        at += len(cell) + 1
    return out, split


def _fit(text, level):
    if not level:
        return True if (hit := [k for k in _LEVELS if re.search(_LEVELS[k], text)]) and len(hit) == 3 else False if hit else None
    return _fits(text, level) if text.strip() else None


def _old_cells(L, i, s, base):
    """「당초 | 변경」 칸이 나란한 표면 당초 칸을, 위아래 줄로 나눠 적었으면 당초 줄을 빈칸으로."""
    if '\t' in s:
        row, top = s.split('\t'), i
        while top and '\t' in L[top - 1]:
            top -= 1
        head = L[top].split('\t')
        old = [c for c, h in enumerate(head) if re.match(r'\s*' + _OLD, h) and len(h) < 16]
        if top != i and old and any(re.match(r'\s*' + _NEW, h) and c < len(row) and read_dates(row[c], base) for c, h in enumerate(head)):
            return '\t'.join(' ' * len(x) if c in old else x for c, x in enumerate(row))
    start = lambda t, rx: re.match(r'\s*' + rx, _MARK.sub('', t, count=1))
    near = [L[k] for k in range(i + 1, min(len(L), i + 4)) if L[k].strip()][:1]
    if start(s, _OLD) and near and start(near[0], _NEW) and read_dates(near[0], base) and len(read_dates(s, base)) == 1:
        return ' ' * len(s)
    return s


_STEP = re.compile(r'^\s*[)）]?\s*까지\s*(?P<what>[^.\t]{2,70}?)(?:을|를)?\s*(?:(?P<get>거[친진쳐치]|받(?:은|아|고|으시|도록))|(?P<end>완료|마[친쳐치]|끝[내마])|(?P<do>실시|이수|진행|수행|시행)\s*(?:하|한|해|후|바|요망))')
_STEP_WHO = re.compile(r'(?:학교|교사|담당자|업무\s*담당|교직원|교원)(?:\s*(?:에서는|에서|께서는|는|은))(?=[\s,])')
_STEP_ASK = re.compile(r'(?:주시기|하시기)\s*바랍|바랍니다|바람(?![가-힣])|주십시오|주세요|요망|할\s*것|하여야|해야')
_STEP_NOT = re.compile(r'(?:교육지원청|교육청|지원청|본청|컨설턴트|위원회?|지원단|업체|연수원|센터|대학교?)(?:에서는|에서|은|는|이|가)(?=[\s,])|희망|경우|해당\s*(?:시|자|교)(?![가-힣])|예정|계획입니다|완료\s*(?:하였|했|됨|되었)|실시\s*(?:하였|했|됨|되었)')


def step_name(s, w, head=''):
    """'학교에서는 … 11. 30.까지 … 후속 점검을 거친 후 …' → '후속 점검 받기'. 학교가 그날까지 마칠 일이 아니면 ''. head: 윗항목 이름 ('점검'만으로는 모자랄 때)"""
    a = max(s.rfind('. ', 0, w.first) + 2 if re.search(r'다\. ', s[:w.first]) else 0, 0)
    b = s.find('다.', w.end)
    said = s[a:b + 2 if b >= 0 else len(s)]
    m = _STEP.match(s[w.end:])
    if '\t' in s or not m or _STEP_NOT.search(said) or not _STEP_WHO.search(s[a:w.first]) or not _STEP_ASK.search(said):
        return ''
    what = re.split(r'(?:통한|위한|따른|대한|의한|관한|통해|통하여|하여|하고|으로|에서|에게|의|등|및)\s+|[,·]\s*', m.group('what'))[-1]
    what = ' '.join(what.split()[-3:]).strip()
    what = re.sub(r'(?:을|를)$', '', what)
    if ' ' not in what and what in head and len(head) <= 24:
        what = head
    if not 2 <= len(what) <= 24 or not re.search(r'[가-힣]{2}', what):
        return ''
    return f"{what} {'받기' if m.group('get') else '완료' if m.group('end') else m.group('do')}"


def find_dates(body, issued=None, level=''):
    """본문에서 기한 · 행사 날짜 후보와, 날짜로 적히지 않은 마감(open)을 찾는다."""
    found, unclear, L = [], [], body.split('\n')
    for i, line in enumerate(L):
        s = _LAW.sub(_blank, _DOCREF.sub(_blank, line))
        if _CUT_DATE.search(s) and '\t' not in s and i + 1 < len(L) and _CUT_REST.match(L[i + 1]):       # '2027. 1. / 8.(금)까지'로 줄이 나뉜 날짜
            s = s.rstrip() + ' ' + L[i + 1].strip()
        s, split = one_of(_old_cells(L, i, s, issued), level, issued)
        head = ''
        if not re.search(r'[:：\t]', s):        # 표의 이름 칸이 바로 윗줄에 있는 모양
            j = next((k for k in range(i - 1, max(-1, i - 3), -1) if L[k].strip()), None)
            if j is not None and len(L[j].strip()) <= 16 and not re.search(r'\d{2}|다\.', L[j]) \
                    and (_PERIOD.search(L[j]) or _SUBMIT.search(L[j].strip() + '\t') or _EVENT.search(' ' + L[j].strip())):
                head = L[j].strip() + '\t'
        elif re.match(r'\s*' + _NEW, _MARK.sub('', s, count=1)) and any(re.match(r'\s*' + _OLD, _MARK.sub('', x, count=1)) for x in L[max(0, i - 2):i]):
            head = '제출기한\t' if re.search(r'제출|회신|보고', ' '.join(L[max(0, i - 5):i])) else ''       # '가. 당초: … / 나. 변경: …'
        prev_end, first = 0, None
        for w in read_dates(s, issued):
            pre = head + s[prev_end:w.first] if prev_end else head + s[:w.first]
            if split:                          # 나뉜 기한인데 우리 것을 못 골랐으면 모두 같은 이름으로 (물어보게)
                first = first or re.split(r'(?<=[:：])', pre)[0]
                pre = first + ' ' + pre if prev_end else pre
            post = s[w.end:w.end + 40]
            prev_end = w.end
            until = bool(re.match(r'[\s,]*[)）]?\s*(?:요일\s*)?까지|한\s|\s*(?:으로|로)\s*(?:변경|연장)', post))
            col = _column_name(L, i, w.first)
            own = _OWN_LABEL.search(pre) if col else None      # '제출 기한' 칸 안에 '- 배정 발표 일시: 3. 5. - 제출 기한: 3. 9.'
            if own and (_SUBMIT.search(own.group(1) + ':') or len(re.sub(r'\s', '', own.group(1))) > 3 and _EVENT.search(' ' + own.group(1))):
                col = own.group(1)
            name = col + '\t' if col else pre.rsplit('.  ', 1)[-1]
            if _BASIS_PRE.search(name) or _BASIS_POST.match(post):
                continue
            if not (col or _SUBMIT.search(name) or _PERIOD.search(name) or _DO_LABEL.search(name) or _EVENT.search(name)):
                up = _parent(L, i)
                name = up + '\t' + name if up else name
            sub, per, lab = _SUBMIT.search(name), _PERIOD.search(name), _DO_LABEL.search(name)
            score = (4 if sub else 3 if per else 2 if lab else 0) + (2 if until else 0)
            if (until or score) and (re.search(_DO, post) or (until and not score - 2 and re.search(_DO, name))):
                score += 1
            in_table = _group(L, i, w.first)
            if in_table[0] and not (sub or per or lab or _EVENT.search(name)):
                name = in_table[0] + '\t'
            days = (w.day - date.fromisoformat(w.begin[:10])).days if w.begin else 0
            event = bool(_EVENT.search(name) or 0 < days <= 14 and re.search(r'(?:^|[\s.)\t])기\s*간\s*[:：\t]\s*$', name)) and not (sub or per or lab)
            if event:
                score -= 3
            quote = re.sub(r'\t+', '  ', line.strip())
            if w.open_end and not until and not (event and w.time):       # '일시: 3. 4.(목) 13:20 ~'은 시작하는 때
                if score >= 2:
                    unclear.append(quote)
                continue
            warn = ''
            if w.bad_weekday:
                warn = f'공문에는 {w.day.month}. {w.day.day}.({w.bad_weekday})인데 달력으로는 {_W[w.day.weekday()]}요일이에요'
            elif issued and (w.day - issued).days < 0:
                warn = '공문을 보낸 날보다 앞선 날짜예요'
            elif issued and (w.day - issued).days > (400 if w.year_given else 200):
                warn = '한참 뒤의 날짜예요. 연도가 맞는지 봐 주세요'
            if score >= 2:
                found.append(Found(w.iso, _label(name) or '기한', quote, i, score, False, warn, step=step_name(s, w, _TAIL.sub('', above(L, i))) if score < 4 else ''))
            elif event and not (issued and w.day < issued):       # 이미 지난 날짜(기준일 등)는 할 일이 아님
                start = w.begin if w.begin and not (issued and w.begin[:10] < issued.isoformat()) else w.iso      # 이미 시작한 기간이면 끝나는 날
                found.append(Found(start, _label(name) or '행사', quote, i, score, True, warn, until=w.iso if w.iso != start else '',
                                   group=group_name(in_table[1]), place=in_table[2]))
    return found, unclear


@dataclass
class Task:
    name: str
    when: str = ''
    checked: bool = True
    line: int = -1


@dataclass
class Result:
    title: str
    doc_no: str
    body: str
    deadline: Found = None                     # 고른 제출기한 (애매하면 첫 후보)
    sure: bool = False                         # True면 그대로 넣어도 됨, False면 사용자가 골라야 함
    ask: str = ''                              # 왜 물어보는지
    options: list = field(default_factory=list)
    dest: str = ''
    dest_note: str = ''                        # 어디를 보고 정했는지
    dest_sure: bool = False
    dest_options: list = field(default_factory=list)
    dest_labels: list = field(default_factory=list)      # 보기마다 버튼에 적을 말 ('공립 → 중등교육과')
    dest_line: int = -1
    method: str = ''
    tasks: list = field(default_factory=list)
    attach_names: list = field(default_factory=list)
    attach_note: str = ''
    attach_ok: bool = True
    end_found: bool = True
    draft: bool = False
    view: str = ''                             # 다른 기관의 줄을 비우고 합쳐진 칸을 채운 본문 (줄 번호는 body와 같다)
    level: str = ''                            # 우리 학교 급 ('고' · '중' · '초')
    ours: dict = field(default_factory=dict)   # {줄 번호: 우리 학교를 가리키는 말}
    school: str = ''                           # 파일 이름 맨 앞의 우리 학교 (지역 목록에서 찾는 데만 쓴다)
    form_nos: set = field(default_factory=set)      # 우리 학교 줄이 가리키는 「붙임 n」
    form_drop: set = field(default_factory=set)     # 다른 기관 줄만 가리키는 「붙임 n」


_TAIL = re.compile(r'\s*(?:협조\s*)?(?:안내|알림|통보|요청|송부|의뢰|공고|공지|홍보)(?:\s*(?:및|·)\s*\S+)?\s*$')


def task_name(title) -> str:
    """공문 제목 → 업무 이름. '[제출] 2027년 정보공시 자료 제출 안내' → '2027년 정보공시 자료 제출'."""
    t = re.sub(r'^\s*(?:[\[(<【〈（][^\])>】〉）]{1,12}[\])>】〉）]\s*)+', '', _TITLE_DUE.sub(' ', title)).strip()
    t = re.sub(r'(?<=\s)(및|등)(?:\s+\1)+(?=\s)', r'\1', t)
    t = re.sub(r'\s*[(（](?:수정|재안내|재송부|긴급|연장|정정)[)）]\s*$', '', t)
    t = re.sub(r'\s*(?:작성\s*)?[매메]뉴얼\s*(?:및|·)\s*제출\s*기한(?:\s*(?:안내|알림))?$', ' 제출', t)
    if not re.search(r'제출|회신|보고', t):    # '「…」 연구 설문조사 협조 요청(고교)' → '「…」 연구 설문조사 참여'
        m = re.match(r'(.*?설문\s*(?:조사)?)\s*(?:참여\s*)?(?:협조|안내|요청|의뢰|홍보|참여).*$', t)
        if m:
            s = m.group(1)
            at = s.find('「')
            return (s[at:] if len(s) > 50 and at > 0 and '」' in s[at:] else s)[:76] + ' 참여'
    m = re.match(r'(.{4,}?)\s*(?:계획\s*)?(?:안내|알림|통보)\s*(?:및|·)\s*((?:\S+\s+){0,2}?(?:신청|제출|회신|보고|신청서\s*제출))(?:\s*(?:안내|알림|요청|협조))*\s*$', t)
    if m:                                      # '○○ 지원 계획 안내 및 신청 안내' → '○○ 지원 신청' (할 일이 남게)
        a, b = m.groups()
        if b.split()[0] == re.split(r'[\s」]', a)[-1]:       # '… 운영 (계획 안내 및) 운영 일정 제출'
            b = b.split(' ', 1)[-1]
        t = f'{a} {b}'
    for _ in range(2):
        cut = _TAIL.sub('', t).strip()
        if len(cut) < 5:
            break
        t = cut
    return (t or title)[:80]


_UNDO = re.compile(r'철회|취소|포기|이의\s*(?:신청|제기)')      # 그럴 일이 있을 때만 내는 것
_MD = r"(?:20\d\d\s*[.년]\s*)?\d{1,2}\s*[.월/]\s*\d{1,2}\s*[.일]?\s*(?:[(（]\s*[월화수목금토일]\s*[)）])?\s*"
_TITLE_DUE = re.compile(r'\s*[(（\[]\s*(?:[~∼～]\s*' + _MD + r'(?:까지|한)?|' + _MD + r'(?:까지|한))\s*[)）\]]')       # '현황 제출(~1. 8.)'


_WANTS = re.compile(r'(?:제출|회신|보고|송부|신청|입력|등록|응답)(?:을|를)?\s*(?:하|해|하여|바라|바랍|부탁|요망|요청)[^\n]{0,20}'
                    r'|(?:제출|회신|신청|접수)\s*(?:기한|기간|마감)')


_GIVES = re.compile(r'(?:제출|회신|보고)(?:합니다|하고자|하오니|드립니다)')       # 이쪽에서 내는 공문


_PLAIN = re.compile(r'위와\s*관련하여|관련하여|다음과\s*같이|아래와\s*같이|붙임\s*\d*(?:의|을|를|과|와)?|서식(?:을|에|에\s*따라)?|자료(?:를|을)?|양식(?:을|에)?|결과(?:를)?|작성(?:하여|하시어|후)?|'
                    r'참고하여|기한\s*내|각급?\s*학교(?:에서는|는)?|해당\s*학교(?:에서는|는)?|학교에서는|반드시|각|및|[\s,·.]')


def _clash(found, best, title):
    """「제출기한: 1. 11.」인데 본문 글에는 같은 것을 '1. 8.까지 제출'이라고 적었으면 그 줄."""
    norm = lambda t: re.sub(r'[^가-힣A-Za-z0-9]', '', t)
    for f in found:
        if f.event or f.step or f.when[:10] == best.when[:10] or f.line == best.line or not re.search(r'까지[^.\t]{0,40}(?:제출|회신|보고)', f.quote):
            continue
        rest = norm(_PLAIN.sub('', '' if f.label == '기한' else f.label))
        if len(rest) < 2 or rest in norm(title) or norm(re.sub(r'(?:을|를)$', '', rest)) in norm(title):
            return f
    return None


def _choose(found, unclear, wants=False, title=''):
    """후보 가운데 제출기한 하나를 고른다 → (고른 것, 확실한지, 물어볼 말, 보기들)."""
    due = sorted((f for f in found if not f.event), key=lambda f: (-f.score, f.when))
    if not due:
        ev = [f for f in found if f.event]
        if unclear:
            return None, False, '마감이 날짜로 적혀 있지 않아요. 본문을 보고 정해 주세요.', ev
        if wants:
            return None, False, '내야 할 것이 있는 공문 같은데 기한이 안 보여요. 붙임에 적혀 있을 수 있어요.', ev
        return None, True, '', ev                 # 기한이 없는 공문 (안내 · 알림)
    best = due[0]
    options, seen = [], set()
    for f in due + [f for f in found if f.event]:
        if f.when not in seen:
            seen.add(f.when)
            options.append(f)
    same_day = [f for f in due if f.when[:10] == best.when[:10]]
    timed = {f.when for f in same_day if len(f.when) > 10}
    if len(best.when) == 10 and len(timed) == 1:   # 같은 날인데 한쪽에만 시각이 있으면 시각까지
        best = next(f for f in same_day if f.when in timed)
    rivals = [f for f in due if f.when[:10] != best.when[:10] and f.score >= min(due[0].score, 6) - 1]
    if len(timed) > 1:
        return best, False, '같은 날짜에 시각이 여러 개예요. 어느 쪽이 맞나요?', options
    if best.warn:
        return best, False, best.warn, options
    if rivals and not (_SUBMIT.search(best.label + '\t') and not any(_SUBMIT.search(r.label + '\t') for r in rivals)):
        return best, False, '날짜가 여러 개예요. 어느 쪽이 제출기한인가요?', options
    if _SUBMIT.search(best.label + '\t') and not re.search(r'차\s|\d\s*차', best.label) and _clash(due, best, title):
        return best, False, '본문에 날짜가 두 가지로 적혀 있어요. 어느 쪽이 제출기한인가요?', options
    if unclear:
        return best, False, '날짜로 적히지 않은 마감이 함께 있어요. 맞는지 봐 주세요.', options
    if due[0].score < 3:
        return best, False, '제출기한이 맞는지 확인해 주세요.', options
    return best, True, '', options


# ── 4. 제출할 곳 ───────────────────────────────────────────────
_ORG = (r'(?:[가-힣○]*(?:교육지원청|교육청|지원청|시청|구청|군청|도청|[가-힣○]{2}청|교육부|위원회|연수원|연구원|진흥원|정보원|교육원|개발원|'
        r'평가원|수련원|관리원|지원센터|교육센터|센터|대학교|고등학교|중학교|초등학교|공단|공사|재단|협회|사무국))')
_DEPT = r'(?:[가-힣○]{2,}(?:과|팀|담당관|추진단|지원단))'
_NOT_DEPT = {'결과', '효과', '성과', '초과', '통과', '평가결과', '조사결과', '점검결과', '운영결과', '추진결과', '처리결과', '심사결과'}
_NOT_ORG = {'해당기관', '신청', '요청', '초청', '각급학교', '고등학교', '중학교', '초등학교', '대학교'}
_GENERIC = {'교육지원청', '지원청', '교육청', '도교육청', '시교육청'}           # 이름 없이 부르는 말
_SELF = re.compile(r'^(?:우리|본|당)\s*(?:교육지원청|교육청|청|기관|원|센터|부서|과)$')
_DEST = re.compile(r'(?:(?P<a>[가-힣○]+)\s+)?(?P<b>[가-힣○]+?)\s*(?:[(（][^)）]{0,24}[)）]\s*)?(?:앞으로|으로|로|에|앞)'
                   r'(?=\s[^.\n]{0,28}?(?:제출|회신|신청|보고|송부|통보|접수)(?!\s*(?:한|된|했던)(?![가-힣])))')
_DEST_LABEL = re.compile(r'(?:제\s*출|접\s*수|회\s*신|신\s*청|보\s*낼|송\s*부)\s*(?:처|할\s*곳|곳|기\s*관|부\s*서)\s*[:：\t]\s*([^\n(（]{2,40})')


def sender_of(doc_no, header):
    """보낸 곳을 시행 번호와 맨 위 기관 이름 두 군데에서 읽어 맞춰 본다 → (이름, 확인됨, 설명, 보기들)."""
    name = doc_no.rsplit('-', 1)[0].strip() if doc_no else ''
    name = re.sub(r'\s+', ' ', name)
    name = '' if re.fullmatch(r'[A-Za-z]*\d+', name) else name       # 'M00012-084900'의 앞은 부서가 아니다
    m = re.match(r'^(.*?' + _ORG + r')\s*(\S*)$', name)
    org, dept = (m.group(1).strip(), m.group(2)) if m else ('', name)
    a, b = org.replace(' ', ''), (header or '').replace(' ', '')
    if a.endswith('센터') and not dept and b.endswith('청'):       # '가람지원센터-12'는 기관이 아니라 교육지원청의 부서
        return f'{header} {org}', True, '맨 위 기관 이름과 관련번호의 부서를 합쳤어요', []
    if a and b:
        if a in b or b in a or b.endswith(a) or a.endswith(b):
            return f'{header} {dept}'.strip(), True, '관련번호와 맨 위 기관 이름이 서로 맞아요', []
        return f'{header} {dept}'.strip(), False, '관련번호와 맨 위 기관 이름이 달라요', \
            [f'{header} {dept}'.strip(), f'{org} {dept}'.strip()]
    if b:
        return f'{header} {dept}'.strip(), True, '맨 위 기관 이름' + ('과 관련번호의 부서를 합쳤어요' if dept else '에서'), []
    if a:
        return f'{org} {dept}'.strip(), True, '관련번호에서', []
    return dept, False, '부서 이름만 찾았어요' if dept else '제출할 곳을 찾지 못했어요', []


_JOB = re.compile(r'담당(?:\s*자)?(?![가-힣])|주무관|장학사|장학관|연구사|연구관|사무관|서기관|팀장|과장|교사|선생님|파견')
_NAME = re.compile(r'[김이박최정강조윤장임한오서신권황안송전홍유고문양손배백허남심노하곽성차주우구민류나진지엄채원천방공현함변염여추도소석선설마길연위표명기반라왕금옥육인맹제모탁국어은편용][가-힣]{2}$')
_ROOM = re.compile(r'(?:소재지|실|팀|과|처|청|센터|문서|메일|공문|우편)$')
_HOW = re.compile(r'K?-?\s*(?:에듀파인\s*)?자료\s*집계(?:\s*시스템)?|업무\s*(?:관리\s*시스템|포털|메일)|구글\s*(?:폼|설문)|네이버\s*폼|온라인|누리집|홈페이지|전자\s*우편|이메일|메일|팩스|우편|방문|시스템|설문')


def no_person(v):
    """'학교교육과 홍길동 주무관 061-…' → '학교교육과'. 부서 · 기관 이름만 남긴다 (담당자 이름 · 연락처는 업무에 남기지 않는다)."""
    t = re.sub(r'\S+@\S+|\(?0\d{1,2}\)?\s*[-.)]\s*\d{3,4}\s*-\s*\d{4}|(?<!\d)\d{3,4}-\d{4}(?!\d)|(?:내선|전화|☎)\s*[:：]?\s*[\d-]*', ' ', v)
    words, keep, place = t.split(), [], 0
    job = bool(_JOB.search(t))
    for w in words:
        bare = w.strip(' ,·:：/()（）')
        if keep and _JOB.match(bare):
            break
        if re.fullmatch(_ORG + '|' + _DEPT, bare):
            keep.append(w)
            place = len(keep)
            continue
        if place and _NAME.match(bare) and not _ROOM.search(bare):
            break
        keep.append(w)
    if job and place:
        keep = keep[:place]                    # 직함이 있으면 그 앞 부서까지만
    return ' '.join(keep).strip(' .,·:：/') or v.strip()


_THEIRS = re.compile(r'(?:[가-힣○]{2,}(?:과|담당관)|교육지원청|(?<!교육)지원청|지역청|직속\s*기관|본청)(?:\s*(?:및|,|·)\s*(?:[가-힣○]{2,}(?:과|담당관)|교육지원청|직속\s*기관|본청))*(?:에서는|에서|은|는)\s')
_REGISTER = re.compile(r'(나라장터|교데통|[가-힣A-Za-z]{2,20}(?:시스템|포털))(?:\s*[(（][^)）]{1,24}[)）])?에\s*(?:직접\s*)?(?:등록|입력|탑재|업로드)')


def _their_line(line):
    """'가람과는 … 3. 5.(금)까지 나래과로 통보'처럼 학교가 아닌 곳에 시키는 문장."""
    m = _THEIRS.match(_MARK.sub('', line, count=1).strip()) if '\t' not in line else None
    return bool(m) and not re.search(r'결과(?:에서)?(?:은|는)', m.group())


def find_dest(body, doc_no, header):
    """→ (제출할 곳, 확인됨, 설명, 보기들, 근거 줄)."""
    body = re.sub(r'(?<=[\s.)])끝\s*\.?\s*$', '', body).rstrip()        # 마지막 줄의 「끝.」이 곳 이름에 붙지 않게
    sender, ok, note, opts = sender_of(doc_no, header)
    for i, line in enumerate(body.split('\n')):
        if _their_line(line):                  # '가람과는 … 나래과로 통보하여 주시기 바랍니다'
            continue
        m = _DEST_LABEL.search(line)
        if m:
            v = re.sub(r'\s+', ' ', m.group(1)).strip(' .,')
            v = no_person(v)
            if re.search(_ORG + '|' + _DEPT, v) and not _SELF.match(v):
                if re.fullmatch(_DEPT, v) and header:
                    v = f'{header} {v}'
                return v, True, '본문에 적혀 있어요', [], i
        for m in _DEST.finditer(line):
            words = [w for w in (m.group('a'), m.group('b')) if w]
            last = words[-1]
            if _SELF.match(last) or (len(words) > 1 and _SELF.match(' '.join(words[-2:]))):
                break                          # '우리 교육지원청으로 제출' = 보낸 곳
            is_org = re.fullmatch(_ORG, last) and last not in _NOT_ORG and len(last) > 3
            is_dept = re.fullmatch(_DEPT, last) and last not in _NOT_DEPT and not last.endswith('결과')
            if is_org:
                a = last
                if a in _GENERIC and not (sender and a.endswith('교육청') and re.match(r'\S*교육청(?:\s|$)', sender)):
                    return a, False, '본문에 어느 기관인지 이름 없이 적혀 있어요', [o for o in dict.fromkeys((a, sender)) if o], i
                if a in _GENERIC:
                    return sender, True, '본문과 보낸 곳이 서로 맞아요', [], i
                if sender.replace(' ', '').startswith(a.replace(' ', '')) or a in sender:
                    return sender, True, '본문과 보낸 곳이 서로 맞아요', [], i
                return a, True, '본문에 적혀 있어요', [], i
            if is_dept:
                if len(words) > 1 and re.fullmatch(_ORG, words[-2]):
                    return f'{words[-2]} {last}', True, '본문에 적혀 있어요', [], i
                base = header or ''
                return f'{base} {last}'.strip(), bool(base), '본문에 부서가 적혀 있어요', [], i
    return sender, ok, note, opts, -1


# ── 5. 붙임 ────────────────────────────────────────────────────
def attachment_names(body):
    """본문 「붙임」에 적힌 이름들."""
    m = re.search(r'(?m)^\s*(?:붙\s*임|별\s*첨)\s*[:：]?\s*(?=\S)', body)
    if not m:
        return []
    text = re.sub(r'\s*끝\s*\.?\s*$', '', body[m.end():])
    text = text.replace('\t', ' ')
    parts, n, many = [text], 1, {}                       # 1. 2. 3. 차례로 자른다 ('1. 2027. 계획서'의 연도에 속지 않게)
    while True:
        m = re.search((r'^\s*' if n == 1 else r'(?:\n\s*|부\s*\.?\s+)') + str(n) + r'(?:\s*[~∼～-]\s*(\d{1,2}))?[.)]\s*', parts[-1])
        if not m:
            break
        cut = m.start() + (1 if parts[-1][m.start()] == '부' else 0)
        parts[-1:] = [parts[-1][:cut], parts[-1][m.end():]]
        last = int(m.group(1) or n)            # '4~6. 결과 보고(서식) 각 1부.' = 세 개
        if n < last <= n + 20:
            many[len(parts) - 1] = last - n + 1
            n = last
        n += 1
    parts = [p for i, p in enumerate(parts) for _ in range(many.get(i, 1))]
    parts = [re.sub(r'\s+', ' ', p) for p in parts]
    out = []
    for p in parts:
        p = re.sub(r'\s*(?:각\s*)?\d+\s*부\s*\.?\s*$', '', p.strip()).strip(' .')
        if p and '생략' not in p[:12]:
            out.append(p)
    return out


def check_attachments(names, files):
    """본문에 적힌 붙임과 받은 파일을 견준다 → (괜찮은지, 알릴 말)."""
    n, k = len(names), len(files)
    if not n and not k:
        return True, ''
    if n <= k:
        return True, f'본문에 적힌 붙임 {n}개와 받은 파일 {k}개가 맞아요' if n == k else f'받은 파일 {k}개를 업무에 연결해요'

    def norm(s):
        return re.sub(r'[^가-힣A-Za-z0-9]', '', re.sub(r'^\W*붙\s*임\s*\d*', '', s)).lower()
    left = [norm(os.path.splitext(os.path.basename(f))[0]) for f in files]
    missing = []
    for name in names:
        a = norm(name)
        hit = max(left, key=lambda b: difflib.SequenceMatcher(None, a, b).ratio(), default=None)
        if hit is not None and hit and (a in hit or hit in a or difflib.SequenceMatcher(None, a, hit).ratio() > .6):
            left.remove(hit)
        else:
            missing.append(name)
    note = f'본문에는 붙임 {n}개인데 받은 파일은 {k}개예요'
    if len(missing) == n - k:
        note += '. 빠진 것: ' + ', '.join(f'「{m[:30]}」' for m in missing)
    return False, note


# ── 6. 기관마다 다른 줄 가운데 우리 학교 것 ─────────────────────
_LEVELS = {'고': r'고등(?!교육)|고교|(?<![가-힣])고(?![가-힣])|(?:일반|자율|특성화|특목|특수목적|마이스터|공립|사립)고(?![가-힣])|중\s*[·․‧ㆍ,/]?\s*고(?![가-힣])|중등\s*학교',
           '중': r'중학교|(?<![가-힣])중(?![가-힣])|초\s*[·․‧ㆍ,/]?\s*중(?![가-힣])|중\s*[·․‧ㆍ,/]\s*고|중등\s*학교',
           '초': r'초등(?!교육)|(?<![가-힣])초(?![가-힣])|초\s*[·․‧ㆍ,/]?\s*중'}
_ALL_SCHOOLS = re.compile(r'(?:전|각급|모든|전체|단위|해당)\s*학교|(?:공\s*[·ㆍ・]?\s*사립|공립|사립|국립)\s*학교|^\W*학교\s*(?=[(（]\s*유치원|[/,]\s*기관)|(?:각급?|전|모든|전체)\s*기관|^\s*학교\s*$|^\s*(?:전체|공통)|(?:식|운영|지정|선정|대상|해당|희망|참가)\s*교(?![가-힣])')
_OTHERS = re.compile(r'유치원|교육지원청|교육청|지원청|지역청|대학|대안학교|각종학교|특수학교|직속|연수원|기관|본청|소관\s*과')
_NOT_WHO = re.compile(r'제\s*출\s*처|수\s*신|접\s*수\s*처|보\s*낼|서\s*식|내\s*용|방\s*법|비\s*고')
_WHEN_COL = re.compile(r'기\s*한|마\s*감|기\s*간|일\s*시|일\s*정|제출\s*일')
_DEST_COL = re.compile(r'제\s*출\s*처|수\s*신\s*처|접\s*수\s*처|(?:제출|보낼)\s*(?:할\s*)?곳')
_ARROW = re.compile(r'\s*([^→\t:：]{2,20}?)\s*→\s*(' + _DEPT + ')')


def level_of(prefix):
    """'○○고등학교-7554' → '고'. 학교 이름이 아니면 ''."""
    m = re.search(r'(고등학교|중학교|초등학교|고|중|초)$', prefix.rsplit('-', 1)[0].strip()) if prefix else None
    return m.group(1)[0] if m else ''


def _fits(text, level):
    """이 말이 우리 학교를 가리키는지: True · False(다른 기관) · None(모름)."""
    m = _MARK.match(text)
    text = text[m.end():] if m else text
    text = text.split('→')[0].strip() or text        # '학교→교육지원청'에서 내는 쪽은 앞
    t = re.sub(r'[(（][^)）]*제외[^)）]*[)）]|[가-힣·]+\s*제외|(?<=청)\s*[(（][^)）]*포함[^)）]*[)）]', '', text)
    t = re.sub(r'^\s*학\s+교\s*$', '학교', t)
    if re.search(_LEVELS[level], t) or _ALL_SCHOOLS.search(t):
        return True
    if _OTHERS.search(t) or any(re.search(rx, t) for k, rx in _LEVELS.items() if k != level):
        return False
    return None


def tidy(t):
    """모양만 다른 화살표(➡ ⇒ ->)는 '→'로, 시각의 넓은 쌍점(17：00)은 ':'로."""
    t = re.sub(r' *(?<![<\-=–—―─])[\-=–—―─]{1,3}[>＞]|[➔➜➝➞➡⇒⟶⟹⇨]\ufe0f?', '→', t)
    return re.sub(r'(?<=\d)\s?[：∶]\s?(?=[0-5]\d)', ':', t)


def _elsewhere(view, dest):
    """표의 「제출처」 칸에 보낸 곳이 아닌 곳이 적혀 있는지 (우리 줄을 찾지 못했을 때)."""
    L = view.split('\n')
    for i, l in enumerate(L):
        if '\t' not in l or i and '\t' in L[i - 1]:
            continue
        c = next((c for c, h in enumerate(l.split('\t')) if _DEST_COL.search(h) and '대상' not in h), None)
        for r in L[i + 1:] if c is not None else ():
            if '\t' not in r:
                break
            cells = r.split('\t') + [''] * (c + 1)
            if any(w not in dest.replace(' ', '') for w in re.findall(_ORG + '|' + _DEPT, cells[c])):
                return True
    return False


def _office(t):
    """'해당지역청' · '관할 교육지원청' → '교육지원청'."""
    return re.sub(r'^(?:해당|관할|소속|소관)?\s*(?:교육)?(?:지원청|지역청)$', '교육지원청', t.strip())


def _to(text):
    """'학교→교육지원청: 1. 5.까지' → '교육지원청' (화살표 뒤의 내는 곳). 없으면 ''."""
    m = re.search(r'→\s*([가-힣○][가-힣○ ]{1,24}?)\s*(?:(?:제출|회신|보고|송부)\s*)?(?=[:：\t(（,)）]|$)', text)
    return _office(m.group(1)) if m and re.fullmatch(_DEPT + '|' + _ORG + '|[가-힣]*지역청', m.group(1).split(' ')[-1]) else ''


_PAIR = re.compile(r'([^→\t:：]{2,60}?)\s*→\s*([가-힣○][가-힣○ ]{1,24}?)?\s*(?:제출\s*)?[:：]?\s*$')


def _flows(cell, level):
    """한 칸에 '학교 → 교육지원청: 3. 2. 교육지원청 → 도교육청: 3. 4.'이 함께 있으면 → (다른 기관 것을 비운 글, [(누가, 어디로)]). 아니면 None."""
    ds = read_dates(cell)
    if len(ds) < 2 or cell.count('→') < 2:
        return None
    parts, a = [], 0
    for d in ds:
        tail = re.match(r'\s*까지', cell[d.end:])
        b = d.end + (tail.end() if tail else 0)
        m = _PAIR.search(cell[a:d.first])
        if not m:
            return None
        who = re.sub(r'^[^가-힣(（]+', '', m.group(1))
        fit = _fits(who, level)
        if fit is None and re.fullmatch(_DEPT, who.split(' ')[-1]):
            fit = False
        parts.append((a, b, fit, who, _office(m.group(2) or '')))
        a = b
    if not any(p[2] for p in parts) or all(p[2] is not False for p in parts):
        return None
    for a, b, fit, _, _ in parts:
        if fit is False:
            cell = cell[:a] + ' ' * (b - a) + cell[b:]
    return cell, [(p[3], p[4]) for p in parts if p[2] and p[4]]


def _sector(who):
    """'(공립)고·특·각' → '공립'. 공립 · 사립 가운데 하나만 적혔을 때."""
    got = set(re.findall(r'공립|사립|국립', who))
    return got.pop() if len(got) == 1 and not re.search(r'공\s*[·ㆍ・]?\s*사립', who) else ''


def _places(H, rows, dc):
    """「제출처」 칸이 '공립학교 | → | 행정지원과'처럼 여러 칸이면 → {줄: (누가, 어디로)}."""
    end = dc + 1
    while end < len(H) and not H[end]:
        end += 1
    out = {}
    for k, r in rows.items():
        cells = [c for c in r[dc:end] if c and c != '→']
        if end - dc > 1 and len(cells) == 2 and re.search(r'공립|사립|국립', cells[0]):
            out[k] = (cells[0], re.sub(r'\s*[(（](?:공립|사립|국립)[)）]', '', re.sub(r'\s*/\s*', '/', cells[1])))
    return out


def our_rows(body, level, org=''):
    """표나 목록이 기관마다 다른 기한을 적었으면 다른 기관의 줄을 비운다 → (본문, {줄: 우리를 가리키는 말}, 제출처(줄, 글, [(누가, 어디로)]), 붙임 번호, 뺄 번호)."""
    L, ours, dest, mine, every = body.split('\n'), {}, None, set(), set()
    if not level:
        return body, ours, dest, mine, every
    full = lambda b: f'{org} {b}' if org and re.fullmatch(_DEPT, b) else b
    for k, line in enumerate(L):
        cells = line.split('\t')
        for c, x in enumerate(cells):
            got = _flows(x, level)
            if got:
                cells[c], ours[k] = got[0], got[1][0][0] if got[1] else ''
                pairs = [(_sector(a) or a, full(b)) for a, b in got[1]]
                if pairs and not dest:
                    dest = (k, got[1][0][1], pairs if len({b for _, b in pairs}) > 1 else [])
        L[k] = '\t'.join(cells)
    i = 0
    while i < len(L):
        if '\t' not in L[i]:
            i += 1
            continue
        end = i
        while end < len(L) and '\t' in L[end]:
            end += 1
        H = [c.strip() for c in L[i].split('\t')]
        rows = {k: [c.strip() for c in L[k].split('\t')] for k in range(i + 1, end)}
        rows = {k: r + [''] * (len(H) - len(r)) for k, r in rows.items()}
        tc = next((c for c, h in enumerate(H) if _WHEN_COL.search(h)), None)
        dc = next((c for c, h in enumerate(H) if _DEST_COL.search(h)), None)
        for c in range(len(H)) if tc is not None else ():
            arrow = sum('→' in r[c] for r in rows.values()) > 1       # 「제출방법」 칸에 '학교→교육지원청'
            if c in (tc, dc) or _NOT_WHO.search(H[c]) and not arrow and not re.search(r'기\s*관|대\s*상', H[c]):
                continue
            fit, last = {}, None
            for k, r in rows.items():          # 합쳐진 칸은 윗줄을 잇는다
                last = _fits(r[c], level) if r[c] else last
                fit[k] = last
            if True not in fit.values() or False not in fit.values():
                continue
            keep, who = {}, ''
            more = [q for q, h in enumerate(H) if re.search(r'서\s*식|붙\s*임|(?:제출|작성)\s*(?:자\s*료|내\s*용)', h)]
            places = _places(H, rows, dc) if dc is not None else {}
            sect, last = {}, ''
            for k, r in rows.items():          # '(공립)고 | 중등교육과 / (사립)고 | 정책기획과'
                last = (dc is not None and r[dc]) or last
                if fit[k] and _sector(r[c]) and re.fullmatch(_DEPT, last):
                    sect[_sector(r[c])] = (k, last)
            if not places and len({b for _, b in sect.values()}) > 1:
                places = {k: (s, full(b)) for s, (k, b) in sect.items()}
            office = '교육지원청 ' if any(fit[k] is False and '교육지원청' in r[c] for k, r in rows.items()) else ''
            for k, r in rows.items():
                who = r[c] or who
                for q in more:                 # 합쳐진 「제출 자료」 칸도 윗줄을 잇는다
                    keep[q] = r[q] = r[q] or keep.get(q, '')
                nos = {int(x) for x in re.findall(r'붙\s*임\s*(\d{1,2})', '\t'.join(r))}
                every |= nos
                for q in (tc, dc):
                    if q is not None:
                        keep[q] = r[q] = r[q] or keep.get(q, '')
                if fit[k] is False:
                    L[k] = '\t' * (len(r) - 1)
                    continue
                L[k] = '\t'.join(r)
                if fit[k]:
                    ours[k] = who
                    mine |= nos
                    if k in places:
                        at = ('' if sect and org in places[k][1] else office) + places[k][1]
                        dest = dest or (k, at, [])
                        dest[2].append((places[k][0], at))
                    elif not dest and (dc is not None and r[dc] or _to(r[c])):
                        dest = (k, _office((dc is not None and r[dc]) or _to(r[c])), [])
            break
        i = end
    # 표가 아닌 목록: '가. 중학교: 5. 1.까지 / 나. 고등학교: 5. 8.까지'
    i = 0
    while i < len(L):
        end = i
        same = lambda k: k < len(L) and '\t' not in L[k] and _mark_kind(L[k]) and _mark_kind(L[k]) == _mark_kind(L[i]) and read_dates(L[k]) and len(L[k]) <= 90
        while same(end) or end > i and end < len(L) and not L[end].strip() and same(end + 1):        # 항목 사이의 빈 줄 하나는 건너뛴다
            end += 1
        fit = {k: _fits(re.split(r'[:：]|→', L[k])[0], level) for k in range(i, end) if L[k].strip()}
        sect = {_sector(re.split(r'[:：]|→', L[k])[0]): (k, _to(L[k])) for k, ok in fit.items() if ok and _to(L[k]) and _sector(re.split(r'[:：]|→', L[k])[0])}
        if not dest and len(sect) > 1 and len({b for _, b in sect.values()}) > 1 and '교육지원청' in {b for _, b in sect.values()}:      # '가. 공립학교 → 교육지원청 / 나. 사립학교 → 기획과'
            first = next(iter(sect.values()))
            dest = (first[0], first[1], [(a, full(b)) for a, (_, b) in sect.items()])
        if True in fit.values() and False in fit.values():
            for k, ok in fit.items():
                if ok is False:
                    L[k] = ''
                elif ok:
                    ours[k] = re.split(r'[:：]|→', _MARK.sub('', L[k], count=1))[0].strip()
                    if not dest and _to(L[k]) and sum(v is True for v in fit.values()) == 1:
                        dest = (k, _to(L[k]), [])
        i = max(end, i + 1)
    return '\n'.join(L), ours, dest, mine, every - mine if mine else set()


# ── 7. 모으기 ──────────────────────────────────────────────────
def analyze(doc: Official, files=(), school='') -> Result:
    """school: 파일 이름 맨 앞 '○○고등학교-7554' (기관마다 기한이 다를 때 우리 줄을 고르는 데만 쓴다)."""
    doc = replace(doc, body=tidy(doc.body))
    view, ours, dcell, mine, drop = our_rows(doc.body, level_of(school), doc.org)
    found, unclear = find_dates(view, doc.issued, level_of(school))
    if not unclear and not any(not f.event for f in found) and _TITLE_DUE.search(doc.title):      # 기한을 제목에만 적은 공문
        for w in read_dates(_TITLE_DUE.search(doc.title).group(), doc.issued)[-1:]:
            bad = f'공문에는 {w.day.month}. {w.day.day}.({w.bad_weekday})인데 달력으로는 {_W[w.day.weekday()]}요일이에요' if w.bad_weekday else ''
            found.append(Found(w.iso, '제출기한', doc.title, -1, 6, False, bad or ('공문을 보낸 날보다 앞선 날짜예요' if doc.issued and w.day < doc.issued else '')))
    theirs = [f for f in found if f.line >= 0 and not f.event and _their_line(view.split('\n')[f.line])]
    if any(not f.event and f.score >= 3 and f not in theirs for f in found):       # '가람과는 … 3. 5.까지 나래과로 통보'
        found = [f for f in found if f not in theirs]
    for f in found:
        if f.line in ours and not f.event:     # 기관마다 적은 기한 가운데 우리 줄
            f.score += 2
    best, sure, ask, options = _choose(found, unclear, bool(_WANTS.search(doc.body) or (re.search(r'제출|회신', doc.title) and not _GIVES.search(doc.body))), doc.title)
    dest, dsure, dnote, dopts, dline = find_dest(view, doc.doc_no, doc.org)
    labels = []
    if dcell and len({b for _, b in dcell[2]}) > 1:
        dest, dsure, dnote, dline = dcell[1], False, ' · '.join(f'{a} → {b}' for a, b in dcell[2]), dcell[0]
        dopts = [b for _, b in dcell[2]]
        labels = [f"{re.sub(r'학교$', '', a)} → {b}" for a, b in dcell[2]]
    elif dcell and re.fullmatch(_DEPT, dcell[1]) and doc.org:
        dest, dsure, dnote, dopts, dline = f'{doc.org} {dcell[1]}', True, '표의 우리 학교 줄에 적혀 있어요', [], dcell[0]
    elif dcell and '교육지원청' in dcell[1]:
        dest, dsure, dnote, dopts, dline = re.sub(r'[(（]\s*소속\s*[)）]\s*', '', dcell[1]), True, '소속 교육지원청에 내는 공문이에요', [], dcell[0]
    elif dline < 0 and dest and not ours and _elsewhere(view, dest):
        dsure, dnote = False, '기관마다 내는 곳이 달라요. 원문을 봐 주세요'
    elif dline < 0 and dest and any(w not in dest.replace(' ', '') for l in view.split('\n') if l.count('→') == 1 and not (level_of(school) and _fits(re.split('→', l)[0], level_of(school)) is False)      # 화살표가 보낸 곳 아닌 데를 가리킴 (여럿이면 메뉴 경로)
                                       for w in re.findall(r'→\s*(' + _DEPT + '|' + _ORG + ')', l)):
        dsure, dnote = False, '본문에 내는 곳이 따로 적혀 있는 것 같아요. 원문을 봐 주세요'
    arrows = []                                # '1) 공립 고등학교 → 중등교육과: 11. 18.까지'
    for f in found:
        m = None if f.event or f.line < 0 else _ARROW.match(_MARK.sub('', view.split('\n')[f.line], count=1))
        if m:
            arrows.append((m.group(1).strip(), m.group(2), f.line))
    if doc.org and len({a[1] for a in arrows}) > 1:
        dest, dsure, dnote, dline = f'{doc.org} {arrows[0][1]}', False, ' · '.join(f'{a} → {b}' for a, b, _ in arrows), arrows[0][2]
        dopts = [f'{doc.org} {b}' for _, b, _ in arrows]
        labels = [f"{re.sub(r'(?<=[가-힣]) *(?:고등|중|초등)?학교$', '', a) or a} → {b}" for a, b, _ in arrows]
    m = re.search(r'(?:제\s*출|회\s*신|신\s*청|접\s*수|참\s*여)\s*방\s*법\s*[:：\t]\s*([^\n\t·]{2,90})', doc.body)
    method = re.sub(r'\s+', ' ', m.group(1)).strip() if m else ''
    if not method:                             # 「제출처: 자료집계시스템」처럼 곳 자리에 적은 방법
        for l in view.split('\n'):
            at = _DEST_LABEL.search(l)
            how = _HOW.search(l[at.start(1):].split('\t')[0]) if at else None
            if how:
                whole = re.sub(r'(?<=[\s.)])끝\s*\.?\s*$', '', l[at.start(1):].split('\t')[0]).strip(' .')
                method = how.group().strip() if re.search(_ORG + '|' + _DEPT, whole) else re.sub(r'\s*(?:으로|로)?\s*(?:제출|회신|송부)$', '', whole)[:90]
                break
    sys_ = _REGISTER.search(view.split('\n')[best.line]) if best and best.line >= 0 and not _their_line(view.split('\n')[best.line]) else None
    if sys_ and not re.search(r'공문(?:으로|을)?\s*(?:제출|회신)', view.split('\n')[best.line]):      # '3. 9.(화)까지 나라장터에 등록'
        dest, dsure, dnote, dopts, labels, dline, method = sys_.group(1), True, '본문에 적혀 있어요', [], [], best.line, method or f'{sys_.group(1)}에 등록'
    if not method:                             # '[교육데이터시스템(교데통)-데이터 취합]을 이용하여 … ※ 별도 공문 제출 없음(교데통-데이터 취합에서 결재상신)'
        m = re.search(r'별도\s*(?:의\s*)?공문\s*(?:제출\s*)?(?:은|는)?\s*(?:없음|불\s*필요|생략)\s*[(（]\s*([^()（）\n]{2,30}?)에서\s', view)
        m = m or re.search(r'(?m)^\W*[가-하]?[.)]?\s*방\s*법\s*[:：]\s*((?:\S+\s)?\S*(?:시스템|교데통))(?=\s)', view)      # '방법: ○○시스템 로그인 > …'
        method = m.group(1) if m else ''
    dest, dopts = no_person(dest) if dest else dest, [no_person(x) for x in dopts]
    name = task_name(doc.title)
    tasks = [Task(name, best.when if best else '', bool(best) or not sure, best.line if best else -1)]
    used = {best.when[:10]} if best and sure else set()       # 아직 못 골랐으면 후보도 할 일 줄로 (고른 날짜와 겹치면 화면이 숨김)
    for f in sorted(found, key=lambda f: f.when):
        if f.when[:10] in used or (doc.issued and f.when[:10] < doc.issued.isoformat()):
            continue
        used.add(f.when[:10])
        label = f.label if len(f.label) <= 40 else f.label[:40]
        if re.search(r'(?:에서는|께서는)|(?:[을를]|으로|하여)$', label):       # 문장 조각은 이름이 못 된다 → 윗항목 이름으로
            day = f'({int(f.when[5:7])}월 {int(f.when[8:10])}일)'
            label = f"{_TAIL.sub('', above(view.split(chr(10)), f.line)) or name} {day}"
        if f.step and sure:
            tasks.append(Task(f.step, f.when, not f.warn, f.line))
            continue
        generic = len(re.sub(r'\s', '', label)) <= 6 or f.event or _SUBMIT.search(label + '\t')
        tasks.append(Task(f'{name} ({label})'[:80] if generic else label, f.when,
                          sure and not f.event and f.score >= 4 and not f.warn and not _UNDO.search(f.label), f.line))
    names = attachment_names(doc.body)
    aok, anote = check_attachments(names, list(files))
    return Result(title=doc.title, doc_no=doc.doc_no, body=doc.body, deadline=best, sure=sure, ask=ask, options=options,
                  dest=dest, dest_note=dnote, dest_sure=dsure, dest_options=dopts, dest_labels=labels or list(dopts), dest_line=dline,
                  method=method, tasks=tasks,
                  attach_names=names, attach_note=anote, attach_ok=aok, end_found=doc.end_found, draft=doc.draft,
                  view=view, level=level_of(school), school=school if level_of(school) else '', ours=ours, form_nos=mine if drop else set(), form_drop=drop)
