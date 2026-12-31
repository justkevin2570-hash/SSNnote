"""doc_gist.py — 공문 본문에서 핵심만 몇 줄로 (AI 없이, 본문에 있는 말만 골라 다듬는다. UI · DB 없음).

    main, rows, lines = gist(body)
    rows  → [('내용', …), ('할 일', …), ('대상', …), …] 많아야 네 줄. 자신 없으면 빈 목록
    lines → 요약에 쓴 원래 문장들 (근거로 보여 줄 것)
"""
import re

LONG = 70
_OWN = re.compile(r'(?:(?:고자|려고)\s*합니다|(?:제출|보고|회신|신청|통보|추천)\s*(?:합니다|드립니다))\s*\.?$')
_TELL = re.compile(r'(.*?)\s*(?:안내|알려|알리|보내|통보|송부|시달)\s*(?:하|드리|되었)?(?:오)?(?:니|며)(?!다)\s*,?\s*(.*)$')
_TOLD = re.compile(r'(.*?)\s*(?:안내|알려|보내|통보|송부)\s*(?:합니다|드립니다)\.?$')
_HOLD = re.compile(r'(.*?)(?:을|를)\s*(운영|개최|실시|추진|파악|조사|시행|모집|진행)하(?:고자\s*하)?(?:오)?니(?!다)\s*,?\s*(.*)$')
_LABELS = (('대상', r'(?:(?:참가|신청|지원|연수|교육|조사|제출)\s*)?대\s*상(?:\s*학\s*교)?'),
           ('일시', r'(?:[가-힣]{1,6}\s*)?(?:일\s*시|기\s*간)'),
           ('장소', r'(?:[가-힣]{1,4}\s*)?장\s*소'),
           ('유의', r'(?:유의|행정|협조)\s*사\s*항'))


def _flat(t):
    return re.sub(r'\s+', ' ', t).strip()


def _clean(t):
    t = re.sub(r'^\d+\.\s*', '', _flat(t))
    t = re.sub(r'([을를]?)\s*(?:붙임과|다음과|아래와|별첨과)\s*같이\s*', lambda m: m.group(1) + ' ', t)
    t = re.sub(r'^(?:위\s*(?:호|관련|대호)?\S*\s*)?관련하여\s*,?\s*|^위\s*호(?:와|에)\s*(?:관련하여|의거하여|의거|따라)\s*,?\s*', '', _flat(t))
    return re.sub(r'\s*\([^)]*(?:붙임|별첨)[^)]*\)', '', t)


def _what(t):
    """'○○을 높이기 위한 교육 자료를' → 길 때만 앞의 까닭을 떼고 '교육 자료'."""
    t = re.sub(r'\s*(?:을|를)$', '', t.strip(' ,'))
    t = re.sub(r'(?:을|를)?(\s*\S+)(?:함|됨)$', r'\1', t)            # '점검을 실시함' → '점검 실시'
    if len(t) > 40:
        cut = re.split(r'(?:위하여|위해|위한|따라|의거하여|의거)\s*,?\s+', t)
        if len(cut[-1]) >= 8:
            t = cut[-1]
    return t


def _todo(t):
    t = t.strip(' .,')
    t = re.sub(r'(?:을|를)?\s*부탁\s*드립니다$', '', t)
    if '만전' in t and len(t) < 40:
        return ''
    t = re.sub(r'(?:할|될|하실|받을)\s*수\s*있도록\s*(?:적극\s*)?(?:협조|안내|추진|조치|홍보)?\s*(?:하여|해)?\s*(?:주시기|주시길)\s*바랍니다$',
               lambda m: ('받도록' if m.group(0).startswith('받') else '되도록' if m.group(0).startswith('될') else '하도록')
               + (' ' + x.group(0) if (x := re.search('협조|안내|추진|조치|홍보', m.group(0))) else ''), t)
    t = re.sub(r'\s*(?:하여|해)\s*(?:주시기|주시길|주기)\s*바랍니다$', '', t)
    t = re.sub(r'\s*하(?:시기|시길|기)\s*바랍니다$', '', t)
    t = re.sub(r'\s*(?:주시기|주시길|바랍니다)\s*(?:바랍니다)?$', '', t)
    t = re.sub(r'^(.{2,24}?)(?:에서는|께서는)\s', r'\1: ', t)
    return t.strip()


def _short(t):
    if len(t) <= LONG:
        return t
    cut = t[:LONG].rsplit(' ', 1)[0]
    return cut.rstrip(' ,·') + ' …'


def gist(body):
    main = ''
    for part in re.split(r'\n(?=\s*\d+\.\s)|\n\s*\n|\n(?=\s*[가-하]\.\s)', body):
        one = _flat(part.replace('\t', ' '))
        if re.match(r'\d+\.\s*관련', one) or not re.search(r'니다', one):
            continue
        main = re.sub(r'(니다)(?:\s*\.|\s).*$', r'\1', one)
        break
    if not main or _OWN.search(main):                    # 우리가 쓴 공문이거나 요약할 문장이 없음
        return '', [], []
    rows, s = [], _clean(main)
    tail = ' 안내'
    m = _TELL.match(s) or _TOLD.match(s)
    if not m and (h := _HOLD.match(s)):
        m, tail = h, ' ' + h.group(2)
    if m and len(_what(m.group(1))) > 3:
        x = _what(m.group(1))
        rows.append(('내용', x if tail == ' 안내' and re.search(r'(?:안내|자료|계획|결과|명단|사항|공고)(?:\([^)]*\))?$', x) else x + tail))
        if m.re is not _TOLD:
            rows.append(('할 일', _todo(m.group(m.re.groups))))
    else:
        rows.append(('할 일', _todo(s)))
    rows = [(k, v) for k, v in rows if len(v) > 1 and '니다' not in v]
    if not rows:
        return '', [], []
    lines = [main]
    for name, rx in _LABELS:
        x = re.search(r'^\s*(?:[가-하]|\d+|[○❍●•·\-※])[.)]?\s*' + rx + r'\s*[:：]\s*(\S.*)$', body, re.M)
        v = re.sub(r'\s*끝\s*\.?\s*$', '', _flat(x.group(1))) if x else ''
        if v and not re.fullmatch(r'(?:붙임|별첨|추후).{0,8}', v):
            rows.append((name, v))
            lines.append(_flat(x.group(0)))
    return main, [(k, _short(v)) for k, v in rows[:4]], lines[:1 + 4]
