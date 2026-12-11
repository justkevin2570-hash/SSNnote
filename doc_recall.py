"""작년 이맘때 공문 — 화면 없이 고르기 · 올해로 바꾸기.

last_year_docs(docs, today): 저장한 공문 중 작년 이맘때(오늘 날짜의 1년 전 −14일 ~ +30일) 쓴 것, 제목이 겹치면 하나만.
to_this_year(text, created_year, this_year): 글 속 연도 · 학년도 · 날짜를 올해로 (요일도 다시 맞춤).
"""
import datetime
import re

import doc_format

BEFORE_DAYS, AFTER_DAYS, LIMIT = 14, 30, 3
_YEAR = re.compile(r'(?<![\d\-])(20\d\d)(?=학년도|년도|\s*년|\s*\.|\s*[\-/]\s*\d)')


def _created(d):
    try:
        return datetime.datetime.strptime((d.get('created_at') or '')[:10], '%Y-%m-%d').date()
    except ValueError:
        return None


def _year_ago(today):
    try:
        return today.replace(year=today.year - 1)
    except ValueError:                                  # 2월 29일
        return today.replace(year=today.year - 1, day=28)


def title_key(title):
    """제목에서 연도를 빼고 비교용 열쇠로 (「2025학년도 겨울방학 …」 = 「2026학년도 겨울방학 …」)."""
    t = re.sub(r'20\d\d\s*(학년도|년도|년)?\.?', '', title or '')
    return re.sub(r'\s+', '', t)


def last_year_docs(docs, today=None):
    today = today or datetime.date.today()
    center = _year_ago(today)
    lo, hi = center - datetime.timedelta(days=BEFORE_DAYS), center + datetime.timedelta(days=AFTER_DAYS)
    this_year_keys = {title_key(d.get('title')) for d in docs
                      if (_created(d) or datetime.date.min) > today - datetime.timedelta(days=60)}
    picked, seen = [], set()
    for d in sorted(docs, key=lambda d: d.get('created_at') or ''):
        day = _created(d)
        if not day or not lo <= day <= hi or not (d.get('title') or '').strip():
            continue
        key = title_key(d['title'])
        if key in seen or key in this_year_keys:        # 올해 벌써 쓴 공문은 빼고
            continue
        seen.add(key)
        picked.append(d)
    return picked[:LIMIT]


def to_this_year(text, created_year, this_year):
    """created_year 둘레(−3 ~ +1년)의 연도를 (this_year − created_year)만큼 올리고, 날짜 요일을 다시 맞춘다."""
    delta = this_year - created_year
    if not delta or not text:
        return text

    def bump(m):
        y = int(m.group(1))
        return str(y + delta) if created_year - 3 <= y <= created_year + 1 else m.group(1)

    text = _YEAR.sub(bump, text)
    fixes = [i for i in doc_format._check_dates(text) if '요일이에요' in i.why]
    return doc_format.apply(text, fixes)
