"""공문 본문의 「붙임」 줄을 붙임 개수에 맞춘다.

    붙임  ○○ 계획 1부.  끝.              (1개)

    붙임  1. ○○ 계획 1부.               (2개 이상: 둘째 줄부터 스페이스 6칸)
          2. 1부.  끝.
"""
import re

EMPTY = '1부'                    # 아직 안 채운 붙임 항목
_HEAD = re.compile(r'^붙임(?=\s|$)')
_ITEM = re.compile(r'^\s+\d+\.\s?')
_END = re.compile(r'\s*끝\.\s*$')


def _find(lines):
    """붙임 줄의 (시작, 끝) 줄 번호. 없으면 None."""
    for i, line in enumerate(lines):
        if _HEAD.match(line.strip()) and not line[:1].isspace():
            j = i + 1
            while j < len(lines) and _ITEM.match(lines[j]):
                j += 1
            return i, j
    return None


def _items(block):
    """붙임 줄들 → 항목 글 목록 (번호 · 끝. · 마지막 마침표 뺀 것)."""
    out = []
    for k, line in enumerate(block):
        t = line.strip()
        if k == 0:
            t = _HEAD.sub('', t).strip()
        t = re.sub(r'^\d+\.\s*', '', t)
        t = _END.sub('', t).strip()
        if t.endswith('.'):
            t = t[:-1].rstrip()
        out.append(t)
    return out


def is_filled(item: str) -> bool:
    return item.strip() not in ('', EMPTY)


def build(items) -> str:
    """항목 글 목록 → 붙임 줄 (마지막에 「  끝.」)."""
    items = [i if i.strip() else EMPTY for i in items]
    if not items:
        return ''
    if len(items) == 1:
        return f'붙임  {items[0]}.  끝.'
    lines = [f'붙임  1. {items[0]}.']
    lines += [f'      {n}. {t}.' for n, t in enumerate(items[1:], start=2)]
    lines[-1] += '  끝.'
    return '\n'.join(lines)


def count(text: str) -> int:
    lines = (text or '').split('\n')
    found = _find(lines)
    return 0 if not found else len(_items(lines[found[0]:found[1]]))


def set_count(text: str, n: int, keep_filled: bool = True):
    """붙임을 n개로 맞춘 (새 본문, 지우지 않고 남긴 항목 수).
    keep_filled=True면 내용이 적힌 항목은 지우지 않는다 (사용자가 개수를 줄였을 때).
    붙임이 없던 본문은 「끝.」으로 끝날 때만 붙임을 새로 단다."""
    text = text or ''
    lines = text.split('\n')
    found = _find(lines)
    n = max(0, int(n))
    if not found:
        if n == 0:
            return text, 0
        body = text.rstrip()
        if not _END.search(body):
            return text, 0
        body = _END.sub('', body).rstrip()
        return body + '\n\n' + build([EMPTY] * n), 0

    a, b = found
    items = _items(lines[a:b])
    kept = 0
    if len(items) < n:
        items += [EMPTY] * (n - len(items))
    elif len(items) > n:
        extra = items[n:]
        items = items[:n]
        if keep_filled:
            stay = [t for t in extra if is_filled(t)]
            kept = len(stay)
            items += stay
    if items:
        new = lines[:a] + build(items).split('\n') + lines[b:]
        return '\n'.join(new), kept

    # 붙임을 모두 뺌: 붙임 앞 빈 줄도 지우고, 본문 마지막 줄에 「끝.」
    before = lines[:a]
    while before and not before[-1].strip():
        before.pop()
    after = lines[b:]
    if before:
        last = _END.sub('', before[-1].rstrip())
        before[-1] = last + '  끝.'
    if not ''.join(after).strip():
        after = []
    return '\n'.join(before + after), 0


def prompt_rule(n: int) -> str:
    """AI에게 알려 줄 붙임 규칙."""
    if n <= 0:
        return '붙임은 없습니다. 붙임 줄을 쓰지 말고 본문 마지막 줄 끝에 「  끝.」을 붙이세요.\n'
    if n == 1:
        return '붙임은 1개입니다. 마지막 줄에 「붙임  ○○ 1부.  끝.」 형식으로 쓰세요.\n'
    return (f'붙임은 정확히 {n}개입니다. 「붙임  1. ○○ 1부.」로 시작하고, 둘째 항목부터는 줄 맨 앞에 '
            f'스페이스 6칸을 두어 「      2. ○○ 1부.」처럼 쓰고, 마지막 항목 끝에 「  끝.」을 붙이세요.\n')


def items(text: str) -> list:
    """본문의 붙임 항목 글 목록 (번호 · 끝. · 마침표 뺀 것)."""
    lines = (text or '').split('\n')
    found = _find(lines)
    return _items(lines[found[0]:found[1]]) if found else []


def set_items(text: str, names) -> str:
    """붙임 항목을 names로 바꾼 본문. 붙임이 없으면 새로 단다."""
    text = set_count(text, len(names), keep_filled=False)[0]
    lines = text.split('\n')
    found = _find(lines)
    if not found or not names:
        return text
    return '\n'.join(lines[:found[0]] + build(names).split('\n') + lines[found[1]:])
