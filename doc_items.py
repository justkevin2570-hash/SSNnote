"""공문 항목 기호 자동 입력 — 화면 없이 글과 커서 자리만 다룬다.

  enter(text, pos)          Enter: 다음 번호 (빈 항목에서는 번호를 지워 목록 끝내기)
  shift_level(text, pos, d) Tab(d=+1) 한 단계 아래 · Shift+Tab(d=-1) 한 단계 위
  renumber_around(text, pos) 줄을 지운 뒤 그 둘레 번호 다시 매기기

모두 (새 글, 새 커서 자리) 또는 None(할 일 없음 — 원래 키 동작대로)을 돌려준다.
항목 기호 단계 · 들여쓰기는 doc_format과 같다: 1. → 가. → 1) → 가) → (1) → (가), 0 · 2 · 4 · 6 · 8 · 10칸.
붙임 줄부터는 건드리지 않는다.
"""
from doc_format import _MARKERS, _marker_text, _parse_marker, attach_line_index

MAX_LEVEL = len(_MARKERS) - 1


def _lines_and_starts(text):
    lines = text.split('\n')
    starts, p = [], 0
    for line in lines:
        starts.append(p)
        p += len(line) + 1
    return lines, starts


def _locate(starts, pos):
    for i in range(len(starts) - 1, -1, -1):
        if starts[i] <= pos:
            return i
    return 0


def _stop(lines):
    s = attach_line_index(lines)
    return len(lines) if s is None else s


def _item(lines, i):
    """i번째 줄의 항목 → (들여쓰기 글, 단계, 순번, 기호 길이) 또는 None."""
    if i >= _stop(lines):
        return None
    line = lines[i]
    body = line.lstrip(' \t　')
    mk = _parse_marker(body, loose=True)
    if not mk:
        return None
    level, n, mlen = mk
    return line[:len(line) - len(body)], level, n, mlen


def _renumber(lines, touched):
    """touched 줄이 든 항목 묶음(같은 부모 아래 같은 단계)마다 1, 2, 3 … 으로 다시 매긴다."""
    stop = _stop(lines)
    run_id = [0] * len(_MARKERS)
    counter, runs, where = 0, {}, {}
    for i in range(stop):
        it = _item(lines, i)
        if not it:
            continue
        level = it[1]
        for deeper in range(level + 1, len(_MARKERS)):
            counter += 1
            run_id[deeper] = counter
        key = (level, run_id[level])
        runs.setdefault(key, []).append(i)
        where[i] = key
    keys = {where[i] for i in touched if i in where}
    for key in keys:
        level = key[0]
        for k, i in enumerate(runs[key], start=1):
            indent, _lv, _n, mlen = _item(lines, i)
            mark = _marker_text(level, k)
            if mark is None:
                break
            lines[i] = indent + mark + lines[i][len(indent) + mlen:]


def _near_items(lines, i):
    """i줄과 그 위아래에서 가장 가까운 항목 줄."""
    out = {i}
    for rng in (range(i - 1, -1, -1), range(i + 1, len(lines))):
        for j in rng:
            if _item(lines, j):
                out.add(j)
                break
    return out


def _pos_in_line(lines, i, col):
    return sum(len(x) + 1 for x in lines[:i]) + col


def enter(text, pos):
    lines, starts = _lines_and_starts(text)
    i = _locate(starts, pos)
    it = _item(lines, i)
    if not it:
        return None
    indent, level, n, mlen = it
    col = pos - starts[i]
    head = len(indent) + mlen
    if col < head:
        return None                                   # 번호 앞에서 누른 Enter는 그대로
    line = lines[i]
    rest = line[head:]
    if not rest.strip():                              # 빈 항목: 번호를 지우고 목록 끝
        lines[i] = ''
        _renumber(lines, _near_items(lines, i))
        return '\n'.join(lines), _pos_in_line(lines, i, 0)
    mark = _marker_text(level, n + 1)
    if mark is None:
        return None
    lines[i] = line[:col].rstrip(' ')
    lines.insert(i + 1, indent + mark + ' ' + line[col:].lstrip(' '))
    _renumber(lines, {i, i + 1})
    new = _item(lines, i + 1)
    return '\n'.join(lines), _pos_in_line(lines, i + 1, len(new[0]) + new[3] + 1)


def shift_level(text, pos, delta):
    lines, starts = _lines_and_starts(text)
    i = _locate(starts, pos)
    it = _item(lines, i)
    if not it:
        return None
    indent, level, n, mlen = it
    new_level = level + delta
    if not 0 <= new_level <= MAX_LEVEL:
        return text, pos                              # 더 갈 단계가 없으면 그대로 (탭 글자도 안 넣음)
    line = lines[i]
    from_end = len(line) - (pos - starts[i])
    rest = line[len(indent) + mlen:]
    if not rest.startswith(' '):
        rest = ' ' + rest
    before = _near_items(lines, i)
    lines[i] = '  ' * new_level + _marker_text(new_level, 1) + rest
    _renumber(lines, before)
    head = len(lines[i]) - len(rest) + 1
    col = max(len(lines[i]) - from_end, min(head, len(lines[i])))
    return '\n'.join(lines), _pos_in_line(lines, i, col)


def renumber_around(text, pos):
    lines, starts = _lines_and_starts(text)
    i = _locate(starts, pos)
    old = list(lines)
    _renumber(lines, _near_items(lines, i))
    if lines == old:
        return None
    line_col = pos - starts[i]
    delta = len(lines[i]) - len(old[i])
    return '\n'.join(lines), _pos_in_line(lines, i, max(0, line_col + delta))
