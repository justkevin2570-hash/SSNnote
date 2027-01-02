"""doc_folder.py — 공문 폴더: 파일 이름 맨 앞(「○○고등학교-7554」)으로 묶고, 처리한 공문을 「처리된 공문」으로 모은다.

화면은 없다. 파일을 지우거나 덮어쓰지 않는다: 옮기기 · 복사만 하고, 이름이 겹치면 「(2)」를 붙인다.
한 공문의 파일은 모두 옮기거나 하나도 옮기지 않는다 (하나라도 안 되면 옮긴 것을 되돌린다).
"""
import errno
import filecmp
import os
import re
import shutil
import tempfile
import unicodedata
from dataclasses import dataclass, field

import doc_intake

KEY = 'official_folder'
DONE = '처리된 공문'
_PREFIX = re.compile(r'^\s*([^-_/\\]{1,39}[가-힣○])\s*-\s*([A-Za-z]?\d{1,7})(?!\d)')
_LOADING = ('.crdownload', '.part', '.partial', '.download', '.tmp', '.opdownload')
_IGNORE = ('~$', '.', 'thumbs.db', 'desktop.ini')


class CantMove(Exception):
    """파일을 옮기거나 복사하지 못한 까닭 (사용자에게 그대로 보여 줄 말)."""


@dataclass
class Group:
    """한 공문으로 묶인 파일들 (아직 읽지 않음)."""
    prefix: str                                # '○○고등학교-7554', 번호가 없는 파일이면 ''
    files: list = field(default_factory=list)


@dataclass
class Entry:
    """읽은 공문 하나. 못 읽었으면 error에 까닭."""
    prefix: str
    path: str
    files: list
    doc: object = None
    result: object = None
    plan: object = None
    error: str = ''
    own: bool = False                          # 우리 학교에서 쓰거나 보낸 공문
    done_before: bool = False                  # 「처리된 공문」에 같은 번호가 있음
    loose: list = field(default_factory=list)  # 어느 공문의 것인지 알 수 없는 파일들

    @property
    def all_files(self):
        return [self.path] + list(self.files)


# ── 폴더 ──────────────────────────────────────────────────────
def folder() -> str:
    """정해 둔 공문 폴더. 안 정했으면 ''. 폴더가 지금 있는지는 따로 본다."""
    import db
    return db.get_setting(KEY, '')


def set_folder(path) -> str:
    import db
    path = os.path.normpath(path)
    if os.path.basename(path) == DONE:         # 「처리된 공문」 자체를 고르면 그 위 폴더로
        path = os.path.dirname(path)
    os.makedirs(os.path.join(path, DONE), exist_ok=True)
    db.set_setting(KEY, path)
    return path


# ── 묶기 (파일 이름만 본다) ────────────────────────────────────
def prefix_of(name) -> str:
    m = _PREFIX.match(unicodedata.normalize('NFC', os.path.basename(name)))
    return re.sub(r'\s', '', m.group(1)) + '-' + m.group(2) if m else ''


def _skip(name):
    return name.lower().startswith(_IGNORE)


def _listdir(path):
    try:
        with os.scandir(path) as it:
            return sorted(e.path for e in it if not _skip(e.name) and e.is_file())
    except OSError:
        return []


def _is_odt(p):
    return p.lower().endswith('.odt')


def scan(root):
    """공문 폴더 → (처리할 Group들, 그대로 두는 것 [(이름, 까닭)]). 폴더 안의 폴더는 보지 않는다."""
    by, left = {}, []
    for p in _listdir(root):
        k = prefix_of(p)
        if k:
            by.setdefault(k, Group(k)).files.append(p)
        elif _is_odt(p):
            left.append((os.path.basename(p), '파일 이름에 번호가 없어요'))
        elif p.lower().endswith('.zip'):
            left.append((os.path.basename(p), '압축을 풀어 주세요'))
    good = []
    for g in by.values():
        if any(f.lower().endswith(_LOADING) for f in g.files):
            left.append((g.prefix, '아직 내려받는 중이에요'))
        elif any(_is_odt(f) for f in g.files):
            good.append(g)
        else:
            zipped = any(f.lower().endswith('.zip') for f in g.files)
            left.append((g.prefix, '압축을 풀어 주세요' if zipped else '공문 본문(.odt)이 없어요'))
    return good, left


def group(paths):
    """끌어다 놓은 파일 · 폴더 → (Group들, 그대로 두는 것). 번호가 없는 파일은 공문이 하나일 때만 그 공문에 붙인다."""
    files, seen = [], set()
    for p in paths:
        for f in (_listdir(p) if os.path.isdir(p) else [p] if os.path.isfile(p) and not _skip(os.path.basename(p)) else []):
            f = os.path.normpath(f)
            if f not in seen:
                seen.add(f)
                files.append(f)
    by, plain, left = {}, [], []
    for f in files:
        k = prefix_of(f)
        if k:
            by.setdefault(k, Group(k)).files.append(f)
        else:
            plain.append(f)
    groups = [g for g in by.values() if any(map(_is_odt, g.files))]
    lone = [g for g in by.values() if g not in groups]
    if not groups:                             # 번호가 있는 공문이 없음: 번호 없는 .odt가 공문
        odts = [f for f in plain if _is_odt(f)]
        rest = [f for f in plain if not _is_odt(f)]
        if odts:
            groups = [Group('', odts + rest + [f for g in lone for f in g.files])]
            plain, lone = [], []
    elif len(groups) == 1:
        groups[0].files += plain
        plain = []
    else:
        for f in [f for f in plain if _is_odt(f)]:
            groups.append(Group('', [f]))
            plain.remove(f)
    left += [(os.path.basename(f), '어느 공문의 붙임인지 알 수 없어요') for f in plain]
    left += [(g.prefix, '공문 본문(.odt)이 없어요') for g in lone]
    return groups, left


# ── 읽기 (뒤에서 도는 스레드에서 부름) ──────────────────────────
def load(g: Group, read_all, done_dir='') -> list:
    """Group → [Entry]. read_all(파일들) → {경로: 줄 목록 또는 못 읽은 까닭}. 붙임의 글은 여기서 버린다."""
    import date_check
    import intake_items
    good, why = [], None
    for f in filter(_is_odt, g.files):
        try:
            good.append((f, doc_intake.read_official(f)))
        except doc_intake.IntakeError as e:
            why = why or str(e)
        except Exception as e:                 # 문서 내용이 새지 않게 오류 종류만
            print(f'[intake] 읽기 실패: {type(e).__name__}')
            why = why or '이 공문은 읽지 못했어요.'
    if not good:
        first = next(filter(_is_odt, g.files))
        return [Entry(g.prefix, first, [f for f in g.files if f != first], error=why or '이 공문은 읽지 못했어요.')]
    # 번호가 같은 .odt가 여럿이면 이름에 「본문」이 있는 것이 공문이고 나머지는 붙임. 번호가 없는 공문은 저마다 하나.
    mine = sorted((x for x in good if g.prefix and prefix_of(x[0]) == g.prefix),
                  key=lambda x: '본문' not in unicodedata.normalize('NFC', os.path.basename(x[0])))
    heads = mine[:1] + [x for x in good if not prefix_of(x[0]) or not g.prefix]
    taken = {f for f, _ in heads}
    rest, loose = [f for f in g.files if f not in taken], []
    if len(heads) > 1 and not g.prefix:        # 번호 없는 공문이 여럿: 붙임이 누구 것인지 알 수 없다
        rest, loose = [], rest
    out = []
    for i, (path, doc) in enumerate(heads):
        files = rest if i == 0 else []
        pre = g.prefix if i == 0 else ''
        try:
            r = doc_intake.analyze(doc, files, prefix_of(path) or pre)
            got = read_all(files)
            try:
                plan = intake_items.build(doc, r, path, got)
                plan.missed = date_check.missed(r, doc, plan, got)
            except Exception as e:
                print(f'[intake] 정리 실패: {type(e).__name__}')
                plan = intake_items.build(doc, r, path)
                plan.unread = [(os.path.basename(f), '내용을 정리하지 못했어요') for f in files]
            got.clear()
        except Exception as e:
            print(f'[intake] 정리 실패: {type(e).__name__}')
            out.append(Entry(pre, path, files, error='이 공문은 읽지 못했어요.'))
            continue
        for it in plan.items:                  # 낼 기한이 없는 안내 공문은 업무로 넣지 않는 것이 기본
            if not it.when and not it.pick:
                it.checked = False
        own = doc.draft or bool(pre) and not doc.received and re.sub(r'\s|\(.*', '', doc.doc_no) == pre
        out.append(Entry(pre, path, files, doc, r, plan, own=own, loose=loose if i == 0 else []))
    if done_dir:
        for e in out:
            e.done_before = bool(e.prefix) and _handled(e, [p for p in _listdir(done_dir) if prefix_of(p) == e.prefix])
    return out


def _handled(e, old):
    """번호는 해마다 다시 쓰므로, 처리된 공문의 제목 · 시행 번호(날짜까지)도 같아야 이미 처리한 공문이다."""
    docs = []
    for p in filter(_is_odt, old):
        try:
            docs.append(doc_intake.read_official(p))
        except Exception:                      # 붙임이거나 깨진 파일
            continue
    return any((d.title, d.doc_no) == (e.doc.title, e.doc.doc_no) for d in docs) if docs else bool(old)


# ── 옮기기 ─────────────────────────────────────────────────────
def _free(path):
    """이미 있는 이름이면 「(2)」, 「(3)」…"""
    base, ext = os.path.splitext(path)
    n = 2
    while os.path.lexists(path):
        path, n = f'{base} ({n}){ext}', n + 1
    return path


def _same(a, b):
    try:
        return os.path.isfile(b) and os.path.getsize(a) == os.path.getsize(b) and filecmp.cmp(a, b, shallow=False)
    except OSError:
        return False


def _inside(path, root):
    try:
        return os.path.normcase(os.path.dirname(os.path.abspath(path))) == os.path.normcase(os.path.abspath(root))
    except ValueError:
        return False


def _name_in(path, prefix):
    name = os.path.basename(path)
    return name if not prefix or prefix_of(name) == prefix else f'{prefix}_{name}'


class Moved:
    """옮긴 결과: paths {원래 경로: 새 경로}. undo()로 되돌린다."""

    def __init__(self):
        self.paths, self._undo = {}, []

    def undo(self):
        for kind, new, old in reversed(self._undo):
            try:
                if kind == 'copy':
                    os.remove(new)             # 방금 우리가 만든 복사본
                elif not os.path.lexists(old):
                    os.rename(new, old)
            except OSError:
                pass
        self._undo.clear()


def late(files, root, prefix) -> list:
    """읽은 뒤에 공문 폴더에 더 들어온 같은 번호의 파일들. 아직 내려받는 중이면 CantMove."""
    if not prefix or not root:
        return []
    have = {os.path.normcase(_name_in(f, prefix)) for f in files}
    more = [p for p in _listdir(root) if prefix_of(p) == prefix and os.path.normcase(os.path.basename(p)) not in have]
    if any(p.lower().endswith(_LOADING) for p in more):
        raise CantMove('붙임을 아직 내려받는 중이에요. 다 받은 뒤에 다시 눌러 주세요')
    return more


def _why(e, name, src, done):
    """옮기지 못한 까닭을 사용자에게 보일 말로."""
    win = getattr(e, 'winerror', None)
    if not os.path.isdir(done):
        return f'「{DONE}」 폴더를 만들 수 없어요. 같은 이름의 파일이 있는지, 쓸 수 있는 폴더인지 봐 주세요'
    if e.errno == errno.ENOSPC or win in (39, 112):
        return '디스크에 남은 공간이 없어요'
    if e.errno == errno.ENAMETOOLONG or win == 206 or isinstance(e, FileNotFoundError) and os.path.lexists(src):
        return f'「{name}」 파일 이름이나 폴더 경로가 너무 길어요'
    if isinstance(e, FileNotFoundError):
        return f'「{name}」 파일이 없어졌어요'
    if win not in (32, 33) and isinstance(e, PermissionError):
        try:
            with tempfile.TemporaryFile(dir=done):
                pass
        except OSError:
            return f'「{DONE}」 폴더에 쓸 권한이 없어요'
    if isinstance(e, PermissionError):
        return f'「{name}」 파일이 다른 프로그램에서 열려 있어요. 닫고 다시 눌러 주세요'
    return f'「{name}」 파일을 옮기지 못했어요'


def finish(files, root, prefix='', need=True) -> Moved:
    """처리한 공문의 파일들을 「처리된 공문」으로. 공문 폴더 안의 것은 옮기고, 밖의 것은 복사한다.

    그사이 없어진 붙임은 빼고 진행한다. 맨 앞의 공문 본문이 없어졌으면 need일 때만 멈춘다."""
    done = os.path.join(root, DONE)
    out = Moved()
    now, f = '', ''
    try:
        os.makedirs(done, exist_ok=True)
        for i, f in enumerate(files):
            now = os.path.basename(f)
            if not os.path.lexists(f) and (i or not need):
                continue
            if _inside(f, done):               # 이미 처리된 폴더에 있는 파일
                out.paths[f] = f
                continue
            name = _name_in(f, prefix)
            src, twin = f, os.path.join(root, name)
            if not _inside(f, root):
                if _same(f, twin):             # 전에 끌어다 놓아 공문 폴더에 남아 있던 같은 파일이면 그것을 옮긴다
                    src = twin
                else:
                    new = _free(os.path.join(done, name))
                    out._undo.append(('copy', new, f))
                    shutil.copy2(f, new)
                    out.paths[f] = new
                    continue
            new = _free(os.path.join(done, name))
            os.rename(src, new)
            out._undo.append(('move', new, src))
            out.paths[f] = new
    except OSError as e:
        out.undo()
        raise CantMove(_why(e, now, f, done)) from None
    return out


def keep(files, root, prefix) -> bool:
    """끌어다 놓았지만 아직 고르지 않은 공문을 공문 폴더에 복사해 둔다 (번호가 있어야 다음에 다시 찾을 수 있음)."""
    if not prefix:
        return False
    out = Moved()
    try:
        for f in files:
            if _inside(f, root):
                continue
            to = os.path.join(root, _name_in(f, prefix))
            if _same(f, to):
                continue
            to = _free(to)
            out._undo.append(('copy', to, f))
            shutil.copy2(f, to)
    except OSError:
        out.undo()
        return False
    return True
