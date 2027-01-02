"""attach_read.py — 붙임 파일(hwp · hwpx · odt · pdf · html · 엑셀)의 글자를 줄 목록으로 (UI · DB · 인터넷 없음).

표는 한 줄(행)의 칸들을 탭으로 이어 붙인다 (doc_intake._lines와 같은 모양).
읽은 글은 doc_intake가 「낼 것」 줄만 골라 쓰고 바로 버린다. 파일은 고치지 않고 실행하지도 않는다.
"""
import os
import re
import struct
import time
import zipfile
import zlib

MAX_FILE = 60 * 1024 * 1024
MAX_OUT = 40 * 1024 * 1024                     # 풀었을 때 크기 (압축 폭탄 막기)
MAX_LINES = 20000
SECONDS = 12                                   # 파일 하나에 쓰는 시간


class CantRead(Exception):
    """못 읽은 까닭 (화면에 그대로 보여 줄 글. 문서 내용은 넣지 않는다)."""


class Lines(list):
    """읽은 줄들. 일부만 읽었으면 note에 그 까닭."""
    note = ''


PICTURES = ('.png', '.jpg', '.jpeg', '.bmp', '.gif', '.tif', '.tiff', '.webp', '.heic')
KINDS = ('.hwp', '.hwpx', '.odt', '.pdf', '.html', '.htm', '.xlsx', '.xlsm', '.xls')


def read(path) -> list:
    ext = os.path.splitext(path)[1].lower()
    if ext not in KINDS:
        raise CantRead('그림 파일이라 읽지 못했어요' if ext in PICTURES else '읽지 않는 종류의 파일이에요')
    try:
        if os.path.getsize(path) > MAX_FILE:
            raise CantRead('파일이 너무 커요')
        until = time.monotonic() + SECONDS
        lines = {'.hwp': _hwp, '.hwpx': _hwpx, '.odt': _odt, '.pdf': _pdf, '.html': _html, '.htm': _html,
                 '.xlsx': _xlsx, '.xlsm': _xlsx, '.xls': _xls}[ext](path, until)
    except CantRead:
        raise
    except OSError:
        raise CantRead('파일을 열 수 없어요') from None
    except Exception:                          # 깨진 파일 등. 오류 글에 문서 내용이 섞일 수 있어 버린다
        raise CantRead('파일 내용을 읽을 수 없어요') from None
    out = Lines()
    out.note = getattr(lines, 'note', '') or ('내용이 많아서 앞부분만 읽었어요' if len(lines) > MAX_LINES else '')
    if ext in ('.hwp', '.hwpx', '.odt') and not ''.join(lines).strip():
        raise CantRead('글자가 없는 파일이에요')
    for l in lines[:MAX_LINES]:
        l = l.replace('\xa0', ' ').replace('\u3000', '  ')
        out.append(re.sub(r'[\u200b\ufeff\r\x00-\x08]', '', re.sub(r'[\ue000-\uf8ff\U000f0000-\U0010ffff]', '·', l)).rstrip())
    return out


def _check(until):
    if time.monotonic() > until:
        raise CantRead('내용이 많아서 끝까지 읽지 못했어요')


def _row(cells):
    """칸(줄 목록)들 → 탭으로 이은 한 줄. 표가 배치용(칸 하나 · 긴 글)이면 줄 그대로."""
    j = [' '.join(' '.join(x.split()) for x in c if x.strip()) for c in cells]
    if sum(map(bool, j)) > 1 and max(map(len, j)) <= 300:
        return ['\t'.join(j).rstrip('\t')]
    return [x for c in cells for x in c if x.strip()]


# ── hwp (한글 5.0) ─────────────────────────────────────────────
def _hwp_text(data):
    out, i, n = [], 0, len(data) // 2
    u = struct.unpack(f'<{n}H', data[:n * 2])
    while i < n:
        c = u[i]
        if c >= 32:
            out.append(c)
            i += 1
            continue
        if c == 10:
            out.append(10)
        elif c in (9, 30, 31):
            out.append(32)
        elif c == 24:
            out.append(45)
        i += 1 if c in (0, 10, 13) or c >= 24 else 8            # 나머지 제어 문자는 8칸을 차지한다
    return struct.pack(f'<{len(out)}H', *out).decode('utf-16-le', 'replace')


def _records(b):
    p = 0
    while p + 4 <= len(b):
        h, = struct.unpack_from('<I', b, p)
        p += 4
        size = h >> 20
        if size == 0xfff:
            if p + 4 > len(b):
                return
            size, = struct.unpack_from('<I', b, p)
            p += 4
        yield h & 0x3ff, (h >> 10) & 0x3ff, b[p:p + size]
        p += size


def _hwp(path, until):
    import olefile
    if not olefile.isOleFile(path):
        with open(path, 'rb') as f:
            head = f.read(4)
        if head == b'PK\x03\x04':              # 이름만 .hwp인 hwpx
            return _hwpx(path, until)
        raise CantRead('파일이 깨졌거나 보안 프로그램이 잠가 둔 파일이에요')
    out, stack = [], []

    def close():
        t, rows = stack.pop(), {}
        for (r, c), v in t['cells'].items():
            rows.setdefault(r, {})[c] = v
        dest = stack[-1]['cur'] if stack else out
        for r in sorted(rows):
            k = rows[r]
            dest.extend(_row([k.get(c, []) for c in range(min(max(k) + 1, 200))]))
    with olefile.OleFileIO(path) as o:
        if not o.exists('FileHeader'):
            raise CantRead('파일 내용을 읽을 수 없어요')
        flag, = struct.unpack_from('<I', o.openstream('FileHeader').read(), 36)
        if flag & 2:
            raise CantRead('암호가 걸린 파일이에요')
        if flag & 4:
            raise CantRead('배포용(보안) 문서라 읽을 수 없어요')
        total = 0
        for i in range(500):
            name = f'BodyText/Section{i}'
            if not o.exists(name):
                break
            b = o.openstream(name).read()
            if flag & 1:
                d = zlib.decompressobj(-15)
                b = d.decompress(b, MAX_OUT)
            total += len(b)
            if total > MAX_OUT:
                raise CantRead('파일이 너무 커요')
            for n, (tag, lv, d) in enumerate(_records(b)):
                if n % 2000 == 0:
                    _check(until)
                while stack and lv <= stack[-1]['lv']:
                    close()
                if tag == 71 and d[:4] == b' lbt':                       # 표 시작
                    stack.append({'lv': lv, 'cells': {}, 'cur': [], 'table': False})
                elif tag == 77 and stack:
                    stack[-1]['table'] = True
                elif tag == 72 and stack and stack[-1]['table'] and lv == stack[-1]['lv'] + 1 and len(d) >= 16:
                    c, r = struct.unpack_from('<HH', d, 8)               # 칸 자리 (열, 행)
                    stack[-1]['cur'] = stack[-1]['cells'].setdefault((r, c), [])
                elif tag == 67:
                    (stack[-1]['cur'] if stack else out).extend(_hwp_text(d).split('\n'))
            while stack:
                close()
    return out


# ── hwpx (한글 새 형식, XML) ───────────────────────────────────
def _tag(el):
    return el.tag.rsplit('}', 1)[-1] if isinstance(el.tag, str) else ''


def _hwpx_text(t):
    out = [t.text or '']
    for ch in t:
        n = _tag(ch)
        out.append('\n' if n == 'lineBreak' else ' ' if n in ('tab', 'nbSpace', 'fwSpace') else '-' if n == 'hyphen' else '')
        out.append(ch.tail or '')
    return ''.join(out)


def _hwpx_para(p, out):
    buf, boxes = [], []

    def walk(el):
        for ch in el:
            n = _tag(ch)
            if n == 't':
                buf.append(_hwpx_text(ch))
            elif n == 'tbl' or n == 'subList':
                boxes.append(ch)
            elif n not in ('secPr', 'linesegarray', 'header', 'footer', 'footNote', 'endNote', 'fieldBegin', 'fieldEnd'):
                walk(ch)
    walk(p)
    out.extend(''.join(buf).split('\n'))
    for b in boxes:
        if _tag(b) == 'subList':
            for q in b:
                if _tag(q) == 'p':
                    _hwpx_para(q, out)
            continue
        for tr in (x for x in b if _tag(x) == 'tr'):
            cells = {}
            for k, tc in enumerate(x for x in tr if _tag(x) == 'tc'):
                part, col = [], k
                for x in tc:
                    if _tag(x) == 'subList':
                        for q in x:
                            if _tag(q) == 'p':
                                _hwpx_para(q, part)
                    elif _tag(x) == 'cellAddr':
                        col = int(x.get('colAddr') or k)
                cells[min(col, 199)] = part
            if cells:
                out.extend(_row([cells.get(c, []) for c in range(max(cells) + 1)]))


def _hwpx(path, until):
    import doc_intake
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            if 'META-INF/manifest.xml' in names and z.getinfo('META-INF/manifest.xml').file_size < 10 ** 6 \
                    and b'encryption-data' in z.read('META-INF/manifest.xml'):
                raise CantRead('암호가 걸린 파일이에요')
            secs = sorted((n for n in names if re.fullmatch(r'Contents/section\d+\.xml', n)), key=lambda n: int(re.findall(r'\d+', n)[0]))
            if not secs:
                raise CantRead('파일 내용을 읽을 수 없어요')
            if sum(z.getinfo(n).file_size for n in secs) > MAX_OUT:
                raise CantRead('파일이 너무 커요')
            out = []
            for n in secs:
                _check(until)
                for p in doc_intake._xml(z, n):
                    if _tag(p) == 'p':
                        _hwpx_para(p, out)
            return out
    except zipfile.BadZipFile:
        raise CantRead('파일이 깨졌거나 보안 프로그램이 잠가 둔 파일이에요') from None


def _odt(path, until):
    import doc_intake
    try:
        return doc_intake._odt_lines(path)[0]
    except doc_intake.IntakeError as e:
        raise CantRead(str(e).rstrip('.')) from None


# ── pdf ────────────────────────────────────────────────────────
def _pdf(path, until):
    import logging
    import pypdf
    logging.getLogger('pypdf').setLevel(logging.CRITICAL)        # 경고에 문서 내용이 섞이지 않게
    r = pypdf.PdfReader(path)
    if r.is_encrypted and not r.decrypt(''):
        raise CantRead('암호가 걸린 파일이에요')
    out, blank = Lines(), []
    for i, page in enumerate(r.pages):
        if i >= 80:
            out.note = '앞의 80쪽만 읽었어요'
            break
        _check(until)
        text = page.extract_text() or ''
        if len(re.sub(r'\s', '', text)) < 10 and _has_picture(page):
            blank.append(i + 1)
        for l in text.split('\n'):   # 글자마다 떨어져 나온 빈칸 정리
            l = re.sub(r'(?<=[(（])\s+|\s+(?=[)）:])', '', re.sub(r'(?<=\S) {2,}', ' ', l))
            out.append(re.sub(r'(?<=[)）]) (?=까지)|(?<=\d) (?=[년월일](?![가-힣]))', '', l))
    if len(re.sub(r'\s', '', ''.join(out))) < 20:
        raise CantRead('스캔한 그림이라 읽지 못했어요')
    if blank and not out.note:
        out.note = f"{', '.join(map(str, blank[:5]))}{' 등' if len(blank) > 5 else ''}쪽은 그림이라 읽지 못했어요"
    return out


def _has_picture(page):
    try:
        x = page['/Resources'].get_object().get('/XObject')
        return any(o.get_object().get('/Subtype') == '/Image' for o in x.get_object().values()) if x else False
    except Exception:
        return False


# ── html ───────────────────────────────────────────────────────
def _html(path, until):
    from html.parser import HTMLParser
    with open(path, 'rb') as f:
        raw = f.read(MAX_OUT)
    m = re.search(rb'charset\s*=\s*["\']?\s*([\w-]+)', raw[:4096], re.I)
    text = None
    for enc in ([m.group(1).decode('ascii')] if m else []) + ['utf-8', 'cp949']:
        try:
            text = raw.decode({'euc-kr': 'cp949', 'ks_c_5601-1987': 'cp949'}.get(enc.lower(), enc))
            break
        except (UnicodeDecodeError, LookupError):
            continue
    if text is None:
        text = raw.decode('utf-8', 'replace')

    class P(HTMLParser):
        def __init__(self):
            super().__init__()
            self.out, self.buf, self.rows, self.skip = [], [], [], 0

        def line(self):
            t = ' '.join(''.join(self.buf).split())
            self.buf = []
            if t:
                (self.rows[-1][-1] if self.rows and self.rows[-1] else self.out).append(t)

        def handle_starttag(self, tag, attrs):
            if tag in ('script', 'style', 'head'):
                self.skip += 1
            elif tag == 'body':
                self.skip = 0
            elif tag == 'tr':
                self.line()
                self.rows.append([])
            elif tag in ('td', 'th'):
                self.line()
                if self.rows:
                    self.rows[-1].append([])
            elif tag in ('br', 'p', 'div', 'li', 'table', 'h1', 'h2', 'h3', 'h4'):
                self.line()

        def handle_endtag(self, tag):
            if tag in ('script', 'style', 'head'):
                self.skip = max(0, self.skip - 1)
            elif tag == 'tr' and self.rows:
                self.line()
                got = _row(self.rows.pop()) if self.rows[-1] else []
                (self.rows[-1][-1] if self.rows and self.rows[-1] else self.out).extend(got)
            elif tag in ('p', 'div', 'li', 'td', 'th', 'table', 'h1', 'h2', 'h3', 'h4'):
                self.line()

        def handle_data(self, d):
            if not self.skip:
                self.buf.append(d)
    p = P()
    for k in range(0, len(text), 100000):
        _check(until)
        p.feed(text[k:k + 100000])
    p.close()
    p.line()
    return p.out


# ── 엑셀 ───────────────────────────────────────────────────────
def _cell(v):
    import datetime
    if v is None:
        return ''
    if isinstance(v, datetime.datetime):
        t = f' {v.hour:02d}:{v.minute:02d}' if v.hour or v.minute else ''
        return f'{v.year}. {v.month}. {v.day}.{t}'
    if isinstance(v, datetime.date):
        return f'{v.year}. {v.month}. {v.day}.'
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return ' '.join(str(v).split())


def _sheet(rows, until):
    out = []
    for i, r in enumerate(rows):
        if i >= 3000:
            break
        if i % 200 == 0:
            _check(until)
        out.extend(_row([[_cell(v)] for v in list(r)[:60]]))
    return out


def _xlsx(path, until):
    import openpyxl
    try:
        with zipfile.ZipFile(path) as z:
            if sum(i.file_size for i in z.infolist() if i.filename.endswith('.xml')) > MAX_OUT:
                raise CantRead('파일이 너무 커요')
    except zipfile.BadZipFile:
        raise CantRead('암호가 걸렸거나 깨진 파일이에요') from None
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        out = []
        for ws in wb.worksheets[:20]:
            if ws.sheet_state == 'visible':
                out += _sheet(ws.iter_rows(values_only=True), until) + ['']
        return out
    finally:
        wb.close()


def _xls(path, until):
    import xlrd
    try:                                       # mmap으로 열면 읽은 뒤에도 파일이 잠겨 있어 Windows에서 옮길 수 없다
        wb = xlrd.open_workbook(path, on_demand=True, use_mmap=False)
    except xlrd.XLRDError as e:
        raise CantRead('암호가 걸린 파일이에요' if 'encrypt' in str(e).lower() else '파일 내용을 읽을 수 없어요') from None
    out = []
    with wb:
        for ws in list(wb.sheets())[:20]:
            def rows(ws=ws):
                for i in range(ws.nrows):
                    yield [xlrd.xldate_as_datetime(c.value, wb.datemode) if c.ctype == 3 and c.value >= 1 else c.value if c.ctype in (1, 2) else None
                           for c in ws.row(i)]
            out += _sheet(rows(), until) + ['']
    return out
