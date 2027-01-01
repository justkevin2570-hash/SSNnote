"""붙임을 읽은 뒤에는 파일을 놓아준다 — 앱이 잡고 있으면 Windows에서 「처리된 공문」으로 옮기지 못한다."""
import gc
import os
import struct

import pytest

import attach_read
import doc_folder


def _old_xls(path):
    """아주 작은 옛 엑셀 파일 (엑셀 97 형식, 칸 두 개). 내용이 파일 안에 이어져 있어 xlrd가 파일을 직접 잡는 모양."""
    def rec(kind, data=b''):
        return struct.pack('<HH', kind, len(data)) + data

    def label(col, text):
        return rec(0x204, struct.pack('<HHHHB', 0, col, 0, len(text), 0) + text)

    def book(at):
        return (rec(0x809, struct.pack('<HHHHII', 0x600, 5, 0, 1997, 0, 0))
                + rec(0x85, struct.pack('<IBBBB', at, 0, 0, 1, 0) + b'S') + rec(10))
    data = (book(len(book(0))) + rec(0x809, struct.pack('<HHHHII', 0x600, 16, 0, 1997, 0, 0))
            + label(0, b'name') + label(1, b'2027. 1. 5.') + rec(10)).ljust(4096, b'\0')
    free, end = 0xFFFFFFFF, 0xFFFFFFFE

    def entry(name, kind, child, start, size):
        n = name.encode('utf-16le')
        return (n.ljust(64, b'\0') + struct.pack('<HBBIII', len(n) + 2 if n else 0, kind, 1, free, free, child)
                + bytes(36) + struct.pack('<IQ', start, size))
    head = (b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1' + bytes(16) + struct.pack('<HHHHH', 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
            + struct.pack('<IIIIIIIII', 0, 1, 1, 0, 4096, end, 0, end, 0) + struct.pack('<I', 0) + struct.pack('<I', free) * 108)
    fat = [0xFFFFFFFD, end] + [3 + k for k in range(7)] + [end]                        # 0 = 이 표, 1 = 목록, 2~9 = 내용
    path.write_bytes(head + struct.pack('<128I', *(fat + [free] * (128 - len(fat))))
                     + entry('Root Entry', 5, 1, end, 0) + entry('Workbook', 2, free, 2, 4096) + entry('', 0, free, 0, 0) * 2 + data)


def _xlsx(path):
    import mimetypes
    if os.name != 'nt':
        mimetypes._winreg = None                # 다른 시험이 넣은 가짜 winreg를 읽지 않게
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active.append(['name', '2027. 1. 5.'])
    wb.save(path)


@pytest.mark.parametrize('ext, make', [('.xls', _old_xls), ('.xlsx', _xlsx)])
def test_file_can_be_moved_right_after_reading(tmp_path, ext, make):
    f = tmp_path / f'가나고등학교-1_첨부{ext}'
    make(f)
    gc.disable()                                # 우연히 정리되어 통과하지 않게
    try:
        assert attach_read.read(str(f))[0] == 'name\t2027. 1. 5.'
        if os.path.exists('/proc/self/maps'):
            with open('/proc/self/maps', encoding='utf-8', errors='replace') as m:
                assert f.name not in m.read()
        moved = doc_folder.finish([str(f)], str(tmp_path))
    finally:
        gc.enable()
    assert not f.exists() and os.path.isfile(moved.paths[str(f)])
