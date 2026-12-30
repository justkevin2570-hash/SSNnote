"""공문 본문: 긴 항목 줄의 둘째 줄을 내용 첫 글자에 맞춤 (보이는 위치만, 글자는 그대로)."""
import os
import sys
import unittest.mock as um

import pytest

from doc_format import hang_end

LONG = '2. 2027년 1~2월분 겸임 수업교사 수당 및 여비 재배정 신청서를 붙임과 같이 제출합니다.'


@pytest.mark.parametrize('line, head', [
    (LONG, '2. '), ('  가. 신청 내용: 수당', '  가. '), ('    1) 수당: 시수', '    1) '),
    ('붙임  1. 신청서 1부.', '붙임  1. '), ('붙임  신청서 1부.  끝.', '붙임  '), ('      2. 시간표 1부.', '      2. '),
    ('안녕하십니까?', ''), ('', ''), ('2027. 1. 4.(월)까지 제출', ''), ('붙임과 같이 제출합니다.', ''), ('2. ', ''),
])
def test_hang_end(line, head):
    assert line[:hang_end(line)] == head


@pytest.fixture
def ed(tmp_path, monkeypatch):
    pytest.importorskip('PyQt5')
    os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
    if sys.platform != 'win32':
        monkeypatch.setitem(sys.modules, 'winreg', um.MagicMock())
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from document_editor import PlainPasteDocEdit
    e = PlainPasteDocEdit()
    e.resize(320, 400)
    e.show()
    yield e, app
    e.close()


def _aligned(e, app, n):
    """n번째 문단: 넘어간 모든 줄이 내용 첫 글자와 같은 x에서 시작하는지."""
    app.processEvents()
    b = e.document().findBlockByNumber(n)
    lay = b.layout()
    assert lay.lineCount() > 1
    x = lay.lineAt(0).cursorToX(hang_end(b.text()))[0]
    return all(abs(lay.lineAt(i).cursorToX(lay.lineAt(i).textStart())[0] - x) < 1 for i in range(1, lay.lineCount()))


def test_wrapped_lines_line_up_and_text_is_untouched(ed):
    e, app = ed
    text = '\n'.join(['1. 관련: 가나다', LONG, '  가. ' + LONG[3:], '붙임  1. ' + LONG[3:], '      2. ' + LONG[3:]])
    e.setPlainText(text)
    assert all(_aligned(e, app, i) for i in (1, 2, 3, 4))
    assert e.toPlainText() == text and not e.document().isUndoAvailable()
    e.resize(260, 400)
    assert _aligned(e, app, 1)
    f = e.font()
    f.setPointSizeF(f.pointSizeF() * 1.5)                      # 글자 크기를 바꿔도 다시 맞춤
    e.setFont(f)
    assert all(_aligned(e, app, i) for i in (1, 2, 3, 4))


def test_typing_undo_redo(ed):
    from PyQt5.QtCore import Qt
    from PyQt5.QtTest import QTest
    e, app = ed
    QTest.keyClicks(e, '2. abc def ghi jkl mno pqr stu vwx yz abc def ghi jkl mno pqr stu vwx yz')
    assert _aligned(e, app, 0)
    full = e.toPlainText()
    seen = 0
    while e.document().isUndoAvailable():
        before = e.toPlainText()
        QTest.keyClick(e, Qt.Key_Z, Qt.ControlModifier)
        seen += 1
        assert e.toPlainText() != before, '글은 그대로인데 되돌리기만 한 번 쓰임'
    assert e.toPlainText() == '' and seen <= 4
    while e.document().isRedoAvailable():
        e.redo()
    assert e.toPlainText() == full and _aligned(e, app, 0)


def test_removing_the_number_removes_the_hang(ed):
    from PyQt5.QtGui import QTextCursor
    e, app = ed
    e.setPlainText(LONG)
    c = e.textCursor()
    c.setPosition(0)
    c.setPosition(3, QTextCursor.KeepAnchor)
    c.removeSelectedText()
    assert e.document().firstBlock().blockFormat().leftMargin() == 0
    e.undo()
    assert e.toPlainText() == LONG and _aligned(e, app, 0)
