"""공문 작성 창 — [공문 다듬기 N] 단추 · 서식 고치기 · Ctrl+Z."""
import pytest

pytest.importorskip('PyQt5')


@pytest.fixture
def win(tmp_path, monkeypatch):
    import sys
    from unittest.mock import MagicMock
    sys.modules.setdefault('winreg', MagicMock())
    import db
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'ssnnote.db'))
    db.init_db()
    monkeypatch.setenv('APPDATA', str(tmp_path))
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    import ai_client
    monkeypatch.setattr(ai_client, 'load_ai_mode', lambda: 'none')
    import document_editor as de
    monkeypatch.setattr(de, 'load_ai_mode', lambda: 'none')
    monkeypatch.setattr(de.DocumentEditorWindow, '_STATE_FILE', str(tmp_path / 'st.json'))
    w = de.DocumentEditorWindow()
    w.show()
    w._enter_edit(generate=False)
    app.processEvents()
    yield w
    w.editor.clear()
    w.close()


BAD = '1. 관련: 학교교육계획\n2. 다음과같이 운영하고자합니다.\n  가. 일시: 2026.12.10(목) 13:00~16:30\n  다. 장소: 본교'


def test_button_counts_issues(win):
    win.editor.setPlainText(BAD)
    win._refresh_format_check()
    n = len(win._format_issues)
    assert n >= 5
    assert win.btn_check.text() == f'공문 다듬기 {n}'
    assert win.btn_check.isVisibleTo(win)


def test_apply_fixes_every_issue_and_undo_once(win, monkeypatch):
    import document_editor as de
    monkeypatch.setattr(de.PolishDialog, 'exec_', lambda self: de.QDialog.Accepted)
    win.editor.setPlainText(BAD)
    win._key_polish()
    text = win.editor.toPlainText()
    assert '다음과 같이 운영하고자 합니다.' in text and '2026. 12. 10.(목) 13:00 ~ 16:30' in text
    assert '  나. 장소: 본교  끝.' in text
    win._refresh_format_check()
    assert win._format_issues == [] and win.btn_check.text() == '공문 다듬기'
    win.editor.undo()
    assert win.editor.toPlainText() == BAD


# ── 항목 기호 자동 입력 (실제 키) ──
def _key(win, key, mods=None):
    from PyQt5.QtCore import Qt
    from PyQt5.QtTest import QTest
    QTest.keyClick(win.editor, key, mods if mods is not None else Qt.NoModifier)


def _set(win, text):
    from PyQt5.QtGui import QTextCursor
    win.editor.setPlainText(text)
    win.editor.moveCursor(QTextCursor.End)
    win.editor.setFocus()


def test_enter_tab_shift_tab_keys(win):
    from PyQt5.QtCore import Qt
    _set(win, '2. 운영합니다.\n  가. 일시')
    _key(win, Qt.Key_Return)
    assert win.editor.toPlainText().endswith('\n  나. ')
    _key(win, Qt.Key_Tab)
    assert win.editor.toPlainText().endswith('\n    1) ')
    win.editor.insertPlainText('준비물')             # (QTest는 한글 글자를 못 침)
    _key(win, Qt.Key_Backtab, Qt.ShiftModifier)
    assert win.editor.toPlainText().endswith('\n  나. 준비물')
    win.editor.undo()                                 # 한 번에 그 전으로
    assert win.editor.toPlainText().endswith('\n    1) 준비물')


def test_enter_on_plain_line_is_normal(win):
    from PyQt5.QtCore import Qt
    _set(win, '그냥 문장')
    _key(win, Qt.Key_Return)
    assert win.editor.toPlainText() == '그냥 문장\n'


def test_backspace_join_renumbers(win):
    from PyQt5.QtCore import Qt
    from PyQt5.QtGui import QTextCursor
    from PyQt5.QtWidgets import QApplication
    _set(win, '  가. 하나\n  나. 둘\n  다. 셋')
    cur = win.editor.textCursor()                    # 「나. 둘」 줄을 통째로 지움
    cur.setPosition(len('  가. 하나'))
    cur.setPosition(len('  가. 하나\n  나. 둘'), QTextCursor.KeepAnchor)
    win.editor.setTextCursor(cur)
    _key(win, Qt.Key_Backspace)
    QApplication.processEvents()
    assert win.editor.toPlainText() == '  가. 하나\n  나. 셋'
