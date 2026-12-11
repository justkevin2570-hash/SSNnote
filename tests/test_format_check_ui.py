"""공문 작성 창 — 서식 검사 단추 · 오른쪽 칸 · 고치기 · Ctrl+Z."""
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
    assert win.btn_check.text() == f'서식 검사 {n}'
    assert win.btn_check.isVisibleTo(win)


def test_panel_toggle_highlights_and_fix_all_undo(win):
    win.editor.setPlainText(BAD)
    win._toggle_format_check()
    assert win.check_panel.isVisible()
    assert len(win.check_panel.items) == len(win._format_issues)
    assert len(win.editor.extraSelections()) >= 4
    win._format_fix(win._format_issues)
    text = win.editor.toPlainText()
    assert '다음과 같이 운영하고자 합니다.' in text
    assert '2026. 12. 10.(목) 13:00 ~ 16:30' in text
    assert '  나. 장소: 본교  끝.' in text
    assert win._format_issues == []
    assert win.check_panel.lbl_empty.isVisibleTo(win.check_panel)
    win.editor.undo()                                 # 한 번에 원래대로
    assert win.editor.toPlainText() == BAD
    win._toggle_format_check()
    assert not win.check_panel.isVisible()
    assert win.editor.extraSelections() == []


def test_fix_one_and_jump(win):
    win.editor.setPlainText(BAD)
    win._toggle_format_check()
    first = win._format_issues[0]
    win._format_jump(first)
    assert win.editor.textCursor().position() == first.where[0]
    assert win.check_panel.current == 0
    win._format_fix([first])
    assert len(win._format_issues) >= 1
    assert win.editor.toPlainText() != BAD


def test_stale_text_is_rechecked(win):
    win.editor.setPlainText(BAD)
    win._toggle_format_check()
    issues = list(win._format_issues)
    win.editor.setPlainText('2026.12.10  끝.')
    win._format_fix(issues)                           # 옛 자리로 고치지 않음
    assert win.editor.toPlainText() == '2026.12.10  끝.'
