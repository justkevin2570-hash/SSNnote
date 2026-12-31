"""공문 작성 창 디자인 고르기 (⋯ → 디자인): 포스트잇(기본) · 하늘하늘 + 단축키 · 상태 줄."""
import sys

import pytest

pytest.importorskip('PyQt5')


@pytest.fixture
def ed(tmp_path, monkeypatch):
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
    app.processEvents()
    yield w, de, db, app
    w.editor.clear()
    w.close()
    de.apply_design(de.DEFAULT_DESIGN)


def _menu_texts(w, monkeypatch):
    from PyQt5.QtWidgets import QMenu
    monkeypatch.setattr(QMenu, 'exec_', lambda self, *a: None)
    w._show_more_menu()
    top = [a.text() for a in w._more_menu.actions() if not a.isSeparator()]
    return top, {k: a.text() for k, a in w._design_actions.items()}


def test_default_is_note_and_menu_has_two_designs(ed, monkeypatch):
    w, de, db, app = ed
    assert w.design == 'note' and de.C.NAME == 'note' and de.C.SHOW_KEYS
    assert not hasattr(w, 'btn_help') and w.btn_more.isVisible()          # ? 단추 대신 ⋯ 메뉴
    top, designs = _menu_texts(w, monkeypatch)
    assert top == ['디자인', '사용 방법']
    assert designs['note'].startswith('✓') and '(기본)' in designs['note']
    assert '포스트잇' in designs['note']
    assert list(designs) == ['note', 'sky'] and designs['sky'].strip() == '하늘하늘'


def test_removed_designs_fall_back_to_note(ed):
    w, de, db, app = ed
    for old in ('paper', 'base'):                                         # 없어진 결재판 · 처음을 고른 PC
        db.set_setting(de.DESIGN_KEY, old)
        assert de.current_design() == 'note' and de.apply_design(old) == 'note'


def test_texts_changed(ed):
    w, de, db, app = ed
    assert w.ref_input.placeholderText() == '' and w.title_input.placeholderText() == ''
    assert w.btn_start_capture.toolTip().startswith('공문 캡처')
    assert '공문 캡처' in w.lbl_hint.text() and '받은 공문' not in w.lbl_hint.text()


def test_switch_keeps_text_and_is_remembered(ed):
    w, de, db, app = ed
    w.title_input.setText('2026학년도 진로 특강 운영 계획')
    w._start_go()
    w.editor.setPlainText('1. 본문입니다.')
    w.set_design('sky')
    assert de.C.NAME == 'sky' and db.get_setting(de.DESIGN_KEY) == 'sky' and de.current_design() == 'sky'
    assert w.title_input.text() == '2026학년도 진로 특강 운영 계획' and w.editor.toPlainText() == '1. 본문입니다.'
    assert w._mode == 'edit' and not w.editor.rule_color and w.lbl_ask.text() == '부탁'
    from PyQt5.QtGui import QFontInfo
    assert QFontInfo(w.btn_save_exit.font()).family() == 'Jua'             # 큰 단추: 앱에 넣은 둥근 글꼴로 실제로 그려짐
    for b in (w.btn_copy, w.btn_doc_type, w.btn_attach):
        b.ensurePolished()
        assert QFontInfo(b.font()).family() == 'Pretendard'                # 작은 단추: ㄹ · ㅌ 받침이 뭉개지지 않게
    assert QFontInfo(w.editor.font()).family() != 'Jua'                    # 본문은 읽기 편한 글꼴 그대로
    w.set_design('note')
    assert w.editor.rule_color and not w.btn_save_exit._kbd.isHidden() and w.step_box.isHidden()


def test_doc_steps():
    import document_editor as de
    f = de._doc_steps
    assert f('', '', '', 0, False) == (0, '다음은 공문 제목이에요')
    assert f('제목', '', '', 0, False)[0] == 1 and '관련 번호' in f('제목', '', '', 0, False)[1]
    assert f('제목', '', '본문', 0, False) == (4, '저장하면 끝이에요')        # 관련 번호는 없어도 됨
    assert f('제목', '번호', '본문', 2, False) == (3, '다음은 공문 다듬기예요 — 고칠 곳 2곳')
    assert f('제목', '번호', '본문', 0, True) == (5, '저장까지 다 했어요!')


def test_progress_bar_and_messages(ed):
    w, de, db, app = ed
    w.set_design('sky')
    w.title_input.setText('제목')
    w._enter_edit(generate=False)
    w.editor.setPlainText('1. 본문입니다.  끝.')
    w._refresh_format_check()
    assert w.lbl_step.text() == '4 / 5'
    w.statusBar().showMessage('저장되었습니다.')
    assert w.step_box.isHidden() and w._msg_timer.isActive()               # 알림이 먼저, 잠시 뒤 막대
    w._message_done()
    assert not w.statusBar().currentMessage() and not w.step_box.isHidden()
    w.statusBar().showMessage('오류: 연결 실패')
    w._msg_timer.stop()
    w._message_done()
    assert w.statusBar().currentMessage()                                  # 잘 안 됐다는 알림은 남아 있음
    w._refresh_format_check()
    assert not w.statusBar().currentMessage()                              # 글을 고치면 지움
    w.save_document()
    assert w.lbl_step.text() == '5 / 5'


def test_jua_is_packed():
    import os
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    spec = open(os.path.join(root, 'SSNnote.spec'), encoding='utf-8').read()
    for name in ('Jua-Regular.ttf', 'Jua-OFL.txt'):
        assert name in spec and os.path.exists(os.path.join(root, 'assets', 'font', name))


def test_window_width_stays_when_expanding(ed):
    w, de, db, app = ed
    from PyQt5.QtTest import QTest
    for name in ('note', 'sky'):
        w.set_design(name)
        w.title_input.setText('2026학년도 진로 특강 운영 계획')
        width0 = w.width()
        w._start_go()
        QTest.qWait(350)
        assert w.width() == width0, name                 # 펼쳐도 가로폭은 그대로 (도구줄이 늘 들어감)
        w.editor.clear()
        w._enter_start()


def test_shortcuts(ed, monkeypatch):
    w, de, db, app = ed
    from PyQt5.QtCore import Qt
    from PyQt5.QtTest import QTest
    w.activateWindow()
    w.title_input.setText('제목')
    w.ref_input.setText('교무부-7')
    w._start_go()
    w.editor.setPlainText('본문 글')
    w.editor.setFocus()
    app.processEvents()
    keys = {sc.key().toString(): sc for sc in w._shortcuts}
    assert set(keys) == {'Ctrl+1', 'Ctrl+2', 'Ctrl+3', 'Ctrl+N', 'Ctrl+O', 'Ctrl+R', 'Ctrl+L', 'Ctrl+S', 'Ctrl+E'}
    for key, want in (('Ctrl+1', '제목'), ('Ctrl+2', '교무부-7'), ('Ctrl+3', '본문 글')):
        keys[key].activated.emit()
        assert app.clipboard().text() == want
    keys['Ctrl+L'].activated.emit()                   # AI가 꺼져 있으면 요청 칸이 막혀 있어 그대로
    saved = []
    monkeypatch.setattr(w, 'save_and_close', lambda: saved.append(1))
    keys['Ctrl+S'].activated.emit()
    assert saved == [1]
    QTest.keyClick(w.editor, Qt.Key_1, Qt.ControlModifier)   # 본문에 커서가 있어도 단축키가 먹힘
    assert app.clipboard().text() == '제목'


def test_status_count(ed):
    w, de, db, app = ed
    w.editor.setPlainText('가나다\n라마')
    assert w._lbl_count.text() == '본문 2줄 · 5자'
    w.editor.clear()
    assert w._lbl_count.text() == '본문 0줄 · 0자'


def _ratio(a, b):
    def lum(h):
        r, g, b_ = (int(h[i:i + 2], 16) / 255 for i in (1, 3, 5))
        f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
        return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b_)
    la, lb = sorted((lum(a), lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


@pytest.mark.parametrize('name', ['note', 'sky'])
def test_text_contrast(name):
    import document_editor as de
    de.apply_design(name)
    C = de.C
    try:
        for fg, bg in ((C.TEXT, C.BG), (C.MUTED, C.BG), (C.BODY, C.SURFACE), (C.SAVED_TEXT, C.SAVED_BG),
                       (C.KBD_TEXT, C.KBD_BG), (C.ACCENT, C.SURFACE)):
            assert _ratio(fg, bg) >= 4.5, (name, fg, bg)
        # 단추 · 머리줄의 굵고 큰 글자: 하늘하늘은 밝은 색 바탕이라 3배 이상이면 됨
        need = 3 if name == 'sky' else 4.5
        for fg, bg in ((C.HEADER_TEXT or C.TEXT, C.HEADER), (C.HEADER_SUB or C.MUTED, C.HEADER), ('#FFFFFF', C.PRIMARY)):
            assert _ratio(fg, bg) >= need, (name, fg, bg)
    finally:
        de.apply_design(de.DEFAULT_DESIGN)


def test_editor_hint_while_ai_writes(ed, monkeypatch):
    w, de, db, app = ed

    class FakeThread:
        def __init__(self, *a, **k):
            from unittest.mock import MagicMock
            self.new_text_signal = MagicMock()
            self.finished_signal = MagicMock()
            self.error_signal = MagicMock()

        def isRunning(self):
            return False

        def start(self):
            pass
    monkeypatch.setattr(de, 'AiStreamThread', FakeThread)
    w._start_ai('요청', structured=True)
    assert w.editor.placeholderText() == de.EDITOR_HINT_BUSY       # AI가 쓰는 동안
    w._on_finished('1. 관련: 교무-1', w._ai_gen)
    assert w.editor.placeholderText() == de.EDITOR_HINT            # 끝나면 원래 안내


def test_capture_hint_says_what_was_found(ed):
    w, de, db, app = ed
    w._cap_got = {'title': False, 'ref': False}
    w._on_analyzed('', '')
    w._on_panel_status('', 'done')
    assert '찾지 못했어요' in w.lbl_hint.text()
    w._cap_got = {'title': False, 'ref': False}
    w._on_analyzed('2026 진로 특강 계획', '')
    w._on_panel_status('', 'done')
    assert '✓ 공문 제목을 채웠어요.' in w.lbl_hint.text() and '관련 번호' not in w.lbl_hint.text()
    w._cap_got = {'title': False, 'ref': False}
    w._on_analyzed('제목', '교무부-1(2026. 11. 1.)')
    w._on_panel_status('', 'done')
    assert '✓ 공문 제목을 채웠어요.' in w.lbl_hint.text() and '✓ 관련 번호를 채웠어요.' in w.lbl_hint.text()
