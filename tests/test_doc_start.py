"""공문 작성: 작은 시작 창(제목 · 관련 번호 · 종류 · 붙임 · 저장한 공문 · [공문 작성]) → 작성 화면으로 펼치기."""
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


def test_opens_as_small_start_window(ed):
    w, de, db, app = ed
    assert w._mode == 'start' and w.start_page.isVisible() and not w.fold.isVisible()
    assert w.width() <= 720 and w.height() < 260
    assert w.title_input.placeholderText() == '' and [k.text() for k in w._form_keys] == ['공문 제목', '관련 번호']
    assert w.btn_start_go.text() == '공문 작성' and w.btn_past.text() == '저장한 공문'
    assert w.btn_start_capture.isHidden() and w.btn_past.objectName() == 'SavedDocs'   # 캡처 단추 없음 (단축키로)
    assert 'Ctrl' in w.lbl_hint.text() and 'Shift' in w.lbl_hint.text()          # 안내 줄: 캡처 단축키
    assert w.start_page.isAncestorOf(w.title_input) and w.start_page.isAncestorOf(w.ref_input)


def test_enter_with_title_expands_and_drafts(ed):
    w, de, db, app = ed
    w._on_return()                                    # 제목이 비면 펼치지 않음
    assert w._mode == 'start'
    w.title_input.setText('2026학년도 진로 특강 운영 계획')
    width0, top0 = w.width(), w.y()
    w._on_return()
    assert w._mode == 'edit' and w.fold.isVisible() and w.start_page.isVisible()   # 위쪽은 그대로, 아래가 펼쳐짐
    assert '진로 특강' in w.editor.toPlainText()          # 뼈대 초안이 들어감
    from PyQt5.QtTest import QTest
    QTest.qWait(400)
    assert w.width() == width0 and w.height() >= 420      # 같은 가로폭으로 아래로
    assert w.btn_start_go.text() == '다시 초안'


def test_new_document_returns_to_start(ed, monkeypatch):
    w, de, db, app = ed
    w.title_input.setText('제목')
    w._start_go()
    w.editor.setPlainText('직접 쓴 글')
    from PyQt5.QtWidgets import QMessageBox
    monkeypatch.setattr(QMessageBox, 'exec_', lambda self: 0)
    monkeypatch.setattr(QMessageBox, 'clickedButton', lambda self: next(b for b in self.buttons() if b.text() == '저장 안 함'))
    w._new_document()
    assert w._mode == 'start' and not w.title_input.text() and not w.editor.toPlainText()


def test_attach_button_and_copy_buttons(ed):
    w, de, db, app = ed
    w.spin_attach.setValue(0)
    assert w.btn_attach.text().startswith('붙임 없음')
    w.spin_attach.setValue(2)
    assert w.btn_attach.text().startswith('붙임 2')
    w.title_input.setText('제목')
    w.show()
    app.processEvents()
    assert w._mode == 'start' and w.btn_copy_title.isVisible()   # 펼치기 전 작은 창에서도 복사 단추
    assert not w.btn_copy_ref.isVisible()                        # 빈 칸이면 숨김
    w._copy_title()
    assert app.clipboard().text() == '제목'
    w._start_go()
    # 제목 · 관련 번호는 칸 바로 옆 [복사] (칸이 비면 숨김), 본문은 위 도구줄 [본문 복사]
    assert w.btn_copy_title.isVisible() and not w.btn_copy_ref.isVisible() and w.btn_copy.isVisible()
    w.ref_input.setText('교무부-1')
    assert w.btn_copy_ref.isVisible()
    w._copy_title()
    assert w.btn_copy_title.text() == '복사됨' and app.clipboard().text() == '제목'
    w._copy_ref()
    assert w.btn_copy_ref.text() == '복사됨' and app.clipboard().text() == '교무부-1'


def test_past_documents_load_with_year_bump(ed, monkeypatch):
    w, de, db, app = ed
    db.save_official_document('2020학년도 진로 특강 계획', '진로과-1', '1. 2020학년도 진로 특강을 합니다.', 'general')
    dlg = de.PastDocumentsDialog()
    assert dlg.list.count() == 1
    dlg.search.setText('없는 제목')
    assert dlg.list.count() == 0
    dlg.close()

    class Fake:
        def __init__(self, parent=None):
            self.chosen = db.get_official_documents()[0]

        def exec_(self):
            return de.QDialog.Accepted
    monkeypatch.setattr(de, 'PastDocumentsDialog', Fake)
    from PyQt5.QtWidgets import QMessageBox
    monkeypatch.setattr(QMessageBox, 'question', lambda *a, **k: QMessageBox.Yes)
    w._open_past_documents()
    old, new = de._school_year_bump('2020학년도')
    assert w._mode == 'edit' and f'{new}학년도' in w.title_input.text()
    assert f'{new}학년도 진로 특강' in w.editor.toPlainText() and w.ref_input.text() == '진로과-1'


def test_school_year_bump():
    import document_editor as de
    assert de._school_year_bump('글') == (None, None)
    assert de._school_year_bump('2099학년도') == (None, None)
    old, new = de._school_year_bump('2019학년도 · 2020학년도')
    assert old == 2020 and new > 2020


def test_capture_in_start_stays_folded(ed, monkeypatch):
    """접힌 시작 창에서 캡처해도 펼치지 않고, 안내 줄에 진행 상태만. [공문 작성]을 눌러야 펼쳐진다."""
    w, de, db, app = ed
    from PyQt5.QtGui import QPixmap
    monkeypatch.setattr(de, 'load_ai_mode', lambda: 'claude')
    monkeypatch.setattr(w.panel, '_analyze', lambda: None)
    w._overlay = type('O', (), {'region_captured': type('S', (), {'disconnect': lambda self: None})()})()
    monkeypatch.setattr(w, '_restore_after_capture', lambda: None)
    w._on_capture_complete(QPixmap(20, 20))
    assert w._mode == 'start' and not w.fold.isVisible() and '읽는 중' in w.lbl_hint.text()
    w._quick_fill_from_ocr('수신 각 학교장\n제목 2학기 진로교육 운영 계획 제출\n진로교육과-1234 (2026. 11. 10.)')
    assert w.title_input.text() == '2학기 진로교육 운영 계획 제출'           # AI를 기다리지 않고 바로
    assert w.ref_input.text() == '진로교육과-1234(2026. 11. 10.)' and w._mode == 'start'
    w._on_analyzed('2학기 진로교육 운영 계획 제출(정정)', '진로교육과-1234(2026. 11. 10.)')
    assert w.title_input.text() == '2학기 진로교육 운영 계획 제출(정정)'      # AI 결과로 고침
    w._quick_fill_from_ocr('제목 늦게 온 글자 인식')                       # AI가 먼저 끝났으면 덮지 않음
    assert w.title_input.text() == '2학기 진로교육 운영 계획 제출(정정)'
    w.panel._set_status('분석 완료', 'done')
    assert '채웠어요' in w.lbl_hint.text() and w._mode == 'start'
    monkeypatch.setattr(de, 'load_ai_mode', lambda: 'none')      # 초안은 AI 없이 (시험 중 AI 스레드를 띄우지 않게)
    w._start_go()
    assert w._mode == 'edit' and not w.panel.isVisible()            # 받은 공문 요약 칸은 없음


def test_quick_fields():
    import document_editor as de
    assert de._quick_fields('') == ('', '')
    t, n = de._quick_fields('제목: 학부모 상담 주간 운영 안내\n중 등 교 육 과-56 7 8(2026.3.2.)')
    assert t == '학부모 상담 주간 운영 안내' and n == '중등교육과-5678(2026. 3. 2.)'
    assert de._quick_fields('아무 글자')[0] == ''                       # 「제목」 줄이 없으면 제목은 비움


def test_quick_fields_drops_labels():
    import document_editor as de
    assert de._quick_fields('관련 교육과정과-12873(2026. 11. 18.)')[1] == '교육과정과-12873(2026. 11. 18.)'
    assert de._quick_fields('시행  교육과정과-12873 (2026. 11. 18.)')[1] == '교육과정과-12873(2026. 11. 18.)'
    assert de._quick_fields('관련과-12(2026. 1. 2.)')[1] == '관련과-12(2026. 1. 2.)'      # 부서 이름은 그대로


def test_ai_fail_hint_when_fields_filled(ed, monkeypatch):
    """AI가 못 읽어도 PC 글자 인식으로 칸을 채웠으면 「못 읽었어요」 대신 채운 칸을 알려 준다 (순서 상관없이)."""
    w, de, db, app = ed
    from PyQt5.QtGui import QPixmap
    monkeypatch.setattr(de, 'load_ai_mode', lambda: 'claude')
    monkeypatch.setattr(w.panel, '_analyze', lambda: None)
    monkeypatch.setattr(w, '_restore_after_capture', lambda: None)
    w._overlay = None
    # ① PC 글자 인식이 먼저 채우고 AI가 실패
    w._on_capture_complete(QPixmap(20, 20))
    w._quick_fill_from_ocr('제목 2학기 진로교육 운영 계획 제출\n진로교육과-1234 (2026. 11. 10.)')
    w._on_panel_status('분석 실패', 'error')
    assert '읽지 못했어요' not in w.lbl_hint.text() and '채웠어요' in w.lbl_hint.text()
    # ② AI가 먼저 실패하고 PC 글자 인식이 나중에 채움
    w.title_input.clear()
    w.ref_input.clear()
    w._on_capture_complete(QPixmap(20, 20))
    w._on_panel_status('분석 실패', 'error')
    assert '읽지 못했어요' in w.lbl_hint.text()
    w._quick_fill_from_ocr('진로교육과-1234 (2026. 11. 10.)')
    assert '관련 번호를 채웠어요' in w.lbl_hint.text() and '읽지 못했어요' not in w.lbl_hint.text()


def test_ai_done_without_fields_then_slow_ocr_fills(ed, monkeypatch):
    """AI는 성공했지만 제목·번호를 못 찾았고, PC 글자 인식이 늦게 채우면 「찾지 못했어요」가 남지 않는다."""
    w, de, db, app = ed
    from PyQt5.QtGui import QPixmap
    monkeypatch.setattr(de, 'load_ai_mode', lambda: 'claude')
    monkeypatch.setattr(w.panel, '_analyze', lambda: None)
    monkeypatch.setattr(w, '_restore_after_capture', lambda: None)
    w._overlay = None
    w._on_capture_complete(QPixmap(20, 20))
    w._on_analyzed('2학기 진로교육 운영 계획', '')       # AI는 제목만 찾음
    w._on_panel_status('분석 완료', 'done')
    assert '번호' not in w.lbl_hint.text()
    w._quick_fill_from_ocr('제목 엉뚱한 줄\n진로교육과-1234 (2026. 11. 10.)')
    assert w.title_input.text() == '2학기 진로교육 운영 계획'     # AI가 찾은 제목은 그대로
    assert '진로교육과-1234' in w.ref_input.text()
    assert '관련 번호를 채웠어요' in w.lbl_hint.text()
    # AI가 아무것도 못 찾은 경우
    w.title_input.clear(); w.ref_input.clear()
    w._on_capture_complete(QPixmap(20, 20))
    w._on_analyzed('', '')
    w._on_panel_status('분석 완료', 'done')
    assert '찾지 못했어요' in w.lbl_hint.text()
    w._quick_fill_from_ocr('진로교육과-1234 (2026. 11. 10.)')
    assert '관련 번호를 채웠어요' in w.lbl_hint.text() and '찾지 못했어요' not in w.lbl_hint.text()


def test_copy_body_is_plain_text_only(ed):
    w, de, db, app = ed
    from PyQt5.QtWidgets import QApplication
    w.editor.setPlainText('1. 관련: 교육부\n2. 다음과같이 안내합니다.  끝.')
    w._copy_body()
    md = QApplication.clipboard().mimeData()
    assert md.text().startswith('1. 관련')
    assert not md.hasHtml()                         # 서식을 담으면 에듀파인이 굴림 10으로 고정함
    assert '서식 고칠 점' in w.lbl_hint.text()      # 「다음과같이」 띄어쓰기 → 복사는 하고 알려만 줌


def test_past_dialog_samples_tab(ed):
    w, de, db, app = ed
    from PyQt5.QtWidgets import QApplication
    dlg = de.PastDocumentsDialog()
    dlg._set_mode('samples')
    import doc_examples
    assert dlg.list.count() == len(doc_examples.EXAMPLES) and dlg.b_ok.text() == '이걸로 시작'
    dlg.search.setText('협조')
    assert 0 < dlg.list.count() < len(doc_examples.EXAMPLES)
    assert dlg.preview.toPlainText().startswith('1. 관련')
    dlg._copy_sample()
    assert QApplication.clipboard().text() == dlg.preview.toPlainText()
    dlg._accept()
    assert dlg.chosen['sample'] and dlg.chosen['content']


def _x_of(editor, line_no, ch):
    """본문 line_no번째 줄에서 글자 ch가 놓인 가로 위치(픽셀)."""
    from PyQt5.QtGui import QTextCursor
    block = editor.document().findBlockByNumber(line_no)
    cur = QTextCursor(block)
    cur.setPosition(block.position() + block.text().index(ch))
    return editor.cursorRect(cur).x()


def test_six_spaces_line_up_under_attach_number(ed):
    """「붙임  1.」 아래 스페이스 6칸 + 「2.」가 「1.」과 같은 세로줄 (한글 1자 = 스페이스 2칸)."""
    w, de, db, app = ed
    w._enter_edit(generate=False)
    w.editor.setPlainText('붙임  1. 계획 1부.\n      2. 사진 1부.  끝.')
    w.show()
    app.processEvents()
    assert abs(_x_of(w.editor, 0, '1') - _x_of(w.editor, 1, '2')) <= 1


def test_attach_count_change_updates_body(ed):
    w, de, db, app = ed
    w._enter_edit(generate=False)
    w._replace_body('2. 보고합니다.\n\n붙임  결과 1부.  끝.')
    w.spin_attach.setValue(3)
    assert w.editor.toPlainText().endswith('붙임  1. 결과 1부.\n      2. 1부.\n      3. 1부.  끝.')
    w.spin_attach.setValue(0)                     # 내용이 적힌 첫 항목은 남김
    assert w.editor.toPlainText().endswith('붙임  결과 1부.  끝.')


def test_template_follows_attach_count(ed):
    w, de, db, app = ed
    import doc_attach
    for kind in ('general', 'result_report', 'recruit', 'recruit_result', 'purchase', 'submit'):
        for n in (0, 1, 2, 5):
            t = de._get_template('2026학년도 행사 운영 계획', kind, '', n)
            assert doc_attach.count(t) == n, (kind, n, t)
            assert t.rstrip().endswith('끝.'), (kind, n)
