"""공문 선택 부분 다듬기 — 비교·개인정보 되살리기 (doc_polish), 창에서 적용·되돌리기 (document_editor)."""
import json
import pytest

from doc_polish import (POLISH_SYSTEM, build_polish_prompt, changed_facts, diff_spans, leftover_masks, restore_masked)

pytest.importorskip('PyQt5')

_APP = None


def test_diff_marks_only_changed_words():
    left, right = diff_spans('가 나 다 라', '가 나 X 라')
    assert [('가 나 다 라'[s:e]) for s, e in left] == ['다']
    assert [('가 나 X 라'[s:e]) for s, e in right] == ['X']


def test_diff_ignores_identical_text():
    assert diff_spans('본문 그대로', '본문 그대로') == ([], [])


def test_restore_puts_back_masked_values_only():
    original = '연락처 010-1234-5678 입니다.'
    masked = '연락처 010-****-5678 입니다.'
    polished = '연락처 010-****-5678 임.'
    text, ok = restore_masked(polished, original, masked)
    assert ok and text == '연락처 010-1234-5678 임.'


def test_restore_refuses_when_word_count_differs():
    assert restore_masked('x', '가 나 다', '가 나') == ('x', False)


def test_leftover_mask_detection():
    assert leftover_masks('김○○ 학생') and leftover_masks('010-****-1234')
    assert not leftover_masks('정상 글입니다.')


def test_prompt_keeps_rules_notes_and_examples():
    assert '○○' in POLISH_SYSTEM and '마크다운' in POLISH_SYSTEM and '공문 문체' in POLISH_SYSTEM
    p = build_polish_prompt('교무회의를 개최함', '[작성 규칙] 시간은 24시간제', '[예시 1] 제목: 회의')
    assert '[작성 규칙]' in p and '[예시 1]' in p and '[다듬을 글]\n교무회의를 개최함' in p
    assert '다듬은 글만 출력' in p


# ── 창 동작 ───────────────────────────────────────────────────────

class _Signal:
    def __init__(self):
        self._subs = []

    def connect(self, fn):
        self._subs.append(fn)

    def emit(self, *args):
        for fn in self._subs:
            fn(*args)


@pytest.fixture
def win(tmp_path, monkeypatch):
    global _APP
    from PyQt5.QtWidgets import QApplication
    _APP = QApplication.instance() or QApplication([])
    import db
    import ai_client as ai
    import document_editor as de
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'ssnnote.db'))
    db.init_db()
    monkeypatch.setattr(ai, 'APPDATA_DIR', str(tmp_path))
    monkeypatch.setattr(ai, 'AI_MODE_FILE', str(tmp_path / 'ai_mode.txt'))
    ai.save_ai_mode('claude_code')
    monkeypatch.setattr(de.DocumentEditorWindow, '_STATE_FILE', str(tmp_path / 'state.json'))
    w = de.DocumentEditorWindow()
    yield w
    w.close()


class _FakeAI:
    """AiStreamThread 대신 쓰는 가짜: start()에서 바로 답을 보낸다. reply=None이면 답하지 않는다."""
    reply = ''
    seen = []

    def __init__(self, prompt, system=None, structured=False):
        _FakeAI.seen.append((prompt, system, structured))
        self.finished_signal = _Signal()
        self.error_signal = _Signal()
        self.new_text_signal = _Signal()

    def start(self):
        if _FakeAI.reply is not None:
            self.finished_signal.emit(_FakeAI.reply)

    def isRunning(self):
        return False

    def stop(self):
        pass


@pytest.fixture
def fake_ai(monkeypatch):
    import document_editor as de
    _FakeAI.reply, _FakeAI.seen = '', []
    monkeypatch.setattr(de, 'AiStreamThread', _FakeAI)
    accept = {'ok': True}
    monkeypatch.setattr(de.PolishDialog, 'exec_', lambda self: de.QDialog.Accepted if accept['ok'] else de.QDialog.Rejected)
    return accept


def _select(win, text):
    doc = win.editor.toPlainText()
    start = doc.index(text)
    from PyQt5.QtGui import QTextCursor
    cur = win.editor.textCursor()
    cur.setPosition(start)
    cur.setPosition(start + len(text), QTextCursor.KeepAnchor)
    win.editor.setTextCursor(cur)
    return start


def test_apply_changes_only_the_selection_and_undo_once(win):
    win.editor.setPlainText('첫 줄\n교무회의를 개최함\n끝.')
    start = win.editor.toPlainText().index('교무회의를 개최함')
    assert win._apply_polish(start, start + len('교무회의를 개최함'), '교무회의를 개최함', '교무회의를 개최하고자 함')
    assert win.editor.toPlainText() == '첫 줄\n교무회의를 개최하고자 함\n끝.'
    win.editor.undo()                                                # Ctrl+Z 한 번이면 원문
    assert win.editor.toPlainText() == '첫 줄\n교무회의를 개최함\n끝.'


def test_apply_refuses_when_the_text_moved_on(win):
    win.editor.setPlainText('가 나 다')
    assert win._apply_polish(0, 3, '다른 글', '새 글') is False
    assert win.editor.toPlainText() == '가 나 다'


def test_undo_link_restores_the_original(win):
    win.editor.setPlainText('첫 줄\n교무회의를 개최함\n끝.')
    old = '교무회의를 개최함'
    s = win.editor.toPlainText().index(old)
    win._apply_polish(s, s + len(old), old, '교무회의를 개최하고자 함')
    assert not win._polish_link.isHidden()
    win._undo_polish()
    assert win.editor.toPlainText() == '첫 줄\n교무회의를 개최함\n끝.' and win._polish_link.isHidden()


def test_polish_selection_sends_only_the_selection_and_applies(win, fake_ai, monkeypatch):
    win.editor.setPlainText('첫 줄\n교무회의를 개최함\n끝.')
    _select(win, '교무회의를 개최함')
    _FakeAI.reply = '교무회의를 개최하고자 함'
    win.polish()
    prompt, system, structured = _FakeAI.seen[-1]
    assert '교무회의를 개최함' in prompt and '첫 줄' not in prompt
    assert system == POLISH_SYSTEM and structured is False
    assert win.editor.toPlainText() == '첫 줄\n교무회의를 개최하고자 함\n끝.'


def test_no_selection_polishes_whole_body(win, fake_ai):
    win.editor.setPlainText('본문 전체 글입니다.  끝.')
    _FakeAI.reply = '본문 전체 글임.  끝.'
    win.polish()
    assert win.editor.toPlainText() == '본문 전체 글임.  끝.'


def test_rejected_in_dialog_keeps_body(win, fake_ai):
    win.editor.setPlainText('원래 글입니다.')
    _FakeAI.reply = '고친 글임.'
    fake_ai['ok'] = False
    win.polish()
    assert win.editor.toPlainText() == '원래 글입니다.' and not win.editor.isReadOnly()


def test_privacy_mask_is_sent_hidden_and_restored(win, fake_ai):
    from school_profile import mask_for_ai
    text = '연락처 010-1234-5678 입니다.  끝.'
    win.editor.setPlainText(text)
    masked, _ = mask_for_ai(text)
    _FakeAI.reply = masked.replace('입니다', '임')
    win.polish()
    prompt = _FakeAI.seen[-1][0]
    assert '1234' not in prompt and '010-****-5678' in prompt        # 보낼 때는 가려짐
    assert win.editor.toPlainText() == '연락처 010-1234-5678 임.  끝.'      # 적용할 때 원래 값으로


def test_ai_off_fixes_format_and_hides_the_switch(win, fake_ai):
    import ai_client as ai
    ai.save_ai_mode('none')
    win.editor.setPlainText('일시: 2027.1.8.  끝.')
    dlg = _open(win)
    assert _FakeAI.seen == [] and dlg._note.text() == '' and not dlg.waiting()
    assert dlg.btn_format.isHidden() and dlg.btn_sentence.isHidden()
    assert dlg.result_text() == '일시: 2027. 1. 8.  끝.'
    dlg.close()


def _open(win):
    """win.polish가 여는 창을 실행 대신 돌려받는다."""
    import document_editor as de
    got = []
    with pytest.MonkeyPatch.context() as m:
        m.setattr(de.PolishDialog, 'exec_', lambda self: got.append(self) or de.QDialog.Rejected, raising=False)
        de.PolishDialog.deleteLater = lambda self: None
        try:
            win.polish()
        finally:
            del de.PolishDialog.deleteLater          # 물려받은 원래 것으로
    return got[0]


def test_format_shows_at_once_and_sentences_follow(win, fake_ai):
    win.editor.setPlainText('1. 2027.1.8. 오후 4시 30분까지 보내주면 됩니다.')
    _FakeAI.reply = None
    dlg = _open(win)
    fixed = dlg.result_text()                                         # 기다리는 동안에는 서식을 고친 글
    assert '2027. 1. 8.' in fixed and '16:30' in fixed and fixed.endswith('  끝.')
    assert dlg.waiting() and dlg.btn_sentence.isChecked() and not dlg.btn_sentence.isHidden()
    assert len(_FakeAI.seen) == 1 and fixed in _FakeAI.seen[-1][0]    # 누르지 않아도 AI에, 서식을 고친 글을
    win._polish_threads[-1].finished_signal.emit('1. 2027.1.8. 16:30까지 제출하여 주시기 바랍니다.  끝.')
    polished = dlg.result_text()
    assert '2027. 1. 8.' in polished and '바랍니다' in polished           # AI 답도 서식에 맞춤
    dlg.set_mode('format')
    assert dlg.result_text() == fixed
    dlg.set_mode('sentence')
    assert dlg.result_text() == polished and len(_FakeAI.seen) == 1
    dlg.close()
    again = _open(win)                                                # 같은 글을 다시 열면 앞서 받은 답
    assert again.result_text() == polished and not again.waiting() and len(_FakeAI.seen) == 1
    again.close()
    win.editor.setPlainText('1. 다른 글  끝.')
    _open(win).close()
    assert len(_FakeAI.seen) == 2


def test_waiting_blocks_apply_and_switching_back_stops(win, fake_ai):
    win.editor.setPlainText('회의를 개최함  끝.')
    _FakeAI.reply = None
    dlg = _open(win)
    assert dlg.waiting() and not dlg._btn_apply.isEnabled() and dlg._right.isReadOnly()
    late = win._polish_threads[-1]
    dlg.set_mode('format')
    assert not dlg.waiting() and dlg._btn_apply.isEnabled()
    late.finished_signal.emit('늦게 온 답')
    assert dlg.result_text() == '회의를 개최함  끝.'
    dlg.set_mode('sentence')
    win._polish_threads[-1].error_signal.emit('연결 끊김')
    assert '연결 끊김' in dlg._note.text() and dlg.btn_format.isChecked()
    dlg.set_mode('sentence')
    dlg.reject()
    assert not dlg.waiting()


def test_selection_only_is_fixed_and_edges_kept(win, fake_ai):
    win.editor.setPlainText('가 2027.1.8. 나\n나 2027.1.9. 다\n마지막 줄')
    _select(win, '나 2027.1.9. 다\n')
    _FakeAI.reply = '나 2027. 1. 9. 라'
    dlg = _open(win)
    dlg.set_mode('format')
    assert dlg.result_text() == '나 2027. 1. 9. 다\n'                   # 고르지 않은 곳에 「끝.」을 달지 않음
    dlg.set_mode('sentence')
    assert dlg.result_text() == '나 2027. 1. 9. 라\n'
    dlg.close()


def test_changed_facts_marks_values_not_style():
    same = [('1월 8일까지', '2027. 1. 8.까지'), ('오후 4시 30분', '16:30'), ('30만원', '300,000원'),
            ('4시까지', '16:00까지'), ('붙임 계획 1부. 끝.', '붙임  계획 1부.  끝.'), ('교육과-12', '교육과 - 12')]
    for a, b in same:
        assert changed_facts(a, b) == [], (a, b)
    for a, b, word in (('1월 8일까지', '2027. 1. 9.까지', '날짜가'), ('오후 4시', '17:00', '시각이'),
                       ('관련: 교육과-12', '관련: 교육과-13', '공문번호가'), ('30만원', '200,000원', '금액이'),
                       ('학생 20명', '학생 30명', '수가'),
                       ('본문\n\n붙임  운영 계획 1부.  끝.', '본문\n\n붙임  결과 보고 1부.  끝.', '붙임 이름이')):
        got = changed_facts(a, b)
        assert len(got) == 1 and got[0][0].startswith(word), (a, b, got)
        assert got[0][1] and got[0][2]
    assert changed_facts('1월 8일까지', '기한까지')[0][0] == '날짜가 빠졌어요: 1월 8일'


def test_dialog_warns_in_red_when_a_date_changes(win, fake_ai):
    win.editor.setPlainText('2027. 1. 8.까지 제출함.  끝.')
    _FakeAI.reply = '2027. 1. 9.까지 제출 바람.  끝.'
    dlg = _open(win)
    assert dlg._note.text() == '날짜가 달라졌어요: 2027. 1. 8. → 2027. 1. 9.'
    dlg._right.setPlainText('2027. 1. 8.까지 제출 바람.  끝.')            # 직접 고치면 사라짐
    assert dlg._note.text() == ''
    dlg.close()


def test_dialog_defaults_to_apply_and_marks_changes(win):
    import document_editor as de
    dlg = de.PolishDialog('가 나 다', fix=lambda t: (t.replace('다', '라'), []))
    assert dlg._btn_apply.isDefault() and dlg.result_text() == '가 나 라'
    assert len(dlg._left.extraSelections()) == 1 and len(dlg._right.extraSelections()) == 1
    dlg.close()


def test_redraft_keeps_attachment_names(win, monkeypatch):
    """[다시 초안]: 직접 적었거나 받은 공문에서 온 붙임 이름은 AI가 바꿔 써도 그대로."""
    win._enter_edit(generate=False)
    win.title_input.setText('실태 조사 결과 제출')
    win.spin_attach.setValue(2)
    win.editor.setPlainText('1. 관련: 교육과-1\n2. 제출합니다.\n\n붙임  1. 조사표 1부.\n      2. 명단 1부.  끝.')
    assert win._own_attach() == ['조사표 1부', '명단 1부']
    sent = {}
    monkeypatch.setattr(win, '_start_ai', lambda p, *a, **k: sent.update(k, prompt=p))
    import document_editor as de
    monkeypatch.setattr(de.QMessageBox, 'question', lambda *a, **k: de.QMessageBox.Yes)
    win.generate_draft()
    assert '조사표' not in sent['prompt'] and sent['names'] == ['조사표 1부', '명단 1부']
    import doc_attach
    ai = '1. 제출합니다.\n\n붙임  1. 현황 1부.\n      2. 계획 1부.  끝.'
    assert doc_attach.items(doc_attach.set_items(ai, sent['names'])) == sent['names']


def test_editor_layout_remembered_and_reset(win):
    """공문 작성 창: 위치·크기·받은 공문 칸 폭을 기억하고, 「창 배치 기본값으로」로 되돌린다."""
    import json
    import document_editor as de
    win._enter_edit(generate=False)
    from PyQt5.QtTest import QTest
    QTest.qWait(400)
    win._state_ready = True
    win.setGeometry(120, 130, 650, 700)
    win._save_window_state()
    s = json.load(open(de.DocumentEditorWindow._STATE_FILE, encoding='utf-8'))
    assert (s['width'], s['fold_h']) == (650, 700)              # 가로폭 · 펼친 높이 기억
    w2 = de.DocumentEditorWindow()
    assert w2.width() == 650 and w2._saved_h == 700           # 다음에도 같은 폭으로 (접힌 채 시작)
    w2._state_ready = True
    w2.reset_layout()
    import os
    assert not os.path.exists(de.DocumentEditorWindow._STATE_FILE) and w2._saved_h == 0
    w2.close()


# ── 공문 작성 창 AI 대화: 앱 전체 기능 목록 (AI 대화 창 · 예산 창과 같음) ──
class _FakeAdapter:
    def __init__(self, reply):
        self.reply, self.prompts = reply, []

    def get_api_key(self):
        return 'k'

    def complete(self, system, prompt, **kw):
        self.prompts.append(prompt)
        return self.reply


def _doc_ai(monkeypatch, reply):
    import ai_actions
    import ai_client
    import school_profile
    fake = _FakeAdapter(json.dumps(reply, ensure_ascii=False))
    monkeypatch.setattr(ai_client, 'get_adapter', lambda: fake)
    monkeypatch.setattr(school_profile, 'privacy_enabled', lambda: False)
    monkeypatch.setattr(ai_actions.AskWorker, 'start', lambda self: self.run())
    return fake


def test_doc_chat_rewrites_body_immediately_with_ctrl_z(win, monkeypatch):
    win.editor.setPlainText('1. 관련: 교육과-1\n2. 회의를 개최하고자 합니다.')
    fake = _doc_ai(monkeypatch, {'answer': '장소를 바꿨어요.', 'actions': [
        {'do': 'document.write', 'body': '1. 관련: 교육과-1\n2. 시청각실에서 회의를 개최하고자 합니다.'}]})
    win.ai_input.setPlainText('장소를 시청각실로')
    win.ask_ai()
    assert '현재 작성된 공문' not in fake.prompts[0] and '[공문 작성 창' in fake.prompts[0]
    assert '회의를 개최하고자' in fake.prompts[0] and 'task.add' in fake.prompts[0]     # 지금 공문 + 앱 전체 기능
    assert '시청각실' in win.editor.toPlainText() and win.ai_confirm.isHidden()
    win.editor.undo()                                                                   # Ctrl+Z 한 번이면 이전 내용
    assert '시청각실' not in win.editor.toPlainText()


def test_doc_chat_other_actions_need_confirm_and_clear(win, monkeypatch):
    import db
    wid = db.create_window()
    from ui import ai_app
    monkeypatch.setattr(ai_app, 'find_host', lambda: None)
    _doc_ai(monkeypatch, {'answer': '업무에 넣을게요.', 'actions': [
        {'do': 'task.add', 'name': '회의 공문 발송', 'window_id': wid}]})
    win.ai_input.setPlainText('이거 업무에도 넣어줘')
    win.ask_ai()
    assert not win.ai_confirm.proposal.isHidden() and '회의 공문 발송' in win.ai_confirm.lbl_proposal.text()
    assert db.get_tasks(wid) == []                                                      # 확인 전
    win.ai_confirm.apply()
    assert [t['name'] for t in db.get_tasks(wid)] == ['회의 공문 발송']
    win.ai_input.setPlainText('/clear')
    win.ask_ai()
    assert win._ai_history == [] and win.ai_answer.isHidden()
