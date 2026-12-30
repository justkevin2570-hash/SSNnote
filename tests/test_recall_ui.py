"""공문 작성 창 — 작년 이맘때 공문 줄."""
import datetime
import sys

import pytest

pytest.importorskip('PyQt5')


@pytest.fixture
def setup(tmp_path, monkeypatch):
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
    made = []

    def open_with(docs):
        for title, body, when in docs:
            i = db.save_official_document(title, '교무부-1', body, 'plan')
            with db._connect() as c:
                c.execute('UPDATE official_documents SET created_at=? WHERE id=?', (when, i))
        w = de.DocumentEditorWindow()
        w.show()
        app.processEvents()
        made.append(w)
        return w
    yield open_with, app
    for w in made:
        w.editor.clear()
        w.close()


def _last_year(days=0):
    t = datetime.date.today()
    try:
        t = t.replace(year=t.year - 1)
    except ValueError:
        t = t.replace(year=t.year - 1, day=28)
    return (t + datetime.timedelta(days=days)).strftime('%Y-%m-%d 09:00:00')


def test_recall_line_shows_and_loads(setup):
    open_with, app = setup
    ly = datetime.date.today().year - 1
    w = open_with([(f'{ly}학년도 겨울방학 운영 계획', f'1. {ly}학년도 겨울방학을 운영하고자 합니다.  끝.',
                    _last_year(3 if _last_year(3).startswith(str(ly)) else -3))])
    assert w._mode == 'start' and w.lbl_recall.isVisible()      # 연말에도 같은 해 안에서
    assert '겨울방학 운영 계획' in w.lbl_recall.text()
    doc_id = next(iter(w._recall_docs))
    w._open_recall(doc_id)
    now = datetime.date.today().year
    assert w._mode == 'edit' and not w.lbl_recall.isVisible()
    assert w.title_input.text() == f'{now}학년도 겨울방학 운영 계획'
    assert w.ref_input.text() == ''
    assert f'{now}학년도 겨울방학을' in w.editor.toPlainText()


def test_no_recall_line_without_old_docs(setup):
    open_with, app = setup
    w = open_with([('먼 공문', '본문', _last_year(-100))])
    assert not w.lbl_recall.isVisible()
