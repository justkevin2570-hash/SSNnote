"""트레이 아이콘은 assets/tray.ico (크기별 그림), 설치 파일에도 들어감."""
import os
import sys
from unittest import mock


def test_tray_icon_loads_ico():
    sys.modules.setdefault('winreg', mock.MagicMock())
    from PyQt5.QtWidgets import QApplication
    from PyQt5.QtGui import QIcon
    QApplication.instance() or QApplication([])
    import main
    icon = main._tray_icon(QIcon())
    assert not icon.isNull() and len(icon.availableSizes()) >= 4


def test_tray_icon_bundled():
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    assert os.path.exists(os.path.join(root, 'assets', 'tray.ico'))
    spec = open(os.path.join(root, 'SSNnote.spec'), encoding='utf-8').read()
    assert "('assets/tray.ico', 'assets')" in spec


def test_doc_and_budget_window_icons(tmp_path, monkeypatch):
    """공문 작성 · 예산 창은 자기 아이콘(ㄱㅁ · ㅇㅅ, 투명 바탕)을 쓰고, 설치 파일에도 들어감."""
    import os
    from unittest import mock
    sys.modules.setdefault('winreg', mock.MagicMock())
    os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
    import db
    monkeypatch.setenv('APPDATA', str(tmp_path))
    monkeypatch.setattr(db, 'DB_DIR', str(tmp_path))
    monkeypatch.setattr(db, 'DB_PATH', str(tmp_path / 'ssnnote.db'))
    db.init_db()
    from PyQt5.QtWidgets import QApplication
    QApplication.instance() or QApplication([])
    from PyQt5.QtGui import QIcon
    from ui import win_identity
    from PIL import Image
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    spec = open(os.path.join(root, 'SSNnote.spec'), encoding='utf-8').read()
    for kind in ('doc', 'budget'):
        path = win_identity.icon_path(kind)
        assert os.path.exists(path) and f"('assets/icon_{kind}.ico', 'assets')" in spec
        im = Image.open(path)
        assert {(16, 16), (32, 32), (256, 256)} <= set(im.info.get('sizes', ()))
        png = Image.open(os.path.join(root, 'assets', f'icon_{kind}.png')).convert('RGBA')
        assert png.getpixel((2, 2))[3] == 0                                   # 바탕은 투명
    import budget
    monkeypatch.setattr(budget, '_STATE_FILE', str(tmp_path / 'b.json'))
    w = budget.BudgetWindow()
    assert len(w.windowIcon().availableSizes()) >= 4
    w.close()
    from document_editor import DocumentEditorWindow
    ed = DocumentEditorWindow()
    assert len(ed.windowIcon().availableSizes()) >= 4
    DocumentEditorWindow._instance = None
    ed.close()


def test_dark_taskbar_uses_white_icons(monkeypatch):
    """어두운 작업 표시줄이면 흰 글자 아이콘 (모양은 밝은 것과 똑같고 색만 흰색)."""
    import os
    from ui import win_identity
    from PIL import Image
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    spec = open(os.path.join(root, 'SSNnote.spec'), encoding='utf-8').read()
    for kind in ('doc', 'budget'):
        dark, light = win_identity.icon_path(kind, dark=True), win_identity.icon_path(kind, dark=False)
        assert dark.endswith(f'icon_{kind}_dark.ico') and light.endswith(f'icon_{kind}.ico')
        assert f"('assets/icon_{kind}_dark.ico', 'assets')" in spec
        w = Image.open(os.path.join(root, 'assets', f'icon_{kind}_dark.png')).convert('RGBA')
        b = Image.open(os.path.join(root, 'assets', f'icon_{kind}.png')).convert('RGBA')
        assert w.split()[3].tobytes() == b.split()[3].tobytes()            # 모양 같음
        bx = w.split()[3].getbbox()
        px = next(w.getpixel((x, y)) for y in range(bx[1], bx[3]) for x in range(bx[0], bx[2]) if w.getpixel((x, y))[3] == 255)
        assert px[:3] == (255, 255, 255)
    monkeypatch.setattr(win_identity, 'dark_taskbar', lambda: True)
    assert win_identity.icon_path('doc').endswith('icon_doc_dark.ico')
