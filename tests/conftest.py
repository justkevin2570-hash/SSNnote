import os
import sys

import pytest

# 프로젝트 루트를 import 경로에 추가 (python -m pytest tests 로 실행)
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

# Windows가 아닌 곳에서도 autostart(winreg)를 불러올 수 있게
if sys.platform != 'win32':
    import unittest.mock as _um
    sys.modules.setdefault('winreg', _um.MagicMock())

# Qt 앱은 시험 내내 하나만 — 파일마다 만들었다 지우면(붙잡아 두지 않으면) 앞 앱에 딸린 타이머 ·
# 창이 지워진 채 남아, Windows에서 엉뚱한 테스트에서 프로세스가 끊길 수 있다 (v3.66 빌드에서 겪음)
try:
    from PyQt5.QtWidgets import QApplication as _QApp
    _SESSION_APP = _QApp.instance() or _QApp([])
except Exception:          # PyQt5가 없는 곳에서는 Qt 테스트가 알아서 건너뜀
    _SESSION_APP = None


@pytest.fixture(autouse=True)
def no_stray_windows(monkeypatch):
    """단추 · 글자 · 체크 칸을 창에 붙이기 전에 보이게 하면 빈 창이 따로 떴다 사라진다 (공문을 여러 건 열 때 깜빡이던 창)."""
    import sys
    try:
        from PyQt5.QtWidgets import QWidget
    except ImportError:
        yield
        return
    parts = {'QWidget', 'QPushButton', 'QToolButton', 'QCheckBox', 'QLabel', 'QFrame', 'QLineEdit', 'QScrollArea', 'QComboBox', 'QListWidget', 'QTextEdit', 'QPlainTextEdit'}
    stray = []

    def watch(name):
        real = getattr(QWidget, name)

        def call(self, *a):
            if (a[0] if a else True) and type(self).__name__ in parts and self.parentWidget() is None:
                f = sys._getframe(1)
                if os.sep + 'tests' + os.sep not in f.f_code.co_filename:
                    stray.append(f'{type(self).__name__} {os.path.basename(f.f_code.co_filename)}:{f.f_lineno}')
            return real(self, *a)
        monkeypatch.setattr(QWidget, name, call)
    watch('show')
    watch('setVisible')
    yield
    assert not stray, f'창에 붙기 전에 보이게 한 것: {sorted(set(stray))}'
