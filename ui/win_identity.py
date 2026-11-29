"""ui/win_identity.py — 창마다 작업 표시줄 아이콘 따로 (공문 작성 · 예산).

Windows는 같은 프로그램의 창을 작업 표시줄 단추 하나로 묶고 프로그램(exe) 아이콘을 보여 준다.
창에 자기 이름표(AppUserModelID)를 붙이면 그 창만 따로 단추가 생기고, 창 아이콘(setWindowIcon)이 보인다.
작업 표시줄이 어두운 모드면 흰 글자 아이콘을 쓴다 (창을 열 때 확인).
Windows가 아니거나 pywin32가 없으면 아무 일도 하지 않는다 (창 아이콘만 바뀜).
"""
import os
import sys

APP_IDS = {'doc': 'SSNnote.Document', 'budget': 'SSNnote.Budget'}


def dark_taskbar() -> bool:
    """Windows 작업 표시줄이 어두운 모드인지 (설정 → 개인 설정 → 색 → 「Windows 모드」)."""
    if sys.platform != 'win32':
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r'Software\Microsoft\Windows\CurrentVersion\Themes\Personalize') as k:
            return winreg.QueryValueEx(k, 'SystemUsesLightTheme')[0] == 0
    except Exception:
        return False


def icon_path(kind: str, dark: bool = None) -> str:
    """어두운 작업 표시줄이면 흰 글자 아이콘 (icon_*_dark.ico), 밝으면 검은 글자."""
    from .common import _base_path
    if dark is None:
        dark = dark_taskbar()
    path = os.path.join(_base_path(), 'assets', f"icon_{kind}{'_dark' if dark else ''}.ico")
    return path if os.path.exists(path) else os.path.join(_base_path(), 'assets', f'icon_{kind}.ico')


def apply(win, kind: str):
    """win에 kind('doc' · 'budget') 아이콘과 작업 표시줄 이름표를 붙인다."""
    from PyQt5.QtGui import QIcon
    path = icon_path(kind)
    if os.path.exists(path):
        win.setWindowIcon(QIcon(path))
    if sys.platform != 'win32':
        return
    try:
        from PyQt5.QtGui import QGuiApplication
        if QGuiApplication.platformName() != 'windows':   # 화면 없는 시험(offscreen) 등: 진짜 창 핸들이 아님
            return
        import ctypes
        hwnd = int(win.winId())
        if not hwnd or not ctypes.windll.user32.IsWindow(hwnd):
            return
        import pythoncom
        from win32comext.propsys import propsys, pscon
        store = propsys.SHGetPropertyStoreForWindow(hwnd, propsys.IID_IPropertyStore)
        store.SetValue(pscon.PKEY_AppUserModel_ID, propsys.PROPVARIANTType(APP_IDS[kind], pythoncom.VT_LPWSTR))
        if os.path.exists(path):
            store.SetValue(pscon.PKEY_AppUserModel_RelaunchIconResource,
                           propsys.PROPVARIANTType(path + ',0', pythoncom.VT_LPWSTR))
        store.Commit()
    except Exception:
        pass
