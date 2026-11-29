"""ui/win_identity.py — 창마다 작업 표시줄 아이콘 따로 (공문 작성 · 예산).

Windows는 같은 프로그램의 창을 작업 표시줄 단추 하나로 묶고 프로그램(exe) 아이콘을 보여 준다.
창에 자기 이름표(AppUserModelID)를 붙이면 그 창만 따로 단추가 생기고, 창 아이콘(setWindowIcon)이 보인다.
Windows가 아니거나 pywin32가 없으면 아무 일도 하지 않는다 (창 아이콘만 바뀜).
"""
import os
import sys

APP_IDS = {'doc': 'SSNnote.Document', 'budget': 'SSNnote.Budget'}


def icon_path(kind: str) -> str:
    from .common import _base_path
    return os.path.join(_base_path(), 'assets', f'icon_{kind}.ico')


def apply(win, kind: str):
    """win에 kind('doc' · 'budget') 아이콘과 작업 표시줄 이름표를 붙인다."""
    from PyQt5.QtGui import QIcon
    path = icon_path(kind)
    if os.path.exists(path):
        win.setWindowIcon(QIcon(path))
    if sys.platform != 'win32':
        return
    try:
        from win32comext.propsys import propsys, pscon
        store = propsys.SHGetPropertyStoreForWindow(int(win.winId()), propsys.IID_IPropertyStore)
        store.SetValue(pscon.PKEY_AppUserModel_ID, propsys.PROPVARIANTType(APP_IDS[kind]))
        if os.path.exists(path):
            store.SetValue(pscon.PKEY_AppUserModel_RelaunchIconResource, propsys.PROPVARIANTType(path + ',0'))
        store.Commit()
    except Exception:
        pass
