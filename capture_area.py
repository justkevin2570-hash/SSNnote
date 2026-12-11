"""캡처 화면 설정 (공문 캡처 Ctrl+Shift+X · 업무 메모 스크린샷).

  adjust   — 놓은 뒤 크기 다듬기(기본) / 놓자마자 바로 캡처(예전 방식)
  remember — 지난번 캡처한 영역을 다음 캡처 때 미리 띄우기(기본 켬)
  rects    — 캡처 종류별 지난 영역 {'doc' | 'memo' | 'shot': [x, y, w, h]} (데스크톱 논리 좌표)

app_settings 'capture_area' (JSON). 메뉴 → 설정 → 캡처 영역에서 바꾼다.
"""
import json

SETTING_KEY = 'capture_area'
KINDS = ('doc', 'memo', 'shot')


def _valid(r):
    return isinstance(r, list) and len(r) == 4 and all(isinstance(v, int) for v in r) and r[2] > 5 and r[3] > 5


def load() -> dict:
    cfg = {'adjust': True, 'remember': True, 'rects': {}}
    try:
        from db import get_setting
        raw = json.loads(get_setting(SETTING_KEY, '') or '{}')
        if isinstance(raw, dict):
            for key in ('adjust', 'remember'):
                if isinstance(raw.get(key), bool):
                    cfg[key] = raw[key]
            rects = raw.get('rects')
            if isinstance(rects, dict):
                cfg['rects'] = {k: v for k, v in rects.items() if k in KINDS and _valid(v)}
            elif _valid(raw.get('rect')):                # v3.88 (공문 캡처 영역 하나)에서 옮겨 오기
                cfg['rects'] = {'doc': raw['rect']}
    except Exception:
        pass
    return cfg


def _save(cfg):
    from db import set_setting
    set_setting(SETTING_KEY, json.dumps(cfg))


def save_rect(kind, rect):
    """rect: QRect 또는 (x, y, w, h) — 논리 좌표."""
    if kind not in KINDS:
        return
    if hasattr(rect, 'getRect'):
        rect = rect.getRect()
    cfg = load()
    cfg['rects'][kind] = [int(v) for v in rect]
    _save(cfg)


def set_option(key, value):
    if key not in ('adjust', 'remember'):
        return
    cfg = load()
    cfg[key] = bool(value)
    _save(cfg)


def clear_rects():
    cfg = load()
    cfg['rects'] = {}
    _save(cfg)


def fits_screens(rect, screen_rects) -> bool:
    """지난 영역이 지금 화면 하나 안에 다 들어가는지 (모니터 구성이 바뀌면 False — 미리 띄우지 않음)."""
    x, y, w, h = rect
    for sx, sy, sw, sh in screen_rects:
        if sx <= x and sy <= y and x + w <= sx + sw and y + h <= sy + sh:
            return True
    return False
