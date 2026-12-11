"""공문 캡처 영역 기억하기 (Ctrl+Shift+X).

처음 한 번 드래그한 영역을 기억해 두고, 다음부터는 드래그 없이 그 영역을 바로 캡처한다.
메뉴 → 설정 → 캡처 영역에서 다시 정하거나, 매번 드래그하는 예전 방식으로 바꾼다.

app_settings 'capture_area' (JSON): {"mode": "saved" | "drag", "rect": [x, y, w, h]}
  rect는 가상 데스크톱의 논리 좌표 (화면 배율이 적용된 Qt 좌표).
"""
import json

SETTING_KEY = 'capture_area'
MODES = ('saved', 'drag')


def load() -> dict:
    cfg = {'mode': 'saved', 'rect': None}
    try:
        from db import get_setting
        raw = json.loads(get_setting(SETTING_KEY, '') or '{}')
        if isinstance(raw, dict):
            if raw.get('mode') in MODES:
                cfg['mode'] = raw['mode']
            r = raw.get('rect')
            if isinstance(r, list) and len(r) == 4 and all(isinstance(v, int) for v in r) and r[2] > 5 and r[3] > 5:
                cfg['rect'] = r
    except Exception:
        pass
    return cfg


def _save(cfg):
    from db import set_setting
    set_setting(SETTING_KEY, json.dumps(cfg))


def save_rect(rect):
    """rect: QRect 또는 (x, y, w, h) — 논리 좌표."""
    if hasattr(rect, 'getRect'):
        rect = rect.getRect()
    cfg = load()
    cfg['rect'] = [int(v) for v in rect]
    _save(cfg)


def set_mode(mode):
    if mode not in MODES:
        return
    cfg = load()
    cfg['mode'] = mode
    _save(cfg)


def fits_screens(rect, screen_rects) -> bool:
    """기억한 영역이 지금 화면 하나 안에 다 들어가는지 (모니터 구성이 바뀌면 False)."""
    x, y, w, h = rect
    for sx, sy, sw, sh in screen_rects:
        if sx <= x and sy <= y and x + w <= sx + sw and y + h <= sy + sh:
            return True
    return False


def decide(cfg, screen_rects) -> str:
    """이번 Ctrl+Shift+X를 어떻게: 'instant'(기억한 영역 바로) · 'first'(처음 — 드래그하고 기억)
    · 'moved'(화면이 바뀜 — 드래그하고 다시 기억) · 'drag'(매번 드래그)."""
    if cfg.get('mode') == 'drag':
        return 'drag'
    rect = cfg.get('rect')
    if not rect:
        return 'first'
    return 'instant' if fits_screens(rect, screen_rects) else 'moved'


BANNERS = {
    'first': ('📌 처음 한 번만 · 공문 제목 · 번호가 보이는 자리를 드래그하세요',
              '다음부터 Ctrl+Shift+X를 누르면 이 영역을 바로 캡처해요'),
    'moved': ('🖥 화면 구성이 바뀌었어요 · 캡처할 영역을 다시 드래그해 주세요',
              '다음부터 이 영역을 바로 캡처해요'),
    'define': ('📌 새 캡처 영역을 드래그하세요 (이번에는 캡처하지 않고 영역만 저장해요)',
               'Esc: 취소'),
}
