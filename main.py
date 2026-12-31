import sys
import os
import json
import socket
import ctypes
import ctypes.wintypes
import threading
from collections import defaultdict

# 빌드 자체 점검: SSNnote.exe --self-check <결과 파일> (자동 빌드가 릴리스 전에 실행 — selfcheck.py)
# 다른 모듈을 불러오기 전에 처리해서, 빌드에 빠진 모듈이 있어도 결과 파일에 원인이 남게 한다.
if __name__ == '__main__' and '--self-check' in sys.argv:
    import selfcheck
    _i = sys.argv.index('--self-check')
    sys.exit(selfcheck.run(sys.argv[_i + 1] if len(sys.argv) > _i + 1 else 'selfcheck.txt'))

if getattr(sys, 'frozen', False):
    sys.stdout = open(os.devnull, 'w')
    sys.stderr = open(os.devnull, 'w')

_SETTINGS_PATH = os.path.join(os.environ.get('APPDATA', '.'), 'SSNnote', 'settings.json')

def _load_settings():
    try:
        with open(_SETTINGS_PATH, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}

def _save_settings(data):
    try:
        os.makedirs(os.path.dirname(_SETTINGS_PATH), exist_ok=True)
        with open(_SETTINGS_PATH, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

from PyQt5.QtWidgets import QApplication, QSystemTrayIcon, QMenu, QAction, QMessageBox
from PyQt5.QtGui import QIcon, QPixmap, QPainter, QColor
from PyQt5.QtCore import Qt, QAbstractNativeEventFilter, QTimer, qInstallMessageHandler, QtMsgType, QRect


def _qt_message_handler(msg_type, context, message):
    if 'Unknown property cursor' in message:
        return
    if msg_type in (QtMsgType.QtDebugMsg, QtMsgType.QtInfoMsg):
        return
    print(message, file=sys.stderr)

qInstallMessageHandler(_qt_message_handler)
from db import init_db, get_all_windows, get_tasks, create_window
from window import MemoWindow
import auth
import sync
import updater

_WELCOME_FLAG = os.path.join(os.environ.get('APPDATA', '.'), 'SSNnote', 'welcome_shown.txt')

_HOTKEY_CAPTURE = 1   # Ctrl+Shift+X: 공문 캡처 (공문 작성 창의 「받은 공문」 칸에서 분석)
_HOTKEY_RESTORE = 2   # Ctrl+Shift+E: 앱 창 불러오기
_MOD_CONTROL    = 0x0002
_MOD_SHIFT      = 0x0004
_VK_X           = 0x58
_VK_E           = 0x45
_WM_HOTKEY      = 0x0312


class _GlobalHotkeyFilter(QAbstractNativeEventFilter):
    # hotkeys: {id: (mod, vk, callback)}
    def __init__(self, hotkeys):
        super().__init__()
        self._hotkeys = hotkeys
        self._enabled = True
        for hid, (mod, vk, _) in hotkeys.items():
            ctypes.windll.user32.RegisterHotKey(None, hid, mod, vk)

    def nativeEventFilter(self, eventType, message):
        if eventType == b'windows_generic_MSG':
            msg = ctypes.wintypes.MSG.from_address(int(message))
            if msg.message == _WM_HOTKEY and msg.wParam in self._hotkeys and self._enabled:
                self._hotkeys[msg.wParam][2]()
        return False, 0

    def unregister(self):
        for hid in self._hotkeys:
            ctypes.windll.user32.UnregisterHotKey(None, hid)

    def set_enabled(self, enabled: bool):
        if enabled == self._enabled:
            return
        self._enabled = enabled
        if enabled:
            for hid, (mod, vk, _) in self._hotkeys.items():
                ctypes.windll.user32.RegisterHotKey(None, hid, mod, vk)
        else:
            for hid in self._hotkeys:
                ctypes.windll.user32.UnregisterHotKey(None, hid)

_SINGLE_INSTANCE_PORT = 47391  # 임의의 고정 포트

_open_windows = []
_last_active_window = None


def _make_tray_icon():
    """앱 · 트레이 아이콘 (크기별로 그린 노란 메모지 — ui.common.app_icon)."""
    from ui.common import app_icon
    return app_icon()


def _tray_icon(fallback):
    """작업 표시줄 트레이 아이콘: assets/tray.ico (없으면 앱 아이콘)."""
    from PyQt5.QtGui import QIcon
    from ui.common import _base_path
    path = os.path.join(_base_path(), 'assets', 'tray.ico')
    icon = QIcon(path) if os.path.exists(path) else QIcon()
    return fallback if icon.isNull() or not icon.availableSizes() else icon


DEFAULT_W, DEFAULT_H = 320, 400
GAP = 4

def _is_spot_free(x, y, exclude_win=None):
    screen = QApplication.primaryScreen().availableGeometry()
    new_rect = QRect(x, y, DEFAULT_W, DEFAULT_H)
    if not screen.contains(new_rect):
        return False
    for w in _open_windows:
        if w is exclude_win:
            continue
        if new_rect.intersects(w.geometry()):
            return False
    return True

def new_window(offset_from=None, memo_mode=False, on_toggle_hotkey=None, on_shortcut_change=None, get_shortcut_enabled=None):
    x, y = 130, 130
    if offset_from:
        px, py = offset_from.pos().x(), offset_from.pos().y()
        pw, ph = offset_from.width(), offset_from.height()
        if _is_spot_free(px + pw + GAP, py, exclude_win=offset_from):
            x, y = px + pw + GAP, py
        elif _is_spot_free(px - DEFAULT_W - GAP, py, exclude_win=offset_from):
            x, y = px - DEFAULT_W - GAP, py
        elif _is_spot_free(px, py + ph + GAP, exclude_win=offset_from):
            x, y = px, py + ph + GAP
        else:
            x, y = px + 30, py + 30
    wid = create_window(x=x, y=y)
    _launch_window(wid, x, y, DEFAULT_W, DEFAULT_H, collapsed=False, memo_mode=memo_mode,
                   on_toggle_hotkey=on_toggle_hotkey,
                   on_shortcut_change=on_shortcut_change, get_shortcut_enabled=get_shortcut_enabled)


_alarm_callbacks = {}  # 정의 전 참조 문제 우회용

def _launch_window(wid, x, y, width, height, collapsed, color='', scale=1.0, memo_mode=False,
                   row_gap=0,
                   on_toggle_hotkey=None, on_shortcut_change=None, get_shortcut_enabled=None):
    win = MemoWindow(
        window_id=wid,
        on_new=new_window,
        open_windows=_open_windows,
        on_toggle_hotkey=on_toggle_hotkey,
        on_alarm_interval_change=lambda m: _alarm_callbacks.get('set', lambda m: None)(m),
        get_alarm_interval=lambda: _alarm_callbacks.get('get', lambda: 180)(),
        on_timed_alarm_change=lambda v: _alarm_callbacks.get('set_timed', lambda v: None)(v),
        get_timed_alarm_enabled=lambda: _alarm_callbacks.get('get_timed', lambda: True)(),
        on_shortcut_change=on_shortcut_change,
        get_shortcut_enabled=get_shortcut_enabled,
        force_memo_mode=memo_mode,
    )
    win.apply_state(x, y, width, height, collapsed, color, scale, row_gap)
    win.show()
    _open_windows.append(win)
    win.destroyed.connect(lambda _: _open_windows.remove(win) if win in _open_windows else None)



def _install_error_log():
    """PyQt는 이벤트 처리 중 처리되지 않은 오류가 나면 앱을 통째로 끈다(기본 excepthook일 때).
    오류를 %APPDATA%/SSNnote/error.log에 남기고 앱은 계속 돌게 한다 (200KB 넘으면 새 파일로)."""
    import traceback
    import datetime
    from db import DB_DIR

    def hook(etype, value, tb):
        try:
            path = os.path.join(DB_DIR, 'error.log')
            if os.path.exists(path) and os.path.getsize(path) > 200_000:
                os.replace(path, path + '.old')
            with open(path, 'a', encoding='utf-8') as f:
                f.write(f"\n[{datetime.datetime.now():%Y-%m-%d %H:%M:%S}]\n")
                f.write(''.join(traceback.format_exception(etype, value, tb)))
        except Exception:
            pass
        try:
            traceback.print_exception(etype, value, tb)
        except Exception:
            pass

    sys.excepthook = hook

if __name__ == '__main__':
    # 중복 실행 방지: Windows는 네임드 뮤텍스, 그 외는 포트 바인드 폴백
    _already_running = False
    if sys.platform == 'win32':
        import ctypes
        _MUTEX_NAME = 'Global\\SSNnote_SingleInstance_9f3a2c'
        _mutex = ctypes.windll.kernel32.CreateMutexW(None, False, _MUTEX_NAME)
        _already_running = (ctypes.windll.kernel32.GetLastError() == 183)  # ERROR_ALREADY_EXISTS
    else:
        _lock_sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        _lock_sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 0)
        try:
            _lock_sock.bind(('127.0.0.1', _SINGLE_INSTANCE_PORT))
        except OSError:
            _already_running = True
    if _already_running:
        sys.exit(0)

    init_db()
    import autostart
    autostart.refresh_if_enabled()
    from ui.common import setup_high_dpi
    setup_high_dpi()          # 배율은 정수로, 글꼴은 Windows가 선명하게 (ui/common.py 설명)
    QApplication.setAttribute(Qt.AA_ShareOpenGLContexts, True)
    QApplication.setAttribute(Qt.AA_DisableWindowContextHelpButton, True)   # 창 제목줄의 쓸모없는 ? 단추 없앰
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)
    _install_error_log()      # 화면 처리 중 오류가 나도 앱이 꺼지지 않고 기록만 남김

    # ── 받아 둔 업데이트가 있으면 지금 화면 없이 설치 → 설치 프로그램이 앱을 다시 켠다 ──
    if updater.install_on_startup():
        from PyQt5.QtWidgets import QLabel
        _note = QLabel('  서서니 노트를 새 버전으로 업데이트하는 중…  잠시 후 다시 켜져요.  ')
        _note.setWindowFlags(Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.Tool)
        _note.setStyleSheet('background:#333; color:white; padding:12px; border-radius:6px; font-size:11pt;')
        _note.adjustSize()
        _geo = app.primaryScreen().availableGeometry()
        _note.move(_geo.right() - _note.width() - 24, _geo.bottom() - _note.height() - 24)
        _note.show()
        _t_end = __import__('time').monotonic() + 2.0
        while __import__('time').monotonic() < _t_end:
            app.processEvents()
            __import__('time').sleep(0.05)
        sys.exit(0)        # 설치 프로그램은 이 프로그램이 끝나기를 기다렸다가 설치한다
    from ui.theme import apply_app_palette
    apply_app_palette(app)  # 다크 테마면 기본 팔레트도 어둡게

    def _on_focus_changed(old, new):
        global _last_active_window
        if new:
            top = new.window()
            if isinstance(top, MemoWindow):
                _last_active_window = top

    def _trigger_ai_capture():
        # 공문 캡처: 공문 작성 창(열려 있으면 그 창)의 「받은 공문」 칸에서 분석
        if not _open_windows:
            return
        target = _last_active_window if _last_active_window in _open_windows else _open_windows[0]
        target._start_ai_capture()

    def _on_capture_hotkey():
        try:
            from ui import onboarding
            onboarding.notify('capture')
        except Exception:
            pass
        active = QApplication.activeWindow()
        if active is not None and type(active).__name__ == 'DocumentEditorWindow' and active.isVisible():
            active._start_capture(extra_hide=list(_open_windows))   # 공문 작성 중: 같은 창에서 캡처
        else:
            _trigger_ai_capture()        # 그 밖: 공문 작성 창을 띄워 캡처

    def _show_or_restore():
        try:
            from ui import onboarding
            onboarding.notify('restore')
        except Exception:
            pass
        if _open_windows:
            for win in _open_windows:
                win.show()
                win.raise_()
                win.activateWindow()
        else:
            _restore_all_windows()

    app.focusChanged.connect(_on_focus_changed)
    _hotkey_filter = _GlobalHotkeyFilter({
        _HOTKEY_CAPTURE: (_MOD_CONTROL | _MOD_SHIFT, _VK_X, _on_capture_hotkey),
        _HOTKEY_RESTORE: (_MOD_CONTROL | _MOD_SHIFT, _VK_E, _show_or_restore),
    })
    app.installNativeEventFilter(_hotkey_filter)
    app.aboutToQuit.connect(_hotkey_filter.unregister)

    # Alt+1~4: 앱 창이 눌려 있을 때 아래 줄 그 자리의 버튼 (공문 · 예산 · 달력 · AI가 기본), Alt+N: 업무 추가 칸 (ui/bottom_bar.py)
    from ui.bottom_bar import AltNumberFilter

    def _bottom_target():
        if not _open_windows:
            return None
        return _last_active_window if _last_active_window in _open_windows else _open_windows[0]
    _alt_filter = AltNumberFilter(_bottom_target, lambda: _shortcut_enabled[0], app)
    app.installEventFilter(_alt_filter)
    from ui import popup_toggle
    popup_toggle.install(app)   # 메뉴 단추: 한 번 누르면 열고, 다시 누르면 닫기

    # ── 단축키 켬/끔 상태 관리 ──────────────────────────────────────
    _sc_settings = _load_settings()
    _shortcut_enabled = [_sc_settings.get('shortcut_enabled', True)]

    def _get_shortcut_enabled():
        return _shortcut_enabled[0]

    def _set_shortcut_enabled(enabled):
        _shortcut_enabled[0] = enabled
        _hotkey_filter.set_enabled(enabled)
        for win in _open_windows:
            win._set_local_shortcuts_enabled(enabled)
        s = _load_settings()
        s['shortcut_enabled'] = enabled
        _save_settings(s)

    # 저장된 상태가 끔이었다면 초기 적용
    if not _shortcut_enabled[0]:
        _hotkey_filter.set_enabled(False)

    _app_icon = _make_tray_icon()
    app.setWindowIcon(_app_icon)

    tray = QSystemTrayIcon(_tray_icon(_app_icon), app)
    tray.setToolTip('서서니 노트')

    from ui import menu_style
    menu = menu_style.make_menu()
    menu_style.add_action(menu, '종료', app.quit, icon='ph.power')
    def _restore_all_windows():
        _all = get_all_windows()
        _first_id = min((w['id'] for w in _all), default=None)
        for w in _all:
            _launch_window(w['id'], w['x'], w['y'], w['width'], w['height'], bool(w['collapsed']), w.get('color', ''), w.get('scale', 1.0),
                           memo_mode=(w['id'] != _first_id), row_gap=w.get('row_gap', 0),
                           on_toggle_hotkey=_hotkey_filter.set_enabled,
                           on_shortcut_change=_set_shortcut_enabled,
                           get_shortcut_enabled=_get_shortcut_enabled)
        if not _open_windows:
            new_window(on_toggle_hotkey=_hotkey_filter.set_enabled,
                       on_shortcut_change=_set_shortcut_enabled,
                       get_shortcut_enabled=_get_shortcut_enabled)

    def on_tray_activated(reason):
        if reason == QSystemTrayIcon.Trigger:  # 좌클릭
            _show_or_restore()

    tray.activated.connect(on_tray_activated)
    tray.setContextMenu(menu)
    tray.show()

    all_db_windows = get_all_windows()
    first_id = min((w['id'] for w in all_db_windows), default=None)
    for w in all_db_windows:
        _launch_window(w['id'], w['x'], w['y'], w['width'], w['height'], bool(w['collapsed']), w.get('color', ''), w.get('scale', 1.0),
                       memo_mode=(w['id'] != first_id), row_gap=w.get('row_gap', 0),
                       on_toggle_hotkey=_hotkey_filter.set_enabled,
                       on_shortcut_change=_set_shortcut_enabled,
                       get_shortcut_enabled=_get_shortcut_enabled)

    # 합체 그룹 복원
    groups = defaultdict(list)
    for i, w in enumerate(all_db_windows):
        mg = w.get('merge_group_id')
        if mg is not None:
            groups[mg].append(_open_windows[i])
    for group_wins in groups.values():
        if len(group_wins) >= 2:
            group_wins[0].reestablish_link(group_wins)

    def _cloud_init():
        """백그라운드: 익명 인증 후 전체 데이터 Supabase 동기화."""
        session = auth.init()
        if not session:
            return
        windows = get_all_windows()
        tasks_by_window = {w['id']: get_tasks(w['id']) for w in windows}
        sync.push_all(windows, tasks_by_window)

    threading.Thread(target=_cloud_init, daemon=True).start()

    def _show_welcome_if_first_run():
        if os.path.exists(_WELCOME_FLAG):
            return
        msg = QMessageBox()
        msg.setWindowTitle('서서니 노트')
        msg.setText(
            '반갑습니다~ 노트 앱이 한 분에게라도\n'
            '도움이 되었으면 하는 마음입니다.\n\n'
            '꼭 도움말 읽어보시고, 단축키 잘 활용하세요!'
        )
        msg.setStandardButtons(QMessageBox.Ok)
        btn = msg.button(QMessageBox.Ok)
        if btn:
            btn.setText('확인')
        msg.exec_()
        os.makedirs(os.path.dirname(_WELCOME_FLAG), exist_ok=True)
        with open(_WELCOME_FLAG, 'w', encoding='utf-8') as f:
            f.write('shown')

    _first_run = not os.path.exists(_WELCOME_FLAG)
    QTimer.singleShot(300, _show_welcome_if_first_run)

    # ── 오늘 한눈에 보기: 하루 한 번, 앱을 켤 때 (첫 실행 날은 환영 인사만) ──
    def _show_dashboard_on_start():
        try:
            from ui.dashboard_dialog import should_show_on_start
            if _first_run or not _open_windows or not should_show_on_start():
                return
            target = _open_windows[0]
            target._task_list_window()._open_dashboard()
        except Exception as e:
            print(f'[dashboard] 시작 시 표시 실패: {e}')

    QTimer.singleShot(1500, _show_dashboard_on_start)

    # ── 외부 변경 감지: 다른 프로그램이 DB의 업무를 추가·수정하면 열린 창을 다시 그림 ──
    from db import get_setting as _get_setting
    _last_external = [_get_setting('external_change', '')]

    def _check_external_change():
        try:
            v = _get_setting('external_change', '')
        except Exception:
            return
        if v != _last_external[0]:
            _last_external[0] = v
            for win in list(_open_windows):
                try:
                    win._refresh_tasks()
                except Exception as e:
                    print(f'[external] 새로고침 실패: {e}')

    _external_timer = QTimer()
    _external_timer.timeout.connect(_check_external_change)
    _external_timer.start(3000)

    # ── 마감 임박 알람 ────────────────────────────────────────────
    _urgent_toast = None  # GC 방지용 참조
    _shown_timed_alerts = set()  # (task_id, hours) 중복 방지

    def _check_urgent_tasks():
        global _urgent_toast
        from ui.dates import calc_dday
        from ui.chrome import UrgentToast
        urgent = []
        seen = set()
        for win_data in get_all_windows():
            for task in get_tasks(win_data['id']):
                if task.get('strikethrough') or not task.get('deadline'):
                    continue
                dday = calc_dday(task['deadline'])
                if dday.startswith('D+') or dday == '날짜오류':
                    continue
                is_urgent = (
                    dday == 'D-day' or '시간' in dday or
                    (dday.startswith('D-') and int(dday[2:]) <= 5)
                )
                if is_urgent and task['id'] not in seen:
                    urgent.append(task)
                    seen.add(task['id'])
        if urgent:
            _urgent_toast = UrgentToast(urgent)
            _urgent_toast.show()

    _settings_cache = _load_settings()
    _timed_alarm_enabled = [_settings_cache.get('timed_alarm_enabled', True)]

    def _check_timed_tasks():
        global _urgent_toast
        if not _timed_alarm_enabled[0]:
            return
        from datetime import datetime
        from ui.chrome import UrgentToast
        urgent = []
        now = datetime.now()

        for win_data in get_all_windows():
            for task in get_tasks(win_data['id']):
                if task.get('strikethrough') or not task.get('deadline'):
                    continue
                dl = task['deadline']
                if len(dl) <= 10:
                    continue
                try:
                    deadline_dt = datetime.strptime(dl, '%Y-%m-%d %H:%M')
                except ValueError:
                    continue
                remaining_min = (deadline_dt - now).total_seconds() / 60
                alerts = [(3, '3시간 후 마감'), (2, '2시간 후 마감'), (1, '1시간 후 마감'), (0.5, '30분 후 마감')]
                for threshold, label in alerts:
                    key = (task['id'], threshold)
                    target_min = threshold * 60
                    if abs(remaining_min - target_min) <= 5 and key not in _shown_timed_alerts:
                        _shown_timed_alerts.add(key)
                        t = dict(task)
                        t['notice'] = label
                        urgent.append(t)
                        break

        # 지난 마감 항목 정리
        to_remove = set()
        for key in _shown_timed_alerts:
            task_id, _ = key
            found = any(
                t['id'] == task_id
                for w in get_all_windows()
                for t in get_tasks(w['id'])
            )
            if not found:
                to_remove.add(key)
        _shown_timed_alerts.difference_update(to_remove)

        if urgent:
            _urgent_toast = UrgentToast(urgent)
            _urgent_toast.show()

    _alarm_interval = [_load_settings().get('alarm_interval_minutes', 180)]

    def _get_alarm_interval():
        return _alarm_interval[0]

    def _set_alarm_interval(minutes):
        _alarm_interval[0] = minutes
        if minutes == 0:
            _alarm_timer.stop()
        else:
            _alarm_timer.setInterval(minutes * 60 * 1000)
            if not _alarm_timer.isActive():
                _alarm_timer.start()
        s = _load_settings()
        s['alarm_interval_minutes'] = minutes
        _save_settings(s)

    def _get_timed_alarm_enabled():
        return _timed_alarm_enabled[0]

    def _set_timed_alarm_enabled(enabled):
        _timed_alarm_enabled[0] = enabled
        s = _load_settings()
        s['timed_alarm_enabled'] = enabled
        _save_settings(s)

    _alarm_callbacks['get'] = _get_alarm_interval
    _alarm_callbacks['set'] = _set_alarm_interval
    _alarm_callbacks['get_timed'] = _get_timed_alarm_enabled
    _alarm_callbacks['set_timed'] = _set_timed_alarm_enabled

    _alarm_timer = QTimer()
    _alarm_timer.timeout.connect(_check_urgent_tasks)
    if _alarm_interval[0] != 0:
        _alarm_timer.start(_alarm_interval[0] * 60 * 1000)
        QTimer.singleShot(10000, _check_urgent_tasks)    # 앱 시작 10초 후 첫 체크

    _timed_alarm_timer = QTimer()
    _timed_alarm_timer.timeout.connect(_check_timed_tasks)
    _timed_alarm_timer.start(60 * 1000)              # 1분마다

    _update_notifier = updater.UpdateNotifier()
    _banner_notifier = updater.StatusBannerNotifier()

    def _show_update_banner(msg: str, ms: int = 8000):
        if _open_windows:
            min_win = min(_open_windows, key=lambda w: w.window_id)
            min_win.title_bar.status_label.setText(msg)
        QTimer.singleShot(ms, _restore_titles)

    def _restore_titles():
        for win in _open_windows:
            win.title_bar.status_label.setText('')

    _banner_notifier.message_signal.connect(_show_update_banner, Qt.QueuedConnection)

    # 업데이트 뒤 처음 켰으면 한 줄로 알림 (큰 창 없이)
    _prev_version = updater.just_updated()
    if _prev_version:
        updater.clear_staged()
        QTimer.singleShot(2500, lambda: _show_update_banner(f'✨ {updater.APP_VERSION}로 업데이트됐어요', 10000))

    # 첫 사용 안내 (코치마크): 처음 켠 PC에서만, 업무 목록 창 위에 (ui/onboarding.py)
    def _start_onboarding():
        from ui import onboarding
        wins = [w for w in _open_windows if not getattr(w, '_memo_mode', True)] or _open_windows
        if wins:
            try:
                onboarding.maybe_start(wins[0])
            except Exception as e:
                print(f'[onboarding] {e}')
    QTimer.singleShot(900, _start_onboarding)

    # 공문 처리 소개 영상: PC마다 한 번, 다른 안내가 다 끝난 뒤에 물어봄 (ui/intro_video.py)
    def _ask_intro_video():
        from ui import intro_video
        wins = [w for w in _open_windows if not getattr(w, '_memo_mode', True)] or _open_windows
        if wins:
            try:
                intro_video.ask_when_free(wins[0])
            except Exception as e:
                print(f'[intro_video] {e}')
    QTimer.singleShot(1000, _ask_intro_video)

    def _open_calendar_on_start():
        """📌 고정 메뉴의 「서서니 노트를 켤 때 달력도 열기」 (컴퓨터를 켜면 자동 실행과 함께)."""
        try:
            from ui.calendar_view import startup_enabled
            if startup_enabled() and _open_windows:
                _open_windows[0]._show_monthly_calendar()
        except Exception:
            pass
    QTimer.singleShot(1200, _open_calendar_on_start)

    # 트레이 → 종료로 끌 때 받아 둔 업데이트 설치 (Windows 로그오프·종료 중에는 하지 않음)
    _session_ending = [False]
    app.commitDataRequest.connect(lambda *_: _session_ending.__setitem__(0, True))
    app.aboutToQuit.connect(lambda: None if _session_ending[0] else updater.install_on_quit())

    # 예전 「Claude 연결」이 Claude 앱에 남긴 ssnnote 커넥터 등록 지우기 (「커넥터 실행이 중지되었습니다」 알림 방지)
    def _cleanup_claude_connector():
        try:
            import claude_connect
            claude_connect.cleanup_old_connector()
        except Exception as e:
            print(f'[claude] 예전 커넥터 등록 지우기 실패: {e}')
    threading.Thread(target=_cleanup_claude_connector, daemon=True).start()

    threading.Thread(
        target=updater.check_for_update_on_startup,
        args=(_update_notifier, _banner_notifier),
        daemon=True,
    ).start()

    sys.exit(app.exec_())
