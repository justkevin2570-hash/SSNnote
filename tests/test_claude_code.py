"""Claude 구독(Claude Code CLI) 연결 — 가짜 claude로 명령줄·표준입력·환경변수·오류 메시지 확인 (실제 구독 호출 없음)."""
import json
import os
import subprocess

import pytest

pytest.importorskip('PyQt5')

FAKE_EXE = 'C:/fake/claude.exe'


class FakeProc:
    """subprocess.Popen 대신 쓰는 가짜. script는 테스트마다 다른 응답을 준다."""
    script = {}
    calls = []

    def __init__(self, args, **kw):
        self.args = args
        self.kw = kw
        self.cwd_existed = os.path.isdir(kw.get('cwd', ''))
        self.input = None
        self.killed = False
        self.terminated = False
        self.returncode = FakeProc.script.get('returncode', 0)
        FakeProc.calls.append(self)
        if FakeProc.script.get('popen_error'):
            raise FileNotFoundError(FakeProc.script['popen_error'])

    def communicate(self, input=None, timeout=None):
        self.input = input
        if FakeProc.script.get('hook'):
            FakeProc.script['hook']()
        if FakeProc.script.get('timeout') and not self.killed:
            raise subprocess.TimeoutExpired(self.args, timeout)
        return FakeProc.script.get('stdout', ''), FakeProc.script.get('stderr', '')

    def kill(self):
        self.killed = True

    def terminate(self):
        self.terminated = True


@pytest.fixture
def cc(tmp_path, monkeypatch):
    import ai_client as ai
    monkeypatch.setattr(ai, 'APPDATA_DIR', str(tmp_path))
    monkeypatch.setattr(ai, 'AI_MODE_FILE', str(tmp_path / 'ai_mode.txt'))
    monkeypatch.setattr(ai, 'CLAUDE_CODE_PATH_FILE', str(tmp_path / 'claude_code_path.txt'))
    monkeypatch.setattr(ai, 'CLAUDE_CODE_MODEL_FILE', str(tmp_path / 'claude_code_model.txt'))
    monkeypatch.setattr(ai.shutil, 'which', lambda name: FAKE_EXE)     # PATH에서 찾은 것처럼
    monkeypatch.setattr(ai.subprocess, 'Popen', FakeProc)
    FakeProc.script = {'stdout': json.dumps({'is_error': False, 'result': '안녕하세요'})}
    FakeProc.calls = []
    yield ai
    FakeProc.script = {}


def _reply(**extra):
    FakeProc.script = {'stdout': json.dumps({'is_error': False, 'result': '2. 장소: 시청각실', **extra})}


def test_command_line_is_print_json_without_tools_or_bare(cc):
    cc.ClaudeCodeAdapter.complete('시스템', '장소를 알려줘')
    args = FakeProc.calls[-1].args
    assert args[0] == FAKE_EXE
    for flag in ('-p', '--no-session-persistence'):
        assert flag in args
    assert args[args.index('--output-format') + 1] == 'json'
    assert args[args.index('--tools') + 1] == ''                     # 도구 전부 끄기
    assert args[args.index('--system-prompt') + 1] == '시스템'
    assert '--bare' not in args and '--model' not in args            # 기본 모델이면 --model을 넣지 않음


def test_prompt_goes_through_stdin(cc):
    cc.ClaudeCodeAdapter.complete('지시', '질문 본문 ' * 50)
    proc = FakeProc.calls[-1]
    assert proc.input == '질문 본문 ' * 50
    assert '질문 본문' not in ' '.join(proc.args)                    # 명령줄에는 질문이 없다


def test_api_keys_removed_and_run_in_empty_temp_folder(cc, monkeypatch):
    for name in ('ANTHROPIC_API_KEY', 'ANTHROPIC_AUTH_TOKEN', 'ANTHROPIC_BASE_URL', 'CLAUDE_CODE_OAUTH_TOKEN'):
        monkeypatch.setenv(name, 'secret')
    cc.ClaudeCodeAdapter.complete('지시', '질문')
    proc = FakeProc.calls[-1]
    for name in ('ANTHROPIC_API_KEY', 'ANTHROPIC_AUTH_TOKEN', 'ANTHROPIC_BASE_URL', 'CLAUDE_CODE_OAUTH_TOKEN'):
        assert name not in proc.kw['env']
    assert proc.kw['encoding'] == 'utf-8' and proc.kw['errors'] == 'replace'
    assert 'ssnnote_claude_' in proc.kw['cwd'] and proc.cwd_existed     # 실행 중에는 빈 임시 폴더
    assert not os.path.exists(proc.kw['cwd'])                            # 끝나면 지운다


def test_result_text_is_extracted(cc):
    _reply()
    assert cc.ClaudeCodeAdapter.complete('지시', '질문') == '2. 장소: 시청각실'


def test_model_option_only_when_chosen(cc):
    cc.save_claude_code_model('sonnet')
    cc.ClaudeCodeAdapter.complete('지시', '질문')
    args = FakeProc.calls[-1].args
    assert args[args.index('--model') + 1] == 'sonnet'
    cc.save_claude_code_model('gpt-x')                                  # 목록에 없는 값은 기본으로
    assert cc.load_claude_code_model() == ''


def test_long_system_prompt_moves_to_stdin(cc):
    long_system = '규칙 ' * 9000
    cc.ClaudeCodeAdapter.complete(long_system, '질문')
    proc = FakeProc.calls[-1]
    assert '--system-prompt' not in proc.args
    assert proc.input.startswith(long_system) and proc.input.endswith('질문')


def test_error_result_is_turned_into_korean_messages(cc):
    cases = [
        ({'is_error': True, 'result': 'You have hit your usage limit'}, '구독 사용 한도'),
        ({'is_error': True, 'result': 'Invalid API key · Please run /login'}, '로그인'),
        ({'is_error': True, 'result': '무언가 이상함'}, 'Claude 연결 실패'),
    ]
    for body, expected in cases:
        FakeProc.script = {'stdout': json.dumps(body)}
        with pytest.raises(cc.ClaudeCodeError, match=expected):
            cc.ClaudeCodeAdapter.complete('지시', '질문')


def test_nonzero_exit_without_json_is_an_error(cc):
    FakeProc.script = {'returncode': 1, 'stdout': '', 'stderr': 'not logged in, please authenticate'}
    with pytest.raises(cc.ClaudeCodeError, match='로그인'):
        cc.ClaudeCodeAdapter.complete('지시', '질문')


def test_timeout_is_killed_and_explained(cc):
    FakeProc.script = {'timeout': True}
    with pytest.raises(cc.ClaudeCodeError, match='너무 오래'):
        cc.ClaudeCodeAdapter.complete('지시', '질문')
    assert FakeProc.calls[-1].killed


def test_missing_executable_gives_install_message(cc, monkeypatch):
    monkeypatch.setattr(cc, 'find_claude_cli', lambda: None)
    with pytest.raises(cc.ClaudeCodeError, match='설치돼 있지 않아요'):
        cc.ClaudeCodeAdapter.complete('지시', '질문')
    assert FakeProc.calls == []                                          # 실행 자체를 하지 않음


def test_popen_failure_gives_install_message(cc):
    FakeProc.script = {'popen_error': 'no such file'}
    with pytest.raises(cc.ClaudeCodeError, match='설치돼 있지 않아요'):
        cc.ClaudeCodeAdapter.complete('지시', '질문')


def test_cancel_terminates_and_reports_cancel(cc):
    FakeProc.script = {'hook': lambda: cc.cancel_claude_code()}
    with pytest.raises(cc.ClaudeCodeError, match='취소'):
        cc.ClaudeCodeAdapter.complete('지시', '질문')
    assert FakeProc.calls[-1].terminated


def test_image_is_sent_as_stream_json(cc):
    import json as _json
    FakeProc.script = {'stdout': '{"type":"system"}\n{"type":"assistant"}\n'
                                 '{"type":"result","result":"교무기획부-4821","is_error":false}\n'}
    out = cc.ClaudeCodeAdapter.complete('지시', '질문', image_b64='aGk=')
    call = FakeProc.calls[-1]
    assert out == '교무기획부-4821' and cc.ClaudeCodeAdapter.supports_image is True
    assert '--input-format' in call.args and 'stream-json' in call.args and '--verbose' in call.args
    msg = _json.loads(call.input.strip())
    content = msg['message']['content']
    assert content[0]['type'] == 'image' and content[0]['source']['data'] == 'aGk='
    assert content[1] == {'type': 'text', 'text': '질문'}
    assert cc.ClaudeCodeAdapter.requires_api_key is False


def test_image_error_is_friendly(cc):
    FakeProc.script = {'stdout': '{"type":"result","result":"Please run /login","is_error":true}\n',
                       'returncode': 1}
    with pytest.raises(cc.ClaudeCodeError, match='로그인'):
        cc.ClaudeCodeAdapter.complete('지시', '질문', image_b64='aGk=')


def test_stream_gives_whole_answer_or_friendly_error(cc):
    chunks, done, errors = [], [], []
    cc.ClaudeCodeAdapter.stream_text('장소는?', chunks.append, done.append, errors.append, system='지시')
    assert chunks == ['안녕하세요'] and done == ['안녕하세요'] and errors == []
    FakeProc.script = {'stdout': json.dumps({'is_error': True, 'result': 'usage limit reached'})}
    errors.clear()
    cc.ClaudeCodeAdapter.stream_text('x', lambda t: None, lambda t: None, errors.append)
    assert errors and '사용 한도' in errors[0]


def test_status_reads_auth_status_json(cc, monkeypatch):
    FakeProc.script = {'stdout': json.dumps({'loggedIn': True, 'authMethod': 'claude.ai',
                                              'email': 'a@b.c', 'subscriptionType': 'pro'})}
    st = cc.claude_code_status()
    assert st['installed'] is True and st['logged_in'] is True
    assert st['email'] == 'a@b.c' and st['plan'] == 'pro'
    assert FakeProc.calls[-2].args[1:] == ['auth', 'status', '--json']
    assert FakeProc.calls[-1].args[1:] == ['--version']          # 로그인돼 있으면 Claude Code 버전도

    FakeProc.script = {'stdout': json.dumps({'loggedIn': False})}
    assert cc.claude_code_status()['logged_in'] is False

    FakeProc.script = {'stdout': json.dumps({'loggedIn': True, 'authMethod': 'api'})}      # 구독 로그인이 아니면 안 됨
    assert cc.claude_code_status()['logged_in'] is False

    FakeProc.script = {'stdout': 'not json'}
    assert cc.claude_code_status() == {'installed': True, 'logged_in': False, 'email': '', 'plan': '',
                                       'path': FAKE_EXE}


def test_status_when_not_installed(cc, monkeypatch):
    monkeypatch.setattr(cc, 'find_claude_cli', lambda: None)
    assert cc.claude_code_status()['installed'] is False
    assert FakeProc.calls == []


def test_login_and_logout_run_the_official_commands(cc):
    cc.claude_code_login()
    assert FakeProc.calls[-1].args[-3:] == ['auth', 'login', '--claudeai']
    cc.claude_code_logout()
    assert FakeProc.calls[-1].args[-2:] == ['auth', 'logout']
    FakeProc.script = {'returncode': 1, 'stderr': 'denied'}
    with pytest.raises(cc.ClaudeCodeError, match='로그인이 끝나지'):
        cc.claude_code_login()


def test_connection_test_reports_success_with_time(cc):
    ok, msg = cc.test_claude_code()
    assert ok and '연결 성공' in msg and '초' in msg
    assert FakeProc.calls[-1].input == '안녕이라고만 답해'
    FakeProc.script = {'stdout': json.dumps({'is_error': True, 'result': 'Please run /login'})}
    ok, msg = cc.test_claude_code()
    assert not ok and '로그인' in msg


def test_registered_as_a_provider(cc):
    assert 'claude_code' in cc._AI_MODES and cc.PROVIDER_LABELS['claude_code'] == 'Claude 구독'
    cc.save_ai_mode('claude_code')
    assert cc.get_adapter() is cc.ClaudeCodeAdapter
    assert cc.ai_status_text() == 'Claude 구독 · 기본 모델'
    cc.save_claude_code_model('opus')
    assert cc.ai_status_text() == 'Claude 구독 · Opus'          # 아직 써 보지 않아 버전은 모름
    assert cc.load_external_model_name() == 'Opus'


def test_text_only_and_privacy_follow_the_setting(cc, monkeypatch):
    import school_profile
    cc.save_ai_mode('claude_code')
    monkeypatch.setattr(school_profile, 'privacy_enabled', lambda: False)
    assert cc.text_only_required() is False                             # 그림을 직접 보냄
    monkeypatch.setattr(school_profile, 'privacy_enabled', lambda: True)
    assert cc.text_only_required() is True                              # 보호 모드면 글자만
    monkeypatch.setattr(school_profile, 'privacy_enabled', lambda: False)
    assert cc.masking_required() is False                               # 보호 모드를 따름 (항상 가리지 않음)
    monkeypatch.setattr(school_profile, 'privacy_enabled', lambda: True)
    assert cc.masking_required() is True


def test_path_setting_is_used_first(cc, tmp_path):
    exe = tmp_path / 'my_claude.exe'
    exe.write_text('x', encoding='utf-8')
    cc.save_claude_code_path(str(exe))
    assert cc.find_claude_cli() == str(exe)
    cc.save_claude_code_path(str(tmp_path / 'nope.exe'))
    assert cc.find_claude_cli() != str(tmp_path / 'nope.exe')           # 없는 경로는 무시


def test_install_runs_official_command_hidden(cc, monkeypatch):
    seen = {}

    def fake_run(args, **kw):
        seen['args'], seen['kw'] = args, kw
        return subprocess.CompletedProcess(args, 0, '', '')

    monkeypatch.setattr(cc.subprocess, 'run', fake_run)
    cc.install_claude_code()
    assert seen['args'][0] == 'powershell' and '-NoProfile' in seen['args']
    assert seen['args'][-1] == 'irm https://claude.ai/install.ps1 | iex'      # 공식 Windows 설치 명령
    assert seen['kw']['timeout'] >= 300 and seen['kw']['stdin'] == subprocess.DEVNULL


def test_install_failure_is_explained(cc, monkeypatch):
    monkeypatch.setattr(cc.subprocess, 'run',
                        lambda args, **kw: subprocess.CompletedProcess(args, 1, '', 'network down'))
    with pytest.raises(cc.ClaudeCodeError, match='설치에 실패'):
        cc.install_claude_code()


def test_actual_model_version_is_remembered_and_shown(cc):
    """Claude Code 결과의 modelUsage에서 실제로 쓴 모델을 읽어 별칭마다 기억하고, 상태 줄 · 연결 창에 버전을 보인다."""
    cc.save_ai_mode('claude_code')
    cc.save_claude_code_model('opus')
    opts = dict(cc.claude_code_model_options())
    assert '쓰면 버전이 표시돼요' in opts['opus']
    _reply(modelUsage={'claude-haiku-5-5': {'outputTokens': 3}, 'claude-opus-5-6': {'outputTokens': 120}})
    ok, msg = cc.test_claude_code()
    assert ok and 'Claude Opus 5.6' in msg
    assert cc.load_claude_code_seen() == {'opus': 'claude-opus-5-6'}
    assert cc.ai_status_text() == 'Claude 구독 · Opus 5.6'
    opts = dict(cc.claude_code_model_options())
    assert opts['opus'] == 'Opus — 가장 똑똑함 (지금: Claude Opus 5.6)'
    assert '쓰면 버전이 표시돼요' in opts['sonnet']
    _reply()                                            # modelUsage가 없으면 기억한 것을 그대로 둔다
    cc.ClaudeCodeAdapter.complete('s', 'p')
    assert cc.load_claude_code_seen() == {'opus': 'claude-opus-5-6'}


def test_claude_model_names_and_choices(cc):
    assert cc.claude_model_name('claude-sonnet-5-6') == 'Claude Sonnet 5.6'
    assert cc.claude_model_name('claude-haiku-4-5-20251001', short=True) == 'Haiku 4.5'
    assert cc.claude_model_name('kimi-k3') == 'kimi-k3'
    got = cc.claude_model_choices(['claude-haiku-5-5', 'claude-sonnet-5-5', 'claude-opus-5-6', 'claude-sonnet-5-6'])
    assert got[0] == ('claude-opus-5-6', 'Claude Opus 5.6  · 최신')
    assert ('claude-sonnet-5-5', 'Claude Sonnet 5.5') in got and ('claude-haiku-5-5', 'Claude Haiku 5.5  · 최신') in got
    assert cc.CLAUDE_DEFAULT_MODELS[:2] == ['claude-opus-5-6', 'claude-sonnet-5-6']


def _fake_cli(cc, monkeypatch, usage_by_alias, version='2.1.0'):
    """claude 실행을 흉내: --model 별칭마다 다른 모델로 답하고, --version · update에도 답한다."""
    import subprocess
    calls = []

    def run(args, stdin_text=None, timeout=None):
        calls.append(list(args))
        if args == ['--version']:
            return subprocess.CompletedProcess(args, 0, f'{version} (Claude Code)', '')
        if args == ['update']:
            return subprocess.CompletedProcess(args, 0, 'updated', '')
        alias = args[args.index('--model') + 1] if '--model' in args else ''
        mid = usage_by_alias.get(alias)
        data = {'is_error': False, 'result': '안녕'}
        if mid:
            data['modelUsage'] = {mid: {'outputTokens': 5}}
        return subprocess.CompletedProcess(args, 0, json.dumps(data), '')
    monkeypatch.setattr(cc, '_run_claude', run)
    return calls


def test_check_versions_fills_all_three_and_flags_old(cc, monkeypatch):
    _fake_cli(cc, monkeypatch, {'opus': 'claude-opus-5-6', 'sonnet': 'claude-sonnet-5-5', 'haiku': 'claude-haiku-5-5'})
    found = cc.check_claude_code_versions()
    assert found == {'opus': 'claude-opus-5-6', 'sonnet': 'claude-sonnet-5-5', 'haiku': 'claude-haiku-5-5'}
    opts = dict(cc.claude_code_model_options())
    assert opts['opus'] == 'Opus — 가장 똑똑함 (지금: Claude Opus 5.6)'
    assert opts['sonnet'] == 'Sonnet — 균형 (지금: Claude Sonnet 5.5 · 최신은 5.6)'
    assert opts['haiku'] == 'Haiku — 빠르고 가벼움 (지금: Claude Haiku 5.5)'
    assert cc.claude_code_outdated() is True


def test_update_runs_official_command_and_forgets_versions(cc, monkeypatch):
    calls = _fake_cli(cc, monkeypatch, {'sonnet': 'claude-sonnet-5-5'}, version='2.3.1')
    cc.check_claude_code_versions()
    assert cc.claude_code_outdated()
    assert cc.update_claude_code() == '2.3.1'
    assert ['update'] in calls
    assert cc.load_claude_code_seen() == {} and not cc.claude_code_outdated()
    assert cc.claude_code_cli_version() == '2.3.1'
