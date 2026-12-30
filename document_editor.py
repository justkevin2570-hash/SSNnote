import json
import re
import sys
import os

def _base_path():
    if getattr(sys, 'frozen', False):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))
import qtawesome as qta
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QTextEdit, QPushButton,
    QVBoxLayout, QHBoxLayout, QGridLayout, QWidget, QLabel, QLineEdit,
    QMessageBox, QInputDialog, QFrame, QSpinBox, QCheckBox, QDialog, QComboBox,
)
from PyQt5.QtCore import Qt, QTimer, QSize, QEvent, QThread, pyqtSignal
from PyQt5.QtGui import QFont, QTextCursor, QTextCharFormat, QColor, QSyntaxHighlighter
from ai_client import (AiStreamThread, PROVIDER_LABELS,
                        load_ai_mode, save_ai_mode, legacy_ai_name, load_external_model_name,
                        claude_code_status, claude_code_login, claude_code_logout,
                        install_claude_code, test_claude_code, CLAUDE_CODE_MODELS, claude_code_model_options,
                        check_claude_code_versions, update_claude_code, claude_code_outdated, CLAUDE_CODE_INSTALL_PAGE,
                        load_claude_code_model, save_claude_code_model,
                        load_claude_code_path, save_claude_code_path, masking_required,
                        codex_status, codex_login, codex_logout, install_codex, test_codex,
                        CODEX_EFFORTS, CODEX_INSTALL_PAGE, load_codex_effort, save_codex_effort,
                        load_codex_path, save_codex_path)

# 구독 계정 연동 창의 제공자별 글 · 함수 (Claude 구독 = Claude Code, ChatGPT 구독 = Codex CLI)
# 함수는 이름으로 적어 두고 부를 때 찾는다 (시험에서 가짜 함수로 바꿔 끼울 수 있게)
_SUB_SPECS = {
    'claude_code': {
        'title': 'Claude 구독 계정 연동', 'brand': 'Claude', 'cli': 'Claude Code', 'exe': 'claude',
        'intro': 'Claude Pro/Max 구독으로 동작합니다 · 사용량은 Claude 채팅·Claude Code와 같은 한도에서 차감 · '
                 '본인만 사용하세요 · 로그인 정보는 Claude Code가 보관하며 서서니노트는 저장하지 않습니다.',
        'status': 'claude_code_status', 'login': 'claude_code_login', 'logout': 'claude_code_logout',
        'install': 'install_claude_code', 'test': 'test_claude_code', 'page': CLAUDE_CODE_INSTALL_PAGE,
        'opt_label': 'AI 모델', 'options': claude_code_model_options,     # 실제로 쓴 버전을 함께 보여 줌
        'versions': 'check_claude_code_versions', 'update': 'update_claude_code', 'outdated': 'claude_code_outdated',
        'load_opt': load_claude_code_model, 'save_opt': save_claude_code_model,
        'load_path': load_claude_code_path, 'save_path': save_claude_code_path,
        'path_hint': '예: C:\\Users\\내이름\\.local\\bin\\claude.exe'},
    'codex': {
        'title': 'ChatGPT 구독 계정 연동', 'brand': 'ChatGPT', 'cli': 'Codex', 'exe': 'codex',
        'intro': 'ChatGPT Plus·Pro·Business·Edu 구독으로 동작합니다 · OpenAI 공식 Codex 프로그램을 씁니다 · '
                 '사용량은 ChatGPT 구독 한도에서 차감 · 본인만 사용하세요 · '
                 '로그인 정보는 Codex가 보관하며 서서니노트는 저장하지 않습니다.',
        'status': 'codex_status', 'login': 'codex_login', 'logout': 'codex_logout',
        'install': 'install_codex', 'test': 'test_codex', 'page': CODEX_INSTALL_PAGE,
        'opt_label': '답 속도', 'options': CODEX_EFFORTS,
        'load_opt': load_codex_effort, 'save_opt': save_codex_effort,
        'load_path': load_codex_path, 'save_path': save_codex_path,
        'path_hint': '예: C:\\Users\\내이름\\AppData\\Local\\Programs\\OpenAI\\Codex\\bin\\codex.exe'},
}
from school_profile import mask_for_ai
from doc_polish import (POLISH_SYSTEM, build_polish_prompt, diff_spans, restore_masked, leftover_masks)
from db import save_official_document, get_official_documents
from html import escape as html_escape  # noqa: E402
import doc_attach  # 붙임 줄을 붙임 개수에 맞춤
import doc_style   # 내 공문 스타일: 비슷한 저장 공문 + 나만의 작성 규칙을 AI에 함께 보냄
from ui.theme import keep_light  # 예산·공문 창은 라이트 전용
from ui.common import fit_to_screen, default_geometry, px, icon_png, icon_label, scaled_size, load_jua, _load_pretendard


# ── 색 · 디자인 (⋯ → 디자인): 포스트잇(기본) · 하늘하늘. 틀과 기능은 같고 색과 모양만 다르다 ──
class C:
    """지금 디자인의 색표. apply_design()이 값을 바꾼다 (아래 기본값 = 디자인을 고르기 전)."""
    BG        = '#F5F6F8'    # 창 바탕
    SURFACE   = '#FFFFFF'    # 카드·종이
    BORDER    = '#E3E6EB'
    BORDER_HI = '#CBD2DC'    # 마우스 올림
    TEXT      = '#1E293B'
    BODY      = '#2B3443'    # 공문 본문 글자
    MUTED     = '#64748B'
    FAINT     = '#94A3B8'
    HOVER     = '#F1F3F6'
    ACCENT    = '#4F46E5'    # 포인트 (링크 · 입력칸 테두리 · 진행 표시)
    ACCENT_HI = '#4338CA'
    ACCENT_SOFT = '#EEF0FD'
    ACCENT_LINE = '#C7CCF7'
    FOCUS     = '#A5B0F5'
    OK        = '#16A34A'
    OFF       = '#94A3B8'
    WARN      = '#D97706'
    PRIMARY, PRIMARY_HI, PRIMARY_OFF = '#4F46E5', '#4338CA', '#C7CCF7'   # [공문 작성] · [저장 후 나가기]
    HEADER    = '#FFFFFF'    # 머리줄 바탕
    HEADER_TEXT, HEADER_SUB = '', ''   # 머리줄 글자 · 아이콘 ('' = TEXT · MUTED)
    TOP       = '#FFFFFF'    # 위쪽(제목 · 관련 번호 · 도구줄)과 펼친 아래쪽 바탕
    SAVED_BG, SAVED_LINE, SAVED_TEXT, SAVED_HOVER = '#E6F6F3', '#A7DED4', '#0F766E', '#D3EFE9'   # [저장한 공문]
    KBD_BG, KBD_LINE, KBD_TEXT = '#F1F3F6', '#E3E6EB', '#2B3443'      # 단축키 글자 상자
    RULE      = ''           # 본문 줄 공책 선 색 ('' = 없음)
    R, R_CARD = 7, 10        # 둥근 모서리 (단추 · 칸 / 본문 · 요청 칸)
    FIELDS    = 'box'        # 제목 · 관련 번호 칸: box(네모 칸) · line(밑줄) · card(흰 카드 한 장)
    EDITOR_FONT = ''         # 본문 글꼴 ('' = 창 글꼴 Pretendard)
    SHOW_KEYS = False        # 단추에 단축키 글자 상자 보이기
    APP_ICON  = True         # 머리줄 왼쪽 아이콘
    ASK_LABEL = ''           # 요청 칸 앞 글자 ('' = 말풍선 아이콘)
    PROGRESS  = False        # 상태 줄에 「3 / 5 ▬▬ 다음은 …」 진행 막대


DESIGN_KEY = 'doc_design'
DEFAULT_DESIGN = 'note'
DESIGN_LABELS = {'note': '포스트잇', 'sky': '하늘하늘'}
_BASE_COLORS = {k: v for k, v in vars(C).items() if k.isupper()}
_DESIGNS = {
    # 포스트잇: 노란 메모지 · 갈색 단추 · 줄 공책 본문 — 서서니 메모와 같은 결
    'note': dict(
        BG='#FFF4BF', SURFACE='#FFFFFF', BORDER='#D9BC3C', BORDER_HI='#B89A22',
        TEXT='#3A2E12', BODY='#2A2410', MUTED='#6B561A', FAINT='#8C7A44', HOVER='#FFEB99',
        ACCENT='#7A5A00', ACCENT_HI='#5C4400', ACCENT_SOFT='#FFF1B8', ACCENT_LINE='#E9D57A', FOCUS='#B89A22',
        OK='#3F7A1E', OFF='#8C7A44', WARN='#A4510B',
        PRIMARY='#3A2E12', PRIMARY_HI='#1F180A', PRIMARY_OFF='#B8A979',
        HEADER='#FFE680', TOP='#FFF4BF',
        SAVED_BG='#FFE680', SAVED_LINE='#D9BC3C', SAVED_TEXT='#4A3A0C', SAVED_HOVER='#FFDA4D',
        KBD_BG='#FFF9DC', KBD_LINE='#C9AE45', KBD_TEXT='#4A3A0C',
        RULE='#F1E7BE', R=3, R_CARD=3, FIELDS='line', SHOW_KEYS=True, APP_ICON=False, ASK_LABEL='부탁'),
    # 하늘하늘: 하늘색 바탕 · 통통한 단추(아래 두께) · 둥근 흰 카드 · 아래 진행 막대 — 모양은 _sky_qss()
    'sky': dict(
        BG='#D9F0FF', SURFACE='#FFFFFF', BORDER='#C3DDF0', BORDER_HI='#8FBDE0',
        TEXT='#27406B', BODY='#22375C', MUTED='#365C8C', FAINT='#6F8DB3', HOVER='#EAF4FF',
        ACCENT='#1F6CC4', ACCENT_HI='#17549B', ACCENT_SOFT='#E3F1FF', ACCENT_LINE='#B5D8F7', FOCUS='#8FBDE0',
        OK='#2BB463', OFF='#8AA5C4', WARN='#B85008',
        PRIMARY='#EE6C1A', PRIMARY_HI='#DF5F0F', PRIMARY_OFF='#F5B78F',
        HEADER='#2F86EA', HEADER_TEXT='#FFFFFF', HEADER_SUB='#FFFFFF', TOP='transparent',
        SAVED_BG='#FFD23F', SAVED_LINE='#E0AE12', SAVED_TEXT='#5E4100', SAVED_HOVER='#FFDB66',
        KBD_BG='#DFECF8', KBD_LINE='#DFECF8', KBD_TEXT='#2F5487',
        RULE='', R=12, R_CARD=18, FIELDS='card', SHOW_KEYS=True, APP_ICON=False, ASK_LABEL='부탁',
        PROGRESS=True),
}


def current_design() -> str:
    """저장해 둔 디자인 (처음에는 포스트잇 — 없어진 결재판 · 처음을 고른 PC도 포스트잇)."""
    try:
        from db import get_setting
        name = get_setting(DESIGN_KEY, DEFAULT_DESIGN)
    except Exception:
        name = DEFAULT_DESIGN
    return name if name in _DESIGNS else DEFAULT_DESIGN


def apply_design(name: str) -> str:
    """색표(C)를 그 디자인으로 바꾼다. 이미 열린 창은 DocumentEditorWindow.set_design으로 다시 칠한다."""
    if name not in _DESIGNS:
        name = DEFAULT_DESIGN
    for k, v in _BASE_COLORS.items():
        setattr(C, k, v)
    for k, v in _DESIGNS[name].items():
        setattr(C, k, v)
    C.NAME = name
    if QApplication.instance() is not None:
        _load_pretendard()                          # 다른 창이 먼저 안 불러왔어도 앱에 넣은 글꼴로
        if name == 'sky':
            load_jua()
    return name


C.NAME = 'base'


_FONT = "'Pretendard GOV', 'Pretendard', 'Malgun Gothic'"

def _arrow_png(name: str, icon: str, color: str = None, size: int = 12) -> str:
    """스핀 박스 화살표 · 체크 표시 그림 (QSS image: url(...)용). 실패하면 '' (Qt 기본 모양).
    글꼴 배율만큼 키우고 200% · 300% 화면용 @2x · @3x 파일도 함께 만든다 (ui.common.icon_png).
    예전에는 16px 한 장을 처음 한 번만 만들어서, 배율이 다른 화면에서는 흐리게 늘어나 보였다."""
    return icon_png(icon, color or C.MUTED, size)


# ── 전체 QSS 테마 ─────────────────────────────────────────────────
def _fields_qss() -> str:
    """제목 · 관련 번호 줄 모양: 포스트잇(점선 밑줄) · 하늘하늘(흰 카드 한 장)."""
    if C.FIELDS == 'line':
        return f"""
    QFrame#FormRow {{ background: transparent; border: none; border-bottom: 1px dashed {C.BORDER}; }}
    QFrame#FormRow QLineEdit {{ background: transparent; border: none; border-radius: 0; padding: 4px 6px; }}
    QFrame#FormRow QLineEdit:focus {{ background: {C.SURFACE}; }}
"""
    if C.FIELDS == 'card':
        return f"""
    QFrame#FormRow {{ background: {C.SURFACE}; border: none; }}
    QFrame#FormRow[first="true"] {{ border-bottom: 2px solid {C.HOVER};
        border-top-left-radius: {C.R_CARD}px; border-top-right-radius: {C.R_CARD}px; }}
    QFrame#FormRow[first="false"] {{ border-bottom: 3px solid #A9D0EE;
        border-bottom-left-radius: {C.R_CARD}px; border-bottom-right-radius: {C.R_CARD}px; }}
    QFrame#FormRow QLineEdit {{ background: transparent; border: none; border-radius: 8px; padding: 4px 8px; font-weight: 500; }}
    QFrame#FormRow QLineEdit:focus {{ background: #F1F8FF; }}"""
    return """
    QFrame#FormRow { background: transparent; border: none; }"""


def _chunky(sel, bg, edge, hover, color='', depth=3) -> str:
    """통통한 단추: 아래쪽만 진한 색으로 두껍게, 누르면 그 두께만큼 내려간다."""
    ink = f'color: {color};' if color else ''
    parts = [p.strip() for p in sel.split(',')]
    on = lambda state: ', '.join(p + state for p in parts)
    return f"""
    {sel} {{ background: {bg}; border: none; border-bottom: {depth}px solid {edge}; {ink} }}
    {on(':hover')} {{ background: {hover}; border: none; border-bottom: {depth}px solid {edge}; {ink} }}
    {on(':pressed')} {{ background: {hover}; border: none; border-top: {depth}px solid transparent; {ink} }}"""


def _sky_qss() -> str:
    """「하늘하늘」만의 모양 (공통 QSS 뒤에 덧붙인다)."""
    # 주아는 제목 · 큰 단추 · 이름표에만. 획이 굵고 틈이 좁아 작은 단추에서는 ㄹ · ㅌ 받침이 뭉개진다 → 프리텐다드
    jua = "font-family: 'Jua', 'Pretendard'; font-weight: 400;"
    small = f"font-family: {_FONT}; font-weight: 600;"
    chip = 'QPushButton#StartChip, QPushButton#TypeChip'
    main = 'QPushButton#Primary, QPushButton#SaveButton'
    return f"""
    QWidget#DocCentral {{ background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #A9E0FF, stop:1 #E6F7FF); }}
    QFrame#Header {{ border-bottom: 4px solid #1F6CC4; }}
    QPushButton {{ {small} }}
    QLabel#WindowTitle {{ {jua} font-size: 16pt; padding-top: 3px; }}
    QLabel#FormKey {{ {jua} color: {C.ACCENT}; font-size: 11pt; padding: 3px 2px 0 14px; }}
    QLabel#AskLabel {{ {jua} color: {C.ACCENT}; font-size: 12pt; }}
    QLabel#StartHint {{ color: {C.MUTED}; padding: 0 4px; }}
    {_chunky('QPushButton', C.SURFACE, '#C3DAF0', '#F6FBFF', '#2F5487')}
    QPushButton#StartChip, QPushButton#TypeChip, QPushButton#SavedDocs, QPushButton#Chip {{ padding-top: 1px; }}
    QPushButton:disabled {{ background: #F2F8FD; border: none; border-bottom: 3px solid #DCEAF6; color: {C.FAINT}; }}
    QPushButton#Ghost, QPushButton#More, QPushButton#WinButton {{ background: transparent; border: none; color: white; }}
    QPushButton#Ghost:hover, QPushButton#More:hover, QPushButton#WinButton:hover {{
        background: rgba(255,255,255,0.20); border: none; border-radius: 10px; color: white; }}
    QPushButton#WinButton[close="true"]:hover {{ background: #E5484D; }}
    {_chunky(chip, C.SURFACE, '#C3DAF0', '#F6FBFF', '#2F5487')}
    {chip} {{ {small} font-size: 10.5pt; min-height: {px(28)}px; max-height: {px(28)}px; }}
    {_chunky('QPushButton#Chip', C.SURFACE, '#BCD8F2', '#F1F8FF', '#2F5487')}
    QPushButton#Chip {{ {small} border-radius: 12px; }}
    {_chunky('QPushButton#FieldCopy', '#EAF4FF', '#C3DAF0', '#DDEDFD', '#2F5487', 2)}
    QPushButton#FieldCopy {{ {small} min-height: {px(25)}px; max-height: {px(25)}px; border-radius: 10px; }}
    {_chunky('QPushButton#SavedDocs', C.SAVED_BG, C.SAVED_LINE, C.SAVED_HOVER, C.SAVED_TEXT)}
    QPushButton#SavedDocs {{ {small} font-size: 10.5pt; min-height: {px(28)}px; max-height: {px(28)}px; }}
    {_chunky(main, C.PRIMARY, '#C04E08', '#F47B2D', 'white', 4)}
    {main} {{ {jua} font-size: 11pt; }}
    QPushButton#Primary:disabled, QPushButton#SaveButton:disabled {{
        background: {C.PRIMARY_OFF}; border: none; border-bottom: 4px solid #E3A079; color: white; }}
    {_chunky('QPushButton#AIPrimaryButton', '#2BB463', '#1D8C4A', '#37C871', 'white')}
    QPushButton#AIPrimaryButton:disabled {{ background: #BFD6EA; border: none; border-bottom: 3px solid #A6C2DB; }}
    QPushButton[copied="true"], QPushButton#FieldCopy[copied="true"], QPushButton#StartChip[copied="true"] {{ background: #DDF8E7; border: none; border-bottom: 3px solid #A5DFBC; color: #11693A; }}
    QTextEdit#editor, QTextEdit#editor:focus {{ border: none; border-bottom: 3px solid #A9D0EE; }}
    QFrame#ChatBar {{ border: 2px solid {C.SURFACE}; border-bottom: 3px solid #A9D0EE; border-radius: {C.R_CARD}px; }}
    QFrame#ChatBar[focused="true"] {{ border: 2px solid #8FC5F5; border-bottom: 3px solid #6CAFEA; }}
    QLabel#Kbd {{ border: none; border-radius: 5px; padding: 1px 4px; }}
    QPushButton#Primary QLabel#Kbd, QPushButton#SaveButton QLabel#Kbd {{ background: rgba(120,40,0,0.28); color: white; }}
    QPushButton#Ghost QLabel#Kbd {{ background: rgba(255,255,255,0.22); color: white; }}
    QStatusBar {{ background: {C.SURFACE}; border-top: none; min-height: {px(32)}px; }}
    QLabel#StepCount {{ {jua} color: #2F5487; font-size: 11pt; padding: 0 2px 0 8px; }}
    QLabel#StepNext {{ color: {C.MUTED}; font-size: 9.5pt; font-weight: 600; }}
"""


def _style_template() -> str:
    """지금 색표(C)로 만든 전체 QSS."""
    return f"""
    QMainWindow, QDialog {{ background-color: {C.BG}; }}
    QWidget {{ font-family: {_FONT}; font-size: 11pt; color: {C.TEXT}; }}
    QLabel {{ background: transparent; color: {C.MUTED}; font-size: 10pt; }}
    QLabel#WindowTitle {{ color: {C.HEADER_TEXT or C.TEXT}; font-size: 13pt; font-weight: 700; }}
    QLabel#FieldLabel {{ color: {C.MUTED}; font-size: 10pt; font-weight: 600; }}
    QLabel#DialogTitle {{ color: {C.TEXT}; font-size: 12pt; font-weight: 700; }}
    QLabel#Hint {{ color: {C.MUTED}; font-size: 9pt; }}

    QFrame#Header {{ background: {C.HEADER}; border: none; border-bottom: 1px solid {C.BORDER}; }}
    QFrame#Card {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R_CARD}px; }}

    QLineEdit, QSpinBox {{
        background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R}px;
        padding: 5px 10px; color: {C.TEXT}; selection-background-color: {C.ACCENT_LINE};
        selection-color: {C.TEXT};
    }}
    QLineEdit:hover, QSpinBox:hover {{ border-color: {C.BORDER_HI}; }}
    QLineEdit:focus, QSpinBox:focus {{ border: 1px solid {C.ACCENT}; }}
    QSpinBox::up-button, QSpinBox::down-button {{
        subcontrol-origin: border; width: {px(18)}px; border: none; border-left: 1px solid {C.BORDER}; background: {C.BG};
    }}
    QSpinBox::up-button {{ subcontrol-position: top right; border-top-right-radius: {C.R}px; }}
    QSpinBox::down-button {{ subcontrol-position: bottom right; border-bottom-right-radius: {C.R}px;
        border-top: 1px solid {C.BORDER}; }}
    QSpinBox::up-button:hover, QSpinBox::down-button:hover {{ background: {C.HOVER}; }}
    QSpinBox::up-arrow {{ image: url(__UP__); width: {px(10)}px; height: {px(10)}px; }}
    QSpinBox::down-arrow {{ image: url(__DOWN__); width: {px(10)}px; height: {px(10)}px; }}

    QTextEdit#editor {{
        background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R_CARD}px;
        padding: 26px 34px; color: {C.BODY};
        selection-background-color: {C.ACCENT_LINE}; selection-color: {C.TEXT};
        {f"font-family: '{C.EDITOR_FONT}';" if C.EDITOR_FONT else ''}
    }}
    QTextEdit#editor:focus {{ border: 1px solid {C.FOCUS}; }}

    QFrame#ChatBar {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R_CARD + 2}px; }}
    QFrame#ChatBar[focused="true"] {{ border: 1px solid {C.ACCENT}; }}
    QFrame#ChatBar QTextEdit {{ background: transparent; border: none; padding: 2px 0; color: {C.TEXT}; }}

    QPushButton {{
        background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R}px;
        padding: 6px 14px; color: {C.TEXT}; font-weight: 600;
    }}
    QPushButton:hover {{ background: {C.HOVER}; border-color: {C.BORDER_HI}; }}
    QPushButton:pressed {{ background: {C.BORDER}; }}
    QPushButton:disabled {{ color: {C.FAINT}; background: {C.SURFACE}; border-color: {C.BORDER}; }}
    QPushButton#Ghost {{ background: transparent; border: 1px solid transparent; color: {C.MUTED}; padding: 6px 10px; }}
    QPushButton#Ghost:hover {{ background: {C.HOVER}; color: {C.TEXT}; }}
    QPushButton#Chip {{
        background: {C.BG}; border: 1px solid {C.BORDER}; border-radius: 15px;
        padding: 4px 12px; color: {C.TEXT}; font-size: 10pt; font-weight: 600; text-align: left;
    }}
    QPushButton#Chip:hover {{ background: {C.HOVER}; border-color: {C.BORDER_HI}; }}
    QPushButton#IconButton {{ padding: 0; }}
    QPushButton#DraftButton {{
        background: {C.ACCENT_SOFT}; border: 1px solid {C.ACCENT_LINE}; color: {C.ACCENT}; font-weight: 700;
    }}
    QPushButton#DraftButton:hover {{ background: #E3E6FC; border-color: {C.FOCUS}; }}
    QPushButton#DraftButton:disabled {{ background: {C.SURFACE}; border-color: {C.BORDER}; color: {C.FAINT}; }}
    QPushButton#TypeChip {{ padding: 0 10px; text-align: left; font-weight: 600; color: {C.TEXT}; }}
    QPushButton#TypeChip[guess="true"] {{ color: {C.BODY}; font-weight: 600; }}
    QFrame#StartPage {{ background: {C.TOP}; }}
    QWidget#Fold {{ background: {C.TOP}; }}
    QLabel#StartHint {{ font-size: 9pt; padding: 0 2px; }}
    QFrame#RecvCard {{ background: {C.BG}; border: 1px solid {C.BORDER}; border-radius: 8px; }}
    QPushButton#RecvToggle {{ background: transparent; border: none; text-align: left; padding: 7px 12px;
        font-weight: 600; color: {C.BODY}; }}
    QPushButton#RecvToggle:hover {{ color: {C.ACCENT}; }}
    QFrame#StartSep {{ background: {C.BORDER}; border: none; }}
    QPushButton#StartIcon {{ padding: 0; min-width: {px(30)}px; max-width: {px(30)}px; min-height: {px(30)}px; max-height: {px(30)}px; }}
    QPushButton#StartChip {{ padding: 0 10px; min-height: {px(30)}px; max-height: {px(30)}px; font-weight: 600; color: {C.TEXT}; }}
    QPushButton#SavedDocs {{ padding: 0 12px; min-height: {px(30)}px; max-height: {px(30)}px; font-weight: 700;
        background: {C.SAVED_BG}; border: 1px solid {C.SAVED_LINE}; color: {C.SAVED_TEXT}; }}
    QPushButton#SavedDocs:hover {{ background: {C.SAVED_HOVER}; border-color: {C.BORDER_HI}; }}
    QPushButton[copied="true"] {{ background: #ECFDF5; border-color: #A7F3D0; color: #047857; }}
    QListWidget#PastList {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: 8px; padding: 4px; }}
    QListWidget#PastList::item {{ padding: 8px 8px; border-radius: 6px; color: {C.TEXT}; }}
    QListWidget#PastList::item:selected {{ background: {C.ACCENT_SOFT}; color: {C.TEXT}; }}
    QPushButton#TypeChip[manual="true"] {{ border-color: {C.ACCENT_LINE}; color: {C.ACCENT}; }}
    QPushButton#SaveButton, QPushButton#Primary {{
        background: {C.PRIMARY}; border: 1px solid {C.PRIMARY}; color: white; font-weight: 700;
    }}
    QPushButton#SaveButton:hover, QPushButton#Primary:hover {{ background: {C.PRIMARY_HI}; border-color: {C.PRIMARY_HI}; }}
    QPushButton#SaveButton:disabled, QPushButton#Primary:disabled {{
        background: {C.PRIMARY_OFF}; border-color: {C.PRIMARY_OFF}; color: white; }}
    QPushButton#AIPrimaryButton {{ background: {C.PRIMARY}; border: none; border-radius: {C.R + 2}px; padding: 0; }}
    QPushButton#AIPrimaryButton:hover {{ background: {C.PRIMARY_HI}; }}
    QPushButton#AIPrimaryButton:disabled {{ background: {C.BORDER}; }}

    QCheckBox {{ color: {C.TEXT}; font-size: 10pt; spacing: 6px; background: transparent; }}

    QFrame#Panel {{ background: {C.SURFACE}; border: none; border-right: 1px solid {C.BORDER}; }}
    QWidget#PanelInner {{ background: {C.SURFACE}; }}
    QLabel#SectionTitle {{ color: {C.TEXT}; font-size: 11pt; font-weight: 700; }}
    QLabel#Thumb {{ background: {C.BG}; border: 1px solid {C.BORDER}; border-radius: 6px; }}
    QLabel#Status {{ color: {C.MUTED}; font-size: 9pt; }}
    QLabel#Status[state="error"] {{ color: #DC2626; }}
    QLabel#Status[state="done"] {{ color: {C.TEXT}; }}
    QPlainTextEdit, QDateEdit, QTimeEdit {{
        background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: 7px; padding: 4px 8px;
        color: {C.TEXT}; selection-background-color: {C.ACCENT_LINE}; selection-color: {C.TEXT};
    }}
    QPlainTextEdit:focus, QDateEdit:focus, QTimeEdit:focus {{ border: 1px solid {C.ACCENT}; }}
    QLineEdit:disabled, QPlainTextEdit:disabled, QDateEdit:disabled, QTimeEdit:disabled {{
        background: {C.BG}; color: {C.FAINT}; }}
    QWidget#PanelFooter {{ background: {C.SURFACE}; border-top: 1px solid {C.BORDER}; }}
    QCheckBox#FieldCheck {{ color: {C.MUTED}; font-weight: 600; }}
    QCheckBox::indicator {{ width: {px(15)}px; height: {px(15)}px; border: 1px solid {C.BORDER_HI}; border-radius: 4px;
        background: {C.SURFACE}; }}
    QCheckBox::indicator:checked {{ background: {C.ACCENT}; border-color: {C.ACCENT}; image: url(__CHECK__); }}
    QCheckBox::indicator:disabled {{ background: {C.BG}; border-color: {C.BORDER}; }}
    QDateEdit::drop-down {{ subcontrol-origin: padding; subcontrol-position: center right; width: {px(20)}px; border: none; }}
    QDateEdit::down-arrow {{ image: url(__DOWN__); width: {px(10)}px; height: {px(10)}px; }}
    QScrollBar:vertical {{ background: transparent; width: {px(8)}px; margin: 2px; }}
    QScrollBar::handle:vertical {{ background: {C.BORDER_HI}; border-radius: 3px; min-height: 30px; }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
    QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: transparent; }}
    QSplitter::handle {{ background: {C.BORDER}; }}
    QScrollArea {{ background: transparent; }}
    QListWidget {{
        background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: 8px; padding: 4px; outline: 0;
    }}
    QListWidget::item {{ padding: 7px 10px; border-radius: 6px; color: {C.TEXT}; }}
    QListWidget::item:hover {{ background: {C.HOVER}; }}
    QListWidget::item:selected {{ background: {C.ACCENT_SOFT}; color: {C.ACCENT}; }}

    QMenu {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: 8px; padding: 6px; }}
    QMenu::item {{ padding: 7px 16px 7px 12px; border-radius: 5px; color: {C.TEXT}; }}
    QMenu::item:selected {{ background: {C.HOVER}; }}
    QMenu::item:disabled {{ color: {C.FAINT}; }}
    QMenu::indicator {{ width: 0; height: 0; }}
    QMenu::separator {{ height: 1px; background: {C.BORDER}; margin: 5px 6px; }}

    QStatusBar {{ background: {C.HEADER if C.NAME == 'note' else C.BG}; color: {C.MUTED}; font-size: 9pt;
        border-top: 1px solid {C.BORDER}; }}
    QStatusBar::item {{ border: none; }}
    QStatusBar QLabel {{ color: {C.MUTED}; font-size: 9pt; padding: 0 6px; }}

    /* 단축키 글자 상자 (단추 오른쪽 · 요청 칸 앞) */
    QLabel#Kbd {{ font-family: Consolas, 'Cascadia Mono', monospace; font-size: 8pt; font-weight: 600;
        color: {C.KBD_TEXT}; background: {C.KBD_BG}; border: 1px solid {C.KBD_LINE}; border-bottom-width: 2px;
        border-radius: 3px; padding: 0 3px; }}
    QPushButton#Primary QLabel#Kbd, QPushButton#SaveButton QLabel#Kbd {{
        color: white; background: rgba(255,255,255,0.14); border-color: rgba(255,255,255,0.32); }}
    QLabel#AskLabel {{ color: {C.TEXT}; font-size: 10pt; font-weight: 700; }}
    QPushButton#More {{ background: transparent; border: 1px solid transparent; padding: 0; }}
    QPushButton#More:hover {{ background: {C.HOVER}; border-color: {C.BORDER}; }}
    QPushButton#WinButton {{ background: transparent; border: none; border-radius: 6px; padding: 0; }}
    QPushButton#WinButton:hover {{ background: {C.HOVER}; }}
    QPushButton#WinButton[close="true"]:hover {{ background: #FAD4D4; }}
    QPushButton#FieldCopy {{ padding: 0 9px; min-height: {px(26)}px; max-height: {px(26)}px; font-size: 9.5pt; font-weight: 600; }}

    /* 제목 · 관련 번호 줄 */
    QLabel#FormKey {{ color: {C.MUTED}; font-size: 10pt; font-weight: 700; padding: 0 2px 0 4px; }}
    {_fields_qss()}
    QToolTip {{ background: {C.TEXT}; color: white; border: none; padding: 4px 8px; }}
""" + (_sky_qss() if C.NAME == 'sky' else '')


def _style() -> str:
    """QApplication이 생긴 뒤에 만든다 (화살표 그림을 그리려면 필요)."""
    return (_style_template().replace('__UP__', _arrow_png('spin_up', 'fa5s.chevron-up', size=10))
            .replace('__DOWN__', _arrow_png('spin_down', 'fa5s.chevron-down', size=10))
            .replace('__CHECK__', _arrow_png('check_white', 'fa5s.check', 'white', size=10)))

# ── 문서 유형 ─────────────────────────────────────────────────────

_DOC_TYPE_LABELS = {
    'result_report':    '결과 보고',
    'home_letter':      '가정통신문 발송',
    'submit':           '제출',
    'recruit_announce': '채용 공고',
    'recruit_result':   '채용 결정',
    'purchase':         '품의/지출',
    'general':          '일반 계획/운영',
}


# 작은 시작 창의 종류 단추에 보일 짧은 이름
_DOC_TYPE_SHORT = {'general': '일반 계획', 'home_letter': '가정통신문'}

# 공문 종류 고르기 메뉴에 보일 순서
_DOC_TYPE_ORDER = ('general', 'result_report', 'submit', 'purchase',
                   'home_letter', 'recruit_announce', 'recruit_result')


def _detect_doc_type(title: str) -> str:
    """제목 키워드로 문서 유형 자동 판별. 전각 괄호(［］)도 지원."""
    # 전각 괄호를 반각으로 정규화 후 비교
    t = title.strip().replace('［', '[').replace('］', ']')
    if '[공고]' in t or '채용 계획 공고' in t or '채용 계획 재공고' in t:
        return 'recruit_announce'
    if '[채용]' in t:
        return 'recruit_result'
    if '가정통신문 발송' in t:
        return 'home_letter'
    if '결과 보고' in t or re.search(r'결과\s*$', t):
        return 'result_report'
    if '제출' in t:
        return 'submit'
    if any(k in t for k in ['지출', '지급']):
        return 'purchase'
    return 'general'


def _eul_reul(text: str) -> str:
    """마지막 글자 받침 여부로 '을'/'를' 자동 선택."""
    if not text:
        return '을(를)'
    code = ord(text[-1]) - 0xAC00
    if 0 <= code < 11172 and code % 28 != 0:
        return '을'
    return '를'


def _extract_subject(title: str) -> str:
    """제목에서 연도·접두어를 제거한 핵심 사업명 추출."""
    s = re.sub(r'^\d{4}(학년도|년도|년)?\.?\s*', '', title)  # 앞 연도+점 제거
    s = re.sub(r'^\[.+?\]\s*', '', s)                        # [공고] 등 반각 제거
    s = re.sub(r'^［.+?］\s*', '', s)                         # ［채용］ 전각 제거
    return s.strip()


def _make_attach_block(first_text: str, count: int) -> str:
    """붙임 블록 생성. first_text는 첫 번째 항목 내용(1부 포함). count=0이면 빈 문자열."""
    if count == 0:
        return ''
    if count == 1:
        return f"붙임  {first_text}.  끝."
    lines = [f"붙임  1. {first_text}."]
    for i in range(2, count + 1):
        suffix = "  끝." if i == count else ""
        lines.append(f"      {i}. 1부.{suffix}")
    return '\n'.join(lines)


def _get_template(title: str, doc_type: str, ref: str = '', attach_count: int = 1) -> str:
    """문서 유형별 뼈대 템플릿 반환. ref가 있으면 관련번호 자동 삽입. 붙임은 attach_count개."""
    text = _base_template(title, doc_type, ref, attach_count)
    if attach_count and doc_type == 'purchase' and not doc_attach.count(text):
        text = doc_attach.set_count(text, 1)[0].replace(f'붙임  {doc_attach.EMPTY}.', '붙임  견적서 1부.')
    text = doc_attach.set_count(text, attach_count, keep_filled=False)[0]
    if not text.rstrip().endswith('끝.'):              # 붙임이 없으면 본문 마지막 줄에 「끝.」
        text = text.rstrip() + '  끝.'
    return text


def _base_template(title: str, doc_type: str, ref: str = '', attach_count: int = 1) -> str:
    subject  = _extract_subject(title)
    josa     = _eul_reul(title)
    ref_line = f"1. 관련: {ref}\n" if ref else "1. 관련: \n"

    if doc_type == 'result_report':
        attach = re.sub(r'\s*(결과\s*보고|결과)\s*$', '', subject).strip()
        attach_block = _make_attach_block(f"{attach} 결과 1부", attach_count)
        body = (
            f"{ref_line}"
            f"2. {title}{josa} 다음과 같이 보고합니다.\n"
            "  가. 일시: \n"
            "  나. 장소: \n"
            "  다. 인원: \n"
            "  라. 내용: \n"
        )
        return body + ("\n" + attach_block if attach_block else "")
    elif doc_type == 'home_letter':
        attach = re.sub(r'\s*가정통신문\s*발송\s*$', '', subject).strip()
        attach_block = _make_attach_block(f"{attach} 가정통신문 1부", attach_count)
        body = (
            f"{ref_line}"
            f"2. {title}{josa} 붙임과 같이 발송하고자 합니다.\n"
        )
        return body + ("\n" + attach_block if attach_block else "")
    elif doc_type == 'submit':
        attach_word = re.sub(r'\s*제출\s*$', '', subject).strip()
        josa_submit = _eul_reul(attach_word)
        attach_block = _make_attach_block(f"{attach_word} 1부", attach_count)
        body = (
            f"{ref_line}"
            f"2. {attach_word}{josa_submit} 붙임과 같이 제출하고자 합니다.\n"
        )
        return body + ("\n" + attach_block if attach_block else "")
    elif doc_type == 'recruit_announce':
        attach = re.sub(r'\s*(채용\s*계획\s*(재)?공고(\(.+?\))?|공고(\(.+?\))?)$', '', subject).strip()
        return (
            f"{ref_line}"
            f"2. {title}{josa} 다음과 같이 공고하고자 합니다.\n"
            "  가. 채용예정인원 및 과목:\n"
            "      구분 | 채용 과목 | 선발예정 인원 | 채용기간 | 비고\n\n"
            "  나. 접수기간: \n"
            "  다. 접수장소: \n"
            "  라. 공고방법: 인터넷 홈페이지(전라남도교육청)\n"
            "  마. 공고일자: \n\n"
            f"붙임  1. {attach} 공고문 1부.\n"
            "      2. 서류평가 및 면접평가표 1부.(별첨)\n"
            "      3. 서류 및 면접 전형 평가표 1부.(별첨)  끝."
        )
    elif doc_type == 'recruit_result':
        return (
            f"{ref_line}"
            f"2. {title}{josa} 다음과 같이 채용하고자 합니다.\n"
            "  가. 채용 대상자:\n"
            "      연번 | 학교명 | 성명 | 생년월일 | 자격증 | 운용요일 | 비고\n\n"
            "  나. 강사 채용 기간: \n"
            "  다. 강사 채용 과목: \n"
            "  라. 강사 근무 시간: \n"
            "  마. 강사 수당: \n\n"
            "붙임  1. 서류(적부) 전형 평가표 1부.(별첨)\n"
            "      2. 응시원서 및 자기소개서 1부.(별첨)\n"
            "      3. 채용계약서 1부.(별첨)  끝."
        )
    elif doc_type == 'purchase':
        return (
            f"{ref_line}"
            f"2. {title}{josa} 다음과 같이 지출하고자 합니다.\n"
            "  가. 일시: \n"
            "  나. 장소: \n"
            "  다. 대상: \n"
            "  라. 내용: \n"
            "  마. 내역: \n"
            "  바. 예상금액: 원.  끝."
        )
    else:  # general
        attach = re.sub(r'\s*(운영\s*)?계획\s*$', '', subject).strip()
        attach_block = _make_attach_block(f"{attach} 계획 1부", attach_count)
        body = (
            f"{ref_line}"
            f"2. {title}{josa} 다음과 같이 운영하고자 합니다.\n"
            "  가. 일시: \n"
            "  나. 장소: \n"
            "  다. 대상: \n"
            "  라. 내용: \n"
        )
        return body + ("\n" + attach_block if attach_block else "")


# ── 공문 규정 자동 보정 ──────────────────────────────────────────

def _correct_document_format(body: str) -> str:
    """공문 규정에 따라 본문 자동 보정 (날짜·들여쓰기·끝.·빈필드)."""
    if not body.strip():
        return body

    # 1. 날짜 마침표 보정: "2026. 4. 28" → "2026. 4. 28."
    body = re.sub(
        r'(?<!\d)(\d{4}\.\s*\d{1,2}\.\s*\d{1,2})(?![.\d])',
        r'\1.',
        body
    )

    # 2. 들여쓰기 보정: 가/나/다/라/마/바 앞 공백 2칸 강제
    lines = body.split('\n')
    corrected = []
    for line in lines:
        # 가-바 항목: 앞에 공백 2칸
        if re.match(r'^ {0,1}[가나라다마바]\.\s', line):
            line = '  ' + line.lstrip()
        # 1)2)3) 항목: 앞에 공백 4칸
        elif re.match(r'^ {0,3}\d\)\s', line):
            line = '    ' + line.lstrip()
        corrected.append(line)
    body = '\n'.join(corrected)

    # 3. 빈 필드 마커: ": \n" 또는 ": $" → ": [미입력]"
    body = re.sub(r':\s*\n', ': [미입력]\n', body)
    body = re.sub(r':\s*$', ': [미입력]', body)

    # 4. 끝. 보장: 마지막이 "끝."으로 끝나지 않으면 추가
    stripped = body.rstrip()
    if not stripped.endswith('끝.'):
        body = stripped + '\n\n끝.'

    return body


class _SpaceWidth(QSyntaxHighlighter):
    """본문의 스페이스마다 글자 간격을 더해 폭을 맞춘다 (PlainPasteDocEdit.fit_space_width)."""
    extra = 0.0

    def highlightBlock(self, text):
        if not self.extra or ' ' not in text:
            return
        fmt = QTextCharFormat()
        fmt.setFontLetterSpacingType(QFont.AbsoluteSpacing)
        fmt.setFontLetterSpacing(self.extra)
        i, n = 0, len(text)
        while i < n:
            if text[i] == ' ':
                j = i
                while j < n and text[j] == ' ':
                    j += 1
                self.setFormat(i, j - i, fmt)
                i = j
            else:
                i += 1


class PlainPasteDocEdit(QTextEdit):
    rule_color = ''          # 줄 공책 선 색 (포스트잇 디자인). '' = 선 없음

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._space_hl = _SpaceWidth(self.document())
        self.fit_space_width()

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() == QEvent.FontChange:            # 디자인(QSS)이 글꼴을 바꾸면 다시 맞춤
            self.fit_space_width()

    def fit_space_width(self):
        """스페이스 폭을 한글 반 글자로 — 에듀파인 기안기처럼 「붙임  1.」 아래에서 스페이스 6칸 + 「2.」가
        「1.」과 같은 세로줄에 오도록 (한글 1자 = 스페이스 2칸). 글꼴은 그대로, 화면에 보이는 폭만 바꾼다
        (본문 글자 · 되돌리기 기록에는 남지 않음)."""
        from PyQt5.QtGui import QFontMetricsF
        fm = QFontMetricsF(self.font())
        extra = round(fm.horizontalAdvance('붙임') / 4 - fm.horizontalAdvance(' '), 2)
        hl = getattr(self, '_space_hl', None)
        if hl is not None and hl.extra != extra:
            hl.extra = extra
            hl.rehighlight()

    def paintEvent(self, event):
        if self.rule_color:
            self._paint_rules()
        super().paintEvent(event)

    def _paint_rules(self):
        """글 줄마다 밑에 옅은 선, 글이 끝난 아래로도 같은 간격으로 이어서 (스크롤과 함께 움직임)."""
        from PyQt5.QtGui import QPainter, QPen
        vp = self.viewport()
        p = QPainter(vp)
        p.setPen(QPen(QColor(self.rule_color), 1))
        doc = self.document()
        lay = doc.documentLayout()
        dy = -self.verticalScrollBar().value()
        w = vp.width()
        y, step = None, None
        block = doc.begin()
        while block.isValid():
            r = lay.blockBoundingRect(block)
            tl = block.layout()
            for i in range(tl.lineCount()):
                line = tl.lineAt(i)
                step = line.height() * 1.23                 # 본문 줄간격 123%
                y = r.top() + line.y() + step
                if 0 <= y + dy <= vp.height():
                    p.drawLine(0, int(y + dy) - 2, w, int(y + dy) - 2)
            block = block.next()
        if step is None:
            step = self.fontMetrics().height() * 1.23
            y = doc.documentMargin()
        while y + dy < vp.height():
            y += step
            p.drawLine(0, int(y + dy) - 2, w, int(y + dy) - 2)
        p.end()

    def insertFromMimeData(self, source):
        if not source.hasText():
            super().insertFromMimeData(source)
            return
        cursor = self.textCursor()
        start = cursor.selectionStart()                  # 붙여넣은 글 처음 (글꼴 맞추기용)
        cursor.insertText(source.text())
        end = cursor.position()
        fmt_cur = QTextCursor(cursor)
        fmt_cur.setPosition(start)
        fmt_cur.setPosition(end, QTextCursor.KeepAnchor)
        char_fmt = QTextCharFormat()
        char_fmt.setFont(self.font())
        fmt_cur.mergeCharFormat(char_fmt)
        cursor.setPosition(end)                          # 커서는 붙여넣은 글 맨 끝 (보통 프로그램처럼)
        self.setTextCursor(cursor)
        self.ensureCursorVisible()


class ApiKeyDialog(QDialog):
    """API 키 입력 + 저장 여부 체크박스 다이얼로그."""
    def __init__(self, title: str, label: str, current_key: str = '', parent=None, hint: str = ''):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        self.setStyleSheet(_style())
        self.setFixedWidth(px(460))

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 20, 22, 18)
        layout.setSpacing(8)

        head = QLabel(title)
        head.setObjectName('DialogTitle')
        layout.addWidget(head)
        lbl = QLabel(label)
        lbl.setWordWrap(True)
        layout.addWidget(lbl)
        layout.addSpacing(2)

        row = QHBoxLayout()
        row.setSpacing(6)
        self._key_edit = QLineEdit()
        self._key_edit.setPlaceholderText('API 키를 붙여 넣으세요')
        self._key_edit.setText(current_key)
        self._key_edit.setEchoMode(QLineEdit.Password)
        self._key_edit.setMinimumHeight(px(36))
        row.addWidget(self._key_edit, 1)
        self._btn_eye = QPushButton()
        self._btn_eye.setObjectName('IconButton')
        self._btn_eye.setFixedSize(px(36), px(36))
        self._btn_eye.setIcon(qta.icon('fa5s.eye', color=C.MUTED))
        self._btn_eye.setIconSize(scaled_size(16))
        self._btn_eye.setToolTip('키 보기')
        self._btn_eye.setCheckable(True)
        self._btn_eye.toggled.connect(lambda on: self._key_edit.setEchoMode(
            QLineEdit.Normal if on else QLineEdit.Password))
        row.addWidget(self._btn_eye)
        layout.addLayout(row)

        if hint:
            h = QLabel(hint)
            h.setObjectName('Hint')
            h.setWordWrap(True)
            h.setTextInteractionFlags(Qt.TextSelectableByMouse)
            layout.addWidget(h)

        self._save_cb = QCheckBox('이 PC에 키 저장 (Windows 암호화)')
        self._save_cb.setChecked(True)
        layout.addWidget(self._save_cb)
        layout.addSpacing(6)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        btn_cancel = QPushButton('취소')
        btn_cancel.setMinimumHeight(px(34))
        btn_cancel.clicked.connect(self.reject)
        btn_ok = QPushButton('다음')
        btn_ok.setObjectName('Primary')
        btn_ok.setMinimumHeight(px(34))
        btn_ok.setDefault(True)
        btn_ok.clicked.connect(self.accept)
        btn_row.addWidget(btn_cancel)
        btn_row.addWidget(btn_ok)
        layout.addLayout(btn_row)
        keep_light(self)

    def key(self) -> str:
        return self._key_edit.text().strip()

    def should_save(self) -> bool:
        return self._save_cb.isChecked()


class _BgCall(QThread):
    """오래 걸리는 일(claude 실행 등)을 뒤 스레드에서 한다. 끝나면 done(결과), 실패하면 failed(메시지)."""
    done = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(self, fn, *args):
        super().__init__()
        self._fn, self._args = fn, args

    def run(self):
        try:
            self.done.emit(self._fn(*self._args))
        except Exception as e:
            self.failed.emit(str(e))


class ClaudeCodeDialog(QDialog):
    """구독 계정 연동: 설치 → 로그인 → 모델(답 속도) → 연결 확인 → 저장. 모든 CLI 호출은 뒤 스레드에서.
    kind: 'claude_code'(Claude 구독) · 'codex'(ChatGPT 구독)."""

    def __init__(self, parent=None, kind='claude_code'):
        super().__init__(parent)
        self._job = None
        self._st = None
        self._kind = kind
        sp = self._sp = _SUB_SPECS[kind]
        self.setWindowTitle(sp['title'])
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        self.setStyleSheet(_style())
        self.setFixedWidth(px(480))

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 20, 22, 18)
        layout.setSpacing(10)

        head = QLabel(sp['title'])
        head.setObjectName('DialogTitle')
        layout.addWidget(head)
        intro = QLabel(sp['intro'])
        intro.setObjectName('Hint')
        intro.setWordWrap(True)
        intro.ensurePolished()                                 # 줄바꿈 높이를 미리 계산해 잘리지 않게
        intro.setMinimumHeight(intro.heightForWidth(px(480) - 44))
        layout.addWidget(intro)

        self.lbl_status = QLabel('확인 중…')
        self.lbl_status.setStyleSheet(f'color: {C.TEXT}; font-weight: 700;')
        self.lbl_status.setWordWrap(True)
        layout.addWidget(self.lbl_status)
        self.lbl_progress = QLabel()
        self.lbl_progress.setObjectName('Hint')
        self.lbl_progress.setWordWrap(True)
        layout.addWidget(self.lbl_progress)

        row = QHBoxLayout()
        row.setSpacing(6)
        self.btn_install = QPushButton('설치')
        self.btn_install.setIcon(qta.icon('fa5s.download', color=C.ACCENT))
        self.btn_install.setCursor(Qt.PointingHandCursor)
        self.btn_install.clicked.connect(self._install)
        self.btn_account = QPushButton(f"{sp['brand']}로 로그인")
        self.btn_account.setCursor(Qt.PointingHandCursor)
        self.btn_account.clicked.connect(self._login_or_logout)
        row.addWidget(self.btn_install)
        row.addWidget(self.btn_account)
        row.addStretch()
        layout.addLayout(row)

        self.lbl_link = QLabel(f'설치가 안 되면 공식 설치 안내를 보세요: '
                               f'<a href="{sp["page"]}">{sp["page"]}</a>')
        self.lbl_link.setObjectName('Hint')
        self.lbl_link.setOpenExternalLinks(True)
        layout.addWidget(self.lbl_link)

        layout.addSpacing(4)
        lbl_model = QLabel(sp['opt_label'])
        lbl_model.setObjectName('FieldLabel')
        layout.addWidget(lbl_model)
        self.cmb_model = QComboBox()
        self._fill_options(sp['load_opt']())
        layout.addWidget(self.cmb_model)

        lbl_path = QLabel(f"{sp['exe']} 실행 파일 (비우면 자동으로 찾아요)")
        lbl_path.setObjectName('FieldLabel')
        layout.addWidget(lbl_path)
        self.edit_path = QLineEdit(sp['load_path']())
        self.edit_path.setPlaceholderText(sp['path_hint'])
        self.edit_path.setMinimumHeight(px(34))
        layout.addWidget(self.edit_path)

        test_row = QHBoxLayout()
        test_row.setSpacing(8)
        self.btn_test = QPushButton('연결 확인')
        self.btn_test.clicked.connect(self._test)
        self.lbl_test = QLabel()
        self.lbl_test.setWordWrap(True)
        test_row.addWidget(self.btn_test)
        test_row.addWidget(self.lbl_test, 1)
        layout.addLayout(test_row)
        # Claude 구독: 세 모델 버전을 한 번에 확인 · Claude Code가 옛 버전이면 업데이트
        ver_row = QHBoxLayout()
        ver_row.setSpacing(8)
        self.btn_versions = QPushButton('버전 확인')
        self.btn_versions.setToolTip('Opus · Sonnet · Haiku에 아주 짧게 한 번씩 물어 실제 버전을 알아봐요 (구독 사용량 조금)')
        self.btn_versions.clicked.connect(self._check_versions)
        self.btn_update = QPushButton(f"{sp['cli']} 업데이트")
        self.btn_update.setIcon(qta.icon('fa5s.sync-alt', color=C.ACCENT))
        self.btn_update.setToolTip(f"최신 모델을 쓰려면 {sp['cli']}를 최신으로 바꿔요 (공식 업데이트 명령)")
        self.btn_update.clicked.connect(self._update_cli)
        ver_row.addWidget(self.btn_versions)
        ver_row.addWidget(self.btn_update)
        ver_row.addStretch()
        layout.addLayout(ver_row)
        has_ver = 'versions' in sp
        self.btn_versions.setVisible(has_ver)
        self.btn_update.setVisible(has_ver and globals()[sp['outdated']]())
        layout.addSpacing(6)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        self.btn_save = QPushButton('저장')
        self.btn_save.setObjectName('Primary')
        self.btn_save.setMinimumHeight(px(34))
        self.btn_save.setDefault(True)
        self.btn_save.clicked.connect(self._save)
        btn_cancel = QPushButton('취소')
        btn_cancel.setMinimumHeight(px(34))
        btn_cancel.clicked.connect(self.reject)
        btn_row.addWidget(self.btn_save)
        btn_row.addWidget(btn_cancel)
        layout.addLayout(btn_row)
        keep_light(self)
        self.btn_install.hide()
        self.btn_account.hide()
        self.lbl_link.hide()

        self._refresh_status()

    # ── 뒤 스레드 실행: 한 번에 하나만, 끝나면 on_done / 실패하면 on_fail ──
    def _run(self, fn, *args, progress='', on_done, on_fail=None):
        if self._job is not None and self._job.isRunning():
            return False
        self._set_busy(True, progress)
        job = _BgCall(fn, *args)
        job.done.connect(lambda r: self._finish(on_done, r))
        job.failed.connect(lambda m: self._finish_fail(on_fail, m))
        self._job = job
        job.start()
        return True

    def _set_busy(self, busy, progress=''):
        self.lbl_progress.setText(progress)
        for w in (self.btn_install, self.btn_account, self.btn_test, self.btn_save,
                  self.btn_versions, self.btn_update):
            w.setEnabled(not busy)

    def _finish(self, on_done, result):
        self._set_busy(False)
        on_done(result)

    def _finish_fail(self, on_fail, msg):
        self._set_busy(False)
        if on_fail:
            on_fail(msg)
        else:
            self._show_error(self._sp['title'], msg)

    def _show_error(self, title, msg):
        self.lbl_progress.setText('')
        QMessageBox.warning(self, title, msg)

    # ── 상태 ──
    def _refresh_status(self, note=''):
        self.lbl_status.setText('확인 중…')
        self._run(globals()[self._sp['status']], on_done=lambda st: self._after_status(st, note))

    def _after_status(self, st, note=''):
        self._show_status(st)
        self.lbl_progress.setText(note)

    def _show_status(self, st):
        self._st = st
        if not st['installed']:
            text, color = '설치 안 됨 — [설치]를 눌러 주세요.', C.WARN
        elif st['logged_in']:
            plan = st['plan'].capitalize() if st['plan'] else ''
            who = ' · '.join(x for x in (st['email'], f'{plan} 구독' if plan else '') if x)
            text, color = '✓ 로그인됨' + (f' ({who})' if who else ''), C.OK
            if st.get('version'):
                text += f" · {self._sp['cli']} {st['version']}"
        else:
            text, color = f"로그인 필요 — [{self._sp['brand']}로 로그인]을 눌러 주세요.", C.WARN
        self.lbl_status.setText(text)
        self.lbl_status.setStyleSheet(f'color: {color}; font-weight: 700;')
        self.btn_install.setVisible(not st['installed'])
        self.lbl_link.setVisible(not st['installed'])
        self.btn_account.setVisible(st['installed'])
        self.btn_account.setText('로그아웃' if st['logged_in'] else f"{self._sp['brand']}로 로그인")

    # ── 동작 ──
    def _install(self):
        self._run(globals()[self._sp['install']], progress=f"{self._sp['cli']}를 설치하는 중… (1~2분 걸릴 수 있어요)",
                  on_done=lambda _: self._refresh_status('설치했어요.'),
                  on_fail=lambda m: self._show_error('설치 실패', m))

    def _login_or_logout(self):
        if self._st and self._st.get('logged_in'):
            brand = self._sp['brand']
            ans = QMessageBox.question(self, f'{brand} 로그아웃', f'{brand} 구독 로그인을 끊을까요?',
                                       QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if ans != QMessageBox.Yes:
                return
            self._run(globals()[self._sp['logout']], progress='로그아웃하는 중…',
                      on_done=lambda _: self._refresh_status('로그아웃했어요.'),
                      on_fail=lambda m: self._show_error('로그아웃 실패', m))
            return
        self._run(globals()[self._sp['login']], progress=f"브라우저에서 {self._sp['brand']} 로그인 후 승인해 주세요…",
                  on_done=lambda _: self._refresh_status('로그인했어요.'),
                  on_fail=lambda m: self._show_error('로그인 실패', m))

    def _test(self):
        self._save_path_and_model()
        self.lbl_test.setText('확인하는 중… (몇 초 걸려요)')
        self._run(globals()[self._sp['test']], self.cmb_model.currentData() or '',
                  on_done=self._show_test, on_fail=lambda m: self._show_test((False, m)))

    def _fill_options(self, current):
        """모델 고르기 목록을 채운다 (Claude 구독은 연결 시험 뒤 실제 버전이 붙도록 다시 채움)."""
        opts = self._sp['options']
        opts = opts() if callable(opts) else opts
        self.cmb_model.blockSignals(True)
        self.cmb_model.clear()
        for value, label in opts:
            self.cmb_model.addItem(label, value)
        self.cmb_model.setCurrentIndex(max(0, self.cmb_model.findData(current)))
        self.cmb_model.blockSignals(False)

    def _check_versions(self):
        self.lbl_test.setText('세 모델 버전을 확인하는 중… (10~30초)')
        self._run(globals()[self._sp['versions']], progress='Opus · Sonnet · Haiku에 차례로 물어보는 중…',
                  on_done=self._after_versions,
                  on_fail=lambda m: self._show_test((False, m)))

    def _after_versions(self, found):
        self._fill_options(self.cmb_model.currentData() or '')
        outdated = globals()[self._sp['outdated']]()
        self.btn_update.setVisible(outdated)
        if not found:
            self._show_test((False, f"{self._sp['cli']}가 버전을 알려 주지 않았어요. [{self._sp['cli']} 업데이트]를 해 보세요."))
            self.btn_update.setVisible(True)
        elif outdated:
            self._show_test((False, f"최신이 아닌 모델이 있어요. [{self._sp['cli']} 업데이트]를 누르면 최신 모델을 써요."))
        else:
            self._show_test((True, '모두 최신 버전이에요.'))

    def _update_cli(self):
        cli = self._sp['cli']
        self.lbl_test.setText('')
        self._run(globals()[self._sp['update']], progress=f'{cli}를 최신으로 바꾸는 중… (1~2분 걸릴 수 있어요)',
                  on_done=self._after_update,
                  on_fail=lambda m: self._show_error(f'{cli} 업데이트 실패', m))

    def _after_update(self, version):
        self._fill_options(self.cmb_model.currentData() or '')
        self.lbl_progress.setText(f"{self._sp['cli']}를 업데이트했어요" + (f' ({version})' if version else '') + '.')
        if self._job is not None:
            self._job.wait(3000)                  # 업데이트 작업이 완전히 끝난 뒤에
        self._check_versions()                    # 바뀐 버전을 바로 다시 확인

    def _show_test(self, result):
        ok, msg = result
        if ok and callable(self._sp['options']):
            self._fill_options(self.cmb_model.currentData() or '')
        self.lbl_test.setText(('✓ ' if ok else '⚠ ') + msg)
        self.lbl_test.setStyleSheet(f'color: {C.OK if ok else C.WARN};')

    def _save_path_and_model(self):
        self._sp['save_path'](self.edit_path.text().strip())
        self._sp['save_opt'](self.cmb_model.currentData() or '')

    def _save(self):
        sp = self._sp
        path = self.edit_path.text().strip()
        if path and not os.path.isfile(path):
            QMessageBox.warning(self, sp['title'], f"그 경로에 {sp['exe']} 파일이 없어요. 경로를 확인하거나 비워 두세요.")
            return
        if not (self._st and self._st.get('installed')):
            QMessageBox.warning(self, sp['title'], f"먼저 [설치]를 눌러 {sp['cli']}를 설치해 주세요.")
            return
        if not self._st.get('logged_in'):
            QMessageBox.warning(self, sp['title'], f"먼저 [{sp['brand']}로 로그인]을 눌러 로그인해 주세요.")
            return
        self._save_path_and_model()
        save_ai_mode(self._kind)
        self.accept()


class PolishDialog(QDialog):
    """선택 부분 다듬기 비교: 왼쪽 원문 · 오른쪽 다듬은 글(고칠 수 있음). 바뀐 단어는 색으로 표시."""
    _DEL = QColor('#FDE2E2')      # 원문에서 빠진 단어
    _INS = QColor('#DCFCE7')      # 다듬은 글에서 새로 들어간 단어

    def __init__(self, original: str, polished: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle('선택 부분 다듬기')
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        self.setStyleSheet(_style())
        self.setMinimumSize(px(780), px(440))

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 20, 22, 18)
        layout.setSpacing(10)
        head = QLabel('선택 부분 다듬기')
        head.setObjectName('DialogTitle')
        layout.addWidget(head)
        hint = QLabel('왼쪽은 원래 글, 오른쪽은 다듬은 글입니다. 오른쪽 글은 직접 고칠 수 있어요. '
                      '바뀐 단어는 색으로 표시됩니다.')
        hint.setObjectName('Hint')
        hint.setWordWrap(True)
        layout.addWidget(hint)

        cols = QHBoxLayout()
        cols.setSpacing(12)
        left = QVBoxLayout()
        lbl_l = QLabel('원문')
        lbl_l.setObjectName('FieldLabel')
        left.addWidget(lbl_l)
        self._left = QTextEdit()
        self._left.setReadOnly(True)
        self._left.setPlainText(original)
        left.addWidget(self._left, 1)
        right = QVBoxLayout()
        lbl_r = QLabel('다듬은 글 (고칠 수 있어요)')
        lbl_r.setObjectName('FieldLabel')
        right.addWidget(lbl_r)
        self._right = QTextEdit()
        self._right.setPlainText(polished)
        self._right.textChanged.connect(self._highlight)
        right.addWidget(self._right, 1)
        cols.addLayout(left, 1)
        cols.addLayout(right, 1)
        layout.addLayout(cols, 1)

        self._warn = QLabel('⚠ 가린 표시(○○·***)가 남아 있어요. 원래 값으로 고친 뒤 적용하세요.')
        self._warn.setStyleSheet(f'color: {C.WARN}; font-weight: 600;')
        layout.addWidget(self._warn)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        self._btn_apply = QPushButton('적용')
        self._btn_apply.setObjectName('Primary')
        self._btn_apply.setMinimumHeight(px(34))
        self._btn_apply.setDefault(True)
        self._btn_apply.clicked.connect(self.accept)
        btn_cancel = QPushButton('취소')
        btn_cancel.setMinimumHeight(px(34))
        btn_cancel.clicked.connect(self.reject)
        btn_row.addWidget(self._btn_apply)
        btn_row.addWidget(btn_cancel)
        layout.addLayout(btn_row)
        keep_light(self)
        self._highlight()

    def result_text(self) -> str:
        return self._right.toPlainText().strip()

    def _highlight(self):
        left_spans, right_spans = diff_spans(self._left.toPlainText(), self._right.toPlainText())
        self._left.setExtraSelections(self._selections(self._left, left_spans, self._DEL))
        self._right.setExtraSelections(self._selections(self._right, right_spans, self._INS))
        self._warn.setVisible(leftover_masks(self._right.toPlainText()))

    @staticmethod
    def _selections(edit, spans, color):
        out = []
        for s, e in spans:
            cur = QTextCursor(edit.document())
            cur.setPosition(s)
            cur.setPosition(e, QTextCursor.KeepAnchor)
            sel = QTextEdit.ExtraSelection()
            sel.cursor = cur
            sel.format.setBackground(color)
            out.append(sel)
        return out


# AI 제공자별 설정 정보 (예산 관리 창과 함께 씀)
from ui.ai_connect import PROVIDERS as _PROVIDERS  # noqa: E402,F401 (테스트·예전 코드가 여기서 찾음)
from ui import ai_connect  # noqa: E402


def _quick_fields(text):
    """캡처 글자에서 (제목, 공문번호)를 빠르게 찾는다 (못 찾으면 빈 글자). 「제목」 줄이 있으면 그 뒤를 제목으로."""
    from capture import find_doc_number
    lines = [re.sub(r'\s+', ' ', l).strip() for l in (text or '').splitlines()]
    lines = [l for l in lines if l]
    number = find_doc_number(text)
    title = ''
    for l in lines:
        m = re.match(r'^제\s*목\s*[:：]?\s*(.+)$', l)
        if m and len(m.group(1)) >= 2:
            title = m.group(1).strip()
            break
    return title[:120], number


def _school_year_bump(text):
    """글 속 가장 최근 「20XX학년도」가 올해 학년도보다 이르면 (그 해, 올해 학년도)를 돌려준다. 아니면 (None, None)."""
    from datetime import date
    today = date.today()
    now = today.year if today.month >= 3 else today.year - 1      # 학년도는 3월에 바뀜
    years = [int(y) for y in re.findall(r'(20\d\d)학년도', text or '')]
    if not years:
        return None, None
    last = max(years)
    return (last, now) if last < now else (None, None)


class PastDocumentsDialog(QDialog):
    """「저장한 공문」: 저장한 공문을 제목으로 찾아 고르는 작은 창. 고른 공문은 chosen.
    위 [내 공문] [공문 예시]로 바꾸면 다른 학교의 공문 예시(doc_examples)를 종류별로 보고 [이걸로 시작]할 수 있다."""

    def __init__(self, parent=None):
        super().__init__(parent)
        from PyQt5.QtWidgets import QListWidget, QListWidgetItem, QPlainTextEdit
        self.setWindowTitle('저장한 공문')
        self.setStyleSheet(_style())
        self.setMinimumSize(px(460), px(420))
        self.chosen = None
        self.mode = 'mine'
        v = QVBoxLayout(self)
        v.setContentsMargins(16, 14, 16, 14)
        v.setSpacing(8)
        tabs = QHBoxLayout()
        tabs.setSpacing(6)
        self.b_mine = QPushButton('내 공문')
        self.b_samples = QPushButton('공문 예시')
        for b, m in ((self.b_mine, 'mine'), (self.b_samples, 'samples')):
            b.setCheckable(True)
            b.setFixedHeight(px(30))
            b.setStyleSheet(f'QPushButton {{ border-radius: {px(15)}px; padding: 0 {px(14)}px; }}'
                            f'QPushButton:checked {{ background: {C.ACCENT}; color: white; border-color: {C.ACCENT}; }}')
            b.clicked.connect(lambda _c, m=m: self._set_mode(m))
            tabs.addWidget(b)
        tabs.addStretch()
        v.addLayout(tabs)
        self.search = QLineEdit()
        self.search.setPlaceholderText('제목으로 찾기')
        self.search.setFixedHeight(px(34))
        v.addWidget(self.search)
        self.list = QListWidget()
        self.list.setObjectName('PastList')
        self.list.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.list.setTextElideMode(Qt.ElideRight)          # 긴 제목은 …로 줄이고 옆 스크롤은 없앰
        v.addWidget(self.list, 1)
        self.preview = QPlainTextEdit()          # 공문 예시: 고른 예시의 본문 미리 보기
        self.preview.setReadOnly(True)
        self.preview.setMinimumHeight(px(150))
        v.addWidget(self.preview, 1)
        self.source = QLabel()
        self.source.setOpenExternalLinks(True)
        self.source.setStyleSheet(f'color: {C.MUTED};')
        v.addWidget(self.source)
        self.empty = QLabel('저장한 공문이 아직 없어요.\n공문을 쓰고 [저장 후 나가기]를 누르면 여기에 모여요.\n'
                            '위의 [공문 예시]에서 다른 학교 공문을 볼 수 있어요.')
        self.empty.setAlignment(Qt.AlignCenter)
        self.empty.setStyleSheet(f'color: {C.MUTED};')
        v.addWidget(self.empty)
        row = QHBoxLayout()
        self.b_copy = QPushButton('본문 복사')
        self.b_copy.clicked.connect(self._copy_sample)
        row.addWidget(self.b_copy)
        row.addStretch()
        b_cancel = QPushButton('취소')
        b_cancel.clicked.connect(self.reject)
        self.b_ok = QPushButton('불러오기')
        self.b_ok.setObjectName('Primary')
        self.b_ok.setDefault(True)
        self.b_ok.clicked.connect(self._accept)
        row.addWidget(self.b_ok)
        row.addWidget(b_cancel)
        v.addLayout(row)
        try:
            self._docs = get_official_documents()
        except Exception:
            self._docs = []
        from doc_examples import EXAMPLES
        self._samples = [{'title': e['제목'], 'content': e['본문'], 'doc_number': '', 'sample': True,
                          'kind': e['종류'], 'org': e['기관'], 'day': e['날짜'], 'source': e['출처']}
                         for e in EXAMPLES]
        self._item_cls = QListWidgetItem
        self.search.textChanged.connect(self._fill)
        self.list.itemDoubleClicked.connect(lambda _it: self._accept())
        self.list.currentItemChanged.connect(self._show_preview)
        self._set_mode('mine' if self._docs else 'samples')
        self.search.setFocus()

    def _set_mode(self, mode):
        self.mode = mode
        self.b_mine.setChecked(mode == 'mine')
        self.b_samples.setChecked(mode == 'samples')
        self.b_ok.setText('이걸로 시작' if mode == 'samples' else '불러오기')
        self.search.setPlaceholderText('제목 · 종류로 찾기' if mode == 'samples' else '제목으로 찾기')
        self._fill()

    def _fill(self, *_):
        q = self.search.text().strip().replace(' ', '')
        samples = self.mode == 'samples'
        self.list.clear()
        for d in (self._samples if samples else self._docs):
            title = d.get('title', '') or '(제목 없음)'
            hay = (title + d.get('kind', '')).replace(' ', '')
            if q and q not in hay:
                continue
            if samples:
                text = f'[{d["kind"]}] {title}'          # 학교 이름 · 날짜는 아래 출처 줄에
            else:
                text = f'{title}    {str(d.get("created_at", "") or "")[:10]}'
            it = self._item_cls(text)
            it.setData(Qt.UserRole, d)
            it.setToolTip(title if samples else (d.get('content', '') or '')[:300])
            self.list.addItem(it)
        has = self.list.count() > 0
        pool = self._samples if samples else self._docs
        self.list.setVisible(bool(pool))
        self.empty.setVisible(not pool)
        self.preview.setVisible(samples)
        self.source.setVisible(samples)
        self.b_copy.setVisible(samples)
        self.b_ok.setEnabled(has)
        self.b_copy.setEnabled(has)
        if has:
            self.list.setCurrentRow(0)
        else:
            self._show_preview(None)

    def _show_preview(self, it, *_):
        d = it.data(Qt.UserRole) if it is not None else None
        if self.mode != 'samples' or not d:
            self.preview.setPlainText('')
            self.source.setText('')
            return
        self.preview.setPlainText(d['content'])
        link = f' · <a href="{d["source"]}">원문 보기</a>' if d.get('source') else ''
        self.source.setText(f'다른 학교 공문 · {d["day"]}{link} · 학교 · 지역 이름은 ○○로 가렸어요')

    def _copy_sample(self):
        it = self.list.currentItem()
        if it is None:
            return
        QApplication.clipboard().setText(it.data(Qt.UserRole).get('content', ''))
        self.b_copy.setText('✓ 복사됨')
        QTimer.singleShot(1200, lambda: self.b_copy.setText('본문 복사'))

    def _accept(self):
        it = self.list.currentItem()
        if it is None:
            return
        self.chosen = it.data(Qt.UserRole)
        self.accept()


def _attach_kbd(btn, key: str):
    """단추 오른쪽 안에 단축키 글자 상자를 붙인다."""
    lab = QLabel(key, btn)
    lab.setObjectName('Kbd')
    lab.setAttribute(Qt.WA_TransparentForMouseEvents)
    lay = QHBoxLayout(btn)
    lay.setContentsMargins(0, 0, 7, 0)
    lay.addStretch(1)
    lay.addWidget(lab, 0, Qt.AlignVCenter)
    btn._kbd = lab
    btn._base_qss = btn.styleSheet()
    from PyQt5.QtWidgets import QSizePolicy
    btn.setSizePolicy(QSizePolicy.Fixed, btn.sizePolicy().verticalPolicy())   # 글자 + 상자 폭만큼만
    return lab


def _fit_kbd(btn, show=None):
    """단축키 상자 자리만큼 단추 오른쪽 여백을 넓힌다 (상자를 숨기면 원래대로)."""
    lab = getattr(btn, '_kbd', None)
    if lab is None:
        return
    show = C.SHOW_KEYS if show is None else (show and C.SHOW_KEYS)
    if getattr(btn, '_kbd_shown', None) == (show, lab.text(), C.NAME):
        return                                      # 그대로면 다시 칠하지 않음 (창 크기를 바꿀 때마다 불림)
    btn._kbd_shown = (show, lab.text(), C.NAME)
    lab.setVisible(show)
    if show:
        lab.ensurePolished()
        pad = lab.sizeHint().width() + 13
        sky = C.NAME == 'sky'                       # 통통한 단추: 아래 두께만큼 글자 · 상자를 맞춤
        btn.layout().setContentsMargins(0, 0, 7, 3 if sky else 0)
        top = 3 if btn.objectName() in ('Primary', 'SaveButton') else 0     # 주아는 글자가 위로 붙어 있어 조금 내림
        btn.setStyleSheet(btn._base_qss + f' QPushButton {{ padding-right: {pad}px;{f" padding-top: {top}px; padding-bottom: 0;" if sky else ""} }}')
    else:
        btn.setStyleSheet(btn._base_qss)


# ── Windows 제목표시줄 숨기기 도우미 (ui/native_frame.py — 달력 창도 같이 씀) ──
from ui.native_frame import (CAPTION_HIDDEN as _CAPTION_HIDDEN, HT as _HT, HTCAPTION as _HTCAPTION,  # noqa: E402
                             setup_native_frame as _setup_native_frame,
                             caption_native_event as _caption_native_event, hit_test as _hit_test)


class _Gauge(QWidget):
    """둥근 진행 막대 (하늘하늘 디자인의 상태 줄)."""

    def __init__(self):
        super().__init__()
        self._part = 0.0
        self.setFixedSize(px(170), px(14))

    def set_part(self, part):
        self._part = max(0.0, min(1.0, part))
        self.update()

    def paintEvent(self, _event):
        from PyQt5.QtGui import QPainter
        from PyQt5.QtCore import QRectF
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)
        w, h = self.width(), self.height()
        p.setBrush(QColor('#DCEBF8'))
        p.drawRoundedRect(QRectF(0, 0, w, h), h / 2, h / 2)
        if self._part > 0:
            fill = max(h, w * self._part)
            p.setBrush(QColor('#37C871'))
            p.drawRoundedRect(QRectF(0, 0, fill, h), h / 2, h / 2)
            p.setBrush(QColor(255, 255, 255, 80))            # 위쪽 반짝임
            p.drawRoundedRect(QRectF(h * 0.35, h * 0.18, fill - h * 0.7, h * 0.28), h * 0.14, h * 0.14)
        p.end()


def _doc_steps(title, ref, body, issues, saved):
    """공문 쓰기 다섯 단계 → (끝낸 수, 다음 할 일 안내). 관련 번호는 선택이라 본문을 쓰기 시작하면 끝낸 것으로 본다."""
    steps = ((bool(title), '다음은 공문 제목이에요'),
             (bool(ref or body), '다음은 관련 번호예요 (없으면 넘어가요)'),
             (bool(body), '다음은 본문이에요'),
             (bool(body) and not issues, f'다음은 서식 검사예요 — 고칠 곳 {issues}곳' if issues else '다음은 서식 검사예요'),
             (bool(title and body and saved), '저장하면 끝이에요'))
    done = sum(ok for ok, _ in steps)
    return done, next((text for ok, text in steps if not ok), '저장까지 다 했어요!')


def _capture_result_hint(got):
    """캡처를 다 읽은 뒤 안내 줄: 채운 칸만 알려 준다. 둘 다 못 찾으면 글자가 작다는 안내. (글, 상태)"""
    parts = []
    if got.get('title'):
        parts.append('✓ 공문 제목을 채웠어요.')
    if got.get('ref'):
        parts.append('✓ 관련 번호를 채웠어요.')
    if parts:
        return '&nbsp; '.join(parts), 'done'
    return '⚠ 공문 제목 · 번호를 찾지 못했어요. 글자가 작거나 공문이 아닌 화면일 수 있어요', 'error'


EDITOR_HINT = '[다시 초안]을 누르거나, 아래에 AI에게 부탁할 내용을 적어 보세요.'
EDITOR_HINT_BUSY = 'AI가 공문을 작성 중…'      # AI가 쓰는 동안 빈 본문 칸에 (멈춘 것처럼 보이지 않게)


class DocumentEditorWindow(QMainWindow):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.ai_thread = None
        self._polish = None            # 다듬기 중인 글 정보 (None = 다듬는 중 아님)
        self._polish_undo = None       # 마지막 다듬기 적용 (되돌리기용)
        self._capturing = False
        DocumentEditorWindow._instance = self
        self.design = apply_design(current_design())   # 포스트잇(기본) · 하늘하늘 (⋯ → 디자인)
        if _CAPTION_HIDDEN:                             # Windows 제목표시줄 숨기기 (머리줄이 대신함)
            self.setWindowFlags(self.windowFlags() | Qt.FramelessWindowHint)
        self._task_id = None           # 업무 메모의 [공문 작성]으로 연 공문이면 그 업무
        self._task_saved_id = None     # 그 공문을 [저장한 공문]에 넣었으면 그 줄
        self._task_base = None         # 마지막으로 업무에 남긴 내용
        self.init_ui()
        keep_light(self)  # 공문 작성 창은 아직 라이트 전용 (다크 테마에서도 원래 모습 유지)
        if _CAPTION_HIDDEN:
            # 제목표시줄 숨김 · 테두리 · 그림자를 화면에 띄우기 전에 끝낸다. 띄운 뒤에 바꾸면
            # Windows가 기본 모양의 창을 한 번 그렸다가 다시 그려 작은 창이 잠깐 보였다
            self.winId()                                # 창 핸들을 지금 만든다 (아직 안 보임)
            _setup_native_frame(self)
            self._frame_ready = True
        from ui import win_identity
        win_identity.apply(self, 'doc')                 # 작업 표시줄 아이콘 ㄱㅁ (예산 · 업무창과 따로)

    def init_ui(self):
        self.setWindowTitle("공문 작성")
        self._restore_window_state()  # 저장된 위치/크기 복원, 없으면 기본값

        _input_h = 36

        central = QWidget()
        central.setObjectName('DocCentral')
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setSpacing(0)
        root.setContentsMargins(0, 0, 0, 0)

        # ── 머리말: 창 이름 · AI 상태(누르면 AI 설정) · 도움말 ──
        header = QFrame()
        header.setObjectName('Header')
        hl = QHBoxLayout(header)
        hl.setContentsMargins(20, 10, 14, 10)
        hl.setSpacing(6)
        icon = icon_label(qta.icon('fa5s.file-signature', color=C.ACCENT), 18)   # 그릴 때마다 벡터로 (어느 배율에서도 또렷)
        hl.addWidget(icon, 0, Qt.AlignVCenter)
        self._app_icon = icon
        title = QLabel('공문 작성')
        title.setObjectName('WindowTitle')
        hl.addWidget(title)
        hl.addStretch()
        self.btn_panel = QPushButton('받은 공문')
        self.btn_panel.setObjectName('Ghost')
        self.btn_panel.setIcon(qta.icon('fa5s.angle-double-right', color=C.MUTED))
        self.btn_panel.setToolTip('받은 공문 칸 펼치기')
        self.btn_panel.setCursor(Qt.PointingHandCursor)
        self.btn_panel.clicked.connect(lambda: self._show_panel(True))
        self.btn_panel.hide()
        hl.addWidget(self.btn_panel)
        self.btn_new = QPushButton('새 공문')
        self.btn_new.setObjectName('Ghost')
        self.btn_new.setIcon(qta.icon('fa5s.plus', color=C.MUTED))
        self.btn_new.setIconSize(scaled_size(10))
        self.btn_new.setCursor(Qt.PointingHandCursor)
        self.btn_new.setToolTip('처음 화면으로 (새 공문 쓰기)')
        self.btn_new.clicked.connect(self._new_document)
        self.btn_capture = QPushButton('공문 캡처')
        self.btn_capture.setIcon(qta.icon('fa5s.crop-alt', color=C.TEXT))
        self.btn_capture.setIconSize(scaled_size(13))
        self.btn_capture.setMinimumHeight(px(30))
        self.btn_capture.setCursor(Qt.PointingHandCursor)
        self.btn_capture.setToolTip('받은 공문을 화면에서 잘라 AI로 읽기 (Ctrl+Shift+X)')
        self.btn_capture.clicked.connect(lambda: self._start_capture())
        hl.addWidget(self.btn_capture)
        hl.addSpacing(4)
        hl.addWidget(self.btn_new)                    # 펼쳤을 때만 보임 (머리줄 왼쪽은 그대로 두기 위해 오른쪽에)
        self.btn_apikey = QPushButton("AI 설정")
        self.btn_apikey.setObjectName('Chip')
        self.btn_apikey.setCursor(Qt.PointingHandCursor)
        self.btn_apikey.setMinimumHeight(px(30))
        self.btn_apikey.setToolTip('AI 연결 바꾸기')
        self.btn_apikey.clicked.connect(self._show_ai_settings_menu)
        hl.addWidget(self.btn_apikey)
        # ⋯ 메뉴: 디자인 고르기 · 사용 방법 (예전 ? 단추는 이 안으로)
        self.btn_more = QPushButton()
        self.btn_more.setObjectName('More')
        self.btn_more.setIconSize(scaled_size(16))
        self.btn_more.setFixedSize(px(32), px(30))
        self.btn_more.setToolTip('디자인 · 사용 방법')
        self.btn_more.setAccessibleName('메뉴')
        self.btn_more.setCursor(Qt.PointingHandCursor)
        self.btn_more.clicked.connect(self._show_more_menu)
        hl.addWidget(self.btn_more)
        # 창 단추 ─ ✕: Windows 제목표시줄을 숨겼을 때(아래 _caption_hidden)만 보인다
        self.btn_win_min = QPushButton()
        self.btn_win_close = QPushButton()
        for b, tip, slot in ((self.btn_win_min, '최소화', self.showMinimized), (self.btn_win_close, '닫기', self.close)):
            b.setObjectName('WinButton')
            b.setFixedSize(px(34), px(30))
            b.setIconSize(scaled_size(14))
            b.setToolTip(tip)
            b.setFocusPolicy(Qt.NoFocus)
            b.clicked.connect(slot)
        self.btn_win_close.setProperty('close', True)
        hl.addSpacing(2)
        hl.addWidget(self.btn_win_min)
        hl.addWidget(self.btn_win_close)
        # 머리줄에 넣은 뒤에 보이기/숨기기를 정한다: 넣기 전에 보이게 하면 부모가 없어서
        # 단추가 따로 아주 작은 창으로 잠깐 떴다
        for b in (self.btn_win_min, self.btn_win_close):
            b.setVisible(_CAPTION_HIDDEN)
        root.addWidget(header)
        self._header = header
        self._root = root

        # ── 왼쪽: 받은 공문 칸 (캡처하면 나타남) | 오른쪽: 공문 작성 ──
        from PyQt5.QtWidgets import QSplitter
        from ui.capture_panel import CapturePanel
        self.splitter = QSplitter(Qt.Horizontal)
        self.splitter.setChildrenCollapsible(False)
        self.splitter.setHandleWidth(1)
        self.panel = CapturePanel()
        self.panel.setMinimumWidth(px(260))
        self.panel.hide()
        self.panel.header_source = lambda: (self.title_input.text().strip(), self.ref_input.text().strip())
        self.panel.collapse_requested.connect(lambda: self._show_panel(False))
        self.panel.message.connect(self.statusBar().showMessage)
        self.panel.analyzed.connect(self._on_analyzed)
        self.splitter.addWidget(self.panel)
        body = QWidget()
        layout = QVBoxLayout(body)
        layout.setSpacing(12)
        layout.setContentsMargins(20, 16, 20, 14)
        self.splitter.addWidget(body)
        self.splitter.setStretchFactor(0, 0)
        self.splitter.setStretchFactor(1, 1)
        self.splitter.splitterMoved.connect(self._schedule_state_save)   # 칸 폭을 끌어 바꾸면 기억
        root.addWidget(self.splitter, 1)

        # ── 입력 카드: 제목 · 관련 번호 · 붙임 · 자동 초안 ──
        card = QFrame()
        card.setObjectName('Card')
        grid = QGridLayout(card)
        grid.setContentsMargins(16, 14, 16, 14)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(10)

        def field_label(text):
            lb = QLabel(text)
            lb.setObjectName('FieldLabel')
            lb.ensurePolished()     # 글자 크기(QSS)를 먼저 적용해야 폭 계산이 맞음
            lb.setFixedWidth(lb.fontMetrics().horizontalAdvance('관련 번호') + 6)   # 글자 길이 기준
            return lb

        self.title_input = QLineEdit()
        self.title_input.setFixedHeight(_input_h)
        self.title_input.textChanged.connect(self._update_draft_button)
        self.title_input.textChanged.connect(self._on_title_changed)
        self.title_input.returnPressed.connect(self._on_return)
        grid.addWidget(field_label('제목'), 0, 0)
        grid.addWidget(self.title_input, 0, 1, 1, 6)

        self.ref_input = QLineEdit()
        self.ref_input.setFixedHeight(_input_h)
        self.ref_input.textChanged.connect(self._update_draft_button)
        self.ref_input.returnPressed.connect(self._on_return)
        self.btn_move_to_title = QPushButton()
        self.btn_move_to_title.setObjectName('IconButton')
        self.btn_move_to_title.setFixedSize(_input_h, _input_h)
        self.btn_move_to_title.setIcon(qta.icon('fa5s.arrow-up', color=C.MUTED))
        self.btn_move_to_title.setIconSize(scaled_size(13))
        self.btn_move_to_title.setToolTip("관련 번호 칸의 글을 제목으로 올리기")
        self.btn_move_to_title.clicked.connect(self._move_ref_to_title)
        lbl_attach = QLabel("붙임")
        lbl_attach.setObjectName('FieldLabel')
        self.spin_attach = QSpinBox()
        self.spin_attach.setRange(0, 9)
        self.spin_attach.setValue(1)
        self.spin_attach.setSuffix(' 개')
        self.spin_attach.setFixedHeight(_input_h)
        self.spin_attach.ensurePolished()
        self.spin_attach.setFixedWidth(self.spin_attach.fontMetrics().horizontalAdvance('0 개') + 52)
        self.spin_attach.setToolTip("붙임 항목 수 (0 = 붙임 없음)")
        self.spin_attach.lineEdit().returnPressed.connect(self._try_generate_draft)
        self.btn_draft = QPushButton("자동 초안")
        self.btn_draft.setObjectName("DraftButton")
        self.btn_draft.setIcon(qta.icon('fa5s.magic', color=C.ACCENT, color_disabled=C.FAINT))
        self.btn_draft.setIconSize(scaled_size(13))
        self.btn_draft.setFixedHeight(_input_h)
        self.btn_draft.setToolTip('제목에 맞는 공문 뼈대를 넣고, AI가 켜져 있으면 내용까지 채웁니다 (Enter)')
        self.btn_draft.clicked.connect(self.generate_draft)
        # 공문 종류: 제목을 칠 때마다 자동으로 바뀌고, 눌러서 직접 고를 수도 있다
        self._doc_type_manual = None      # 직접 고른 종류 (None = 제목으로 자동 판별)
        self.btn_doc_type = QPushButton()
        self.btn_doc_type.setObjectName('TypeChip')
        self.btn_doc_type.setFixedHeight(_input_h)
        self.btn_doc_type.setCursor(Qt.PointingHandCursor)
        self.btn_doc_type.ensurePolished()
        self._type_chip_w = (max(self.btn_doc_type.fontMetrics().horizontalAdvance(v)
                                 for v in _DOC_TYPE_LABELS.values()) + 26 + px(18))
        self.btn_doc_type.setFixedWidth(self._type_chip_w)
        self.btn_doc_type.clicked.connect(self._show_doc_type_menu)
        grid.addWidget(field_label('관련 번호'), 1, 0)
        grid.addWidget(self.ref_input, 1, 1)
        self.btn_move_to_title.hide()                 # 제목 올리기 단추는 쓰지 않음 (캡처가 제목을 채움)
        # 붙임 개수: 숫자 칸 대신 「붙임 1 ▾」 단추 (값은 숨긴 spin_attach에 둔다)
        lbl_attach.hide()
        self.spin_attach.hide()
        self.btn_attach = QPushButton()
        self.btn_attach.setObjectName('TypeChip')
        self.btn_attach.setFixedHeight(_input_h)
        self.btn_attach.setCursor(Qt.PointingHandCursor)
        self.btn_attach.setToolTip('붙임 개수')
        self.btn_attach.clicked.connect(self._show_attach_menu)
        self.spin_attach.valueChanged.connect(self._update_attach_button)
        self.spin_attach.valueChanged.connect(self._sync_attach_lines)
        self._update_attach_button()
        grid.addWidget(self.btn_attach, 1, 3, 1, 2)
        grid.addWidget(self.btn_doc_type, 1, 5)
        grid.addWidget(self.btn_draft, 1, 6)
        grid.setColumnStretch(1, 1)
        layout.addWidget(card)
        self._grid = grid

        # ── 본문 (종이) ──
        self.editor = PlainPasteDocEdit()
        self.editor.setObjectName("editor")
        _editor_font = QFont('굴림체', 12)
        _editor_font.setStretch(100)
        _editor_font.setLetterSpacing(QFont.PercentageSpacing, 100.0)
        self.editor.setFont(_editor_font)
        self.editor.document().blockCountChanged.connect(self._apply_editor_line_height)
        self._apply_editor_line_height()
        self.editor.setPlaceholderText(EDITOR_HINT)
        self.editor.setContextMenuPolicy(Qt.CustomContextMenu)
        self.editor.customContextMenuRequested.connect(self._show_editor_menu)
        layout.addWidget(self.editor, stretch=1)

        # ── AI 답 · 확인 칸 (AI 대화 창 · 예산 창과 같은 기능 목록 · 같은 모양) ──
        self.ai_answer = QLabel()
        self.ai_answer.setObjectName('AiAnswer')
        self.ai_answer.setWordWrap(True)
        self.ai_answer.setTextInteractionFlags(Qt.TextSelectableByMouse | Qt.LinksAccessibleByMouse)
        self.ai_answer.setStyleSheet(f'QLabel#AiAnswer {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; '
                                     f'border-radius: 8px; padding: 8px 12px; color: {C.TEXT}; }}')
        self.ai_answer.linkActivated.connect(lambda _h: self._ai_undo())
        self.ai_answer.hide()
        layout.addWidget(self.ai_answer)
        from ui.ai_confirm import AiConfirmPanel
        self.ai_confirm = AiConfirmPanel(self._ai_app, self._ai_say)
        layout.addWidget(self.ai_confirm)

        # ── AI 요청 칸 ──
        self.ai_frame = QFrame()
        self.ai_frame.setObjectName("ChatBar")
        ai_frame_layout = QHBoxLayout(self.ai_frame)
        ai_frame_layout.setContentsMargins(14, 6, 6, 6)
        ai_frame_layout.setSpacing(8)
        spark = icon_label(qta.icon('fa5s.comment-dots', color=C.FAINT), 16, top=8)
        ai_frame_layout.addWidget(spark, 0, Qt.AlignTop)
        self._spark = spark
        # 아이콘 대신 「부탁 Ctrl+L」 글자
        self.lbl_ask = QLabel()
        self.lbl_ask.setObjectName('AskLabel')
        self.lbl_ask.setContentsMargins(0, 7, 0, 0)
        self.lbl_ask.setAlignment(Qt.AlignTop)
        self.lbl_ask_key = QLabel('Ctrl+L')
        self.lbl_ask_key.setObjectName('Kbd')
        ask_box = QVBoxLayout()
        ask_box.setContentsMargins(0, 0, 0, 0)
        ask_box.setSpacing(3)
        ask_box.addWidget(self.lbl_ask)
        ask_box.addWidget(self.lbl_ask_key, 0, Qt.AlignLeft)
        ask_box.addStretch()
        ai_frame_layout.addLayout(ask_box)
        self.ai_input = QTextEdit()
        self.ai_input.setPlaceholderText("AI에게 요청")
        self.ai_input.ensurePolished()               # 두 줄이 다 보이게 (화면 배율 150%에서도)
        self.ai_input.setFixedHeight(max(52, self.ai_input.fontMetrics().lineSpacing() * 2 + 14))
        self.ai_input.setAcceptRichText(False)
        self.ai_input.installEventFilter(self)
        self.editor.installEventFilter(self)
        self.btn_send = QPushButton()
        self.btn_send.setObjectName("AIPrimaryButton")
        self.btn_send.setIcon(qta.icon('fa5s.arrow-up', color='white'))
        self.btn_send.setIconSize(scaled_size(15))
        self.btn_send.setFixedSize(px(38), px(38))
        self.btn_send.setCursor(Qt.PointingHandCursor)
        self.btn_send.setToolTip("보내기 (Enter · 줄바꿈은 Shift+Enter)")
        self.btn_send.clicked.connect(self.ask_ai)
        ai_frame_layout.addWidget(self.ai_input, 1)
        ai_frame_layout.addWidget(self.btn_send, 0, Qt.AlignBottom)
        layout.addWidget(self.ai_frame)

        # ── 아래 버튼 ──
        ctrl_row = QHBoxLayout()
        ctrl_row.setSpacing(8)
        # 복사 단추: 제목 · 관련 번호는 칸 바로 옆, 본문은 위 도구줄 [다시 초안] 옆 (_build_start_page에서 놓음)
        self.btn_copy_title = QPushButton("제목 복사")
        self.btn_copy_title.setObjectName('FieldCopy')
        self.btn_copy_title.setToolTip('제목 복사 (Ctrl+1)')
        self.btn_copy_title.clicked.connect(self._copy_title)
        self.btn_copy_ref = QPushButton("번호 복사")
        self.btn_copy_ref.setObjectName('FieldCopy')
        self.btn_copy_ref.setToolTip('관련 번호 복사 (Ctrl+2)')
        self.btn_copy_ref.clicked.connect(self._copy_ref)
        for b in (self.btn_copy_title, self.btn_copy_ref):
            b.setCursor(Qt.PointingHandCursor)
            b.setFocusPolicy(Qt.NoFocus)          # Tab은 제목 → 관련 번호로 바로
        self.btn_copy = QPushButton("본문 복사")
        self.btn_copy.setObjectName('StartChip')
        self.btn_copy.setToolTip('본문 복사 (Ctrl+3)')
        self.btn_copy.setCursor(Qt.PointingHandCursor)
        self.btn_copy.clicked.connect(self._copy_body)
        self.btn_check = QPushButton("서식 검사")       # 공문 서식 검사 — 고칠 곳 수를 함께 보임
        self.btn_check.setObjectName('StartChip')
        self.btn_check.setToolTip('서식 검사 (Ctrl+E) — 날짜 · 시간 · 항목 기호 · 붙임 · 끝. 등을 살펴요')
        self.btn_check.setCursor(Qt.PointingHandCursor)
        self.btn_check.clicked.connect(self._toggle_format_check)
        self.btn_save_exit = QPushButton("저장 후 나가기")
        self.btn_save_exit.setObjectName("SaveButton")
        self.btn_save_exit.setMinimumHeight(px(36))
        self.btn_save_exit.setMinimumWidth(px(130))
        self.btn_save_exit.setToolTip('저장하고 창 닫기 (Ctrl+S)')
        self.btn_save_exit.setCursor(Qt.PointingHandCursor)
        self.btn_save_exit.clicked.connect(self.save_and_close)
        ctrl_row.addStretch()
        ctrl_row.addWidget(self.btn_save_exit)
        layout.addLayout(ctrl_row)

        self.setStyleSheet(_style())
        self.statusBar().setSizeGripEnabled(False)
        self._polish_link = QLabel()                         # 다듬기 적용 뒤 [되돌리기] 링크
        self._polish_link.setTextFormat(Qt.RichText)
        self._polish_link.linkActivated.connect(lambda _: self._undo_polish())
        self._polish_link.hide()
        self.statusBar().addPermanentWidget(self._polish_link)
        # 상태 줄 오른쪽: 본문 줄 수 · 글자 수 · Esc 안내
        self._lbl_count = QLabel()
        self._lbl_esc = QLabel('Esc 닫기')
        self.statusBar().addPermanentWidget(self._lbl_count)
        self.statusBar().addPermanentWidget(self._lbl_esc)
        self.editor.textChanged.connect(self._update_count)
        self._update_count()
        self._format_issues = []
        self._format_timer = QTimer(self)               # 쓰는 동안 잠깐 멈추면 서식 검사 수를 새로
        self._format_timer.setSingleShot(True)
        self._format_timer.setInterval(400)
        self._format_timer.timeout.connect(self._refresh_format_check)
        self.editor.textChanged.connect(self._schedule_format_check)
        self._task_timer = QTimer(self)               # 업무의 공문은 쓰는 대로 업무에 남긴다
        self._task_timer.setSingleShot(True)
        self._task_timer.setInterval(900)
        self._task_timer.timeout.connect(self._flush_task_doc)
        for sig in (self.editor.textChanged, self.title_input.textChanged, self.ref_input.textChanged):
            sig.connect(lambda *_: self._task_timer.start())
        # 진행 막대 (하늘하늘): 알림이 뜨면 잠깐 자리를 내주고 다시 나온다
        self.step_box = QWidget()
        sb = QHBoxLayout(self.step_box)
        sb.setContentsMargins(0, 0, 0, 0)
        sb.setSpacing(8)
        self.lbl_step = QLabel()
        self.lbl_step.setObjectName('StepCount')
        self.gauge = _Gauge()
        self.lbl_next = QLabel()
        self.lbl_next.setObjectName('StepNext')
        for x in (self.lbl_step, self.gauge, self.lbl_next):
            sb.addWidget(x, 0, Qt.AlignVCenter)
        self.statusBar().addWidget(self.step_box)
        self.step_box.hide()
        self._msg_timer = QTimer(self)
        self._msg_timer.setSingleShot(True)
        self._msg_timer.timeout.connect(self._message_done)
        self.statusBar().messageChanged.connect(self._on_message)
        for field in (self.title_input, self.ref_input):
            field.textChanged.connect(lambda _t: self._schedule_format_check())
        self.statusBar().showMessage("준비 완료")
        self._apply_ai_mode()
        ai_connect.on_change(self._on_ai_changed)   # 예산 창 등 다른 곳에서 바꿔도 맞춤
        self._update_draft_button()  # 초기 상태: 빈칸이면 비활성
        self._update_doc_type_chip()
        self._apply_editor_line_height()
        self._build_start_page()
        for b, key in ((self.btn_past, 'Ctrl+O'), (self.btn_start_go, 'Enter'), (self.btn_copy, 'Ctrl+3'),
                       (self.btn_check, 'Ctrl+E'),
                       (self.btn_new, 'Ctrl+N'), (self.btn_save_exit, 'Ctrl+S'),
                       (self.btn_copy_title, 'Ctrl+1'), (self.btn_copy_ref, 'Ctrl+2')):
            _attach_kbd(b, key)
        self._setup_shortcuts()
        self._apply_design_widgets()
        self._enter_start(first=True)

    # ── 시작 화면 (작은 창: 제목 · 관련 번호 · 종류 · 붙임 · 저장한 공문 · [공문 작성]) ──
    _mode = 'edit'
    START_W = 460

    def _build_start_page(self):
        page = QFrame()
        page.setObjectName('StartPage')
        v = QVBoxLayout(page)
        v.setContentsMargins(12, 10, 12, 8)
        v.setSpacing(7)
        self._start_fields = QVBoxLayout()
        self._start_fields.setSpacing(7)
        v.addLayout(self._start_fields)
        bar = QHBoxLayout()
        bar.setSpacing(4)
        self._start_bar = bar
        sep = QFrame()
        sep.setObjectName('StartSep')
        sep.setFixedSize(1, 18)
        self._start_sep = sep
        self.btn_start_capture = QPushButton()
        self.btn_start_capture.setObjectName('StartIcon')
        self.btn_start_capture.setIcon(qta.icon('fa5s.crop-alt', color=C.MUTED))
        self.btn_start_capture.setIconSize(scaled_size(14))
        self.btn_start_capture.setToolTip('공문 캡처 (Ctrl+Shift+X)')
        self.btn_start_capture.setCursor(Qt.PointingHandCursor)
        self.btn_start_capture.clicked.connect(lambda: self._start_capture())
        self.btn_start_capture.hide()                 # 캡처는 단축키(Ctrl+Shift+X)로 — 안내 줄에 적혀 있음
        self.btn_past = QPushButton('저장한 공문')
        self.btn_past.setObjectName('SavedDocs')        # 옅은 청록 바탕 (보라 [공문 작성]과 구분)
        self.btn_past.setCursor(Qt.PointingHandCursor)
        self.btn_past.clicked.connect(self._open_past_documents)
        self.btn_ai_dot = QPushButton()               # (예전 AI 점 — 이제 머리줄 AI 단추를 씀)
        self.btn_ai_dot.hide()
        self.btn_start_go = QPushButton('공문 작성')
        self.btn_start_go.setObjectName('Primary')
        self.btn_start_go.setCursor(Qt.PointingHandCursor)
        self.btn_start_go.setMinimumHeight(px(32))
        self.btn_start_go.setStyleSheet('QPushButton { padding: 0 14px; }')
        self.btn_start_go.clicked.connect(self._start_go)
        bar.addWidget(self.btn_doc_type)
        bar.addWidget(self.btn_attach)
        for w in (sep, self.btn_past):
            bar.addWidget(w)
        bar.addStretch(1)
        bar.addWidget(self.btn_check)                 # 서식 검사 — 펼친 뒤에만 보임
        bar.addWidget(self.btn_copy)                  # 본문 복사 — 펼친 뒤에만 보임
        bar.addWidget(self.btn_start_go)
        v.addLayout(bar)
        # 안내 줄: 평소엔 캡처 단축키, 캡처한 공문을 읽는 동안 · 다 읽은 뒤에는 진행 상태
        self.lbl_hint = QLabel()
        self.lbl_hint.setObjectName('StartHint')
        self.lbl_hint.setTextFormat(Qt.RichText)
        v.addWidget(self.lbl_hint)
        self._set_hint()
        # 작년 이맘때 쓴 공문 (접힌 창에서만, 있을 때만) — 누르면 날짜 · 학년도를 올해로 바꿔 불러옴
        self.lbl_recall = QLabel()
        self.lbl_recall.setObjectName('StartHint')
        self.lbl_recall.setTextFormat(Qt.RichText)
        self.lbl_recall.setWordWrap(True)
        self.lbl_recall.linkActivated.connect(self._open_recall)
        self.lbl_recall.hide()
        self._recall_docs = {}
        v.addWidget(self.lbl_recall)
        # 제목 · 관련 번호 칸은 늘 이 위쪽에 (작성 화면으로 펼쳐도 그대로)
        # 한 줄 = [공문 제목/관련 번호] 글자 · 입력 칸 · [복사]. 포스트잇은 점선 밑줄, 하늘하늘은 흰 카드
        self._form_rows, self._form_keys = [], []
        for i, (key, field, copy) in enumerate((('공문 제목', self.title_input, self.btn_copy_title),
                                                ('관련 번호', self.ref_input, self.btn_copy_ref))):
            row = QFrame()
            row.setObjectName('FormRow')
            row.setProperty('first', 'true' if i == 0 else 'false')
            h = QHBoxLayout(row)
            h.setContentsMargins(0, 0, 0, 0)
            h.setSpacing(6)
            k = QLabel(key)
            k.setObjectName('FormKey')
            k.setBuddy(field)
            h.addWidget(k)
            h.addWidget(field, 1)
            copy.setParent(None)
            h.addWidget(copy)
            field.setFixedHeight(px(36))                     # 제목 · 관련 번호 칸 높이를 똑같이
            field.textChanged.connect(lambda _t: self._update_field_copy())
            copy.hide()                                  # 칸이 비면 복사 단추도 숨김
            self._start_fields.addWidget(row)
            self._form_rows.append(row)
            self._form_keys.append(k)
        for b in (self.btn_doc_type, self.btn_attach):
            b.setFixedHeight(px(30))
        self._root.insertWidget(1, page)
        self.start_page = page
        self._build_fold()
        # 예전 작성 화면 틀(제목 카드 · 좌우 칸)은 쓰지 않는다 — 위 칸과 아래 펼침으로 대신
        self.splitter.hide()
        self.btn_capture.hide()
        self.btn_panel.hide()
        self.btn_draft.hide()
        self.panel.status_changed.connect(self._on_panel_status)

    def _build_fold(self):
        """[공문 작성]을 누르면 아래로 펼쳐지는 부분: 받은 공문 요약(접는 카드) · 본문 · AI 요청 · 아래 단추."""
        fold = QWidget()
        fold.setObjectName('Fold')
        v = QVBoxLayout(fold)
        v.setContentsMargins(12, 2, 12, 10)
        v.setSpacing(8)
        # 받은 공문 칸(요약)은 화면에 두지 않는다 — 캡처 분석은 안 보이게 남겨 두고 초안 · AI 요청의 참고로만 쓴다
        self.panel.setParent(fold)
        self.panel.hide()
        for w in (self.editor, self.ai_answer, self.ai_confirm, self.ai_frame):
            w.setParent(None)
        from ui.format_check import FormatCheckPanel
        self.check_panel = FormatCheckPanel()
        self.check_panel.jump.connect(self._format_jump)
        self.check_panel.fix.connect(lambda iss: self._format_fix([iss]))
        self.check_panel.fix_all.connect(lambda: self._format_fix(self._format_issues))
        self.check_panel.closed.connect(self._toggle_format_check)
        self.check_panel.hide()
        body = QHBoxLayout()
        body.setSpacing(8)
        body.addWidget(self.editor, 1)
        body.addWidget(self.check_panel)
        v.addLayout(body, 1)
        v.addWidget(self.ai_answer)
        v.addWidget(self.ai_confirm)
        # 맨 아래 한 줄: AI 요청 칸 · [저장 후 나가기]
        row = QHBoxLayout()
        row.setSpacing(8)
        row.addWidget(self.ai_frame, 1)
        self.btn_save_exit.setParent(None)
        row.addWidget(self.btn_save_exit, 0, Qt.AlignBottom)
        v.addLayout(row)
        self.ai_answer.hide()
        fold.hide()
        self._root.insertWidget(2, fold, 1)
        self.fold = fold

    # ── 디자인 (⋯ → 디자인) ──
    def _show_more_menu(self):
        """⋯ 메뉴: 디자인(포스트잇 · 하늘하늘) · 사용 방법."""
        from PyQt5.QtWidgets import QMenu
        menu = QMenu(self)
        menu.setStyleSheet(_style())
        dm = menu.addMenu('디자인')
        self._design_actions = {}
        for key in DESIGN_LABELS:
            label = DESIGN_LABELS[key] + ('  (기본)' if key == DEFAULT_DESIGN else '')
            act = dm.addAction(('✓  ' if key == self.design else '     ') + label)
            act.triggered.connect(lambda _=False, k=key: self.set_design(k))
            self._design_actions[key] = act
        menu.addSeparator()
        menu.addAction('사용 방법', self._show_help)
        self._more_menu = menu
        menu.exec_(self.btn_more.mapToGlobal(self.btn_more.rect().bottomLeft()))

    def set_design(self, name):
        """디자인 바꾸기: 색 · 모양만 바뀌고 쓰던 제목 · 번호 · 본문은 그대로. 고른 것은 기억한다."""
        self.design = apply_design(name)
        try:
            from db import set_setting
            set_setting(DESIGN_KEY, self.design)
        except Exception:
            pass
        self.setStyleSheet(_style())
        self._apply_design_widgets()

    def _apply_design_widgets(self):
        """QSS 밖에서 색 · 글꼴 · 보이기를 정하는 것들을 지금 디자인에 맞춘다."""
        self._app_icon.setIcon(qta.icon('fa5s.file-signature', color=C.ACCENT))
        self._app_icon.setVisible(C.APP_ICON)
        sub = C.HEADER_SUB or C.MUTED
        self.btn_more.setIcon(qta.icon('fa5s.ellipsis-h', color=C.HEADER_SUB or C.TEXT))
        self.btn_win_min.setIcon(qta.icon('ph.minus', color=sub))
        self.btn_win_close.setIcon(qta.icon('ph.x', color=sub))
        self.btn_new.setIcon(qta.icon('fa5s.plus', color=sub))
        self._update_attach_button()
        self._update_doc_type_chip()
        # 제목 · 관련 번호 줄: 하늘하늘은 두 줄을 붙여 흰 카드 한 장으로
        card = C.FIELDS == 'card'
        self._start_fields.setSpacing(0 if card else 7)
        for k in self._form_keys:
            k.ensurePolished()
            k.setFixedWidth(k.fontMetrics().horizontalAdvance('관련 번호') + (24 if card else 12))
        for r in self._form_rows:
            r.layout().setContentsMargins(0, 2 if card else 0, 12 if card else 0, 2 if card else 0)
        # 요청 칸 앞: 「부탁」 + Ctrl+L
        self._spark.setVisible(not C.ASK_LABEL)
        self.lbl_ask.setText(C.ASK_LABEL)
        self.lbl_ask.setVisible(bool(C.ASK_LABEL))
        self.lbl_ask_key.setVisible(bool(C.ASK_LABEL) and C.SHOW_KEYS)
        self._lbl_esc.setVisible(C.SHOW_KEYS)
        self._update_progress()
        self._on_message(self.statusBar().currentMessage())
        for b in (self.btn_past, self.btn_start_go, self.btn_copy, self.btn_new, self.btn_save_exit,
                  self.btn_copy_title, self.btn_copy_ref):
            _fit_kbd(b)
        # 본문: 글꼴(Pretendard — QSS가 정함) · 줄 공책 선.
        # 붙여 넣은 글은 글꼴이 글자마다 박혀 있으므로 지금 디자인 글꼴로 맞춘다
        self.editor.ensurePolished()
        if self.editor.toPlainText():
            cur = QTextCursor(self.editor.document())
            cur.select(QTextCursor.Document)
            fmt = QTextCharFormat()
            fmt.setFontFamily(self.editor.font().family())
            cur.mergeCharFormat(fmt)
        self.editor.rule_color = C.RULE
        self.editor.viewport().update()
        self.ai_answer.setStyleSheet(f'QLabel#AiAnswer {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; '
                                     f'border-radius: {C.R_CARD}px; padding: 8px 12px; color: {C.TEXT}; }}')
        if self._polish_link.text():
            self._polish_link.setText('<a href="undo" style="color:%s;">되돌리기</a>' % C.ACCENT)
        self._apply_ai_mode()
        self._fit_chips()
        if not self.panel._worker or not self.panel._worker.isRunning():
            self._set_hint()
        # 펼쳐도 가로폭이 그대로이도록: 펼친 도구줄(종류 · 붙임 · 저장한 공문 · 본문 복사 · 다시 초안)이
        # 들어갈 만큼을 접힌 창에서도 최소 폭으로 둔다. 좁으면 저장한 공문 · 본문 복사의 단축키 상자는 숨긴다
        # (화면 배율 150%에서 창이 너무 넓어지지 않게)
        for b in (self.btn_past, self.btn_check, self.btn_copy):
            _fit_kbd(b, show=False)
        bar = self._start_bar
        need = sum(b.sizeHint().width() for b in (self.btn_past, self.btn_check, self.btn_copy, self.btn_start_go))
        need += self.btn_doc_type.width() + self.btn_attach.width() + self._start_sep.width()
        need += bar.spacing() * 7 + 12 + 12 + 8 + 20  # 창 안쪽 여백 · 다시 초안(Ctrl+R) · 서식 검사 수 글자 여유
        self.start_page.setMinimumWidth(need)
        extra = (sum(b._kbd.sizeHint().width() + 13 for b in (self.btn_past, self.btn_check, self.btn_copy))
                 if C.SHOW_KEYS else 0)
        self._bar_need_full = need + extra
        self._fit_bar_keys()
        if self._mode == 'start' and self.isVisible():   # 칸 모양이 바뀌면 접힌 창 높이도 맞춤
            self.setFixedHeight(self._start_height())

    def _fit_bar_keys(self):
        """도구줄이 넉넉하면 저장한 공문 · 본문 복사에도 단축키 상자를 보인다."""
        need = getattr(self, '_bar_need_full', 0)
        if not need:
            return
        roomy = self.start_page.width() >= need
        for b in (self.btn_past, self.btn_check, self.btn_copy):
            _fit_kbd(b, show=roomy)

    def _set_go_key(self, key):
        lab = getattr(self.btn_start_go, '_kbd', None)
        if lab is not None:
            lab.setText(key)
            _fit_kbd(self.btn_start_go)

    # ── 단축키 (이 창 안에서만) ──
    def _setup_shortcuts(self):
        from PyQt5.QtWidgets import QShortcut
        from PyQt5.QtGui import QKeySequence
        self._shortcuts = []
        for key, fn in (('Ctrl+1', self._copy_title), ('Ctrl+2', self._copy_ref), ('Ctrl+3', self._copy_body),
                        ('Ctrl+N', self._new_document), ('Ctrl+O', self._open_past_documents),
                        ('Ctrl+R', self._key_redraft), ('Ctrl+L', self._key_focus_ask),
                        ('Ctrl+S', self._key_save), ('Ctrl+E', self._key_format_check)):
            sc = QShortcut(QKeySequence(key), self)
            sc.activated.connect(fn)
            self._shortcuts.append(sc)

    def _key_redraft(self):
        if self._mode == 'edit':
            self._start_go()                          # 다시 초안

    def _key_focus_ask(self):
        if self._mode == 'edit' and self.ai_input.isEnabled():
            self.ai_input.setFocus()

    def _key_format_check(self):
        if self._mode == 'edit':
            self._toggle_format_check()

    def _key_save(self):
        if self._mode == 'edit':
            self.save_and_close()

    # ── 항목 기호 자동 입력 (Enter 다음 번호 · Tab 아래 단계 · Shift+Tab 위 단계) ──
    def _item_key(self, event):
        """본문 키 하나를 항목 기호 자동 입력으로 처리했으면 True (아니면 원래 키 동작)."""
        import doc_items
        key, mods = event.key(), event.modifiers() & ~Qt.KeypadModifier
        if key in (Qt.Key_Backspace, Qt.Key_Delete):
            if mods in (Qt.NoModifier, Qt.ShiftModifier) and not self.editor.isReadOnly():
                blocks = self.editor.document().blockCount()
                QTimer.singleShot(0, lambda: self._items_after_delete(blocks))
            return False
        if self.editor.isReadOnly() or (self.ai_thread and self.ai_thread.isRunning()):
            return False
        cur = self.editor.textCursor()
        if cur.hasSelection():
            return False
        text, pos = self.editor.toPlainText(), cur.position()
        if key in (Qt.Key_Return, Qt.Key_Enter) and mods == Qt.NoModifier:
            result = doc_items.enter(text, pos)
        elif key == Qt.Key_Tab and mods == Qt.NoModifier:
            result = doc_items.shift_level(text, pos, +1)
        elif key == Qt.Key_Backtab:
            result = doc_items.shift_level(text, pos, -1)
        else:
            return False
        if result is None:
            return False
        self._apply_item_text(text, *result)
        return True

    def _items_after_delete(self, blocks_before):
        """줄을 지워 항목이 빠지면 그 둘레 번호를 다시 매긴다."""
        import doc_items
        if self.editor.document().blockCount() >= blocks_before:
            return
        text = self.editor.toPlainText()
        result = doc_items.renumber_around(text, self.editor.textCursor().position())
        if result is not None:
            self._apply_item_text(text, *result)

    def _apply_item_text(self, old, new, pos):
        """old → new에서 바뀐 가운데만 한 번의 편집으로 — Ctrl+Z 한 번이면 그 전으로."""
        if new != old:
            a = 0
            while a < min(len(old), len(new)) and old[a] == new[a]:
                a += 1
            b = 0
            while b < min(len(old), len(new)) - a and old[-1 - b] == new[-1 - b]:
                b += 1
            self._replace_range(a, len(old) - b, new[a:len(new) - b])
        cur = self.editor.textCursor()
        cur.setPosition(min(pos, len(new)))
        self.editor.setTextCursor(cur)
        self.editor.ensureCursorVisible()

    # ── 서식 검사 (Ctrl+E) ──
    def _schedule_format_check(self):
        if self.isVisible() and self._mode == 'edit':     # 닫힌 창 · 접힌 창은 살피지 않음
            self._format_timer.start()

    def _refresh_format_check(self):
        """고칠 곳을 다시 찾아 [서식 검사 N] · 오른쪽 칸 · 본문 칠하기를 맞춘다."""
        import doc_format
        text = self.editor.toPlainText()
        self._format_issues = doc_format.check(text) if text.strip() else []
        self._format_text = text
        n = len(self._format_issues)
        self.btn_check.setText(f'서식 검사 {n}' if n else '서식 검사')
        if self.check_panel.isVisible():
            self.check_panel.set_issues(self._format_issues)
        self._paint_format_issues()
        self._update_progress()

    def _paint_format_issues(self, current=None):
        """검사 칸이 열려 있을 때만 본문의 고칠 곳을 주황으로 칠한다 (고르면 더 진하게)."""
        sels = []
        if self.check_panel.isVisible():
            doc_len = self.editor.document().characterCount() - 1
            for k, iss in enumerate(self._format_issues):
                a, b = iss.where
                a, b = max(0, min(a, doc_len)), max(0, min(b, doc_len))
                if a == b:
                    continue
                sel = QTextEdit.ExtraSelection()
                cur = QTextCursor(self.editor.document())
                cur.setPosition(a)
                cur.setPosition(b, QTextCursor.KeepAnchor)
                sel.cursor = cur
                fmt = QTextCharFormat()
                fmt.setBackground(QColor('#FBBF24' if k == current else '#FFE7B3'))
                fmt.setUnderlineStyle(QTextCharFormat.WaveUnderline)
                fmt.setUnderlineColor(QColor('#F59E0B'))
                sel.format = fmt
                sels.append(sel)
        self.editor.setExtraSelections(sels)

    def _toggle_format_check(self):
        """[서식 검사] · Ctrl+E: 오른쪽 검사 칸을 열고 닫는다."""
        panel = self.check_panel
        if panel.isVisible():
            panel.hide()
            self._paint_format_issues()
            return
        self._refresh_format_check()
        panel.set_issues(self._format_issues)
        panel.show()
        # 창이 좁으면 검사 칸만큼 넓힌다 (화면 안에서)
        screen = QApplication.desktop().availableGeometry(self)
        want = self.editor.width() < 420 and self.width() + panel.width() + 8
        if want and not self.isMaximized():
            g = self.geometry()
            w = min(want, screen.width())
            x = min(g.x(), screen.right() - w + 1)
            self.setGeometry(max(screen.x(), x), g.y(), w, g.height())
        self._paint_format_issues()
        if self._format_issues:
            self.statusBar().showMessage(f'서식 검사: 고칠 곳 {len(self._format_issues)}곳 — 항목을 누르면 본문 그 자리로 가요.')
        else:
            self.statusBar().showMessage('✓ 서식에 맞아요')

    def _format_jump(self, iss):
        """검사 칸 항목을 누르면 본문 그 자리로 간다."""
        if iss not in self._format_issues:
            return
        k = self._format_issues.index(iss)
        self.check_panel.set_current(k)
        self._paint_format_issues(current=k)
        cur = self.editor.textCursor()
        cur.setPosition(min(iss.where[0], self.editor.document().characterCount() - 1))
        self.editor.setTextCursor(cur)
        self.editor.ensureCursorVisible()
        self.editor.setFocus()

    def _format_fix(self, issues):
        """고칠 곳을 본문에 한 번의 편집으로 반영 — Ctrl+Z 한 번이면 원래대로."""
        if self.editor.toPlainText() != getattr(self, '_format_text', None):
            self._refresh_format_check()              # 그새 글이 바뀌었으면 다시 살펴본 뒤 고르게
            self.statusBar().showMessage('글이 바뀌어서 다시 살펴봤어요. 한 번 더 눌러 주세요.')
            return
        edits = sorted({e for iss in issues for e in iss.edits}, key=lambda e: (e[0], e[1]), reverse=True)
        if not edits:
            return
        cur = QTextCursor(self.editor.document())
        last = None
        self._bulk_edit = True
        try:
            cur.beginEditBlock()
            for start, end, after in edits:
                if last is not None and end > last:
                    continue                          # 겹치는 곳은 건너뜀
                cur.setPosition(start)
                cur.setPosition(end, QTextCursor.KeepAnchor)
                cur.insertText(after)
                last = start
            cur.endEditBlock()
        finally:
            self._bulk_edit = False
        self._format_timer.stop()
        self._refresh_format_check()
        n = len(self._format_issues)
        done = '고쳤어요' + (f' — 남은 곳 {n}곳' if n else ' — ✓ 서식에 맞아요')
        self.statusBar().showMessage(done + ' (Ctrl+Z: 되돌리기)')

    # ── 진행 막대 (하늘하늘 디자인) ──
    def _ai_busy(self):
        return bool(self._polish is not None or (self.ai_thread and self.ai_thread.isRunning()))

    def _on_message(self, text):
        self.step_box.setVisible(C.PROGRESS and not text)
        if C.PROGRESS and text:
            self._msg_timer.start(5000)
        else:
            self._msg_timer.stop()

    def _message_done(self):
        """알림을 지우고 진행 막대를 다시 보인다. AI가 쓰는 중이거나 잘 안 됐다는 알림이면 그대로 둔다."""
        text = self.statusBar().currentMessage()
        if self._ai_busy():
            self._msg_timer.start(2000)
        elif C.PROGRESS and not re.search('오류|빈 답|못했|없|않았', text):
            self.statusBar().clearMessage()

    def _update_progress(self):
        if not C.PROGRESS:
            return
        if self.statusBar().currentMessage() and not self._msg_timer.isActive() and not self._ai_busy():
            self.statusBar().clearMessage()           # 남아 있던 알림은 글을 고치면 지움
        body = self.editor.toPlainText().strip()
        done, text = _doc_steps(self.title_input.text().strip(), self.ref_input.text().strip(), body,
                                len(self._format_issues), bool(body) and self._saved_now())
        self.lbl_step.setText(f'{done} / 5')
        self.gauge.set_part(done / 5)
        self.lbl_next.setText(text)

    def _update_count(self):
        text = self.editor.toPlainText()
        lines = self.editor.document().blockCount() if text else 0
        self._lbl_count.setText(f'본문 {lines}줄 · {len(text.replace(chr(10), "")):,}자')

    # ── 안내 줄 ──
    def _set_hint(self, text=None, state=''):
        if text is None:
            kbd = (f'<span style="background:{C.HOVER}; border:1px solid {C.BORDER}; border-radius:3px; '
                   f'color:{C.BODY}; font-weight:600;">&nbsp;%s&nbsp;</span>')
            text = '공문 캡처&nbsp; ' + '+'.join(kbd % k for k in ('Ctrl', 'Shift', 'X'))
            color = C.MUTED
        else:
            color = {'busy': C.ACCENT, 'done': '#047857', 'error': C.WARN}.get(state, C.MUTED)
        self.lbl_hint.setText(f'<span style="color:{color}">{text}</span>')

    def _on_panel_status(self, text, state):
        if state == 'done':
            self._ai_failed = False
            self._ai_done = True
            self._set_hint(*_capture_result_hint(getattr(self, '_cap_got', {'title': True, 'ref': True})))
        elif state == 'error':
            self._ai_failed = True
            self._hint_after_ai_fail()

    def _hint_after_ai_fail(self):
        """AI가 못 읽었어도 PC 글자 인식으로 채운 칸이 있으면 그걸 알려 준다 (칸이 채워졌는데 「못 읽었어요」가 뜨지 않게)."""
        got = getattr(self, '_cap_got', None) or {}
        if got.get('title') or got.get('ref'):
            text, _state = _capture_result_hint(got)
            self._set_hint(text + '&nbsp; <span style="color:%s">(AI 정리는 실패 — 맞는지 확인해 주세요)</span>'
                           % C.MUTED, 'done')
        else:
            self._set_hint('⚠ 공문을 읽지 못했어요. 다시 캡처해 보세요', 'error')

    def _update_ai_dot(self):
        pass

    def _place(self, widget, layout, index=None, stretch=0):
        if index is None:
            layout.addWidget(widget, stretch)
        else:
            layout.insertWidget(index, widget, stretch)

    # ── 시작(접힘) ↔ 작성(펼침) ──
    START_W = 680

    def _start_height(self):
        self.start_page.adjustSize()
        return self._header.sizeHint().height() + self.start_page.sizeHint().height()

    def _update_field_copy(self):
        """[제목 복사] · [번호 복사]: 칸에 글이 있으면 (펼치기 전 작은 창에서도)."""
        for field, btn in ((self.title_input, self.btn_copy_title), (self.ref_input, self.btn_copy_ref)):
            btn.setVisible(bool(field.text().strip()))

    def _enter_start(self, first=False):
        """접기: 위쪽(제목 · 관련 번호 · 도구줄)만 남은 작은 창으로."""
        if self._mode == 'start' and not first:
            return
        if not first and self._mode == 'edit':
            self._save_window_state()
            if self.isMaximized():
                self.showNormal()
        self._mode = 'start'
        self.fold.hide()
        self.statusBar().hide()
        self.btn_new.hide()
        self.btn_copy.hide()                          # 본문 복사는 펼친 뒤에만
        self.btn_check.hide()
        self._update_recall()
        self._update_field_copy()                     # 제목 · 번호 복사도 펼친 뒤에만 (첫 창은 원래 모양)
        self._header.layout().setContentsMargins(14, 8, 12, 8)
        self.btn_start_go.setText('공문 작성')
        self.btn_start_go.setToolTip('본문을 아래로 펼치고 초안을 넣어요 (Enter)')
        self._set_go_key('Enter')
        self._update_doc_type_chip()
        self._set_hint()
        self.setMinimumSize(0, 0)
        h = self._start_height()
        g = self.geometry()
        w = getattr(self, '_saved_w', 0) or self.START_W
        if first:
            sx, sy = getattr(self, '_saved_pos', (None, None))
            screen = QApplication.desktop().availableGeometry(self)
            if sx is None:
                sx = screen.x() + (screen.width() - w) // 2
                sy = screen.y() + int(screen.height() * 0.2)
            x, y = sx, sy
        else:
            x, y, w = g.x(), g.y(), g.width()
        self.setGeometry(x, y, w, h)
        self.setFixedHeight(h)                       # 접혀 있는 동안은 높이를 끌어 바꾸지 않음
        self.title_input.setFocus()

    def _enter_edit(self, generate=True):
        """[공문 작성]: 같은 가로폭으로 아래가 스르륵 펼쳐진다. generate면 본문이 비었을 때 자동 초안."""
        if self._mode == 'edit':
            if generate and not self.editor.toPlainText().strip():
                self.generate_draft()
            return
        self._mode = 'edit'
        g = self.geometry()
        start_h = g.height()
        screen = QApplication.desktop().availableGeometry(self)
        target_h = getattr(self, '_saved_h', 0) or int(screen.height() * 0.7)
        target_h = max(460, min(target_h, screen.height() - 20))
        y = g.y()
        if y + target_h > screen.bottom():           # 아래 자리가 모자라면 창을 조금 올림
            y = max(screen.y(), screen.bottom() - target_h)
        self.btn_new.show()
        self.btn_copy.show()
        self.btn_check.show()
        self.lbl_recall.hide()
        self._format_timer.start()                    # 펼치면 서식 검사 수를 새로
        self._update_field_copy()
        self.btn_start_go.setText('다시 초안')
        self.btn_start_go.setToolTip('제목 · 종류에 맞춰 초안을 다시 넣어요 (Ctrl+R)')
        self._set_go_key('Ctrl+R')
        self.setMinimumHeight(0)
        self.setMaximumHeight(16777215)
        self.fold.show()
        self.statusBar().show()
        if not self.panel._worker or not self.panel._worker.isRunning():
            self._set_hint()
        try:
            from ui import motion
            animate = motion.load()['enabled'] and self.isVisible()
        except Exception:
            animate = False
        from PyQt5.QtCore import QRect
        end = QRect(g.x(), y, g.width(), target_h)
        if animate:
            from PyQt5.QtCore import QPropertyAnimation, QEasingCurve
            anim = QPropertyAnimation(self, b'geometry', self)
            anim.setDuration(260)
            anim.setStartValue(QRect(g.x(), y, g.width(), start_h))
            anim.setEndValue(end)
            anim.setEasingCurve(QEasingCurve.OutCubic)
            anim.finished.connect(lambda: self.setMinimumSize(px(420), px(420)))
            self._fold_anim = anim
            anim.start()
        else:
            self.setGeometry(end)
            self.setMinimumSize(px(420), px(420))
        if generate and not self.editor.toPlainText().strip():
            self.generate_draft()
        self.editor.setFocus()

    def _start_go(self):
        if not self.title_input.text().strip():
            self.title_input.setFocus()
            self.title_input.setStyleSheet(f'QLineEdit {{ border: 1px solid {C.WARN}; }}')
            self._later(900, lambda: self.title_input.setStyleSheet(''))
            return
        if self._mode == 'edit':
            self.generate_draft()                    # 다시 초안 (쓴 글이 있으면 바꾸기 전에 물어봄)
            return
        self._enter_edit(generate=True)

    def _update_start_button(self):
        pass

    def _on_return(self):
        """제목 · 관련 번호 칸에서 Enter: 접혀 있으면 펼치고 초안, 펼쳐져 있으면 자동 초안."""
        if self._mode == 'start':
            self._start_go()
        else:
            self._try_generate_draft()

    # ── 업무의 공문 (업무 메모 → [공문 작성]) ──
    def _task_state(self):
        return (self.title_input.text().strip(), self.ref_input.text().strip(), self.editor.toPlainText().rstrip(),
                self._doc_type_manual or '')

    def _flush_task_doc(self, force=False):
        """업무의 공문이면 지금 내용을 그 업무에 남긴다 (「저장한 공문」에는 넣지 않음)."""
        if self._task_id is None or (not force and self.ai_thread and self.ai_thread.isRunning()):
            return
        now = self._task_state() + (self._task_saved_id,)
        if now == self._task_base:
            return
        import db
        title, ref, body, kind, saved = now
        db.set_task_draft(self._task_id, json.dumps(
            {'title': title, 'ref': ref, 'body': body, 'type': kind, 'saved_id': saved}, ensure_ascii=False))
        self._task_base = now

    def open_for_task(self, task_id) -> bool:
        """이 업무의 공문을 연다. 처음이면 업무 이름 · 관련번호로 만든다. 쓰던 다른 공문이 있으면 먼저 묻는다."""
        import db
        import doc_attach
        task = db.get_task(task_id)
        if task is None:
            return False
        if self._task_id == task_id:
            return True
        if not self._leave_document():
            return False
        try:
            d = json.loads(task.get('draft') or '')
        except ValueError:
            d = None
        if not isinstance(d, dict):
            name, ref = task['name'], task.get('related_no') or ''
            if re.search(r'(?:신청|보고|회신|제출)\s*(?:[(（][^)）]*[)）])?\s*$', name):
                import intake_items
                d = intake_items.make_draft(name, ref)
            else:
                d = {'title': name, 'ref': ref, 'body': _get_template(name, _detect_doc_type(name), ref, 1), 'type': ''}
        self._clear_document()
        body = d.get('body') or ''
        self.title_input.setText(d.get('title') or task['name'])
        self.ref_input.setText(d.get('ref') or task.get('related_no') or '')
        if d.get('type') in _DOC_TYPE_LABELS:
            self._doc_type_manual = d['type']
            self._update_doc_type_chip()
        self._bulk_edit = True                        # 붙임 개수 단추만 맞추고 본문은 그대로
        try:
            self.spin_attach.setValue(min(doc_attach.count(body), 9))
        finally:
            self._bulk_edit = False
        self._enter_edit(generate=False)
        self._replace_body(body)
        self._last_draft = self.editor.toPlainText()
        self._task_id, self._task_saved_id = task_id, d.get('saved_id')
        self._task_base = self._task_state() + (self._task_saved_id,)
        self.statusBar().showMessage('이 업무의 공문이에요. 닫아도 업무에 그대로 남고, [저장 후 나가기]를 눌러야 [저장한 공문]에 들어가요.')
        return True

    def _new_document(self):
        """[‹ 새 공문]: 쓰던 공문을 비우고 시작 화면으로 (저장하지 않은 본문이 있으면 묻는다)."""
        if self._leave_document():
            self._clear_document()
            self._enter_start()

    def _leave_document(self) -> bool:
        """다른 공문으로 넘어가도 되는지. 업무의 공문은 업무에 남기고, 그 밖의 쓰던 본문은 묻는다."""
        if self.ai_thread and self.ai_thread.isRunning():
            self._cancel_ai()
        if self._task_id is not None:
            self._flush_task_doc(force=True)
            self._task_id = self._task_saved_id = self._task_base = None
            return True
        body = self.editor.toPlainText().strip()
        if body and body != (getattr(self, '_last_draft', '') or '').strip() and not self._saved_now():
            box = QMessageBox(QMessageBox.Question, '새 공문',
                              '작성 중인 공문을 저장하지 않고 새로 시작할까요?', parent=self)
            b_save = box.addButton('저장하고 새로', QMessageBox.AcceptRole)
            b_new = box.addButton('저장 안 함', QMessageBox.DestructiveRole)
            box.addButton('취소', QMessageBox.RejectRole)
            box.setDefaultButton(b_save)
            box.exec_()
            if box.clickedButton() is b_save:
                if not self.save_document():
                    return False
            elif box.clickedButton() is not b_new:
                return False
        return True

    def _clear_document(self):
        self.title_input.clear()
        self.ref_input.clear()
        self.editor.clear()
        self._last_draft = None
        self._doc_type_manual = None
        self.spin_attach.setValue(1)
        self.panel.clear()

    def _saved_now(self) -> bool:
        """지금 내용이 저장한 공문과 똑같은지."""
        try:
            t, r, c = self.title_input.text().strip(), self.ref_input.text().strip(), self.editor.toPlainText().strip()
            return any(d.get('title', '') == t and d.get('doc_number', '') == r and d.get('content', '') == c
                       for d in get_official_documents())
        except Exception:
            return False

    # ── 붙임 개수 단추 ──
    def _update_attach_button(self, *_):
        n = self.spin_attach.value()
        self.btn_attach.setText(f'붙임 {n}' if n else '붙임 없음')
        self._set_caret(self.btn_attach, C.MUTED)
        self._fit_chips()

    def _sync_attach_lines(self, n):
        """붙임 개수를 바꾸면 본문의 붙임 줄도 따라 바꾼다. 내용이 적힌 붙임은 지우지 않는다 (Ctrl+Z로 되돌림)."""
        if not hasattr(self, 'editor') or getattr(self, '_bulk_edit', False):
            return
        if self.ai_thread and self.ai_thread.isRunning():
            return
        text = self.editor.toPlainText()
        if not text.strip():
            return
        new, kept = doc_attach.set_count(text, n)
        if new != text:
            was_draft = text == getattr(self, '_last_draft', None)
            self._replace_body(new)
            if was_draft:
                self._last_draft = self.editor.toPlainText()
        if kept:
            self._set_hint(f'내용이 적힌 붙임 {kept}개는 지우지 않았어요', 'error')

    @staticmethod
    def _set_caret(btn, color):
        """단추 오른쪽 ▼: 글자(▾) 대신 벡터 아이콘 — 화면 배율에서도 또렷하게."""
        btn.setLayoutDirection(Qt.RightToLeft)        # 아이콘을 글자 오른쪽에
        btn.setIcon(qta.icon('ph.caret-down-fill', color=color))
        btn.setIconSize(scaled_size(11))

    def _fit_chips(self):
        """시작 창에서는 종류 · 붙임 단추를 글자 길이만큼만 (작성 화면에서는 종류 칸 폭을 고정)."""
        if not hasattr(self, 'btn_attach'):
            return
        start = True                              # 종류 · 붙임 단추는 늘 위쪽 도구줄에 (글자 길이만큼)
        for b in (self.btn_doc_type, self.btn_attach):
            b.ensurePolished()
            need = b.fontMetrics().horizontalAdvance(b.text()) + (20 if start else 26)
            if not b.icon().isNull():
                need += b.iconSize().width() + px(6)      # 오른쪽 ▼ 아이콘 자리
            if start:
                b.setFixedWidth(need)
            elif b is self.btn_doc_type:
                b.setFixedWidth(getattr(self, '_type_chip_w', need))
            else:
                b.setMinimumWidth(need)
                b.setMaximumWidth(16777215)

    def _show_attach_menu(self):
        from PyQt5.QtWidgets import QMenu
        menu = QMenu(self)
        menu.setStyleSheet(_style())
        cur = self.spin_attach.value()
        acts = {}
        for n in range(0, 10):
            a = menu.addAction(('✓  ' if n == cur else '     ') + ('붙임 없음' if n == 0 else f'{n}개'))
            acts[a] = n
        chosen = menu.exec_(self.btn_attach.mapToGlobal(self.btn_attach.rect().bottomLeft()))
        if chosen is not None:
            self.spin_attach.setValue(acts[chosen])

    # ── 작년 이맘때 공문 ──
    def _update_recall(self):
        """접힌 창 아래에 「작년 이맘때」 공문 제목을 (있으면) 보인다."""
        import doc_recall
        try:
            docs = doc_recall.last_year_docs(get_official_documents())
        except Exception:
            docs = []
        self._recall_docs = {str(d['id']): d for d in docs}
        if not docs:
            self.lbl_recall.hide()
            return
        def short(t):
            t = re.sub(r'^20\d\d\s*(학년도|년도|년)?\.?\s*', '', t.strip())
            return t if len(t) <= 18 else t[:17] + '…'
        links = ' · '.join(f'<a href="{d["id"]}" style="color:{C.ACCENT}; text-decoration:none;">'
                           f'{html_escape(short(d["title"]))}</a>' for d in docs)
        self.lbl_recall.setText(f'<span style="color:{C.MUTED}">작년 이맘때&nbsp; </span>{links}')
        self.lbl_recall.setToolTip('작년 이맘때 쓴 공문 — 누르면 날짜 · 학년도를 올해로 바꿔 불러와요')
        self.lbl_recall.show()

    def _open_recall(self, doc_id):
        """작년 공문을 날짜 · 학년도만 올해로 바꿔 바로 불러온다."""
        import doc_recall
        from datetime import date
        d = self._recall_docs.get(str(doc_id))
        if not d:
            return
        if self.editor.toPlainText().strip():
            ans = QMessageBox.question(self, '작년 이맘때 공문', '쓰던 본문을 작년 공문으로 바꿀까요?',
                                       QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if ans != QMessageBox.Yes:
                return
        made = int((d.get('created_at') or '0000')[:4] or 0)
        now = date.today().year
        title = doc_recall.to_this_year(d.get('title', ''), made, now)
        body = doc_recall.to_this_year(d.get('content', '') or '', made, now)
        self.title_input.setText(title)
        self.ref_input.setText('')                    # 작년 관련 번호는 올해와 다름
        if d.get('doc_type') in _DOC_TYPE_LABELS:
            self._doc_type_manual = d['doc_type']
            self._update_doc_type_chip()
        self._enter_edit(generate=False)
        self._replace_body(body)
        self._last_draft = self.editor.toPlainText()
        self.statusBar().showMessage(f'작년 공문을 불러와 날짜 · 학년도를 {now}년으로 바꿨어요. 내용을 확인해 주세요.')

    # ── 지난 공문 불러오기 ──
    def _open_past_documents(self):
        dlg = PastDocumentsDialog(self)
        if dlg.exec_() != QDialog.Accepted or not dlg.chosen:
            return
        d = dlg.chosen
        title, ref, body = d.get('title', ''), d.get('doc_number', '') or '', d.get('content', '') or ''
        old, new = _school_year_bump(title + '\n' + body)
        if old and new:
            ans = QMessageBox.question(self, '저장한 공문 불러오기',
                                       f'「{old}학년도」를 「{new}학년도」로 바꿔서 불러올까요?',
                                       QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes)
            if ans == QMessageBox.Yes:
                title = title.replace(f'{old}학년도', f'{new}학년도')
                body = body.replace(f'{old}학년도', f'{new}학년도')
        self.title_input.setText(title)
        self.ref_input.setText(ref)
        if d.get('doc_type') in _DOC_TYPE_LABELS:
            self._doc_type_manual = d['doc_type']
            self._update_doc_type_chip()
        self._enter_edit(generate=False)
        self._replace_body(body)
        self._last_draft = self.editor.toPlainText()
        if d.get('sample'):
            self.statusBar().showMessage('다른 학교 공문 예시로 시작했어요. 기관명 · 날짜 · 내용을 우리 학교에 맞게 고쳐 주세요.')
        else:
            self.statusBar().showMessage('저장한 공문을 불러왔어요. 고쳐 쓴 뒤 저장하면 새 공문으로 남아요.')

    # ── 선택 부분 다듬기 ──
    def _show_editor_menu(self, pos):
        from PyQt5.QtWidgets import QMenu, QAction
        menu = self.editor.createStandardContextMenu()
        first = menu.actions()[0] if menu.actions() else None
        act = QAction('선택 부분 다듬기  (선택이 없으면 본문 전체)', menu)
        act.setEnabled(bool(self.editor.toPlainText().strip()) and self._polish is None)
        act.triggered.connect(self.polish_selection)
        menu.insertAction(first, act)
        menu.insertSeparator(first)
        menu.exec_(self.editor.mapToGlobal(pos))

    def polish_selection(self):
        """선택한 글(없으면 본문 전체)을 AI가 공문 문체로 다듬는다. 결과는 비교 창에서 확인한 뒤 적용."""
        if self._polish is not None or (self.ai_thread and self.ai_thread.isRunning()):
            return
        if load_ai_mode() == 'none':
            self.statusBar().showMessage('AI가 꺼져 있어요 — 위의 [AI 꺼짐 · 연결하기]에서 연결하면 다듬을 수 있어요.')
            return
        cursor = self.editor.textCursor()
        if cursor.hasSelection():
            start, end = cursor.selectionStart(), cursor.selectionEnd()
            text = cursor.selectedText().replace('\u2029', '\n')
        else:
            start, end = 0, self.editor.document().characterCount() - 1
            text = self.editor.toPlainText()
        if not text.strip():
            self.statusBar().showMessage('다듬을 글이 없습니다. 글을 선택하거나 본문을 써 주세요.')
            return

        counts = {}
        masked = text
        if masking_required():
            masked, counts = mask_for_ai(text)      # 가린 채로 보내고, 답이 오면 되살린다 (doc_polish)
        title = self.title_input.text().strip()
        examples = []
        try:
            docs = get_official_documents()
            for d in docs:
                d['doc_type'] = d.get('doc_type') or _detect_doc_type(d.get('title', ''))
            examples = doc_style.search_similar(title, docs, doc_type=self._current_doc_type(), top_k=2) if title else []
        except Exception:
            pass
        prompt = build_polish_prompt(masked, doc_style.style_notes_prompt(), doc_style.examples_prompt(examples))

        self._polish = {'start': start, 'end': end, 'original': text, 'masked': masked, 'counts': counts}
        self._set_polish_busy(True)
        self.statusBar().showMessage('선택한 글을 AI가 다듬는 중… (Esc: 멈추기)')
        self.ai_thread = AiStreamThread(prompt, system=POLISH_SYSTEM, structured=False)
        self.ai_thread.finished_signal.connect(self._on_polish_done)
        self.ai_thread.error_signal.connect(self._on_polish_error)
        self.ai_thread.start()

    def _set_polish_busy(self, busy: bool):
        self.editor.setReadOnly(busy)           # 다듬는 동안 본문은 고정 (선택 위치가 어긋나지 않게)
        self._set_controls_enabled(not busy)
        if busy:
            self._hide_polish_link()

    def _cancel_polish(self):
        if self.ai_thread and self.ai_thread.isRunning():
            self.ai_thread.stop()
        self._polish = None
        self._set_polish_busy(False)
        self.statusBar().showMessage('다듬기를 멈췄어요. 원래 글 그대로예요.')

    def _on_polish_error(self, msg):
        if self._polish is None:
            return
        self._polish = None
        self._set_polish_busy(False)
        self.statusBar().showMessage(f'다듬기 오류: {msg}')

    def _on_polish_done(self, result):
        ctx, self._polish = self._polish, None
        self._set_polish_busy(False)
        if ctx is None:
            return
        polished = (result or '').strip()
        if not polished:
            self.statusBar().showMessage('AI가 빈 답을 보냈어요. 원래 글 그대로예요. 다시 시도해 주세요.')
            return
        if ctx['counts']:
            polished, restored = restore_masked(polished, ctx['original'], ctx['masked'])
            if not restored:
                self.statusBar().showMessage('가린 개인정보를 되살릴 수 없어 적용하지 않았어요. '
                                             '개인정보가 든 부분을 빼고 다시 다듬어 주세요.')
                return
        dlg = PolishDialog(ctx['original'], polished, self)
        if dlg.exec_() != QDialog.Accepted:
            self.statusBar().showMessage('다듬기를 취소했어요. 원래 글 그대로예요.')
            return
        self._apply_polish(ctx['start'], ctx['end'], ctx['original'], dlg.result_text())

    def _apply_polish(self, start, end, original, new_text) -> bool:
        if self.editor.toPlainText()[start:end] != original:
            self.statusBar().showMessage('그 사이 본문이 바뀌어서 적용하지 못했어요. 다시 선택해 주세요.')
            return False
        self._replace_range(start, end, new_text)
        self._polish_undo = {'start': start, 'old': original, 'new': new_text}
        self.statusBar().showMessage('다듬은 글을 적용했어요. Ctrl+Z를 누르면 원래 글로 돌아갑니다.')
        self._polish_link.setText('<a href="undo" style="color:%s;">되돌리기</a>' % C.ACCENT)
        self._polish_link.show()
        return True

    def _undo_polish(self):
        info = self._polish_undo
        if not info:
            return
        self._polish_undo = None
        self._hide_polish_link()
        cur = self.editor.toPlainText()
        s, new = info['start'], info['new']
        if cur[s:s + len(new)] != new:
            self.statusBar().showMessage('적용한 뒤 글이 더 바뀌어서 되돌리지 못했어요. Ctrl+Z를 써 주세요.')
            return
        self._replace_range(s, s + len(new), info['old'])
        self.statusBar().showMessage('다듬기 전 글로 되돌렸어요.')

    def _hide_polish_link(self):
        self._polish_link.hide()

    def _replace_range(self, start, end, text):
        """본문의 [start, end) 글을 text로 바꾼다 — 편집 한 번이라 Ctrl+Z 한 번이면 원래대로."""
        from PyQt5.QtGui import QTextBlockFormat
        cursor = self.editor.textCursor()
        self._bulk_edit = True
        try:
            cursor.beginEditBlock()
            cursor.setPosition(start)
            cursor.setPosition(end, QTextCursor.KeepAnchor)
            cursor.insertText(text)
            cursor.setPosition(start)
            cursor.setPosition(start + len(text), QTextCursor.KeepAnchor)
            fmt = QTextBlockFormat()
            fmt.setLineHeight(123, QTextBlockFormat.ProportionalHeight)
            cursor.mergeBlockFormat(fmt)
            cursor.endEditBlock()
        finally:
            self._bulk_edit = False
        cursor.setPosition(start + len(text))
        self.editor.setTextCursor(cursor)

    # ── AI 초안 생성 ──
    def generate_draft(self):
        title = self.title_input.text().strip()
        if not title:
            self.statusBar().showMessage("제목을 먼저 입력하세요.")
            return

        doc_type   = self._current_doc_type()
        type_label = _DOC_TYPE_LABELS.get(doc_type, '일반 계획/운영')
        ref        = self.ref_input.text().strip()
        template   = _get_template(title, doc_type, ref, self.spin_attach.value())
        mode       = load_ai_mode()

        # 본문에 직접 쓴 글이 있으면 바꾸기 전에 물어본다 (방금 만든 초안 그대로면 묻지 않음)
        current = self.editor.toPlainText()
        if current.strip() and current != getattr(self, '_last_draft', None):
            ans = QMessageBox.question(
                self, '자동 초안',
                f'본문에 쓴 내용을 새 「{type_label}」 초안으로 바꿀까요?\n'
                '바꾼 뒤에도 Ctrl+Z를 누르면 지금 내용으로 돌아옵니다.',
                QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes)
            if ans != QMessageBox.Yes:
                return

        # 1단계: 뼈대 템플릿 (AI 없이도 바로 사용 가능) — Ctrl+Z 한 번이면 원래 글로
        if mode == 'none':
            self._replace_body(template)
            self._last_draft = self.editor.toPlainText()
            self.statusBar().showMessage(f'템플릿 삽입 완료 — {type_label} (Ctrl+Z: 이전 내용)')
            return

        # 2단계: AI가 빈칸 채우기
        from ai_client import (FEWSHOT_PLAN_SYSTEM, FEWSHOT_PURCHASE_SYSTEM,
                                FEWSHOT_DEFAULT_SYSTEM, FEWSHOT_SUBMIT_SYSTEM)
        if doc_type == 'purchase':
            system = FEWSHOT_PURCHASE_SYSTEM
        elif doc_type == 'submit':
            system = FEWSHOT_SUBMIT_SYSTEM
        elif doc_type == 'general':
            system = FEWSHOT_PLAN_SYSTEM
        else:
            system = FEWSHOT_DEFAULT_SYSTEM
        ref_line = f"관련: {ref}\n" if ref else ""

        # 내 스타일: 예전에 저장한 비슷한 공문 + 나만의 작성 규칙
        examples = []
        try:
            docs = get_official_documents()
            for d in docs:
                d['doc_type'] = d.get('doc_type') or _detect_doc_type(d.get('title', ''))
            examples = doc_style.search_similar(title, docs, doc_type=doc_type, top_k=2)
        except Exception:
            pass  # 못 찾아도 초안은 만든다
        examples = doc_style.with_samples(title, examples, doc_type=doc_type, top_k=2)   # 모자라면 학교 공문 예시로
        notes = doc_style.load_style_notes()

        prompt = (
            f"제목: {title}\n{ref_line}"
            f"공문 종류: {type_label}\n"
            f"{doc_style.examples_prompt(examples)}"
            f"{doc_style.style_notes_prompt(notes)}\n"
            f"{self._received_context()}"
            f"{doc_attach.prompt_rule(self.spin_attach.value())}"
            '반드시 JSON 형식({"body": "공문 본문"})으로만 출력하세요.'
        )
        used = [f'내 공문 {len(examples)}개'] if examples else []
        if notes:
            used.append('작성 규칙')
        self._start_ai(prompt, system=system, structured=True, fallback=template,
                       note=(' · '.join(used) + ' 참고') if used else '', attach=self.spin_attach.value())

    # ── AI 입력창 Enter 키 → 전송 ──
    def eventFilter(self, obj, event):
        if obj is self.ai_input and event.type() in (QEvent.FocusIn, QEvent.FocusOut):
            self.ai_frame.setProperty('focused', event.type() == QEvent.FocusIn)   # 요청 칸 테두리 강조
            self.ai_frame.style().unpolish(self.ai_frame)
            self.ai_frame.style().polish(self.ai_frame)
        if obj is self.ai_input and event.type() == QEvent.KeyPress:
            if event.key() in (Qt.Key_Return, Qt.Key_Enter) and not (event.modifiers() & Qt.ShiftModifier):
                self.ask_ai()
                return True
        if obj is self.editor and event.type() == QEvent.KeyPress:
            if self._item_key(event):
                return True
            if event.modifiers() == Qt.ControlModifier:
                if event.key() == Qt.Key_C:
                    selected = self.editor.textCursor().selectedText().replace('\u2029', '\n')
                    if selected:
                        QApplication.clipboard().setText(selected)
                    return True
                if event.key() == Qt.Key_X:
                    cursor = self.editor.textCursor()
                    selected = cursor.selectedText().replace('\u2029', '\n')
                    if selected:
                        QApplication.clipboard().setText(selected)
                        cursor.removeSelectedText()
                    return True
        return super().eventFilter(obj, event)

    # ── 자유 AI 채팅 (앱 전체 기능 목록 — ai_actions) ──
    # 공문 고쳐 쓰기(document.write)는 바로 반영(Ctrl+Z로 되돌림), 다른 일은 확인 칸 [넣기]·[지우기].
    def _ai_app(self):
        from ui.ai_app import AppAdapter
        ed = self

        class _DocApp(AppAdapter):
            def _editor(self, open_it=False):
                return ed
        return _DocApp(on_clear=self._ai_clear)

    def _ai_say(self, text, undo=False):
        self.statusBar().showMessage(text)
        if undo:
            self.ai_answer.setText(html_escape(text) + ' <a href="undo">되돌리기</a>')
            self.ai_answer.show()

    def _ai_undo(self):
        self.ai_confirm.undo()
        self.ai_answer.hide()

    def _ai_clear(self):
        """/clear: AI 답 · 이전 질문 기억 · 확인 칸 지우기 (공문 내용은 그대로)."""
        self._ai_history = []
        self.ai_confirm.clear()
        self.ai_answer.clear()
        self.ai_answer.hide()
        self.statusBar().showMessage('대화를 지웠어요.')

    def ask_ai(self):
        user_text = self.ai_input.toPlainText().strip()
        if not user_text or (self.ai_thread and self.ai_thread.isRunning()):
            return
        if getattr(self, '_ai_worker', None) is not None and self._ai_worker.isRunning():
            return
        if user_text.startswith('/'):                  # 입력칸 명령 (AI에게 보내지 않음)
            self.ai_input.clear()
            if user_text.lower() == '/clear':
                self._ai_clear()
            else:
                self.statusBar().showMessage(f'모르는 명령이에요: {user_text} — /clear(대화 지우기)만 쓸 수 있어요.')
            return
        if load_ai_mode() == 'none':
            self.statusBar().showMessage('AI가 꺼져 있어요 — 위의 [AI 꺼짐 · 연결하기]에서 연결하세요.')
            return
        import ai_actions
        notes = doc_style.style_notes_prompt()
        extra = {'received': self._received_context(), 'notes': notes}
        ctx = ai_actions.build_state(self._ai_app(), doc_extra=extra)
        self._ai_q = user_text
        self.ai_confirm.clear()
        self.ai_answer.hide()
        self._set_controls_enabled(False)
        self.statusBar().showMessage('AI가 생각 중...' + (' (작성 규칙 참고)' if notes else ''))
        w = ai_actions.AskWorker(user_text, ctx, getattr(self, '_ai_history', []))
        w.done.connect(self._on_ai_reply)
        w.failed.connect(self._on_ai_reply_failed)
        self._ai_worker = w
        w.start()

    def _on_ai_reply(self, reply, masked):
        import ai_actions
        answer = reply.get('answer') or ''
        self._ai_history = (getattr(self, '_ai_history', []) + [(self._ai_q, answer)])[-2:]
        self._set_controls_enabled(True)
        self.ai_input.clear()
        doc_items = [c for c in reply.get('changes') or [] if c['do'] == 'document.write']
        others = {**reply, 'changes': [c for c in reply.get('changes') or [] if c['do'] != 'document.write']}
        parts = []
        if doc_items:                                   # 공문 고쳐 쓰기: 바로 (Ctrl+Z 한 번이면 이전 내용)
            try:
                ai_actions.execute(doc_items, self._ai_app())
                parts.append('완료 — Ctrl+Z를 누르면 이전 내용으로 돌아갑니다.')
            except Exception as e:
                parts.append(f'공문에 넣지 못했어요: {e}')
        done = self.ai_confirm.show_reply(others)
        if done:
            parts.append(' · '.join(done) + ' 했어요.')
        if masked:
            from privacy import describe
            parts.append(f'🛡 개인정보 {describe(masked)}을 가리고 보냈습니다.')
        self.statusBar().showMessage(' '.join(parts) if parts else '완료')
        if answer and (not doc_items or others['changes'] or others.get('deletes')):   # 공문만 고쳤으면 상태 줄로 충분
            self.ai_answer.setText(html_escape(answer).replace('\n', '<br>'))
            self.ai_answer.show()

    def _on_ai_reply_failed(self, msg):
        self._set_controls_enabled(True)
        self.statusBar().showMessage(f'오류: {msg}')

    # ── 공통 AI 실행 ──
    # AI가 쓰는 동안 원래 내용을 보관한다. 오류·빈 답·취소면 원래 내용으로 되돌리고,
    # 성공하면 결과를 '되돌리기(Ctrl+Z) 한 번'으로 원래 내용에 돌아갈 수 있게 넣는다.
    def _start_ai(self, prompt, system=None, structured=False, fallback=None, note='', attach=None):
        """fallback: AI가 실패·취소되면 원래 내용 대신 넣을 글 (자동 초안의 뼈대). Ctrl+Z로 원래 내용.
        note: 상태줄에 함께 보일 참고 내용 (예: '내 공문 2개 · 작성 규칙 참고')."""
        if self.ai_thread and self.ai_thread.isRunning():
            return
        self._ai_fallback = fallback
        self._ai_note = note
        self._ai_attach = attach          # 자동 초안: 붙임을 이 개수로 맞춤 (None = 그대로)

        msg = "AI가 생각 중..." if not structured else "AI가 공문을 작성 중..."
        self.statusBar().showMessage(f"{msg} ({note})" if note else msg)
        self._set_controls_enabled(False)

        self._ai_gen = getattr(self, '_ai_gen', 0) + 1          # 이번 요청 번호 (늦게 온 이전 응답 무시용)
        gen = self._ai_gen
        self._before_ai = self.editor.toPlainText()
        self.editor.setUndoRedoEnabled(False)                     # 흘러들어오는 글자는 되돌리기 기록에 안 남김
        self.editor.clear()
        self.editor.setPlaceholderText(EDITOR_HINT_BUSY)          # 끝나면 _set_controls_enabled(True)에서 원래대로

        self.ai_thread = AiStreamThread(prompt, system=system, structured=structured)
        self.ai_thread.new_text_signal.connect(lambda t, g=gen: self._append_text(t, g))
        self.ai_thread.finished_signal.connect(lambda t, g=gen: self._on_finished(t, g))
        self.ai_thread.error_signal.connect(lambda m, g=gen: self._on_error(m, g))
        self.ai_thread.start()

    def _is_current_ai(self, gen):
        return gen is None or gen == getattr(self, '_ai_gen', 0)

    def _append_text(self, text, gen=None):
        if not self._is_current_ai(gen):
            return
        cursor = self.editor.textCursor()
        cursor.movePosition(cursor.End)
        cursor.insertText(text)
        self.editor.setTextCursor(cursor)

    def _restore_before_ai(self):
        """AI가 쓰기 전 내용으로 되돌린다. 자동 초안이었으면 뼈대를 넣는다 (Ctrl+Z: 원래 내용).
        뼈대를 넣었으면 True."""
        self.editor.blockSignals(True)
        self.editor.setPlainText(getattr(self, '_before_ai', ''))
        self.editor.blockSignals(False)
        self._apply_editor_line_height()
        self.editor.setUndoRedoEnabled(True)
        fallback = getattr(self, '_ai_fallback', None)
        if fallback:
            self._replace_body(fallback)
            self._last_draft = self.editor.toPlainText()
            return True
        return False

    def _replace_body(self, text):
        """본문을 text로 통째로 바꾼다 — 한 번의 편집이라 Ctrl+Z 한 번이면 이전 내용으로."""
        if self._mode == 'start' and text:
            self._enter_edit(generate=False)       # AI가 본문을 쓰면 작성 화면으로 펼침
        from PyQt5.QtGui import QTextBlockFormat
        cursor = self.editor.textCursor()
        self._bulk_edit = True
        try:
            cursor.beginEditBlock()
            cursor.select(QTextCursor.Document)
            cursor.insertText(text)
            cursor.select(QTextCursor.Document)                   # 줄간격도 같은 편집 안에서 (되돌리기 1번)
            fmt = QTextBlockFormat()
            fmt.setLineHeight(123, QTextBlockFormat.ProportionalHeight)
            cursor.mergeBlockFormat(fmt)
            cursor.endEditBlock()
        finally:
            self._bulk_edit = False
        cursor.movePosition(QTextCursor.End)
        self.editor.setTextCursor(cursor)

    def _on_finished(self, _, gen=None):
        if not self._is_current_ai(gen):
            return
        self._ai_gen = getattr(self, '_ai_gen', 0) + 1          # 이 요청은 끝 — 이후 신호 무시
        raw = self.editor.toPlainText()
        if not raw.strip():
            if self._restore_before_ai():
                self.statusBar().showMessage("AI가 빈 답을 보냈습니다 — 뼈대만 넣었습니다. 다시 시도해 주세요.")
            else:
                self.statusBar().showMessage("AI가 빈 답을 보냈습니다 — 원래 내용을 그대로 두었습니다. 다시 시도해 주세요.")
            self._set_controls_enabled(True)
            return
        # AI 응답 후 공문 규정 자동 보정
        corrected = _correct_document_format(raw)
        if getattr(self, '_ai_attach', None) is not None:     # AI가 붙임 개수를 틀려도 고른 개수로
            corrected = doc_attach.set_count(corrected, self._ai_attach, keep_filled=False)[0]
        # 원래 내용 → (한 번의 편집으로) 새 내용: Ctrl+Z 한 번이면 원래 내용으로 돌아감
        self._ai_fallback = None
        self._restore_before_ai()
        self._replace_body(corrected)
        self._last_draft = self.editor.toPlainText()
        masked = getattr(self.ai_thread, 'masked_counts', None) or {}
        note = getattr(self, '_ai_note', '')
        note = f"{note} · " if note else ''
        if masked:
            from privacy import describe
            self.statusBar().showMessage(f"완료 — {note}🛡 개인정보 {describe(masked)}을 가리고 보냈습니다. (Ctrl+Z: 이전 내용)")
        else:
            self.statusBar().showMessage(f"완료 — {note}Ctrl+Z를 누르면 이전 내용으로 돌아갑니다.")
        self._set_controls_enabled(True)
        self.ai_input.clear()

    def _on_error(self, msg, gen=None):
        if not self._is_current_ai(gen):
            return
        self._ai_gen = getattr(self, '_ai_gen', 0) + 1
        if self._restore_before_ai():
            self.statusBar().showMessage(f"오류: {msg} — 뼈대만 넣었습니다. (Ctrl+Z: 이전 내용)")
        else:
            self.statusBar().showMessage(f"오류: {msg} — 원래 내용으로 되돌렸습니다.")
        self._set_controls_enabled(True)

    def _set_controls_enabled(self, enabled):
        if enabled:
            self.editor.setPlaceholderText(EDITOR_HINT)
        mode = load_ai_mode()
        ai_available = mode != 'none'
        self.btn_send.setEnabled(enabled and ai_available)
        self.ai_input.setEnabled(enabled and ai_available)
        if enabled:
            self._update_draft_button()   # 입력값 기반으로 복원
        else:
            self.btn_draft.setEnabled(False)  # AI 실행 중엔 무조건 비활성
        if hasattr(self, 'btn_start_go'):
            self.btn_start_go.setEnabled(enabled)

    def _update_draft_button(self):
        """제목이 있어야 초안을 만들 수 있다 (관련 번호만으로는 만들 수 없음)."""
        self.btn_draft.setEnabled(bool(self.title_input.text().strip()))
        self.btn_draft.setText('자동 초안 생성')
        self.btn_draft.setToolTip('제목에 맞는 공문 뼈대를 넣고, AI가 켜져 있으면 내용까지 채웁니다 (Enter)'
                                  if self.title_input.text().strip() else '제목을 먼저 입력하세요')

    # ── 공문 종류 ──
    def _current_doc_type(self) -> str:
        return self._doc_type_manual or _detect_doc_type(self.title_input.text())

    def _on_title_changed(self, text):
        if not text.strip():
            self._doc_type_manual = None   # 제목을 비우면(새 공문) 다시 자동 판별
        self._update_doc_type_chip()

    def _update_doc_type_chip(self):
        doc_type = self._current_doc_type()
        manual = self._doc_type_manual is not None
        # 아무 키워드도 안 맞아 '일반'으로 간 경우는 흐리게 — 추측한 것
        guess = not manual and doc_type == 'general'
        label = _DOC_TYPE_SHORT.get(doc_type, _DOC_TYPE_LABELS[doc_type])
        self.btn_doc_type.setText(label)
        self._set_caret(self.btn_doc_type, C.ACCENT if manual else C.MUTED)
        if manual:
            tip = '직접 고른 공문 종류 — 눌러서 바꾸거나 [자동]으로 되돌리기'
        elif guess:
            tip = '제목에서 종류를 못 찾아 일반 계획/운영으로 만듭니다 — 눌러서 바꾸기'
        else:
            tip = '제목으로 판별한 공문 종류 — 눌러서 바꾸기'
        self.btn_doc_type.setToolTip(tip)
        self._fit_chips()
        for name, val in (('manual', manual), ('guess', guess)):
            self.btn_doc_type.setProperty(name, 'true' if val else 'false')
        self.btn_doc_type.style().unpolish(self.btn_doc_type)
        self.btn_doc_type.style().polish(self.btn_doc_type)

    def _show_doc_type_menu(self):
        from PyQt5.QtWidgets import QMenu
        menu = QMenu(self)
        menu.setStyleSheet(_style())
        auto_type = _detect_doc_type(self.title_input.text())
        manual = self._doc_type_manual

        def mark(on):
            return '✓  ' if on else '     '
        act_auto = menu.addAction(f"{mark(manual is None)}자동 — 제목으로 판별 ({_DOC_TYPE_LABELS[auto_type]})")
        menu.addSeparator()
        actions = {}
        for key in _DOC_TYPE_ORDER:
            actions[menu.addAction(f"{mark(manual == key)}{_DOC_TYPE_LABELS[key]}")] = key
        chosen = menu.exec_(self.btn_doc_type.mapToGlobal(self.btn_doc_type.rect().bottomLeft()))
        if chosen is None:
            return
        self._doc_type_manual = None if chosen is act_auto else actions[chosen]
        self._update_doc_type_chip()

    def _try_generate_draft(self):
        """Enter 키 → 버튼 활성 상태일 때만 초안 생성."""
        if self.btn_draft.isEnabled():
            self.generate_draft()

    def _copy_title(self):
        """공문 제목을 클립보드에 복사."""
        title = self.title_input.text().strip()
        if not title:
            self.statusBar().showMessage('복사할 제목이 없습니다.')
            return
        QApplication.clipboard().setText(title)
        self._flash_copied(self.btn_copy_title, '제목 복사')

    def _later(self, ms, fn, owner=None):
        """잠시 뒤 fn — 창(또는 owner)에 딸린 타이머라 창이 먼저 닫히면 같이 사라진다
        (QTimer.singleShot + lambda는 닫힌 창을 건드려 Windows에서 앱이 죽을 수 있음)."""
        t = QTimer(owner or self)
        t.setSingleShot(True)
        t.timeout.connect(fn)
        t.timeout.connect(t.deleteLater)
        t.start(ms)
        return t

    def _flash_copied(self, btn, label):
        """복사 단추를 잠깐 「✓ 복사됨」으로."""
        icon = btn.icon()
        btn.setIcon(qta.icon('fa5s.check', color='#047857'))
        btn.setText('복사됨')
        btn.setProperty('copied', 'true')
        btn.style().unpolish(btn)
        btn.style().polish(btn)

        def back():
            try:
                btn.setText(label)
                btn.setIcon(icon)
                btn.setProperty('copied', 'false')
                btn.style().unpolish(btn)
                btn.style().polish(btn)
            except RuntimeError:
                pass
        self._later(1500, back, owner=btn)

    def _copy_ref(self):
        """관련 번호(받은 공문 번호)를 클립보드에 복사."""
        ref = self.ref_input.text().strip()
        if not ref:
            self.statusBar().showMessage('복사할 관련 번호가 없습니다.')
            return
        QApplication.clipboard().setText(ref)
        self._flash_copied(self.btn_copy_ref, '번호 복사')

    def _copy_body(self):
        """본문 텍스트를 클립보드에 복사."""
        content = self.editor.toPlainText().strip()
        if not content:
            self.statusBar().showMessage('복사할 내용이 없습니다.')
            return
        # 글자만 복사 — 서식(HTML)을 함께 담으면 에듀파인 기안기가 굴림 10으로 고정해 버린다
        import doc_format
        QApplication.clipboard().setText(content)
        self._flash_copied(self.btn_copy, '본문 복사')
        n = len(doc_format.check(content))
        if n:                                   # 복사는 그대로 하고, 남은 서식 고칠 점만 알려 줌
            self._set_hint(f'⚠ 서식 고칠 점 {n}개 남음 (Ctrl+E로 확인)', 'error')

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            if self._polish is not None:
                self._cancel_polish()          # 다듬기 중이면 본문은 건드리지 않고 멈추기만
            elif self.ai_thread and self.ai_thread.isRunning():
                self._cancel_ai()          # AI가 쓰는 중이면 먼저 멈추기만
            elif self.has_text() and self._task_id is None:
                self.showMinimized()       # 쓰던 공문은 지우지 않고 작업 표시줄로 내려 둠 (다시 열면 그대로)
                self._focus_memo_window()
            else:
                self.close()
        elif event.key() == Qt.Key_X and event.modifiers() == (Qt.ControlModifier | Qt.ShiftModifier):
            self._start_capture()
        else:
            super().keyPressEvent(event)

    def _show_help(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("사용 방법")
        dlg.setWindowFlags(dlg.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        dlg.setStyleSheet(_style())
        dlg.setFixedWidth(px(500))

        layout = QVBoxLayout(dlg)
        layout.setContentsMargins(24, 22, 24, 18)
        layout.setSpacing(12)
        head = QLabel('공문 작성 사용 방법')
        head.setObjectName('DialogTitle')
        layout.addWidget(head)

        items = [
            ('fa5s.magic', '자동 초안',
             '제목을 넣고 Enter나 [공문 작성]을 누르면 창이 아래로 펼쳐지며 공문 뼈대가 들어가고, '
             'AI가 연결되어 있으면 내용까지 채웁니다. 공문 종류(「일반 계획 ▾」)는 제목으로 정해지고, '
             '눌러서 직접 고를 수 있습니다. 펼친 뒤에는 [다시 초안]으로 다시 넣고, '
             '쓰던 본문은 Ctrl+Z로 되찾을 수 있습니다.'),
            ('fa5s.pen', '선택 부분 다듬기',
             '본문 글을 드래그한 뒤 우클릭 → 「선택 부분 다듬기」 (선택이 없으면 본문 전체). '
             '원문과 나란히 비교하고 고쳐서 [적용]하세요. 적용 후 Ctrl+Z나 상태 줄의 [되돌리기]로 원래 글에 돌아갑니다.'),
            ('fa5s.user-edit', '내 스타일로',
             '[저장 후 나가기]로 저장한 공문 중 제목이 비슷한 것을 AI가 예시로 보고 같은 말투로 씁니다. '
             '저장할수록 더 닮아 갑니다. 꼭 지킬 규칙은 머리줄의 AI 단추 → 「나만의 작성 규칙」에 적어 두세요.'),
            ('fa5s.comment-dots', 'AI에게 요청',
             '아래 칸에 "장소를 시청각실로 바꿔줘"처럼 적고 Enter. 줄바꿈은 Shift+Enter. '
             '결과가 마음에 안 들면 Ctrl+Z 한 번으로 이전 내용으로 돌아갑니다.'),
            ('fa5s.crop-alt', '공문 캡처',
             'Ctrl+Shift+X로 받은 공문을 잘라 오면 제목 · 공문번호를 읽어 제목 · 관련 번호 칸에 채웁니다 '
             '(아래 안내 줄에 진행 상황이 나와요). '
             '번호가 안 잡혔으면 그 부분만 한 번 더 캡처하세요 — 같은 공문에 합쳐서 다시 읽습니다. '
             '읽은 내용(핵심 내용 · 기한)은 화면에 따로 보이지 않고, 자동 초안 · AI 요청 때 참고로 함께 보냅니다. '
             '다른 공문을 쓰려면 [새 공문] (Ctrl+N).'),
            ('fa5s.keyboard', '단축키 · 디자인',
             'Ctrl+1 제목 복사 · Ctrl+2 관련 번호 복사 · Ctrl+3 본문 복사 · Ctrl+N 새 공문 · Ctrl+O 저장한 공문 · '
             'Ctrl+R 다시 초안 · Ctrl+E 서식 검사 · Ctrl+L 요청 칸으로 · Ctrl+S 저장 후 나가기. 번호 줄에서 Enter는 다음 번호, Tab · Shift+Tab은 단계 아래 · 위. '
             '오른쪽 위 ⋯ → 디자인에서 포스트잇 · 하늘하늘 중에 고를 수 있어요 (고른 것은 기억).'),
            ('fa5s.stop-circle', '취소·닫기', 'AI가 쓰는 중에 Esc를 누르면 멈추고 원래 내용으로 되돌립니다. '
             '그 밖에는 Esc로 창을 닫습니다.'),
            ('fa5s.shield-alt', '개인정보 보호',
             '보호 모드가 켜져 있으면 AI로 보내기 전에 주민번호·전화번호·이름 등을 가립니다.'),
        ]
        for ic, name, desc in items:
            row = QHBoxLayout()
            row.setSpacing(12)
            i = icon_label(qta.icon(ic, color=C.ACCENT), 16, top=3)     # 벡터로 그려 배율이 커도 또렷
            row.addWidget(i, 0, Qt.AlignTop)
            t = QLabel(f"<span style='color:{C.TEXT}; font-weight:700;'>{name}</span><br>"
                       f"<span style='color:{C.MUTED};'>{desc}</span>")
            t.setWordWrap(True)
            t.setStyleSheet('font-size: 10pt;')
            t.ensurePolished()                              # 글자 크기(10pt)를 먼저 적용해야 높이 계산이 맞음
            t.setFixedWidth(px(420))
            t.setMinimumHeight(t.heightForWidth(px(420)))      # 줄바꿈한 높이만큼 (잘림 방지)
            row.addWidget(t, 1)
            layout.addLayout(row)

        layout.addSpacing(4)
        btn_ok = QPushButton("확인")
        btn_ok.setObjectName('Primary')
        btn_ok.setMinimumSize(px(84), px(34))
        btn_ok.setDefault(True)
        btn_ok.clicked.connect(dlg.accept)
        btn_row = QHBoxLayout()
        btn_row.addStretch()
        btn_row.addWidget(btn_ok)
        layout.addLayout(btn_row)
        keep_light(dlg)
        dlg.exec_()

    def _cancel_ai(self):
        if self.ai_thread and self.ai_thread.isRunning():
            self.ai_thread.stop()
            self._ai_gen = getattr(self, '_ai_gen', 0) + 1      # 취소 뒤에 도착하는 글자는 무시
            self.ai_thread.wait(500)
            if self._restore_before_ai():
                self.statusBar().showMessage('AI 생성을 취소했습니다 — 뼈대만 넣었습니다. (Ctrl+Z: 이전 내용)')
            else:
                self.statusBar().showMessage('AI 생성을 취소하고 원래 내용으로 되돌렸습니다.')
            self._set_controls_enabled(True)

    def _apply_editor_line_height(self):
        """에디터 본문 줄간격 123% 적용."""
        if getattr(self, '_bulk_edit', False):
            return    # _replace_body가 같은 편집 안에서 직접 적용 (따로 하면 되돌리기가 여러 번으로 쪼개짐)
        from PyQt5.QtGui import QTextCursor, QTextBlockFormat
        cursor = self.editor.textCursor()
        cursor.select(QTextCursor.Document)
        fmt = QTextBlockFormat()
        fmt.setLineHeight(123, QTextBlockFormat.ProportionalHeight)
        cursor.mergeBlockFormat(fmt)

    def _on_ai_changed(self):
        try:
            self._apply_ai_mode()
        except RuntimeError:          # 이미 닫힌 창
            pass

    def _apply_ai_mode(self):
        """현재 AI 모드에 따라 AI 상태 표시와 AI 관련 버튼을 맞춘다."""
        self._update_ai_dot()
        mode = load_ai_mode()
        ai_available = mode != 'none'
        self._update_draft_button()
        self.btn_send.setEnabled(ai_available)
        self.ai_input.setEnabled(ai_available)
        if ai_available:
            model = load_external_model_name()
            self.btn_apikey.setText(f'{PROVIDER_LABELS[mode]} · {model}')
            self.btn_apikey.setIcon(qta.icon('fa5s.circle', color=C.OK))
            self.btn_apikey.setToolTip('AI 연결 바꾸기')
            self.ai_input.setPlaceholderText('AI에게 요청')
            return
        self.btn_apikey.setIcon(qta.icon('fa5s.circle', color=C.OFF))
        legacy = legacy_ai_name()
        if legacy:
            self.btn_apikey.setText('AI 다시 연결 필요')
            self.btn_apikey.setIcon(qta.icon('fa5s.exclamation-circle', color=C.WARN))
            self.ai_input.setPlaceholderText('AI 다시 연결 필요')   # 자세한 안내는 단추 툴팁 · 연결 창에서
        else:
            self.btn_apikey.setText('AI 꺼짐 · 연결하기')
            self.ai_input.setPlaceholderText('AI 꺼짐')   # 짧게: 「부탁」 글자가 있어도 잘리지 않게
        self.btn_apikey.setIconSize(scaled_size(9) if not legacy else scaled_size(12))

    # ── AI 설정 메뉴 ──
    def _show_ai_settings_menu(self):
        has_notes = bool(doc_style.load_style_notes())
        choice = ai_connect.show_menu(self, self.btn_apikey, _style(),
                                      extra=[('style', ('✓  ' if has_notes else '     ') + '나만의 작성 규칙…')])
        if choice is None:
            return
        if choice == 'style':
            self._edit_style_notes()
        elif choice == 'none':
            ai_connect.turn_off()
            self.statusBar().showMessage('AI를 껐습니다 — 자동 초안은 뼈대만 넣습니다.')
        else:
            ai_connect.connect(self, choice, self.statusBar().showMessage)

    def _edit_style_notes(self):
        """나만의 작성 규칙 — 자동 초안·AI 대화 때마다 AI에 함께 보낸다."""
        from PyQt5.QtWidgets import QPlainTextEdit
        dlg = QDialog(self)
        dlg.setWindowTitle('나만의 작성 규칙')
        dlg.setStyleSheet(_style())
        layout = QVBoxLayout(dlg)
        layout.setContentsMargins(24, 22, 24, 18)
        layout.setSpacing(10)
        head = QLabel('나만의 작성 규칙')
        head.setObjectName('DialogTitle')
        layout.addWidget(head)
        hint = QLabel('자동 초안과 AI 대화 때마다 AI에게 함께 알려 줍니다. 한 줄에 하나씩 적어 보세요.\n'
                      '저장한 공문도 비슷한 제목이면 예시로 함께 보내므로, 공문 자체의 말투는 저절로 따라갑니다.')
        hint.setWordWrap(True)
        layout.addWidget(hint)
        edit = QPlainTextEdit()
        edit.setPlaceholderText('예)\n'
                                "일시는 '2026. 5. 13.(수) 13:00 ~ 16:30' 형식으로\n"
                                "대상은 '전교생' 대신 '1~3학년 전체 학생'으로\n"
                                "'협조 바랍니다' 대신 '협조하여 주시기 바랍니다'로")
        edit.setPlainText(doc_style.load_style_notes())
        edit.setMinimumSize(px(460), px(180))
        layout.addWidget(edit, 1)
        count = QLabel()
        layout.addWidget(count)

        def update_count():
            n = len(edit.toPlainText().strip())
            count.setText(f'{n} / {doc_style.STYLE_NOTES_MAX}자' + ('  — 넘는 부분은 저장되지 않습니다' if n > doc_style.STYLE_NOTES_MAX else ''))
        edit.textChanged.connect(update_count)
        update_count()

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        btn_cancel = QPushButton('취소')
        btn_cancel.clicked.connect(dlg.reject)
        btn_ok = QPushButton('저장')
        btn_ok.setObjectName('Primary')
        btn_ok.setDefault(True)
        btn_ok.clicked.connect(dlg.accept)
        btn_row.addWidget(btn_cancel)
        btn_row.addWidget(btn_ok)
        layout.addLayout(btn_row)
        keep_light(dlg)
        if dlg.exec_() == QDialog.Accepted:
            doc_style.save_style_notes(edit.toPlainText())
            self.statusBar().showMessage('작성 규칙을 저장했습니다.' if doc_style.load_style_notes()
                                         else '작성 규칙을 비웠습니다.')

    def _busy(self, msg):
        self.statusBar().showMessage(msg)
        QApplication.setOverrideCursor(Qt.WaitCursor)
        QApplication.processEvents()

    def _idle(self):
        QApplication.restoreOverrideCursor()

    def _setup_keyed_ai(self, mode: str):
        ai_connect.connect(self, mode, self.statusBar().showMessage)

    def _setup_claude_code_ai(self):
        ai_connect.connect(self, 'claude_code', self.statusBar().showMessage)

    def _setup_claude_ai(self):
        self._setup_keyed_ai('claude')

    def _setup_openai_ai(self):
        self._setup_keyed_ai('openai')

    def _setup_opencode_ai(self):
        ai_connect.connect(self, 'opencode', self.statusBar().showMessage)

    # ── 저장 ──
    def save_document(self):
        title = self.title_input.text().strip()
        content = self.editor.toPlainText().strip()

        if not title:
            QMessageBox.warning(self, '저장 실패', '제목을 입력하세요.')
            return
        if not content:
            QMessageBox.warning(self, '저장 실패', '본문 내용이 없습니다.')
            return

        doc_number = self.ref_input.text().strip()

        existing = get_official_documents()
        if self._task_id is not None and any(d['id'] == self._task_saved_id for d in existing):
            from db import update_official_document   # 같은 업무의 공문은 새로 쌓지 않고 고쳐 저장
            update_official_document(self._task_saved_id, title, doc_number, content)
            self.statusBar().showMessage('저장한 공문을 고쳤어요.')
            return True
        for doc in existing:
            if (doc.get('title', '') == title and
                    doc.get('doc_number', '') == doc_number and
                    doc.get('content', '') == content):
                self.statusBar().showMessage('같은 내용이 저장되어 있습니다.')
                self._later(1000, lambda: self.statusBar().showMessage(''))
                return

        # 저장한 공문은 다음 자동 초안 때 '내 공문' 예시로 쓰인다 (doc_style)
        saved = save_official_document(title, doc_number, content, self._current_doc_type())
        if self._task_id is not None:
            self._task_saved_id = saved
            self._flush_task_doc()
        self._update_progress()
        self.statusBar().showMessage('저장되었습니다.')
        self._later(1000, lambda: self.statusBar().showMessage(''))

        return True

    def has_text(self) -> bool:
        """제목 · 관련 번호 · 본문 중 하나라도 적었는지."""
        try:
            return bool(self.editor.toPlainText().strip() or self.title_input.text().strip()
                        or self.ref_input.text().strip())
        except RuntimeError:
            return False

    def _focus_memo_window(self):
        """내려 둔 뒤 업무창으로 돌아가기 (다른 프로그램으로 넘어가지 않게)."""
        try:
            for w in QApplication.topLevelWidgets():
                if type(w).__name__ == 'MemoWindow' and w.isVisible() and not w.isMinimized():
                    w.raise_()
                    w.activateWindow()
                    return
        except Exception:
            pass

    def _confirm_discard(self) -> bool:
        """Esc로 닫을 때: 본문에 쓴 내용이 있으면 한 번 묻는다 (Esc를 한 번 더 누르면 취소)."""
        if not self.editor.toPlainText().strip():
            return True
        box = QMessageBox(QMessageBox.Question, '공문 작성 닫기',
                          '작성 중인 본문이 있습니다. 저장하지 않고 닫을까요?', parent=self)
        b_close = box.addButton('닫기', QMessageBox.AcceptRole)
        box.addButton('계속 쓰기', QMessageBox.RejectRole)
        box.setDefaultButton(b_close)
        box.exec_()
        return box.clickedButton() is b_close

    def save_and_close(self):
        self.save_document()
        self.close()

    # ── 창 위치/크기 저장·복원 ────────────────────────────────────
    _STATE_FILE = __import__('os').path.join(
        __import__('os').environ.get('APPDATA', '.'), 'SSNnote', 'doc_editor_state.json'
    )

    # 창 위치·크기·최대화·「받은 공문」 칸 폭. 바꿀 때마다 잠깐 뒤 저장 (창을 닫지 않고 앱·PC를 꺼도 남게)
    _saved_panel_w = 0

    def _restore_window_state(self):
        """창 위치 · 가로폭(접힘 · 펼침 같음) · 펼친 높이를 되살린다."""
        import json
        try:
            with open(self._STATE_FILE, 'r', encoding='utf-8') as f:
                s = json.load(f)
            x, y, w, h = fit_to_screen(s['x'], s['y'], s['width'], s.get('height') or 600, min_w=420, min_h=300)
            self._saved_pos, self._saved_w = (x, y), w
            self._saved_h = int(s.get('fold_h') or 0)
            self._saved_panel_w = int(s.get('panel_w') or 0)
        except Exception:
            self._saved_pos, self._saved_w, self._saved_h = (None, None), 0, 0
        self._restore_maximized = False
        self._edit_geom = None

    def _save_window_state(self):
        import json, os
        if not getattr(self, '_state_ready', False):
            return
        try:
            os.makedirs(os.path.dirname(self._STATE_FILE), exist_ok=True)
            g = self.normalGeometry() if self.isMaximized() else self.geometry()
            self._saved_pos, self._saved_w = (g.x(), g.y()), g.width()
            anim = getattr(self, '_fold_anim', None)
            if self._mode == 'edit' and (anim is None or anim.state() == 0):   # 펼치는 중이 아닐 때만
                self._saved_h = g.height()
            data = {'x': g.x(), 'y': g.y(), 'width': g.width(), 'height': g.height(),
                    'fold_h': getattr(self, '_saved_h', 0), 'panel_w': self._saved_panel_w}
            tmp = self._STATE_FILE + '.tmp'
            with open(tmp, 'w', encoding='utf-8') as f:
                json.dump(data, f)
            os.replace(tmp, self._STATE_FILE)
        except Exception:
            pass

    def _schedule_state_save(self, *_):
        t = getattr(self, '_state_timer', None)
        if t is None:
            t = self._state_timer = QTimer(self)
            t.setSingleShot(True)
            t.setInterval(800)
            t.timeout.connect(self._save_window_state)
        t.start()

    def reset_layout(self):
        """「화면 배치 기본값으로」: 창 위치 · 가로폭 · 펼친 높이를 처음 상태로 (쓰던 글은 그대로)."""
        self._saved_pos, self._saved_w, self._saved_h, self._saved_panel_w = (None, None), 0, 0, 0
        try:
            os.remove(self._STATE_FILE)
        except OSError:
            pass
        if self._mode == 'edit':
            self.showNormal()
            screen = QApplication.desktop().availableGeometry(self)
            h = int(screen.height() * 0.7)
            self.setGeometry(screen.x() + (screen.width() - self.START_W) // 2, screen.y() + int(screen.height() * 0.12),
                             self.START_W, h)

    # ── Windows 제목표시줄 숨기기 (위 _setup_native_frame · _caption_native_event) ──
    # 머리줄 빈 곳은 Windows에 「제목표시줄」이라고 알려(HTCAPTION) 끌기 · 더블클릭 최대화 ·
    # 화면 가장자리에 붙이기 · 우클릭 창 메뉴가 그대로 된다.
    def nativeEvent(self, event_type, message):
        if _CAPTION_HIDDEN and event_type == b'windows_generic_MSG':
            try:
                r = _caption_native_event(self, message)
            except Exception:
                r = None
            if r is not None:
                return True, r
        return super().nativeEvent(event_type, message)

    def _is_caption_point(self, pos) -> bool:
        """pos(창 기준)가 머리줄의 빈 곳(단추 · 입력 칸이 아닌 곳)인지."""
        hdr = getattr(self, '_header', None)
        if hdr is None or not hdr.isVisible():
            return False
        hp = hdr.mapFrom(self, pos)
        if not hdr.rect().contains(hp):
            return False
        w = self.childAt(pos)
        while w is not None and w is not hdr:
            if isinstance(w, (QPushButton, QLineEdit, QComboBox)) or w.focusPolicy() != Qt.NoFocus:
                return False
            w = w.parentWidget()
        return True

    def showEvent(self, event):
        super().showEvent(event)
        if _CAPTION_HIDDEN and not getattr(self, '_frame_ready', False):
            self._frame_ready = True
            _setup_native_frame(self)                  # 테두리 · 그림자는 Windows 그대로, 제목표시줄만 숨김
        if not getattr(self, '_state_ready', False):
            if getattr(self, '_restore_maximized', False):
                self.showMaximized()
            self._later(0, lambda: setattr(self, '_state_ready', True))

    def moveEvent(self, event):
        super().moveEvent(event)
        self._schedule_state_save()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._schedule_state_save()
        if hasattr(self, 'start_page'):
            self._fit_bar_keys()

    def closeEvent(self, event):
        for name in ('_state_timer', '_format_timer', '_task_timer'):
            t = getattr(self, name, None)
            if t is not None:
                t.stop()
        if self._task_id is not None:
            if self.ai_thread and self.ai_thread.isRunning():
                self._cancel_ai()
            self._flush_task_doc(force=True)
        self._save_window_state()
        self.panel.shutdown()
        if DocumentEditorWindow._instance is self:
            DocumentEditorWindow._instance = None
        super().closeEvent(event)

    # ── 캡처 ──────────────────────────────────────────────────────
    def _start_capture(self, extra_hide=()):
        """공문 캡처 (Ctrl+Shift+X·[공문 캡처]). AI가 연결되어 있으면 왼쪽 「받은 공문」 칸에서 분석하고,
        AI가 꺼져 있으면 글자만 읽어 제목·관련 번호 칸에 넣는다. extra_hide: 캡처하는 동안 숨길 다른 창.
        캡처 화면은 드래그해서 놓으면 그린 네모 그대로 바로 캡처 (capture.open_overlay)."""
        self._capturing = True
        self._capture_hidden = [w for w in extra_hide if w.isVisible()]
        for w in self._capture_hidden:
            w.hide()
        self.hide()
        QApplication.processEvents()
        self._later(250, self._show_capture_overlay)

    def _show_capture_overlay(self):
        from capture import open_overlay
        self._overlay = open_overlay('doc')
        self._overlay.region_captured.connect(self._on_capture_complete)
        self._overlay.cancelled.connect(self._restore_after_capture)
        self._overlay.show()
        self._overlay.activateWindow()
        self._overlay.setFocus()

    def _disconnect_overlay(self):
        ov = getattr(self, '_overlay', None)
        if ov is not None:
            try:
                ov.region_captured.disconnect()
            except TypeError:
                pass

    def _restore_after_capture(self):
        self._capturing = False
        for w in getattr(self, '_capture_hidden', []):
            w.show()
        self._capture_hidden = []
        self.show()
        self.raise_()
        self.activateWindow()

    def _move_ref_to_title(self):
        text = self.ref_input.text().strip()
        if text:
            self.title_input.setText(text)
            self.ref_input.clear()

    def _capture_target(self):
        """
        캡처 결과를 어느 칸에 넣을지 결정.
        반환값: 'title' | 'ref' | 'auto'
        - 둘 다 비어있으면 'auto' (AI/OCR 패턴으로 자동 판별)
        - 제목만 차있으면 'ref'
        - 관련번호만 차있으면 'title'
        - 둘 다 차있으면 'auto' (덮어쓰지 않도록 자동 판별)
        """
        has_title = bool(self.title_input.text().strip())
        has_ref   = bool(self.ref_input.text().strip())
        if has_title and not has_ref:
            return 'ref'
        if has_ref and not has_title:
            return 'title'
        return 'auto'

    def _on_capture_complete(self, pixmap):
        self._disconnect_overlay()
        self._restore_after_capture()
        if load_ai_mode() == 'none':
            self._ocr_fallback(pixmap, self._capture_target())
            return
        self._ai_filled = False
        self._ai_failed = False
        self._ai_done = False
        self._cap_got = {'title': False, 'ref': False}     # 이번 캡처로 찾은 칸 (끝나면 안내 줄에 알려 줌)
        self.panel.add_capture(pixmap)
        self._set_hint('⏳ 받은 공문을 읽는 중…', 'busy')
        self._quick_ocr(pixmap)                    # AI를 기다리지 않고 PC 글자 인식으로 먼저 칸을 채움
        n = self.panel.capture_count()
        self.statusBar().showMessage(
            f'캡처 {n}장을 합쳐서 AI가 다시 읽는 중… (다른 공문은 왼쪽 [새 공문])' if n > 1
            else '받은 공문을 AI가 읽는 중… (번호가 안 잡혔으면 그 부분만 한 번 더 캡처하세요)')

    # ── 받은 공문 칸 ─────────────────────────────────────────────
    _instance = None          # 지금 열려 있는 공문 작성 창 (메모 창·단축키가 같은 창을 쓰도록)
    _panel_extra = 0          # 칸을 펼치면서 넓힌 창 폭

    def _show_panel(self, show: bool):
        """(예전 「받은 공문」 칸) 이제 화면에 보이지 않는다 — 분석 내용은 초안 · AI 요청 참고로만."""
        self.panel.hide()

    def _update_recv_toggle(self):
        pass

    # ── 캡처 직후 바로 채우기 (PC 글자 인식) ──
    def _quick_ocr(self, pixmap):
        try:
            import winrt  # noqa: F401  (Windows 10 이상 글자 인식)
        except ImportError:
            return
        from capture import run_ocr
        self._quick_worker = run_ocr(pixmap, self._quick_fill_from_ocr, lambda _m: None)

    def _quick_fill_from_ocr(self, text):
        """PC 글자 인식 결과에서 공문번호 · 제목으로 보이는 줄을 찾아 먼저 넣는다.
        AI가 먼저 끝났으면 AI가 못 찾은 칸만 넣고, AI 결과가 나중에 오면 이 값을 더 정확한 값으로 바꾼다."""
        title, number = _quick_fields(text)
        if getattr(self, '_ai_filled', False):       # AI가 먼저 끝났으면 AI가 못 찾은 칸만 채움
            got = getattr(self, '_cap_got', None) or {'title': True, 'ref': True}
            title = '' if got.get('title') else title
            number = '' if got.get('ref') else number
        if not (title or number):
            return
        self._fill_from_capture(title, number)       # 안내 줄은 「읽는 중…」 그대로 — 다 읽은 뒤 채운 칸만 알려 줌

    def _on_analyzed(self, title, doc_number):
        self._ai_filled = True
        self._fill_from_capture(title, doc_number)

    def _fill_from_capture(self, title: str, doc_number: str):
        """캡처 분석 결과를 오른쪽 제목·관련 번호 칸에도 넣는다. 찾은 값만 넣고, 칸이 비어 있거나
        지난번에 캡처로 넣은 값 그대로일 때만 바꾼다 (사용자가 고친 제목·번호는 유지)."""
        got = getattr(self, '_cap_got', None)
        for value, box, key in ((title, self.title_input, '_auto_title'), (doc_number, self.ref_input, '_auto_ref')):
            if value and got is not None:
                got['title' if key == '_auto_title' else 'ref'] = True
            cur = box.text().strip()
            if value and (not cur or cur == getattr(self, key, None)):
                box.setText(value)
                box.setCursorPosition(0)          # 긴 번호도 앞부분부터 보이게
                setattr(self, key, value)
        # AI가 먼저 끝난 뒤(성공이든 실패든) PC 글자 인식이 늦게 채웠으면 안내 줄도 채운 칸에 맞게 바꿈
        if getattr(self, '_ai_failed', False):
            self._hint_after_ai_fail()
        elif getattr(self, '_ai_done', False) and got is not None:
            self._set_hint(*_capture_result_hint(got))

    def _received_context(self) -> str:
        """AI 대화·자동 초안에 함께 보낼 받은 공문 정리 (받은 공문 칸에 내용이 있을 때)."""
        return self.panel.context() if self.panel.use_as_context() else ''

    def _ocr_fallback(self, pixmap, target='auto'):
        """Windows OCR로 캡처한 글자를 읽어 제목·관련 번호 칸에 넣는다. winrt 없으면 안내."""
        try:
            import winrt  # noqa: F401
        except ImportError:
            self.statusBar().showMessage('OCR을 쓸 수 없습니다 (Windows OCR 없음).')
            QMessageBox.warning(
                self, 'OCR 불가',
                'Windows OCR(winrt) 모듈이 없습니다.\n\n'
                'Windows 10 이상에서 쓸 수 있습니다. 제목·관련 번호를 직접 입력해 주세요.'
            )
            return

        from capture import run_ocr, _normalize_doc_number
        self.statusBar().showMessage('OCR 인식 중...')

        def _after_ocr(text):
            text = text.strip()
            if target == 'title':
                self.title_input.setText(text)
                self.statusBar().showMessage('캡처 완료 → 제목')
            elif target == 'ref':
                self.ref_input.setText(text)
                self.statusBar().showMessage('캡처 완료 → 관련번호')
            else:  # auto
                normalized = _normalize_doc_number(text)
                if normalized != text:
                    self.ref_input.setText(normalized)
                    self.statusBar().showMessage('캡처 완료 (공문번호 인식)')
                else:
                    self.title_input.setText(text)
                    self.statusBar().showMessage('캡처 완료 (제목 인식)')

        def _on_error(msg):
            self.statusBar().showMessage(f'OCR 오류: {msg}')
            if '인식하지 못' in msg:                  # 글자를 하나도 못 읽음 — 대개 글자가 너무 작을 때
                self._set_hint(*_capture_result_hint({}))

        self._ocr_worker = run_ocr(pixmap, _after_ocr, _on_error)


class _ModelSelectDialog(QDialog):
    """AI 모델 목록에서 클릭으로 선택하는 다이얼로그 (검색 가능)."""

    def __init__(self, title: str, models: list, current: str, parent=None, subtitle: str = ''):
        from PyQt5.QtWidgets import QListWidget
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setStyleSheet(_style())
        self.setMinimumWidth(px(420))
        self.setMinimumHeight(px(440))
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)

        layout = QVBoxLayout(self)
        layout.setSpacing(8)
        layout.setContentsMargins(20, 18, 20, 16)

        head = QLabel(title)
        head.setObjectName('DialogTitle')
        layout.addWidget(head)
        sub = QLabel(subtitle or '사용할 모델을 고르세요.')
        sub.setWordWrap(True)
        layout.addWidget(sub)

        self._search = QLineEdit()
        self._search.setPlaceholderText('모델 검색')
        self._search.addAction(qta.icon('fa5s.search', color=C.FAINT), QLineEdit.LeadingPosition)
        self._search.setMinimumHeight(px(34))
        self._search.textChanged.connect(self._filter)
        layout.addWidget(self._search)

        self._list = QListWidget()
        self._list.itemDoubleClicked.connect(self.accept)
        self._models = models
        self._populate(models, current)
        layout.addWidget(self._list, stretch=1)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        btn_cancel = QPushButton('취소')
        btn_cancel.setMinimumHeight(px(34))
        btn_cancel.clicked.connect(self.reject)
        btn_ok = QPushButton('선택')
        btn_ok.setObjectName('Primary')
        btn_ok.setMinimumHeight(px(34))
        btn_ok.setDefault(True)
        btn_ok.clicked.connect(self.accept)
        btn_row.addWidget(btn_cancel)
        btn_row.addWidget(btn_ok)
        layout.addLayout(btn_row)
        keep_light(self)

    def _populate(self, models, select=''):
        from PyQt5.QtWidgets import QListWidgetItem
        self._list.clear()
        for name in models:
            item = QListWidgetItem(name)
            item.setTextAlignment(Qt.AlignVCenter | Qt.AlignLeft)
            self._list.addItem(item)
            if name == select:
                self._list.setCurrentItem(item)
        if not self._list.currentItem() and self._list.count():
            self._list.setCurrentRow(0)

    def _filter(self, text):
        filtered = [m for m in self._models if text.lower() in m.lower()]
        current = self._list.currentItem()
        self._populate(filtered, current.text() if current else '')

    def selected_model(self) -> str:
        item = self._list.currentItem()
        return item.text() if item else ''



if __name__ == "__main__":
    QApplication.setAttribute(Qt.AA_DisableWindowContextHelpButton, True)   # 제목줄 ? 단추 없앰
    app = QApplication(sys.argv)
    window = DocumentEditorWindow()
    window.show()
    sys.exit(app.exec_())
