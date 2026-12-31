# -*- coding: utf-8 -*-
"""budget.py — 예산 관리 창.

화면: 위 요약 한 줄(예산현액·집행액·잔액·집행률) / 왼쪽 세부항목 목록 / 오른쪽 세부항목별 표.
  · 집행액 칸은 눌러서 바로 고치고, 완료·수정·삭제는 행에 마우스를 올리면 나온다.
  · 완료한 항목은 흐리게 아래에 늘 보인다. 집행률 색: 높을수록 진한 파랑 → 100% 넘으면 빨강.
가져오기: 엑셀 파일(끌어다 놓기) · 엑셀에서 복사한 표 · 예산 화면 캡처([가져오기] → 붙여넣기, Ctrl+V)
  → 세부항목별로 보여 주고(_ImportPreviewDialog) 고친 뒤 가져온다. 캡처 읽기는 budget_image.py.
데이터는 ssnnote.db의 budget_categories, budget_items 테이블에 저장.
"""

import os
import sys
import json
import re

import qtawesome as qta
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QPushButton,
    QLabel, QLineEdit, QScrollArea, QFrame, QTableWidget, QTableWidgetItem,
    QHeaderView, QDialog, QMessageBox, QComboBox, QAbstractItemView,
    QProgressBar, QFileDialog, QButtonGroup, QTextEdit, QPlainTextEdit,
    QMenu, QRadioButton, QProgressDialog, QLayout, QCompleter, QTextBrowser,
    QInputDialog, QCheckBox, QSizePolicy, QGridLayout
)
from PyQt5.QtCore import Qt, QEvent, QObject, QSize, QBuffer, QIODevice, QPoint, QRect, pyqtSignal
from PyQt5.QtGui import QColor, QFont, QFontDatabase, QKeySequence, QImage, QPixmap, QIcon

from db import (get_budget_categories, add_budget_category, rename_budget_category,
                delete_budget_category, get_budget_items, add_budget_item,
                update_budget_item, delete_budget_item, set_budget_item_spent,
                toggle_budget_item_completed, clear_budget_data,
                set_budget_category_excluded, set_budget_category_group, get_budget_groups,
                add_budget_group, rename_budget_group, delete_budget_group, set_budget_group_collapsed,
                get_budget_expenses, add_budget_expense, save_budget_item_edit, delete_budget_expense,
                update_budget_expense, record_unassigned_expense)
from ui.theme import keep_light  # 예산·공문 창은 라이트 전용
from ui.common import px, load_jua


# ── 예산 창 글꼴 ──────────────────────────────────────────────────
# 예산 창은 작은 글자가 많아서 Windows에서 글자를 픽셀에 맞춰 또렷하게 그려 주는(힌팅된) 맑은 고딕을 쓴다.
# 번들 Pretendard는 힌팅 정보가 없어 12px 안팎에서 흐려 보였다. 맑은 고딕이 없는 PC에서만 Pretendard로 보인다.
# (되돌리려면 이 목록의 순서를 'Pretendard', 'Malgun Gothic'으로 바꾸면 됨)
_UI_FONTS = ('Pretendard', 'Malgun Gothic', 'Apple SD Gothic Neo')   # 다른 창과 같은 Pretendard (글자는 10.5pt로 조금 키움)
_UI_FONT_QSS = ', '.join(f"'{f}'" for f in _UI_FONTS)


# ── 번들 Pretendard 등록 (맑은 고딕이 없는 PC의 대체 글꼴) ───────────────
# Pretendard가 설치되지 않은 PC에서도 예산 창이 Pretendard로 보이도록
# assets의 정적 폰트(여러 굵기)를 앱 폰트로 등록한다. QSS의
# font-family: 'Pretendard' 가 이 등록된 패밀리를 사용한다.
_pretendard_loaded = False


def _base_path():
    if getattr(sys, 'frozen', False):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))


def _load_pretendard():
    """assets/font 안의 Pretendard 정적 폰트(.ttf/.otf)를 모두 등록한다. 1회만."""
    global _pretendard_loaded
    if _pretendard_loaded:
        return
    _pretendard_loaded = True
    for dirpath, _dirs, files in os.walk(os.path.join(_base_path(), 'assets', 'font')):
        for fn in sorted(files):
            low = fn.lower()
            if low.startswith('pretendard') and low.endswith(('.ttf', '.otf')):
                QFontDatabase.addApplicationFont(os.path.join(dirpath, fn))
    load_jua()                     # 이름 · 단추의 둥근 글꼴


# ── 색 (공문 작성 창과 같은 결: 회색 바탕 + 포인트 색 하나) ─────────────
class C:
    # 크림 디자인 (달력 · 업무창과 같은 결): 크림 바탕 · 흰 카드 · 베이지 선 · 먹색 주 단추
    BG          = '#FFFDF8'
    SURFACE     = '#FFFFFF'
    BORDER      = '#F0E5D0'
    BORDER_HI   = '#E2C98F'
    LINE        = '#F6EFE2'    # 표 줄 구분
    TEXT        = '#2B2A27'
    BODY        = '#37352F'
    MUTED       = '#625B4C'    # 보조 글 (흰 바탕 대비 6.7:1)
    FAINT       = '#7A715F'    # 흐린 글·완료 항목 (4.8:1)
    HOVER       = '#FFF7E6'
    ACCENT      = '#7A4A00'    # 켜진 토글 · 지출 추가 글자 (금갈색)
    ACCENT_HI   = '#5A3E00'
    ACCENT_SOFT = '#FFF1D6'
    ACCENT_LINE = '#EAD7AE'
    FOCUS       = '#C8A45C'    # 입력 칸을 눌렀을 때 테두리
    PRIMARY, PRIMARY_HI, PRIMARY_OFF = '#2F3437', '#1F2224', '#C9C3B6'   # 주 단추 (업무창 · 공문과 같은 먹색)
    AI          = '#6D28D9'    # AI 표시 (앱 전체 같은 보라)
    NEG         = '#B91C1C'
    WARN_BG     = '#FFF7E0'
    # 집행 상태 색 (의미 하나에 색 하나): 진행 파랑 · 90% 이상 주황 · 초과 빨강 · 완료 회색
    OK_BAR, OK_TEXT, OK_SOFT       = '#4A86E8', '#2F6FDB', '#EEF4FD'
    WARN_BAR, WARN_TEXT, WARN_SOFT = '#F59E0B', '#B45309', '#FFF4E5'
    OVER_BAR, OVER_TEXT, OVER_SOFT = '#E5484D', '#B91C1C', '#FDECEC'
    DONE_BAR                       = '#DDD5C4'
    SPEND_BG, SPEND_LINE = '#FFF1D6', '#EAD7AE'   # [지출 추가] 단추
    HEAD_BG, HEAD_TEXT = '#FFFCF5', '#7A715F'     # 표 머리줄
    SOFT, SOFT_HI, SOFT_TEXT = '#F8F0E0', '#F1E5CC', '#4A4336'   # 테두리 없는 옅은 단추
    FIELD       = '#F8F2E6'    # 찾기 · AI에게 묻기 칸 바탕
    TRACK       = '#F3EAD9'    # 원 · 막대의 빈 부분
    # 모서리 둥글기 (px)
    R_CARD, R_BTN, R_ROW, R_ICON, R_PILL, R_TAG, R_BAR = 12, 9, 8, 6, 11, 4, 3
    # 사무형 디자인에서만 켜는 모양
    OFFICE = False             # 왼쪽 목록 진한 바탕 · 표 격자선 · 90% 이상 줄 바탕 · 요약 칸 세로선
    NAV_BG, NAV_TEXT, NAV_MUTED = '#1F2925', '#D9E0DB', '#9FB0A7'
    NAV_ON_BG, NAV_HOVER, NAV_MARK, NAV_TRACK = '#2E3F37', '#2A3832', '#6FCF97', '#3B4B44'
    NAV_OK, NAV_WARN, NAV_OVER, NAV_DONE = '#6FCF97', '#F2C46D', '#FF9C8F', '#5C6B64'
    GRID        = '#E1E3DE'    # 사무형 표 격자선
    NAV_GUIDE   = '#EADFC8'    # 그룹 안 세부항목 왼쪽 안내선
    NAV_ALL_BG_D, NAV_GUIDE_D = '#2A3832', '#3B4B44'  # 사무형(진한 바탕)용


# ── 디자인 (⋯ → 디자인): 기본 · 사무형. 틀(칸 · 단추 · 기능)은 같고 색과 모양만 다르다 ──────────
DESIGNS = {'base': '기본', 'office': '사무형'}
DESIGN_KEY = 'budget_design'
_BASE_COLORS = {k: v for k, v in vars(C).items() if k.isupper()}
_OFFICE_COLORS = {
    'BG': '#EDEDEA', 'SURFACE': '#FFFFFF', 'BORDER': '#D5D8D2', 'BORDER_HI': '#C4C7C1', 'LINE': '#E1E3DE',
    'TEXT': '#1B2420', 'BODY': '#22302A', 'MUTED': '#55605A', 'FAINT': '#6B746F', 'HOVER': '#F3F4F1',
    'ACCENT': '#1E6B47', 'ACCENT_HI': '#17573A', 'ACCENT_SOFT': '#E8F2EC', 'ACCENT_LINE': '#B9CDBF',
    'WARN_BG': '#FFF7E6',
    'OK_BAR': '#2E8B5A', 'OK_TEXT': '#1E6B47', 'OK_SOFT': '#E8F2EC',
    'WARN_BAR': '#E0A040', 'WARN_TEXT': '#8A4B00', 'WARN_SOFT': '#FFF7E6',
    'DONE_BAR': '#C4C7C1',
    'SPEND_BG': '#FFFFFF', 'SPEND_LINE': '#B9CDBF', 'HEAD_BG': '#F3F4F1', 'HEAD_TEXT': '#3C4742',
    'SOFT': '#E3E6E0', 'SOFT_HI': '#D9DDD6', 'SOFT_TEXT': '#22302A', 'FIELD': '#E6E8E3', 'TRACK': '#DDE1DA',
    'R_CARD': 3, 'R_BTN': 3, 'R_ROW': 3, 'R_ICON': 3, 'R_PILL': 3, 'R_TAG': 2, 'R_BAR': 0,
    'OFFICE': True,
}


def current_design():
    try:
        from db import get_setting
        d = get_setting(DESIGN_KEY, 'base')
    except Exception:
        d = 'base'
    return d if d in DESIGNS else 'base'


# ── 글자 크기 (⋯ → 글자 크기): 기본 · 크게 · 더 크게 · 더더 크게 · 아주 크게 ─────────────────────
TEXT_SIZES = {'base': ('기본', 1.0), 'large': ('크게', 1.15), 'xlarge': ('더 크게', 1.3),
              'xxlarge': ('더더 크게', 1.45), 'huge': ('아주 크게', 1.6)}
TEXT_SIZE_KEY = 'budget_text_size'
_TEXT_SCALE = 1.0


def current_text_size():
    try:
        from db import get_setting
        t = get_setting(TEXT_SIZE_KEY, 'base')
    except Exception:
        t = 'base'
    return t if t in TEXT_SIZES else 'base'


def apply_text_size(name):
    """글자 크기 배율을 정하고 QSS · 칸 크기 계산을 다시 한다."""
    global _TEXT_SCALE, STYLE, _SIZES
    name = name if name in TEXT_SIZES else 'base'
    _TEXT_SCALE = TEXT_SIZES[name][1]
    STYLE = _build_style()
    _SIZES = None
    return name


def _pt(n):
    """글자 크기(pt)에 배율을 곱한다 (0.5pt 단위)."""
    return round(n * _TEXT_SCALE * 2) / 2


def _tx(n):
    """QSS 문자열 안에서만: 글자 크기 배율만 곱한 px (화면 배율은 _scale_qss가 곱한다)."""
    return int(round(n * _TEXT_SCALE))


def _sz(n):
    """글자를 따라 커져야 하는 크기(px): 화면 배율 × 글자 크기. 위젯 크기 · 아이콘에 쓴다."""
    return px(n * _TEXT_SCALE)


_isz = _sz


def _scale_qss(css):
    """QSS의 모든 px를 화면 배율만큼 늘린다 (여백 · 모서리 · 두께가 글자와 같은 비율로).
    1px 선은 가늘게 두고, 그림 주소 url(...) 안의 글자는 건드리지 않는다."""
    from ui.common import ui_scale
    k = ui_scale()

    def grow(m):
        if m.group(1) is None:
            return m.group(0)
        n = float(m.group(1))
        return f'{int(n * k) if n <= 1 else int(round(n * k))}px'
    return re.sub(r'url\([^)]*\)|(?<![\w#.])(\d+(?:\.\d+)?)px', grow, css)


def _set_min(w, width, height=0):
    """창의 최소 크기: 화면 배율만큼 늘리되, 작은 화면에서는 화면의 90%를 넘지 않게."""
    screen = QApplication.primaryScreen()
    ag = screen.availableGeometry() if screen else None
    width, height = px(width), px(height)
    if ag is not None:
        width, height = min(width, int(ag.width() * 0.9)), min(height, int(ag.height() * 0.9))
    w.setMinimumSize(width, height)


def apply_design(name):
    """색표를 바꾸고 전체 QSS를 다시 만든다. 이미 열린 창은 BudgetWindow.set_design으로 다시 그린다."""
    global STYLE
    name = name if name in DESIGNS else 'base'
    for k, v in _BASE_COLORS.items():
        setattr(C, k, v)
    if name == 'office':
        for k, v in _OFFICE_COLORS.items():
            setattr(C, k, v)
    STYLE = _build_style()
    globals()['_SIZES'] = None
    return name


def _big_r():
    """카드(세부항목 · 확인이 필요해요)의 큰 모서리. 사무형은 네모."""
    return C.R_CARD if C.OFFICE else 18


# ── 전체 QSS ─────────────────────────────────────────────────────
def _build_style():
    return _scale_qss(_BASE_QSS() + (_OFFICE_QSS() if C.OFFICE else _GAME_QSS()))


def _BASE_QSS():
    return f"""
    QMainWindow, QDialog {{ background: {C.BG}; }}
    QWidget {{ font-family: {_UI_FONT_QSS}; font-size: {_pt(10.5)}pt; color: {C.TEXT}; }}
    QLabel {{ background: transparent; }}
    QScrollArea {{ border: none; background: transparent; }}
    QScrollArea > QWidget > QWidget {{ background: transparent; }}
    QFrame#Card {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R_CARD}px; }}
    QFrame#Card[nav="true"] {{ background: transparent; border: none; }}
    QFrame#Card[soft="true"] {{ background: {C.FIELD}; border: none; }}
    QFrame#CatCard {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {_big_r()}px; }}
    QFrame#CatCard:hover {{ background: {C.HOVER}; border-color: {C.BORDER_HI}; }}
    QFrame#Todo {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {_big_r()}px; }}
    QFrame#TodoRow {{ background: transparent; border: none; border-radius: {C.R_ROW}px; }}
    QFrame#TodoRow:hover {{ background: {C.HOVER}; }}
    QLabel#CardName {{ font-size: {_pt(12)}pt; font-weight: 700; }}
    QLabel#CardMoney {{ font-size: {_pt(18)}pt; font-weight: 700; }}
    QLabel#HeadMoney {{ font-size: {_pt(20)}pt; font-weight: 700; }}
    QLabel#Small {{ color: {C.FAINT}; font-size: {_pt(10)}pt; }}
    QWidget#Header {{ background: transparent; }}
    QPushButton#Round, QPushButton#Toggle {{ background: {C.SOFT}; color: {C.SOFT_TEXT}; border: none;
                          border-radius: {C.R_BTN}px; padding: 4px 14px; font-weight: 600; }}
    QPushButton#Round:hover, QPushButton#Toggle:hover {{ background: {C.SOFT_HI}; }}
    QPushButton#ChipOver, QPushButton#ChipWarn {{ border: 1px solid transparent; border-radius: {_tx(14)}px;
                          padding: 4px 14px; font-weight: 700; }}
    QPushButton#ChipOver {{ background: {C.OVER_SOFT}; color: {C.OVER_TEXT}; }}
    QPushButton#ChipWarn {{ background: {C.WARN_SOFT}; color: {C.WARN_TEXT}; }}
    QPushButton#ChipOver:hover, QPushButton#ChipOver:checked {{ border-color: {C.OVER_BAR}; }}
    QPushButton#ChipWarn:hover, QPushButton#ChipWarn:checked {{ border-color: {C.WARN_BAR}; }}
    QPushButton#RowAdd {{ background: transparent; color: {C.BODY}; border: none; border-radius: {min(C.R_ICON, 6)}px;
                          padding: 0 8px; font-size: {_pt(10)}pt; font-weight: 600; }}
    QPushButton#RowAdd:hover {{ background: {C.ACCENT_SOFT}; color: black; }}
    QPushButton#WinBtn {{ background: transparent; border: none; border-radius: 6px; padding: 0; }}
    QPushButton#WinBtn:hover {{ background: {C.HOVER}; }}
    QPushButton#WinBtn[close="true"]:hover {{ background: #E5484D; }}
    QFrame#VSep {{ background: {C.BORDER}; border: none; }}
    QLabel#Title {{ font-size: {_pt(16)}pt; font-weight: 800; }}
    QLabel#Meta {{ color: {C.MUTED}; font-size: {_pt(10)}pt; }}
    QLabel#StatLabel {{ color: {C.MUTED}; font-size: {_pt(10)}pt; font-weight: 600; }}
    QLabel#StatValue {{ font-size: {_pt(15)}pt; font-weight: 700; }}
    QPushButton#Chip {{ border-radius: {_tx(13)}px; padding: 3px 11px; font-weight: 600; color: {C.BODY}; }}
    QPushButton#SpendBtn {{ background: {C.SPEND_BG}; color: {C.ACCENT_HI}; border: 1px solid {C.SPEND_LINE};
                            border-radius: {C.R_ROW}px; padding: 0 10px; font-weight: 700; }}
    QPushButton#SpendBtn:hover {{ background: #FFE6B3; border-color: {C.BORDER_HI}; }}
    QLineEdit#Search {{ border: 1px solid {C.FIELD}; padding: 0 8px; background: {C.FIELD}; }}
    QLineEdit#Search:focus {{ border-color: {C.FOCUS}; }}
    QLabel#SectionTitle {{ font-size: {_pt(12)}pt; font-weight: 800; }}
    QLabel#SectionMeta {{ color: {C.MUTED}; font-size: {_pt(10)}pt; }}
    QLabel#Muted {{ color: {C.MUTED}; }}
    QLabel#EmptyTitle {{ font-size: {_pt(13)}pt; font-weight: 800; }}
    QLabel#AskTitle {{ color: {C.AI}; font-weight: 700; }}

    QPushButton {{
        background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R_BTN}px;
        padding: 6px 14px; color: {C.TEXT}; font-weight: 600;
    }}
    QPushButton:hover {{ background: {C.HOVER}; border-color: {C.BORDER_HI}; }}
    QPushButton:pressed {{ background: {C.BORDER}; }}
    QPushButton:disabled {{ color: {C.FAINT}; background: {C.SURFACE}; border-color: {C.BORDER}; }}
    QPushButton::menu-indicator {{ subcontrol-position: right center; right: 8px; width: 8px; }}
    QPushButton#Primary {{ background: {C.PRIMARY}; border: 1px solid {C.PRIMARY}; color: white; font-weight: 700; }}
    QPushButton#Primary:hover {{ background: {C.PRIMARY_HI}; border-color: {C.PRIMARY_HI}; }}
    QPushButton#Primary:disabled {{ background: {C.PRIMARY_OFF}; border-color: {C.PRIMARY_OFF}; color: white; }}
    QPushButton#IconBtn {{ background: transparent; border: none; border-radius: {C.R_ICON}px; padding: 0; }}
    QPushButton#IconBtn:hover {{ background: {C.HOVER}; }}
    QPushButton#IconBtn:disabled {{ background: transparent; }}
    QPushButton#RowBtn {{
        background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R_ROW}px;
        padding: 0 10px; font-size: {_pt(10)}pt; font-weight: 600; color: {C.BODY};
    }}
    QPushButton#RowBtn:hover {{ background: {C.HOVER}; border-color: {C.BORDER_HI}; }}
    QPushButton#RowDone {{
        background: #ECFDF5; border: 1px solid #A7F3D0; border-radius: {C.R_ROW}px;
        padding: 0 10px; font-size: {_pt(10)}pt; font-weight: 700; color: #047857;
    }}
    QPushButton#RowDone:hover {{ background: #D1FAE5; border-color: #6EE7B7; }}
    QPushButton#Danger {{ background: {C.SURFACE}; border: 1px solid #FBCFD8; color: #E11D48; font-weight: 700; }}
    QPushButton#Danger:hover {{ background: #FFF1F3; border-color: #F9A8B8; }}
    QPushButton#Link {{ background: transparent; border: none; color: {C.MUTED}; padding: 4px 2px; text-align: left; }}
    QPushButton#Link:hover {{ color: {C.TEXT}; }}
    QPushButton#QuickBtn {{
        background: {C.BG}; border: 1px solid {C.BORDER}; border-radius: {C.R_PILL}px; padding: 3px 11px;
        font-size: {_pt(10)}pt; font-weight: 600; color: {C.BODY};
    }}
    QPushButton#QuickBtn:hover {{ border-color: {C.ACCENT_LINE}; color: {C.ACCENT_HI}; background: {C.ACCENT_SOFT}; }}
    QTextBrowser#Answer {{
        background: {C.BG}; border: none; border-radius: {C.R_BTN}px; padding: 8px 10px; color: {C.TEXT};
    }}
    QFrame#Proposal {{ background: {C.ACCENT_SOFT}; border: 1px solid {C.ACCENT_LINE}; border-radius: {C.R_BTN}px; }}

    QFrame#Nav {{ background: transparent; border: none; border-radius: {C.R_BTN}px; }}
    QFrame#StatSep {{ background: transparent; border: none; }}
    QFrame#Nav:hover {{ background: {C.HOVER}; }}
    QFrame#Nav[active="true"] {{ background: {C.ACCENT_SOFT}; }}
    QLabel#NavName {{ font-weight: 600; }}
    QFrame#Nav[indent="true"] {{ margin-left: 14px; border-left: 2px solid {C.NAV_GUIDE};
        border-top-left-radius: 0; border-bottom-left-radius: 0; }}
    QLabel#NavCount {{ background: {C.HOVER}; color: {C.FAINT}; border-radius: {C.R_TAG}px; padding: 0 5px;
        font-size: {_pt(10)}pt; font-weight: 600; }}
    QFrame#Nav[excluded="true"] QLabel#NavName {{ color: {C.FAINT}; }}
    QFrame#Nav[group="true"] QLabel#NavName {{ color: {C.TEXT}; font-weight: 800; }}
    QLabel#ExTag {{
        background: {C.HOVER}; color: {C.FAINT}; border-radius: {C.R_ICON}px; padding: 1px 6px;
        font-size: {_pt(10)}pt; font-weight: 600;
    }}
    QPushButton#NavFold {{ background: transparent; border: none; padding: 0; color: {C.MUTED}; font-weight: 800; }}

    QTableWidget {{
        background: {C.SURFACE}; border: none; gridline-color: transparent;
        selection-background-color: transparent; selection-color: {C.TEXT}; outline: 0;
    }}
    QTableWidget::item {{ border-bottom: 1px solid {C.LINE}; padding: 0 10px; }}
    QTableWidget::item:selected {{ background: transparent; color: {C.TEXT}; }}
    QTableWidget#Rows {{ background: transparent; }}
    QTableWidget#Rows::item {{ border: none; }}
    QTableWidget QLineEdit {{ border: 1px solid {C.FOCUS}; border-radius: 4px; padding: 2px 6px; }}
    QHeaderView::section {{
        background: {C.HEAD_BG}; color: {C.HEAD_TEXT}; padding: 6px 10px; border: none;
        border-top: 1px solid {C.LINE}; border-bottom: 1px solid {C.LINE}; font-weight: 500; font-size: {_pt(10)}pt;
    }}
    QPushButton#RowIcon {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R_ICON}px; padding: 0; }}
    QPushButton#RowIcon:hover {{ background: {C.HOVER}; border-color: {C.BORDER_HI}; }}
    QPushButton#RowSpend {{ background: {C.SPEND_BG}; border: 1px solid {C.SPEND_LINE}; border-radius: {C.R_ICON}px; padding: 0 9px;
        color: {C.OK_TEXT}; font-weight: 600; font-size: {_pt(10)}pt; }}
    QPushButton#RowSpend:hover {{ background: {C.OK_SOFT}; border-color: {C.OK_BAR}; }}
    QLabel#Legend {{ color: {C.FAINT}; font-size: {_pt(10)}pt; }}
    QLineEdit, QComboBox {{
        background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R_BTN}px; padding: 6px 9px;
    }}
    QLineEdit:focus, QComboBox:focus {{ border: 1px solid {C.FOCUS}; }}
    QRadioButton {{ spacing: 8px; }}
    QProgressBar {{ background: {C.LINE}; border: none; border-radius: {C.R_BAR}px; }}
    QProgressBar::chunk {{ background: {C.ACCENT}; border-radius: {C.R_BAR}px; }}
    QMenu {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: {C.R_BTN}px; padding: 6px; }}
    QMenu::item {{ padding: 7px 18px 7px 12px; border-radius: 5px; color: {C.TEXT}; }}
    QMenu::item:selected {{ background: {C.HOVER}; }}
    QMenu::item:disabled {{ color: {C.FAINT}; }}
    QMenu::separator {{ height: 1px; background: {C.BORDER}; margin: 5px 6px; }}
    QToolTip {{ background: {C.TEXT}; color: white; border: none; padding: 5px 8px; border-radius: 4px; }}
    QScrollBar:vertical {{ width: 10px; background: transparent; margin: 2px; }}
    QScrollBar::handle:vertical {{ background: #E8DCC3; border-radius: 4px; min-height: 24px; }}
    QScrollBar::handle:vertical:hover {{ background: {C.FAINT}; }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
    QScrollBar:horizontal {{ height: 10px; background: transparent; margin: 2px; }}
    QScrollBar::handle:horizontal {{ background: #E8DCC3; border-radius: 4px; min-width: 24px; }}
    QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
"""


def _GAME_QSS():
    """기본 디자인 「크림 게임」: 색은 크림 그대로, 단추 · 카드는 아래쪽이 도톰하고 이름은 둥근 글꼴(주아). 금액은 Pretendard."""
    jua = f"font-family: 'Jua', {_UI_FONT_QSS}; font-weight: 400;"
    edge, big = '#EADBC0', _big_r()                       # 도톰한 아래 두께 색 · 큰 모서리
    btn = 'QPushButton#Round, QPushButton#Toggle'
    combo = ''
    if QApplication.instance():                           # 고르는 칸 화살표 (그림은 앱이 켜진 뒤에만 만들 수 있다)
        from ui.common import icon_png
        combo = (f'QComboBox::drop-down {{ border: none; width: 24px; }}'
                 f'QComboBox::down-arrow {{ image: url({icon_png("ph.caret-down-bold", C.MUTED, 24)});'
                 f' width: 12px; height: 12px; }}')
    return f"""
    QWidget#Header {{ background: #FFF0D6; border-bottom: 4px solid #F0DDB8; }}
    QLabel#Title {{ {jua} font-size: {_pt(18)}pt; padding-top: 3px; }}
    QLabel#CardName, QLabel#SectionTitle, QLabel#EmptyTitle {{ {jua} font-size: {_pt(13)}pt; }}
    QLabel#AskTitle {{ {jua} font-size: {_pt(12)}pt; color: {C.AI}; padding-top: 2px; }}
    QLabel#NavName {{ {jua} font-size: {_pt(12)}pt; padding-top: 3px; }}
    QFrame#Nav[group="true"] QLabel#NavName {{ {jua} }}
    QFrame#Nav {{ border-radius: 12px; border-bottom: 3px solid transparent; }}
    QFrame#Nav[active="true"] {{ background: #FFE3AE; border-bottom: 3px solid #EDC67C; }}

    QFrame#CatCard, QFrame#Todo, QFrame#ListCard {{ background: {C.SURFACE}; border: 1px solid {C.BORDER};
        border-bottom: 4px solid {C.BORDER}; border-radius: {big}px; }}
    QFrame#CatCard:hover {{ background: {C.HOVER}; border-color: {C.BORDER_HI}; }}
    QFrame#Card[soft="true"] {{ background: {C.SURFACE}; border: 1px solid {C.BORDER};
        border-bottom: 4px solid {C.BORDER}; border-radius: 16px; }}

    QPushButton {{ {jua} border-bottom: 3px solid {edge}; padding-top: 7px; padding-bottom: 4px; }}
    QPushButton:pressed {{ border-top: 3px solid transparent; border-bottom: 1px solid {edge}; }}
    {btn} {{ background: {C.SURFACE}; {jua} font-size: {_pt(11)}pt; border: 1px solid {C.BORDER};
        border-bottom: 3px solid {edge}; border-radius: 11px; padding: 3px 13px 0 13px; }}
    {btn.replace(',', ':hover,')}:hover {{ background: {C.HOVER}; }}
    QPushButton#Primary {{ {jua} border-bottom: 3px solid #14171A; }}
    QPushButton#Primary:hover {{ border-bottom: 3px solid #0B0D0F; }}
    QPushButton#Primary:disabled {{ border-bottom: 3px solid #B3AC9C; }}
    QPushButton#ChipOver, QPushButton#ChipWarn {{ {jua} font-size: {_pt(11)}pt; border: 1px solid transparent;
        padding: 3px 14px 0 14px; }}
    QPushButton#ChipOver {{ border-bottom: 3px solid #F3BFBF; }}
    QPushButton#ChipWarn {{ border-bottom: 3px solid #F2CD9B; }}
    QPushButton#ChipOver:hover, QPushButton#ChipOver:checked {{ border: 1px solid {C.OVER_BAR}; border-bottom: 3px solid {C.OVER_BAR}; }}
    QPushButton#ChipWarn:hover, QPushButton#ChipWarn:checked {{ border: 1px solid {C.WARN_BAR}; border-bottom: 3px solid {C.WARN_BAR}; }}
    QPushButton#Chip {{ border-radius: 9px; padding: 5px 11px 2px 11px; }}
    {combo}
    QPushButton#RowAdd {{ {jua} font-size: {_pt(11)}pt; padding: 2px 8px 0 8px; border: none; }}
    QPushButton#Link, QPushButton#NavFold, QPushButton#IconBtn, QPushButton#WinBtn {{ border: none; }}
    QPushButton#WinBtn:hover {{ background: #FFE3AE; }}
    QPushButton#WinBtn[close="true"]:hover {{ background: #E5484D; }}
    QLineEdit#Search {{ background: {C.SURFACE}; border: 1px solid {C.BORDER}; border-radius: 11px; }}
    QLineEdit#Search:focus {{ border-color: {C.FOCUS}; }}
"""


def _OFFICE_QSS():
    """사무형에만 더하는 모양: 진한 왼쪽 목록 · 격자표 머리 · 요약 칸 세로선."""
    return f"""
    QFrame#Card[nav="true"] {{ background: {C.NAV_BG}; border: 1px solid {C.NAV_BG}; }}
    QFrame#Card[nav="true"] QFrame#Nav {{ border-radius: 0; border-left: 3px solid transparent; }}
    QFrame#Card[nav="true"] QFrame#Nav:hover {{ background: {C.NAV_HOVER}; }}
    QFrame#Card[nav="true"] QFrame#Nav[active="true"] {{ background: {C.NAV_ON_BG}; border-left: 3px solid {C.NAV_MARK}; }}
    QFrame#Card[nav="true"] QLabel#NavName {{ color: {C.NAV_TEXT}; }}
    QFrame#Card[nav="true"] QFrame#Nav[active="true"] QLabel#NavName {{ color: white; }}
    QFrame#Card[nav="true"] QFrame#Nav[group="true"] QLabel#NavName {{ color: {C.NAV_MUTED}; }}
    QFrame#Card[nav="true"] QFrame#Nav[excluded="true"] QLabel#NavName {{ color: {C.NAV_MUTED}; }}
    QFrame#Card[nav="true"] QLabel#ExTag {{ background: {C.NAV_TRACK}; color: {C.NAV_TEXT}; }}
    QFrame#Card[nav="true"] QPushButton#NavFold {{ color: {C.NAV_MUTED}; }}
    QFrame#Card[nav="true"] QFrame#Nav[indent="true"] {{ border-left: 3px solid {C.NAV_GUIDE_D}; }}
    QFrame#Card[nav="true"] QFrame#Nav[indent="true"][active="true"] {{ border-left: 3px solid {C.NAV_MARK}; }}
    QFrame#Card[nav="true"] QFrame#Nav[kind="all"] {{ background: {C.NAV_ALL_BG_D}; border: none; border-left: 3px solid transparent; }}
    QFrame#Card[nav="true"] QFrame#Nav[kind="all"][active="true"] {{ background: {C.NAV_ON_BG}; border-left: 3px solid {C.NAV_MARK}; }}
    QFrame#Card[nav="true"] QFrame#Nav[kind="all"] QLabel#NavName {{ color: white; }}
    QFrame#Card[nav="true"] QFrame#Nav[group="true"] QLabel#NavName {{ color: white; }}
    QFrame#Card[nav="true"] QLabel#NavCount {{ background: {C.NAV_TRACK}; color: {C.NAV_TEXT}; }}
    QFrame#Card[nav="true"] QScrollBar::handle:vertical {{ background: {C.NAV_TRACK}; }}
    QFrame#StatSep {{ background: {C.LINE}; }}
    QHeaderView::section {{ border: none; border-right: 1px solid {C.BORDER}; border-bottom: 1px solid {C.BORDER}; }}
    QTableWidget {{ gridline-color: {C.GRID}; }}
    QTableWidget::item {{ border-bottom: none; }}
"""


STYLE = _build_style()

_STATE_FILE = os.path.join(os.environ.get('APPDATA', '.'), 'SSNnote', 'budget_state.json')

_ROW_H = 38

# 열: 이름(+ 아래에 비목 · 예산) · 쓴 비율(막대 + %) · 남은 돈. 칸 이름 줄은 보이지 않는다.
# 창이 좁으면 막대부터 짧아지고, 그다음 이름 칸이 줄어든다 (100% 배율 기준, _sizes()가 배율을 곱함).
_COLS = ('산출내역', '쓴 비율', '남은 돈')
_COL_PCT, _COL_REM = 1, 2
_NAME_W, _NAME_MIN = 300, 150
_BAR_W, _BAR_MIN = 130, 50

# 집행률 색: 0%는 연한 파랑, 100%에 가까울수록 진한 파랑, 100% 초과는 빨강, 완료는 회색.
# 글자용 파랑은 흰 바탕에서 읽히도록 바보다 한 단계 진하게 시작한다.
# 잔액 숫자는 고정: 양수 진한 파랑, 음수 빨강.
WARN_PCT = 90                     # 이만큼 쓰면 주황 (거의 다 씀)
def _level(pct, done=False):
    if done:
        return 'done'
    if pct > 100:
        return 'over'
    if pct >= WARN_PCT:
        return 'warn'
    return 'ok'


def _state(budget, spent, done=False):
    """항목 · 세부항목의 상태: ok · warn(거의 다 씀) · over(초과) · done. 예산이 0이어도 썼으면 초과."""
    return 'over' if not done and spent > budget else _level(_pct(spent, budget), done)


def _pct_text(budget, spent):
    """쓴 비율 글자. 반올림 때문에 「100%」가 다 쓴 것 · 넘은 것과 헷갈리지 않게 99% · 101%로 끊는다."""
    if budget <= 0 < spent:
        return '초과'
    pct = _pct(spent, budget)
    n = round(pct)
    return f'{min(n, 99) if pct < 100 else max(n, 101) if pct > 100 else 100}%'


def _left_text(budget, spent):
    """「○원 남았어요 · 다 썼어요 · ○원 넘었어요」"""
    if spent > budget:
        return f'{_fmt(spent - budget)}원 넘었어요'
    if spent == budget and spent > 0:
        return '다 썼어요'
    return f'{_fmt(budget - spent)}원 남았어요'


def _money_color(state):
    """남은 돈 글자색: 보통은 검정, 경고일 때만 색."""
    return {'done': C.FAINT, 'over': C.OVER_TEXT, 'warn': C.WARN_TEXT}.get(state, C.TEXT)


def _mix(a, b, t):
    return '#%02X%02X%02X' % tuple(round(x + (y - x) * t) for x, y in zip(a, b))


def _bar_color(state):
    return {'done': C.DONE_BAR, 'over': C.OVER_BAR, 'warn': C.WARN_BAR}.get(state, C.OK_BAR)


def _text_color(pct, done=False):
    return {'done': C.FAINT, 'over': C.OVER_TEXT, 'warn': C.WARN_TEXT}.get(_level(pct, done), C.OK_TEXT)


def _bal_color(rem, done=False, pct=None):
    """잔액 글자색: 완료 회색 · 초과(음수) 빨강 · 90% 이상 쓴 항목 주황 · 나머지 파랑."""
    if done:
        return C.FAINT
    if rem < 0:
        return C.OVER_TEXT
    if pct is not None and pct >= WARN_PCT:
        return C.WARN_TEXT
    return C.OK_TEXT


class _Bar(QProgressBar):
    """쓴 비율 막대: 둥글고 위쪽이 살짝 반짝인다. 아주 조금 썼어도 둥근 점으로 보인다."""

    def __init__(self, color):
        super().__init__()
        self.color = color
        self.setRange(0, 100)
        self.setTextVisible(False)

    def paintEvent(self, e):
        from PyQt5.QtCore import QRectF
        from PyQt5.QtGui import QPainter
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)
        w, h = self.width(), self.height()
        rad = 0 if C.OFFICE else h / 2
        p.setBrush(QColor(C.TRACK))
        p.drawRoundedRect(QRectF(0, 0, w, h), rad, rad)
        if self.value() > 0:
            fill = max(2 * rad, w * self.value() / 100)
            p.setBrush(QColor(self.color))
            p.drawRoundedRect(QRectF(0, 0, fill, h), rad, rad)
            if not C.OFFICE and fill > h * 1.5:
                p.setBrush(QColor(255, 255, 255, 85))
                p.drawRoundedRect(QRectF(h * .4, h * .18, fill - h * .8, h * .28), h * .14, h * .14)
        p.end()


def _won(n):
    """요약 칸 금액: 사무형은 「원」을 작고 흐리게."""
    if C.OFFICE:
        return (f'{_fmt(n)}<span style="font-size: {_pt(10)}pt; font-weight:400; color:{C.MUTED}"> 원</span>')
    return f'{_fmt(n)}원'


def _fmt(n):
    try:
        return f'{int(n):,}'
    except (TypeError, ValueError):
        return '0'


def _parse_amount(text):
    digits = ''.join(ch for ch in str(text) if ch.isdigit())
    return int(digits) if digits else 0


def _pct(spent, budget):
    return (spent / budget * 100) if budget > 0 else 0.0


def _attach_amount_format(edit):
    """금액 칸에 쉼표를 자동으로 붙인다. 커서는 고치던 자리 그대로 (쉼표가 생기거나 없어져도 끝으로 튀지 않게)."""
    def on_change(text):
        digits = ''.join(ch for ch in text if ch.isdigit())
        formatted = f'{int(digits):,}' if digits else ''
        if formatted != text:
            left = sum(ch.isdigit() for ch in text[:edit.cursorPosition()])   # 커서 왼쪽 숫자 개수
            if digits and int(digits) and digits[0] == '0':                    # 앞의 0이 사라진 만큼 보정
                left = max(0, left - (len(digits) - len(digits.lstrip('0'))))
            pos, seen = 0, 0
            while pos < len(formatted) and seen < left:
                if formatted[pos].isdigit():
                    seen += 1
                pos += 1
            edit.blockSignals(True)
            edit.setText(formatted)
            edit.blockSignals(False)
            edit.setCursorPosition(pos)
    edit.textChanged.connect(on_change)


class _ZeroHint(QObject):
    """빈 금액 칸에 흐린 안내 글자 「0」. 칸을 누르면(포커스) 사라지고, 비운 채 나가면 다시 보인다."""
    def eventFilter(self, obj, event):
        if event.type() == QEvent.FocusIn:
            obj.setPlaceholderText('')
        elif event.type() == QEvent.FocusOut:
            obj.setPlaceholderText('0')
        return False


def _attach_zero_hint(edit):
    edit.setPlaceholderText('' if edit.hasFocus() else '0')
    hint = _ZeroHint(edit)
    edit.installEventFilter(hint)
    edit._zero_hint = hint


def _make_strike_font(font):
    f = QFont(font)
    f.setStrikeOut(True)
    return f


def _icon_btn(icon_name, tooltip, color=None, size=16):
    color = color or C.MUTED
    btn = QPushButton()
    btn.setObjectName('IconBtn')
    btn.setIcon(qta.icon(icon_name, color=color))
    btn.setIconSize(QSize(size, size))
    btn.setFixedSize(_sz(28), _sz(28))
    btn.setToolTip(tooltip)
    return btn


_EXCEL_EXTS = ('.xls', '.xlsx')


def _cell_text(value):
    if value is None:
        return ''
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value).strip()


def _to_number(value):
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(round(value))
    text = str(value).strip().replace(',', '').replace(' ', '')
    negative = False
    if text.startswith('(') and text.endswith(')'):
        negative = True
        text = text[1:-1]
    if text in ('', '-', '–', '—'):
        return None
    try:
        num = int(round(float(text)))
    except ValueError:
        return None
    return -num if negative else num


def _read_excel_sheets(path):
    """엑셀 파일을 [(시트이름, rows)] 형태로 읽는다. (.xls: xlrd, .xlsx: openpyxl)"""
    ext = os.path.splitext(path)[1].lower()
    sheets = []
    if ext == '.xls':
        import xlrd
        wb = xlrd.open_workbook(path)
        for sh in wb.sheets():
            rows = [[sh.cell_value(r, c) for c in range(sh.ncols)]
                    for r in range(sh.nrows)]
            sheets.append((sh.name, rows))
    elif ext == '.xlsx':
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True, read_only=True)
        try:
            for sh in wb.worksheets:
                rows = [list(row) for row in sh.iter_rows(values_only=True)]
                sheets.append((sh.title, rows))
        finally:
            wb.close()
    else:
        raise ValueError('지원하지 않는 파일 형식입니다. (.xls, .xlsx)')
    return sheets


def _parse_budget_sheet(rows):
    """사업관리카드(예산) 시트를 세부항목/항목 구조로 파싱. 헤더 없으면 None."""
    header_row = None
    col_cost = col_desc = col_budget = col_spent = None
    for r in range(min(len(rows), 30)):
        texts = [_cell_text(v).replace(' ', '') for v in rows[r]]
        budget_idx = next((i for i, t in enumerate(texts) if '예산현액' in t), None)
        desc_idx = next((i for i, t in enumerate(texts) if '산출내역' in t), None)
        if budget_idx is None or desc_idx is None:
            continue
        header_row = r
        col_budget = budget_idx
        col_desc = desc_idx
        col_cost = next((i for i, t in enumerate(texts)
                         if '원가통계비목' in t or '세부사업' in t), 0)
        # 하위 헤더 행(집행 세부 열)까지 합쳐서 집행 열을 찾는다
        merged = list(texts)
        for extra in rows[r + 1:r + 3]:
            for i in range(min(len(merged), len(extra))):
                merged[i] += _cell_text(extra[i]).replace(' ', '')
        col_spent = next((i for i, t in enumerate(merged) if '원인행위' in t), None)
        if col_spent is None:
            col_spent = next((i for i, t in enumerate(merged) if '지출결의' in t), None)
        if col_spent is None:
            col_spent = next((i for i, t in enumerate(merged) if '지급액' in t), None)
        break
    if header_row is None:
        return None

    def cell(row, idx):
        return row[idx] if idx is not None and idx < len(row) else None

    categories = []
    current = None
    for row in rows[header_row + 1:]:
        cost = _cell_text(cell(row, col_cost))
        desc = _cell_text(cell(row, col_desc))
        budget = _to_number(cell(row, col_budget))
        spent = _to_number(cell(row, col_spent)) or 0
        if not cost and not desc and budget is None:
            continue
        if any(key in cost for key in ('합계', '총계', '소계')):
            continue
        if not desc and budget is not None:
            # 세부항목(카테고리) 소계 행
            current = {'name': cost or '미분류', 'items': []}
            categories.append(current)
            continue
        if desc:
            if current is None:
                current = {'name': '미분류', 'items': []}
                categories.append(current)
            current['items'].append({
                'cost_type': cost or '일반',
                'description': desc,
                'budget': budget or 0,
                'spent': spent,
            })
    return categories


def parse_budget_excel(path):
    """엑셀 파일 → [{'name': 세부항목, 'items': [...]}]. 실패 시 ValueError."""
    try:
        sheets = _read_excel_sheets(path)
    except ImportError as e:
        raise ValueError(f'엑셀 읽기 모듈을 불러오지 못했습니다: {e}')
    for _name, rows in sheets:
        if not rows:
            continue
        categories = _parse_budget_sheet(rows)
        if categories:
            return categories
    raise ValueError("'예산현액'/'산출내역' 헤더를 찾지 못했습니다.")


def _parse_tsv(text):
    """엑셀 클립보드 텍스트(탭 구분, 따옴표 셀 처리)를 행렬로 변환."""
    rows = []
    row = []
    cur = []
    in_quotes = False
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if in_quotes:
            if ch == '"':
                if i + 1 < n and text[i + 1] == '"':
                    cur.append('"')
                    i += 1
                else:
                    in_quotes = False
            else:
                cur.append(ch)
        elif ch == '"' and not cur:
            in_quotes = True
        elif ch == '\t':
            row.append(''.join(cur))
            cur = []
        elif ch == '\n':
            row.append(''.join(cur))
            cur = []
            rows.append(row)
            row = []
        elif ch != '\r':
            cur.append(ch)
        i += 1
    if cur or row:
        row.append(''.join(cur))
        rows.append(row)
    return rows


def _parse_budget_rows_no_header(rows):
    """헤더 없이 데이터만 복사된 경우: A=원가통계비목, B=산출내역,
    C=예산현액, E=원인행위금액(B) 위치 기준으로 파싱."""
    categories = []
    current = None

    def cell(row, idx):
        return row[idx] if idx < len(row) else None

    for row in rows:
        cost = _cell_text(cell(row, 0))
        desc = _cell_text(cell(row, 1))
        budget = _to_number(cell(row, 2))
        spent = _to_number(cell(row, 4)) or 0
        if not cost and not desc and budget is None:
            continue
        if any(key in cost for key in ('합계', '총계', '소계')):
            continue
        if not desc and budget is not None:
            current = {'name': cost or '미분류', 'items': []}
            categories.append(current)
            continue
        if desc:
            if current is None:
                current = {'name': '미분류', 'items': []}
                categories.append(current)
            current['items'].append({
                'cost_type': cost or '일반',
                'description': desc,
                'budget': budget or 0,
                'spent': spent,
            })
    if not categories or not any(c['items'] for c in categories):
        return None
    return categories


def parse_budget_clipboard(text):
    """클립보드 텍스트(엑셀 셀 복사) → [{'name': 세부항목, 'items': [...]}]."""
    text = (text or '').replace('\ufeff', '')
    if '\t' not in text:
        raise ValueError('탭으로 구분된 표 형식이 아닙니다.\n'
                         '엑셀에서 셀 범위(A~E열)를 복사한 뒤 다시 시도해주세요.')
    rows = _parse_tsv(text)
    categories = _parse_budget_sheet(rows) or _parse_budget_rows_no_header(rows)
    if not categories or not any(c['items'] for c in categories):
        raise ValueError('예산 데이터를 찾지 못했습니다.\n'
                         '세부항목 소계 행 포함, A열~E열 범위를 복사했는지 확인해주세요.')
    return categories


# ── 표 열 폭 / 높이 자동 맞춤 ──────────────────────────────────────
_SIZES = None


def _sizes():
    """열 폭·버튼 크기 (화면 배율과 실제 글꼴 폭으로 계산, 한 번만).

    픽셀로 고정하면 Windows 125% 배율에서 글자만 커져 집행률 '100.0%'가 잘린다.
    """
    global _SIZES
    if _SIZES is None:
        # 실제 화면과 같은 스타일을 입힌 견본으로 잰다 (QFont만 만들어 재면 Windows에서 실제 글꼴과 폭이 달랐다)
        def metrics(size, weight):
            sample = QLabel('0')
            sample.setStyleSheet(STYLE + f'QLabel {{ font-size: {_pt(size)}pt; font-weight: {weight}; }}')
            sample.ensurePolished()
            return sample.fontMetrics()
        name, small, money = metrics(11, 700), metrics(10, 400), metrics(12, 700)
        pad = px(20)                       # 표 칸 안쪽 여백(QSS 'padding: 0 10px')만큼 칸 속 위젯이 좁아진다
        pct_lbl = metrics(10.5, 700).horizontalAdvance('100.0%') + px(6)
        pct_gap = px(10) + pct_lbl + pad
        num_w = money.horizontalAdvance('-999,999,999') + pad + px(4)
        num_min = money.horizontalAdvance('-9,999,999') + pad
        date_w = 8 * max(small.horizontalAdvance(c * 10) for c in '0123456789') // 10 + small.horizontalAdvance('--') + px(4)
        nav = metrics(10.5, 600).horizontalAdvance('가' * 12) + px(60)   # 열두 글자까지 한 줄에 (더 길면 줄을 바꿈)
        _SIZES = {'w': (px(_NAME_W), px(_BAR_W) + pct_gap, num_w),
                  'min': (px(_NAME_MIN), px(_BAR_MIN) + pct_gap, num_min),
                  'pct_lbl': pct_lbl, 'row_h': name.height() + small.height() + px(20), 'nav_w': max(px(210), nav),
                  'date_w': date_w}      # 사용 내역 날짜 (가장 넓은 숫자로만 이뤄져도 안 잘리게)
    return _SIZES


def _fit_columns(table):
    """표 폭에 맞춰 열 폭을 배분한다(넘치면 최소 폭까지 비례 축소, 남으면 산출내역이 가져감)."""
    hdr = table.horizontalHeader()
    avail = table.viewport().width()
    col_w, col_min = list(_sizes()['w']), list(_sizes()['min'])
    n = len(col_w)
    if avail <= 0 or hdr.count() < n:
        return
    total = sum(col_w)
    if avail >= total:
        widths = list(col_w)
        widths[0] += avail - total
    else:
        slack = [max(0, col_w[i] - col_min[i]) for i in range(n)]
        pool = sum(slack)
        if pool <= 0:
            return
        cut = min(total - avail, pool)
        widths = [max(col_min[i], int(col_w[i] - cut * slack[i] / pool)) for i in range(n)]
        over = sum(widths) - avail
        while over > 0:
            i = max(range(n), key=lambda k: widths[k] - col_min[k])
            if widths[i] <= col_min[i]:
                break
            widths[i] -= 1
            over -= 1
    for i, wd in enumerate(widths):
        if hdr.sectionSize(i) != wd:
            hdr.resizeSection(i, wd)


class _FlowLayout(QLayout):
    """폭이 모자라면 다음 줄로 넘어가는 가로 배치 (원가통계비목 칩)."""

    def __init__(self, parent=None, spacing=6):
        super().__init__(parent)
        self._items = []
        self._sp = spacing

    def addItem(self, item):
        self._items.append(item)

    def count(self):
        return len(self._items)

    def itemAt(self, i):
        return self._items[i] if 0 <= i < len(self._items) else None

    def takeAt(self, i):
        return self._items.pop(i) if 0 <= i < len(self._items) else None

    def expandingDirections(self):
        return Qt.Orientations(Qt.Orientation(0))

    def hasHeightForWidth(self):
        return True

    def heightForWidth(self, width):
        return self._layout(QRect(0, 0, width, 0), dry=True)

    def setGeometry(self, rect):
        super().setGeometry(rect)
        self._layout(rect)

    def sizeHint(self):
        return self.minimumSize()

    def minimumSize(self):
        size = QSize()
        for it in self._items:
            size = size.expandedTo(it.minimumSize())
        m = self.contentsMargins()
        return size + QSize(m.left() + m.right(), m.top() + m.bottom())

    def _layout(self, rect, dry=False):
        m = self.contentsMargins()
        r = rect.adjusted(m.left(), m.top(), -m.right(), -m.bottom())
        x, y, line_h = r.x(), r.y(), 0
        for it in self._items:
            hint = it.sizeHint()
            if x + hint.width() > r.right() + 1 and line_h > 0:
                x, y = r.x(), y + line_h + self._sp
                line_h = 0
            if not dry:
                it.setGeometry(QRect(QPoint(x, y), hint))
            x += hint.width() + self._sp
            line_h = max(line_h, hint.height())
        return y + line_h - rect.y() + m.bottom()


def _cost_totals(items):
    """원가통계비목별 합계 {비목: [예산, 집행, 항목 수]} (처음 나온 순서)."""
    out = {}
    for it in items:
        t = out.setdefault(it['cost_type'] or '일반', [0, 0, 0])
        t[0] += it['budget']
        t[1] += it['spent']
        t[2] += 1
    return out


def _cost_chip_text(cost, budget, spent):
    from budget_types import short_name, cost_style
    if cost_style(cost):                       # 글자 아이콘이 이름을 보여 주므로 집행률만
        return f'{_pct(spent, budget):.0f}%'
    return f'{short_name(cost)}  {_pct(spent, budget):.0f}%'


COST_CHIP_PX = 24          # 칩 · 요약 줄에 쓰는 조금 작은 글자 아이콘 높이
_COST_PM_CACHE = {}


def _cost_badge_w(h):
    return int(round(h * 1.32))


def _cost_pixmap(cost, size):
    """비목 글자 아이콘: 옅은 같은 색 바탕의 둥근 네모 안에 줄임말을 진한 색 굵은 글자로.
    4글자는 두 줄(교육/운영), 2·3글자는 한 줄. size는 높이(논리 px), 너비는 비례.
    화면 배율만큼 크게 직접 그려 선명하게."""
    from budget_types import cost_style
    from PyQt5.QtCore import QRectF
    from PyQt5.QtGui import QPainter, QFont
    st = cost_style(cost)
    if not st:
        return None
    app = QApplication.instance()
    dpr = max(1.0, app.devicePixelRatio()) if app else 1.0
    key = (st[0], st[2], size, dpr)
    if key in _COST_PM_CACHE:
        return _COST_PM_CACHE[key]
    w = _cost_badge_w(size)
    pm = QPixmap(int(round(w * dpr)), int(round(size * dpr)))
    pm.setDevicePixelRatio(dpr)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHints(QPainter.Antialiasing | QPainter.TextAntialiasing)
    col = QColor(st[2])
    bg = QColor(col)
    bg.setAlphaF(0.13)
    p.setPen(Qt.NoPen)
    p.setBrush(bg)
    rad = max(4.0, size * 0.24)
    p.drawRoundedRect(QRectF(0, 0, w, size), rad, rad)
    text = st[0]
    two = len(text) >= 4                         # 4글자 이상은 두 줄 (교육/운영, 기간제/부담금)
    if two:
        half = (len(text) + 1) // 2
        text = text[:half] + '\n' + text[half:]
    wide = two and len(text) > 5                 # 한 줄에 3글자면 조금 작게
    _load_pretendard()
    f = QFont()
    f.setFamilies(list(_UI_FONTS))
    f.setWeight(QFont.Bold)
    f.setPixelSize(max(7, int(round(size * (0.32 if wide else 0.37 if two else 0.4)))))
    f.setLetterSpacing(QFont.PercentageSpacing, 94)
    p.setFont(f)
    p.setPen(col)
    if two:
        # 두 줄은 줄 간격을 좁혀 가운데에 모은다
        lh = f.pixelSize() * 1.08
        top = (size - lh * 2) / 2
        for i, line in enumerate(text.split('\n')):
            p.drawText(QRectF(0, top + lh * i, w, lh), Qt.AlignCenter, line)
    else:
        p.drawText(QRectF(0, 0, w, size), Qt.AlignCenter, text)
    p.end()
    _COST_PM_CACHE[key] = pm
    return pm


def _cost_icon(cost, size=None):
    """자주 쓰는 비목의 글자 아이콘 (아니면 빈 아이콘)."""
    pm = _cost_pixmap(cost, size or _sz(COST_CHIP_PX))
    return QIcon(pm) if pm is not None else QIcon()


def _cost_icon_size(size=None):
    h = size or _sz(COST_CHIP_PX)
    return QSize(_cost_badge_w(h), h)


def _cost_icon_html(cost, size=None):
    size = size or _sz(COST_CHIP_PX)
    pm = _cost_pixmap(cost, size)
    if pm is None:
        return ''
    import os
    import tempfile
    from budget_types import cost_style
    st = cost_style(cost)
    dpr = pm.devicePixelRatio()
    path = os.path.join(tempfile.gettempdir(),
                        f"ssnnote_costb_{st[2].strip('#')}_{len(st[0])}_{abs(hash(st[0])) % 99999}_{size}_{int(dpr * 100)}.png")
    if not os.path.exists(path):
        pm.save(path)
    path = path.replace('\\', '/')
    return f'<img src="{path}" width="{_cost_badge_w(size)}" height="{size}" align="middle">&nbsp;'


def _cost_chip_tip(cost, budget, spent, n):
    return (f'{cost} ({n}개 항목)\n예산 {_fmt(budget)}원\n집행 {_fmt(spent)}원\n'
            f'잔액 {_fmt(budget - spent)}원 · 집행률 {_pct(spent, budget):.1f}%')


def _cost_chip_qss(budget, spent, selector='QPushButton'):
    """비목 칩: 흰 바탕 · 옅은 테두리, 집행률 글자만 상태 색 (초과는 빨강)."""
    pct = _pct(spent, budget)
    color = C.BODY if _level(pct) == 'ok' else _text_color(pct)
    return _scale_qss(
            f'{selector} {{ background: {C.SURFACE}; color: {color};'
            f' border: 1px solid {C.BORDER}; border-radius: {C.R_PILL}px; padding: 3px 10px;'
            f' min-height: {_tx(COST_CHIP_PX)}px;'
            f' font-family: {_UI_FONT_QSS}; font-weight: 600; font-size: {_pt(10)}pt; }}'
            f'{selector}:hover {{ border-color: {C.BORDER_HI}; }}'
            f'{selector}:checked {{ background: {C.OK_SOFT}; border: 1px solid {C.OK_BAR}; color: {C.OK_TEXT}; }}')


class _SpendButton(QPushButton):
    """줄 끝 [＋ 지출 추가] (옅은 파랑 바탕, 화면 배율 · 글자 크기에 맞춤)."""

    def __init__(self):
        super().__init__('＋ 지출 추가')
        self.setObjectName('SpendBtn')
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.NoFocus)
        self.setToolTip('쓴 금액을 집행액에 더하고 사용 내역에 남겨요')
        self.setFixedHeight(max(_sz(26), self.fontMetrics().height() + px(8)))


class _BudgetTable(QTableWidget):
    """세부항목 하나의 표. 폭에 맞춰 열을 나누고 높이를 내용에 맞춘다(안쪽 스크롤 없음).

    - 수정 · 지출 단추는 마우스를 올린 줄에만 보인다 (숫자가 먼저 눈에 들어오게).
    - 오른쪽 클릭하면 「쓴 돈 추가 · 수정 · 완료 · 지우기」 메뉴.
    - follow: 같은 세부항목의 다른 표(완료 항목)는 첫 표와 열 폭을 똑같이 맞춘다.
    """
    rowMenu = pyqtSignal(int, QPoint)           # 항목 id, 화면 위치 (오른쪽 클릭)

    def __init__(self):
        super().__init__()
        self.setObjectName('Rows')
        self.action_buttons = []           # 행마다 (수정, 지출)
        self.row_costs = []
        self.pct_labels = []
        self.row_items = {}                # 표 줄 번호 → 항목 id
        self.follow = None                 # 열 폭을 따라 할 표
        self.followers = []
        self.tint_rows = {}                # 줄 번호 → 바탕색 (사무형: 거의 다 쓴 줄)
        self._hover_row = -1
        self.setMouseTracking(True)
        self.viewport().setMouseTracking(True)
        self.viewport().installEventFilter(self)

    def _sync_pct_labels(self):
        """집행률 글자 칸 폭을 창에 입혀진 실제 글꼴로 다시 잰다 (모든 줄을 같은 폭으로 → 막대가 나란히)."""
        if not self.pct_labels or not self.isVisible():
            return
        need = self.pct_labels[0].fontMetrics().horizontalAdvance('100.0%') + px(6)
        for lb in self.pct_labels:
            if lb.width() != need:
                lb.setFixedWidth(need)

    def _copy_columns(self, src):
        hdr, sh = self.horizontalHeader(), src.horizontalHeader()
        for c in range(min(hdr.count(), sh.count())):
            if self.isColumnHidden(c) != src.isColumnHidden(c):
                self.setColumnHidden(c, src.isColumnHidden(c))
            if hdr.sectionSize(c) != sh.sectionSize(c):
                hdr.resizeSection(c, sh.sectionSize(c))

    def sync_geometry(self):
        self._sync_pct_labels()
        if self.follow is not None:
            try:
                self._copy_columns(self.follow)
            except RuntimeError:
                self.follow = None
                _fit_columns(self)
        else:
            _fit_columns(self)
        hdr = self.horizontalHeader()
        rows_h = sum(self.rowHeight(r) for r in range(self.rowCount()) if not self.isRowHidden(r))
        head_h = 0 if hdr.isHidden() else max(hdr.height(), hdr.sizeHint().height())
        cols = sum(hdr.sectionSize(c) for c in range(hdr.count()) if not self.isColumnHidden(c))
        hbar = self.horizontalScrollBar().sizeHint().height() if cols > self.viewport().width() + 1 > 1 else 0
        target = head_h + rows_h + hbar + 2
        if self.height() != target:
            self.setFixedHeight(target)
        for f in list(self.followers):
            try:
                f.sync_geometry()
            except RuntimeError:
                self.followers.remove(f)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.sync_geometry()

    def paintEvent(self, event):
        # 줄 바탕색은 칸 그림(QSS ::item)이 덮어 버려서, 표 바탕에 먼저 칠한다 (칸 속 위젯은 투명)
        if self.tint_rows:
            from PyQt5.QtGui import QPainter
            p = QPainter(self.viewport())
            w = self.viewport().width()
            for r, color in self.tint_rows.items():
                if 0 <= r < self.rowCount() and not self.isRowHidden(r):
                    p.fillRect(QRect(0, self.rowViewportPosition(r), w, self.rowHeight(r)), QColor(color))
            p.end()
        if not C.OFFICE:                                        # 항목 사이 옅은 선
            from PyQt5.QtGui import QPainter
            p = QPainter(self.viewport())
            first = self.follow is None                          # 완료 항목 표는 첫 줄 위에도 선
            for r in sorted(self.row_items):
                if self.isRowHidden(r):
                    continue
                if not first:
                    p.fillRect(QRect(px(6), self.rowViewportPosition(r), self.viewport().width() - px(12), 1), QColor(C.LINE))
                first = False
            p.end()
        if self._hover_row in self.row_items:
            from PyQt5.QtGui import QPainter
            p = QPainter(self.viewport())
            p.setRenderHint(QPainter.Antialiasing)
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(C.HOVER))
            r = self._hover_row                                  # 항목 줄 + 펼친 사용 내역 줄을 한 덩어리로
            h = sum(self.rowHeight(x) for x in (r, r + 1) if x < self.rowCount() and not self.isRowHidden(x))
            p.drawRoundedRect(QRect(0, self.rowViewportPosition(r), self.viewport().width(), h), px(C.R_CARD), px(C.R_CARD))
            p.end()
        super().paintEvent(event)

    # ── 마우스를 올린 줄에만 단추 ───────────────────────────────────
    def _item_row(self, r):
        """사용 내역 줄(홀수)에 마우스가 있어도 그 위 항목 줄로."""
        if r < 0:
            return -1
        return r - (r % 2) if (r - (r % 2)) in self.row_items else -1

    def set_hover_row(self, r):
        """마우스를 올린 줄: 바탕을 옅게 칠하고, 그 줄의 아이콘(＋ · ✓)만 보이게."""
        if r == self._hover_row:
            return
        self.viewport().update()
        for row in (self._hover_row, r):
            pair = self.action_buttons[row] if 0 <= row < len(self.action_buttons) else None
            if pair:
                for b in pair:
                    b.setVisible(row == r)
        self._hover_row = r

    def watch_row(self, widget):
        """칸 속 위젯(산출내역 · 막대 · 단추)에 마우스가 들어가도 그 줄을 '마우스 올린 줄'로.
        칸 속 위젯 위에서는 표 바탕(viewport)에 마우스 움직임이 오지 않고 오히려 '떠남'이 오기 때문."""
        widget.installEventFilter(self)
        for child in widget.findChildren(QWidget):
            child.installEventFilter(self)

    def _sync_hover_to_cursor(self):
        from PyQt5.QtGui import QCursor
        pos = self.viewport().mapFromGlobal(QCursor.pos())
        if not self.viewport().rect().contains(pos):
            self.set_hover_row(-1)
        else:
            self.set_hover_row(self._item_row(self.rowAt(pos.y())))

    def eventFilter(self, obj, e):
        t = e.type()
        if obj is self.viewport():
            if t == QEvent.MouseMove:
                self.set_hover_row(self._item_row(self.rowAt(e.pos().y())))
            elif t == QEvent.Leave:
                self._sync_hover_to_cursor()          # 칸 속 단추로 들어간 것이면 그대로 둠
            elif t == QEvent.ContextMenu:
                r = self._item_row(self.rowAt(e.pos().y()))
                if r >= 0:
                    self.rowMenu.emit(self.row_items[r], e.globalPos())
                    return True
        elif t in (QEvent.Enter, QEvent.MouseMove, QEvent.Leave) and isinstance(obj, QWidget):
            self._sync_hover_to_cursor()
        return super().eventFilter(obj, e)


class _Dot(QWidget):
    """예산을 넘긴 항목이 있다는 작은 빨간 점."""

    def __init__(self):
        super().__init__()
        self._d = px(7)
        self.setFixedSize(self._d + px(2), self._d + px(2))
        self.setToolTip('예산을 넘긴 항목이 있어요')

    def paintEvent(self, e):
        from PyQt5.QtGui import QPainter
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(C.OVER_BAR))
        p.drawEllipse(px(1), px(1), self._d, self._d)


class _NavItem(QFrame):
    """왼쪽 세부항목 목록의 한 줄: 이름 (+ 초과한 항목이 있으면 빨간 점). 금액은 마우스를 올리면.
    group=True면 그룹 줄(접기 ▾/▸ 단추), indent면 그룹 안 세부항목(왼쪽으로 들여 씀)."""
    clicked = pyqtSignal()
    menuRequested = pyqtSignal(QPoint)
    foldClicked = pyqtSignal()

    def __init__(self, name, group=False, indent=False, excluded=False, collapsed=False, total=False, count=0):
        super().__init__()
        self.setObjectName('Nav')
        self.setProperty('active', 'false')
        self.setProperty('kind', 'all' if total else ('group' if group else 'cat'))
        self.setProperty('group', 'true' if group else 'false')
        self.setProperty('excluded', 'true' if excluded else 'false')
        self.setProperty('indent', 'true' if indent else 'false')
        self.setCursor(Qt.PointingHandCursor)
        top = QHBoxLayout(self)
        top.setContentsMargins(px(12), px(9), px(10), px(9))
        top.setSpacing(px(5))
        self.btn_fold = None
        if group:
            # 접기 단추: 글자(▾▸) 대신 벡터 아이콘 — 화면 배율에 맞는 크기로 바로 그려 선명하게
            self.btn_fold = QPushButton()
            self.btn_fold.setObjectName('NavFold')
            self.btn_fold.setIcon(qta.icon('ph.caret-right-bold' if collapsed else 'ph.caret-down-bold',
                                           color=C.NAV_TEXT if C.OFFICE else C.BODY))
            ip = _sz(13)
            self.btn_fold.setIconSize(QSize(ip, ip))
            self.btn_fold.setFixedSize(_sz(18), _sz(18))
            self.btn_fold.setCursor(Qt.PointingHandCursor)
            self.btn_fold.setToolTip('펼치기' if collapsed else '접기')
            self.btn_fold.clicked.connect(self.foldClicked.emit)
            top.addWidget(self.btn_fold, 0, Qt.AlignVCenter)
        self.lbl_name = QLabel(name)
        self.lbl_name.setObjectName('NavName')
        long = len(name) > (8 if group or indent or excluded else 12)      # 긴 이름만 줄을 바꾸고 점은 오른쪽 끝에
        self.lbl_name.setWordWrap(long)
        top.addWidget(self.lbl_name, 1 if long else 0)
        self.dot = _Dot()
        self.dot.hide()
        top.addWidget(self.dot, 0, Qt.AlignVCenter)
        if not long:
            top.addStretch(1)
        if group and count:
            cnt = QLabel(f'{count}개')
            cnt.setObjectName('NavCount')
            cnt.setToolTip(f'세부항목 {count}개를 묶은 그룹')
            top.addWidget(cnt, 0, Qt.AlignVCenter)
        if excluded:
            tag = QLabel('합계 제외')
            tag.setObjectName('ExTag')
            tag.setToolTip('전체 합계에 넣지 않는 세부항목이에요 (우클릭 → 전체 합계에 넣기)')
            top.addWidget(tag, 0, Qt.AlignVCenter)

    def set_active(self, on):
        self.setProperty('active', 'true' if on else 'false')
        for w in (self, self.lbl_name):
            w.style().unpolish(w)
            w.style().polish(w)

    def set_values(self, budget, spent, over=False):
        """마우스를 올리면 보일 금액과 빨간 점."""
        self.dot.setVisible(over)
        self.setToolTip(f'{_left_text(budget, spent)}\n예산 {_fmt(budget)}원 · 집행액 {_fmt(spent)}원')

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            self.clicked.emit()

    def contextMenuEvent(self, e):
        self.menuRequested.emit(e.globalPos())
        e.accept()


# ── 전체 화면: 원 그래프 카드 ─────────────────────────────────────
class _Ring(QWidget):
    """쓴 비율 원 그래프 (가운데 글자는 %). 파랑 · 90%부터 주황 · 넘으면 빨강."""

    def __init__(self, size, thick, pt):
        super().__init__()
        self._size, self._thick, self._pt_size = _sz(size), _sz(thick), pt
        self.setFixedSize(self._size, self._size)
        self._ratio, self._color, self.text = 0.0, C.OK_BAR, '0%'

    def set_values(self, budget, spent, faint=False):
        state = _state(budget, spent)
        self._ratio = 1.0 if state == 'over' else min(1.0, _pct(spent, budget) / 100)
        self._color = _bar_color('done' if faint and state == 'ok' else state)
        self._ink = C.FAINT if faint else C.TEXT
        self.text = _pct_text(budget, spent)
        self.setToolTip(f'예산 {_fmt(budget)}원 · 집행액 {_fmt(spent)}원')
        self.update()

    def paintEvent(self, e):
        from PyQt5.QtCore import QRectF
        from PyQt5.QtGui import QPainter, QPen
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        m = self._thick / 2 + 0.5
        box = QRectF(m, m, self._size - 2 * m, self._size - 2 * m)
        p.setPen(QPen(QColor(C.TRACK), self._thick))
        p.drawEllipse(box)
        if self._ratio >= 1:
            p.setPen(QPen(QColor(self._color), self._thick))
            p.drawEllipse(box)
        elif self._ratio > 0:
            p.setPen(QPen(QColor(self._color), self._thick, Qt.SolidLine, Qt.RoundCap))
            p.drawArc(box, 90 * 16, -max(1, int(round(self._ratio * 360 * 16))))
        if self._ratio > 0 and not C.OFFICE:                    # 바깥쪽 살짝 반짝임
            g = self._thick * 0.22
            p.setPen(QPen(QColor(255, 255, 255, 105), self._thick * 0.24, Qt.SolidLine, Qt.RoundCap))
            p.drawArc(box.adjusted(-g, -g, g, g), 90 * 16, -max(1, int(round(self._ratio * 360 * 16))))
        f = QFont(self.font())
        f.setPointSizeF(_pt(self._pt_size))
        f.setBold(True)
        p.setFont(f)
        p.setPen(QColor(self._ink))
        p.drawText(self.rect(), Qt.AlignCenter, self.text)


class _CatCard(QFrame):
    """전체 화면의 세부항목 카드: 이름 · 남은 돈(크게) · 항목 수 | 원 그래프. 누르면 그 세부항목으로."""
    clicked = pyqtSignal()
    menuRequested = pyqtSignal(QPoint)

    def __init__(self, cat, items):
        super().__init__()
        self.setObjectName('CatCard')
        self.setCursor(Qt.PointingHandCursor)
        excluded = bool(cat.get('excluded'))
        budget, spent = sum(i['budget'] for i in items), sum(i['spent'] for i in items)
        h = QHBoxLayout(self)
        h.setContentsMargins(px(20), px(16), px(20), px(16))
        h.setSpacing(px(12))
        v = QVBoxLayout()
        v.setSpacing(px(4))
        self.lbl_name = QLabel(cat['name'])
        self.lbl_name.setObjectName('CardName')
        self.lbl_name.setWordWrap(True)
        self.lbl_money = QLabel(f'{_fmt(budget - spent)}원')
        self.lbl_money.setObjectName('CardMoney')
        self.lbl_money.setToolTip(f'남은 돈 · 예산 {_fmt(budget)}원 중 {_fmt(spent)}원 썼어요')
        n = {'over': 0, 'warn': 0}
        for i in items:
            st = _state(i['budget'], i['spent'], i['completed'])
            if st in n:
                n[st] += 1
        info = f'항목 {len(items)}개' if items else '아직 항목이 없어요'
        if n['over']:
            info += f' · <b style="color:{C.OVER_TEXT}">초과 {n["over"]}건</b>'
        if n['warn']:
            info += f' · <b style="color:{C.WARN_TEXT}">거의 다 씀 {n["warn"]}건</b>'
        if excluded:
            info += ' · 합계 제외'
        self.lbl_info = QLabel(info)
        self.lbl_info.setObjectName('Small')
        self.lbl_info.setTextFormat(Qt.RichText)
        self.lbl_info.setAttribute(Qt.WA_TransparentForMouseEvents)   # 색 글자(RichText) 라벨은 클릭을 삼켜 카드가 안 눌린다
        self.lbl_info.setWordWrap(True)
        if excluded:                                  # 전체 합계에 안 들어가는 세부항목은 흐리게
            for lb in (self.lbl_name, self.lbl_money):
                lb.setStyleSheet(f'color: {C.FAINT};')
        elif spent > budget:
            self.lbl_money.setStyleSheet(f'color: {C.OVER_TEXT};')
        v.addStretch(1)
        for lb in (self.lbl_name, self.lbl_money, self.lbl_info):
            v.addWidget(lb)
        v.addStretch(1)
        h.addLayout(v, 1)
        self.ring = _Ring(80, 10, 12.5)
        self.ring.set_values(budget, spent, faint=excluded)
        h.addWidget(self.ring, 0, Qt.AlignVCenter)

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.LeftButton and self.rect().contains(e.pos()):
            self.clicked.emit()

    def contextMenuEvent(self, e):
        self.menuRequested.emit(e.globalPos())
        e.accept()


class _CardGrid(QWidget):
    """카드를 창 폭에 맞춰 한 줄에 1 · 2 · 3장씩."""
    CARD_MIN = 320                                    # 카드가 이보다 좁아지면 한 줄에 한 장 덜 놓음
    MAX = 3

    def __init__(self, cards):
        super().__init__()
        self.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        self.cards = cards
        self.columns = 0
        self._grid = QGridLayout(self)
        self._grid.setContentsMargins(0, 0, 0, 0)
        self._grid.setSpacing(px(12))
        self._place(2)

    def _place(self, n):
        if n == self.columns:
            return
        self.columns = n
        for c in self.cards:
            self._grid.removeWidget(c)
        for i, c in enumerate(self.cards):
            self._grid.addWidget(c, i // n, i % n)
        for k in range(self.MAX):
            self._grid.setColumnStretch(k, 1 if k < n else 0)

    def minimumSizeHint(self):                        # 두 장 폭을 최소로 잡으면 좁은 창에서 잘린다
        return QSize(0, super().minimumSizeHint().height())

    def resizeEvent(self, e):
        super().resizeEvent(e)
        gap = self._grid.spacing()
        self._place(max(1, min(self.MAX, (self.width() + gap) // (_sz(self.CARD_MIN) + gap))))


class _Head(QWidget):
    """왼쪽 내용(content) + 오른쪽 단추(chips). 글자가 커서 한 줄에 다 안 들어가면 단추를 아래 줄로."""

    def __init__(self):
        super().__init__()
        self.content, self.chips = QWidget(), QWidget()
        self._grid = QGridLayout(self)
        self._grid.setContentsMargins(px(12), 0, px(4), px(4))
        self._grid.setSpacing(px(8))
        self._grid.setColumnStretch(0, 1)
        self._grid.addWidget(self.content, 0, 0)
        self._below = None
        self.fit()

    def minimumSizeHint(self):
        return QSize(0, super().minimumSizeHint().height())

    def fit(self):
        need = self.content.sizeHint().width() + self.chips.sizeHint().width() + px(24)
        below = need > self.width()
        if below != self._below:
            self._below = below
            self._grid.removeWidget(self.chips)
            self._grid.addWidget(self.chips, *((1, 0) if below else (0, 1)),
                                 Qt.AlignVCenter | (Qt.AlignLeft if below else Qt.AlignRight))

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self.fit()


class _TodoRow(QFrame):
    """「확인이 필요해요」 한 줄. 누르면 그 항목으로."""
    clicked = pyqtSignal()

    def __init__(self, item, cat_name):
        super().__init__()
        self.setObjectName('TodoRow')
        self.setCursor(Qt.PointingHandCursor)
        h = QHBoxLayout(self)
        h.setContentsMargins(px(8), px(5), px(8), px(5))
        h.setSpacing(px(8))
        self.lbl_name = QLabel(item['description'])
        self.lbl_name.setMinimumWidth(px(40))
        self.lbl_name.setToolTip(item['description'])
        cat = QLabel(cat_name)
        cat.setObjectName('Small')
        cat.setMinimumWidth(1)
        self.lbl_left = QLabel(_left_text(item['budget'], item['spent']))
        self.lbl_left.setStyleSheet(
            f"color: {_money_color(_state(item['budget'], item['spent']))}; font-weight: 700;")
        h.addWidget(self.lbl_name)
        h.addWidget(cat)
        h.addStretch(1)
        h.addWidget(self.lbl_left)

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.LeftButton and self.rect().contains(e.pos()):
            self.clicked.emit()


_IMAGE_EXTS = ('.png', '.jpg', '.jpeg', '.bmp', '.gif')
_IMAGE_METHOD = {
    'ai-image': 'AI가 이미지를 읽어 정리',
    'ai-text': 'PC 글자 인식 + AI 정리',
    'ocr': 'PC 글자 인식 (AI 없음) — 숫자를 꼭 확인하세요',
}


class _ElideLabel(QLabel):
    """자리가 모자라면 끝을 '…'로 줄여 보여 주는 한 줄 글 (글자를 크게 해도 단추를 밀어내지 않게)."""

    def __init__(self, *a):
        super().__init__(*a)
        self._full = ''
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)

    def setText(self, text):
        self._full = text or ''
        self.setToolTip(self._full)
        self._elide()

    def sizeHint(self):
        sh = super().sizeHint()
        return QSize(self.fontMetrics().horizontalAdvance(self._full) + 4, sh.height())

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._elide()

    def changeEvent(self, e):
        super().changeEvent(e)
        if e.type() in (QEvent.FontChange, QEvent.StyleChange):
            self._elide()

    def _elide(self):
        QLabel.setText(self, self.fontMetrics().elidedText(self._full, Qt.ElideRight, max(0, self.width())))


class BudgetWindow(QMainWindow):
    def __init__(self, parent=None):
        super().__init__(parent)
        _load_pretendard()
        self.categories = []
        self.items = []
        self.groups = []
        self._overview_scope = None       # 원가통계비목별 합계 범위 (None이면 전체 합계)
        self.active_tab = 'ALL'          # 'ALL' · 세부항목 id · ('G', 그룹 id)
        self._items_by_id = {}
        self._row_refs = {}
        self._sec_refs = {}
        self._nav_refs = {}
        self._show_done = set()           # 완료 항목을 펼쳐 둔 세부항목 (기본은 접음)
        self._cost_filter = {}            # 세부항목별로 골라 본 원가통계비목 (없으면 전부)
        self._search = ''                 # 찾기 칸 글자 (산출내역 · 비목 · 내역)
        self._quick = None                # 빠른 보기: None · 'warn'(거의 다 씀) · 'over'(초과)
        self._sort_rem = self._load_flag('budget_sort_rem')   # 남은 돈 많은 순
        self._home = False                # 전체를 카드로 보여 주는 중인가 (찾기 · 모아 보기 때는 항목 목록)
        self._cards = {}                  # 세부항목 id → 전체 화면 카드
        self._todo_all = False            # 「확인이 필요해요」를 모두 펼쳤는가
        self._overview_chips = {}
        self._img_worker = None
        self._ask_worker = None
        self._ask_history = []            # [(질문, 답)] — 이어지는 질문에 쓰려고 최근 것만
        self._ask_q = ''
        self._expenses_by_item = {}       # 항목별 사용 내역 (최근 날짜 먼저)
        self._expense_ui = {}             # 이번 창을 여는 동안만 기억: 펼침 · 더 보기 (창을 닫으면 사라짐)
        self._restore_window_state()
        self.text_size = apply_text_size(current_text_size())   # 기본 ~ 아주 크게 (⋯ → 글자 크기)
        if current_design() != 'base':             # 디자인은 하나로 (예전 사무형을 고른 PC도 기본으로)
            try:
                from db import set_setting
                set_setting(DESIGN_KEY, 'base')
            except Exception:
                pass
        self.design = apply_design('base')
        self._show_costs = self._load_show_costs()   # 원가통계비목 칩 (▦ 비목별 보기) — 기본 숨김
        self._undo = None                 # Ctrl+Z: 방금 넣은 · 지운 지출 하나
        from ui.native_frame import CAPTION_HIDDEN
        self._caption_hidden = CAPTION_HIDDEN      # Windows: 제목표시줄을 숨기고 머리줄이 대신 (달력 · 공문 작성과 같게)
        if self._caption_hidden:
            self.setWindowFlags(self.windowFlags() | Qt.FramelessWindowHint)
        self._init_ui()
        from PyQt5.QtWidgets import QShortcut
        self._undo_key = QShortcut(QKeySequence.Undo, self, self._do_undo)   # 입력 칸 안에서는 그 칸의 되돌리기
        self._find_key = QShortcut(QKeySequence.Find, self, self._focus_search)
        self._apply_ai_btn()
        from ui import ai_connect
        ai_connect.on_change(self._on_ai_changed)   # 공문 작성 창에서 바꿔도 바로 맞춤
        self.refresh()
        keep_light(self)  # 예산 창은 라이트 전용 (다크 테마에서도 원래 모습 유지)
        if self._caption_hidden:                   # 띄우기 전에 끝내야 기본 모양 창이 잠깐 보이지 않음
            from ui.native_frame import setup_native_frame
            self.winId()
            setup_native_frame(self)
        from ui import win_identity
        win_identity.apply(self, 'budget')         # 작업 표시줄 아이콘 ㅇㅅ (공문 · 업무창과 따로)

    # ── Windows 제목표시줄 숨기기 (ui/native_frame) ─────────────────
    def nativeEvent(self, event_type, message):
        if getattr(self, '_caption_hidden', False) and event_type == b'windows_generic_MSG':
            try:
                from ui.native_frame import caption_native_event
                r = caption_native_event(self, message)
            except Exception:
                r = None
            if r is not None:
                return True, r
        return super().nativeEvent(event_type, message)

    def _is_caption_point(self, pos) -> bool:
        """머리줄 빈 곳(단추 · 글이 아닌 곳)이면 Windows 제목표시줄처럼 (끌기 · 더블클릭 최대화)."""
        hdr = getattr(self, '_header', None)
        if hdr is None or not hdr.isVisible():
            return False
        top = hdr.mapTo(self, hdr.rect().bottomLeft()).y()
        if pos.y() > top:
            return False
        w = self.childAt(pos)
        while w is not None and w is not self:
            if isinstance(w, (QPushButton, QLineEdit)):
                return False
            w = w.parentWidget()
        return True

    # ── UI 구성 ────────────────────────────────────────────────────
    def _init_ui(self):
        self.setWindowTitle('예산 관리')
        _set_min(self, 1000 * _TEXT_SCALE, 600)              # 글자를 키우면 창 최소 너비도 같은 비율로
        self.setStyleSheet(STYLE)
        self.setAcceptDrops(True)

        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # 머리줄: 제목 · 안내 글 | [가져오기] [⋯] ─ ✕  (Windows 제목표시줄 대신 — 빈 곳을 끌어 옮기기)
        self._header = QWidget()
        self._header.setObjectName('Header')
        header = QHBoxLayout(self._header)
        header.setContentsMargins(px(22), px(9), px(14) if self._caption_hidden else px(22), px(9))     # 머리줄 바탕은 창 끝까지
        header.setSpacing(px(8))
        tb = QHBoxLayout()
        tb.setSpacing(px(10))
        title = QLabel('예산 관리')
        title.setObjectName('Title')
        self.lbl_meta = _ElideLabel()
        self.lbl_meta.setObjectName('Meta')
        tb.addWidget(title)
        tb.addWidget(self.lbl_meta, 1, Qt.AlignBottom)
        header.addLayout(tb, 1)
        header.addStretch()

        self.btn_import = QPushButton('가져오기')
        self.btn_import.setIcon(qta.icon('ph.file-arrow-down', color=C.MUTED))
        self.btn_import.setIconSize(QSize(_isz(13), _isz(13)))
        self.btn_import.setToolTip('엑셀 파일, 엑셀에서 복사한 표, 예산 화면 캡처를 가져와 세부항목별로 정리')
        self.btn_import.clicked.connect(lambda: self._exec_menu(self._import_menu(), self.btn_import))
        self.btn_manage = QPushButton('세부항목 관리')
        self.btn_manage.setIcon(qta.icon('ph.folder-open', color=C.MUTED))
        self.btn_manage.setIconSize(QSize(_isz(11), _isz(11)))
        self.btn_manage.setToolTip('세부항목을 만들고 이름을 바꾸거나 지웁니다')
        self.btn_manage.clicked.connect(lambda: self._open_category_manager())
        self.btn_more = QPushButton()
        self.btn_more.setObjectName('IconBtn')
        self.btn_more.setIcon(qta.icon('ph.dots-three-bold', color=C.MUTED))
        self.btn_more.setFixedSize(_sz(34), _sz(34))
        self.btn_more.setToolTip('원가통계비목 목록 · 전체 지우기')
        self.btn_more.clicked.connect(lambda: self._exec_menu(self._more_menu(), self.btn_more))
        # AI 연결 (공문 작성 창과 같은 메뉴 · 같은 설정)
        self.btn_ai = QPushButton()
        self.btn_ai.setIconSize(QSize(_isz(9), _isz(9)))
        self.btn_ai.setToolTip('AI 연결 바꾸기')
        self.btn_ai.clicked.connect(lambda: self._ai_menu())
        for b in (self.btn_ai, self.btn_import, self.btn_manage):
            b.setFixedHeight(_sz(34))
            b.setCursor(Qt.PointingHandCursor)
        self.btn_manage.setParent(self)              # 머리줄에서 뺌 → ⋯ 메뉴 「세부항목 관리…」
        self.btn_manage.hide()
        self.btn_import.setObjectName('Round')
        self.btn_more.setObjectName('Round')
        self.btn_more.setStyleSheet('QPushButton { padding: 0; }')
        self.btn_ai.setObjectName('Round')
        header.addWidget(self.btn_import)
        header.addWidget(self.btn_more)
        self.win_btns = []
        if self._caption_hidden:                     # ─ ✕ (Windows 제목표시줄을 숨겼을 때만)
            header.addSpacing(px(6))
            for icon, tip, slot, name in (('ph.minus', '최소화', self.showMinimized, 'WinBtn'),
                                          ('ph.x', '닫기', self.close, 'WinClose')):
                b = QPushButton()
                b.setObjectName('WinBtn')
                if name == 'WinClose':
                    b.setProperty('close', True)
                b.setIcon(qta.icon(icon, color=C.MUTED, color_active='white' if name == 'WinClose' else C.TEXT))
                b.setIconSize(QSize(_isz(14), _isz(14)))
                b.setFixedSize(_sz(32), _sz(28))
                b.setToolTip(tip)
                b.setCursor(Qt.PointingHandCursor)
                b.clicked.connect(slot)
                header.addWidget(b)
                self.win_btns.append(b)
        root.addWidget(self._header)
        inner = QVBoxLayout()                        # 머리줄 아래는 양옆에 여백
        inner.setContentsMargins(px(22), px(8), px(22), px(14))
        inner.setSpacing(px(12))
        root.addLayout(inner, 1)

        # 본문: 왼쪽 세부항목 목록 | 오른쪽 (머리 · 찾기 한 줄 · 내용)
        self.body = QWidget()
        bl = QHBoxLayout(self.body)
        bl.setContentsMargins(0, px(6), 0, 0)
        bl.setSpacing(px(22))
        self.nav_card = QFrame()
        self.nav_card.setObjectName('Card')
        self.nav_card.setProperty('nav', 'true')          # 사무형에서는 진한 바탕
        self.nav_card.setFixedWidth(_sizes()['nav_w'])
        nl = QVBoxLayout(self.nav_card)
        nl.setContentsMargins(0, 0, 0, 0)
        nav_scroll = QScrollArea()
        nav_scroll.setWidgetResizable(True)
        nav_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        nav_box = QWidget()
        self.nav_layout = QVBoxLayout(nav_box)
        self.nav_layout.setContentsMargins(0, 0, 0, 0)
        self.nav_layout.setSpacing(px(3))
        nav_scroll.setWidget(nav_box)
        nl.addWidget(nav_scroll, 1)
        bl.addWidget(self.nav_card)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.scroll.verticalScrollBar().valueChanged.connect(self._schedule_save)   # 보던 자리 기억
        self.sections_container = QWidget()
        self.sections_layout = QVBoxLayout(self.sections_container)
        self.sections_layout.setContentsMargins(0, 0, px(4), 0)
        self.sections_layout.setSpacing(px(12))
        self.scroll.setWidget(self.sections_container)
        right = QVBoxLayout()
        right.setContentsMargins(0, 0, 0, 0)
        right.setSpacing(px(12))
        right.addWidget(self._make_head())
        right.addLayout(self._make_tools())
        right.addWidget(self.scroll, 1)
        bl.addLayout(right, 1)
        inner.addWidget(self.body, 1)

        self.empty = self._make_empty()
        inner.addWidget(self.empty, 1)

        self.ask_card = self._make_ask_panel()
        inner.addWidget(self.ask_card)

    def _make_head(self):
        """오른쪽 맨 위: 전체면 총액 · 잔액만 가볍게, 세부항목(그룹)이면 원 그래프 · 「○원 남았어요」.
        오른쪽 끝에는 [초과 n건] [거의 다 씀 n건] — 누르면 그 항목만 모아 보기."""
        self.head = head = _Head()
        h = QHBoxLayout(head.content)
        h.setContentsMargins(0, 0, 0, 0)

        self.summary = QWidget()                      # 전체
        sl = QHBoxLayout(self.summary)
        sl.setContentsMargins(0, 0, 0, 0)
        sl.setSpacing(px(44))
        self.stat = {}
        for key, text in (('budget', '총액'), ('remaining', '잔액')):
            box = QVBoxLayout()
            box.setSpacing(px(2))
            cap = QLabel(text)
            cap.setObjectName('Small')
            self.stat[key] = QLabel('0원')
            self.stat[key].setObjectName('StatValue')
            box.addWidget(cap)
            box.addWidget(self.stat[key])
            sl.addLayout(box)
            if key == 'budget':
                self.lbl_total_cap = cap
        sl.addStretch(1)
        h.addWidget(self.summary)

        self.detail = QWidget()                       # 세부항목 하나 · 그룹
        dl = QHBoxLayout(self.detail)
        dl.setContentsMargins(0, 0, 0, 0)
        dl.setSpacing(px(20))
        self.ring = _Ring(96, 12, 15.5)
        dl.addWidget(self.ring, 0, Qt.AlignVCenter)
        tv = QVBoxLayout()
        tv.setSpacing(px(2))
        self.lbl_name = QLabel()
        self.lbl_name.setObjectName('CardName')
        self.lbl_name.setWordWrap(True)
        self.lbl_left = QLabel()
        self.lbl_left.setObjectName('HeadMoney')
        self.lbl_left.setWordWrap(True)
        self.lbl_used = QLabel()
        self.lbl_used.setObjectName('Muted')
        self.lbl_used.setWordWrap(True)
        tv.addStretch(1)
        for lb in (self.lbl_name, self.lbl_left, self.lbl_used):
            tv.addWidget(lb)
        tv.addStretch(1)
        dl.addLayout(tv, 1)
        h.addWidget(self.detail)

        ch = QHBoxLayout(head.chips)
        ch.setContentsMargins(0, 0, 0, 0)
        ch.setSpacing(px(8))
        self.quick_btns = {}
        for key, name, tip in (('over', 'ChipOver', '예산보다 많이 쓴 항목만 보기'),
                               ('warn', 'ChipWarn', f'{WARN_PCT}% 이상 쓴 항목만 보기')):
            b = QPushButton()
            b.setObjectName(name)
            b.setCheckable(True)
            b.setChecked(self._quick == key)
            b.setCursor(Qt.PointingHandCursor)
            b.setToolTip(tip + ' (다시 누르면 전부)')
            b.clicked.connect(lambda on, k=key: self._set_quick(k if on else None))
            b.setFixedHeight(2 * _sz(14) + 2)            # 둥근 끝(반지름)이 높이의 절반을 넘으면 네모로 그려진다
            ch.addWidget(b)
            self.quick_btns[key] = b
        return head

    def _make_tools(self):
        """찾기 칸 (Ctrl+F) · [보기 ▾] ……… 전체: [남은 돈 정리] / 세부항목: [＋ 항목 추가]"""
        tools = QHBoxLayout()
        tools.setContentsMargins(0, 0, px(4), 0)
        tools.setSpacing(px(8))
        self.search = QLineEdit()
        self.search.setObjectName('Search')
        self.search.setPlaceholderText('찾기 (Ctrl+F)')
        self.search.setToolTip('산출내역 · 비목 · 내역으로 찾기 (Esc로 지우기)')
        self.search.setClearButtonEnabled(True)
        self.search.addAction(qta.icon('ph.magnifying-glass', color=C.FAINT), QLineEdit.LeadingPosition)
        self.search.setFixedHeight(_sz(32))
        self.search.setMinimumWidth(px(150))
        self.search.setMaximumWidth(_sz(230))
        self.search.setText(self._search)
        self.search.textChanged.connect(self._on_search)
        tools.addWidget(self.search, 20)

        def button(text, icon, tip, slot):
            b = QPushButton(text)
            b.setObjectName('Toggle')
            b.setIcon(qta.icon(icon, color=C.SOFT_TEXT))
            b.setIconSize(QSize(_isz(12), _isz(12)))
            b.setFixedHeight(_sz(32))
            b.setCursor(Qt.PointingHandCursor)
            b.setToolTip(tip)
            b.clicked.connect(slot)
            return b
        self.btn_view = button('보기', 'ph.caret-down-bold', '남은 돈 많은 순 · 비목별 보기',
                               lambda: self._exec_menu(self._view_menu(), self.btn_view))
        self.btn_view.setLayoutDirection(Qt.RightToLeft)        # 아이콘을 글자 오른쪽에
        tools.addWidget(self.btn_view)
        self.lbl_found = QLabel()
        self.lbl_found.setObjectName('Muted')
        tools.addWidget(self.lbl_found)
        tools.addStretch(1)
        self.btn_leftover = button('남은 돈 정리', 'ph.wallet',
                                   '아직 다 쓰지 않은 항목을 남은 돈이 많은 순으로 모아 봐요 (학기말 소진 계획)',
                                   lambda: self._open_leftover())
        self.btn_add = button('항목 추가', 'ph.plus-bold', '이 세부항목에 항목을 더해요', lambda: self._open_add_item())
        tools.addWidget(self.btn_leftover)
        tools.addWidget(self.btn_add)
        return tools

    def _view_menu(self):
        m = self._menu()
        for text, on, slot in (('남은 돈 많은 순', self._sort_rem, self._set_sort_rem),
                               ('비목별 보기', self._show_costs, self._set_show_costs)):
            a = m.addAction(text)
            a.setCheckable(True)
            a.setChecked(on)
            a.toggled.connect(slot)
        return m

    # ── AI에게 묻기 ────────────────────────────────────────────────
    def _make_ask_panel(self):
        card = QFrame()
        card.setObjectName('Card')
        card.setProperty('soft', 'true')
        v = QVBoxLayout(card)
        v.setContentsMargins(px(14), px(6), px(8), px(6))
        v.setSpacing(px(6))

        self.ask_answer = QTextBrowser()
        self.ask_answer.setObjectName('Answer')
        self.ask_answer.setOpenLinks(False)
        self.ask_answer.hide()
        v.addWidget(self.ask_answer)

        # AI 제안 확인 칸 (AI 대화 창 · 공문 작성 창과 같은 기능 목록 · 같은 모양)
        from ui.ai_confirm import AiConfirmPanel
        self.ask_confirm = AiConfirmPanel(self._ai_app, self._ai_say, on_done=lambda: self.refresh())
        v.addWidget(self.ask_confirm)

        # 한 줄: 💬 AI에게 묻기 [입력칸 ……] 상태 · 되돌리기 · 보내기
        row = QHBoxLayout()
        row.setSpacing(px(8))
        icon = QLabel()
        icon.setPixmap(qta.icon('ph.chat-circle-dots', color=C.AI).pixmap(_sz(14), _sz(14)))
        title = QLabel('AI에게 묻기')
        title.setObjectName('AskTitle')
        self.quick_buttons = []           # 빠른 질문 버튼은 없앰 (AI 대화 창과 같게)
        self.ask_input = QLineEdit()
        self.ask_input.setFixedHeight(_sz(32))
        self.ask_input.setStyleSheet(_scale_qss('QLineEdit { border: none; background: transparent; padding: 0 4px; }'))
        self.ask_input.returnPressed.connect(lambda: self._ask(self.ask_input.text()))
        self.ask_status = QLabel()
        self.ask_status.setObjectName('Muted')
        self.btn_undo_apply = QPushButton('되돌리기')
        self.btn_undo_apply.setObjectName('QuickBtn')
        self.btn_undo_apply.setCursor(Qt.PointingHandCursor)
        self.btn_undo_apply.setToolTip('방금 [넣기]·[지우기]로 한 일을 전으로 되돌립니다')
        self.btn_undo_apply.clicked.connect(self._undo_apply)
        self.btn_undo_apply.hide()
        self.ask_send = QPushButton()
        self.ask_send.setObjectName('Primary')
        self.ask_send.setIcon(qta.icon('ph.paper-plane-right', color='white'))
        self.ask_send.setFixedSize(_sz(36), _sz(30))
        self.ask_send.setToolTip('보내기 (Enter)')
        self.ask_send.setCursor(Qt.PointingHandCursor)
        self.ask_send.clicked.connect(lambda: self._ask(self.ask_input.text()))
        row.addWidget(icon)
        row.addWidget(title)
        row.addWidget(self.ask_input, 1)
        row.addWidget(self.ask_status)
        row.addWidget(self.btn_undo_apply)
        self.btn_ai.setFixedHeight(_sz(30))
        row.addWidget(self.btn_ai)                       # AI 연결 (머리줄에서 옮김)
        row.addWidget(self.ask_send)
        v.addLayout(row)
        return card

    def _ai_ready(self):
        try:
            from ai_client import load_ai_mode
            return load_ai_mode() != 'none'
        except Exception:
            return False

    # ── AI 연결 버튼 ───────────────────────────────────────────────
    def _apply_ai_btn(self):
        from ui import ai_connect
        try:
            text, state = ai_connect.status()
        except Exception:
            text, state = 'AI 꺼짐 · 연결하기', 'off'
        icon, color = {'on': ('ph.circle-fill', '#16A34A'), 'legacy': ('ph.warning-circle-fill', '#D97706')}.get(
            state, ('ph.circle-fill', C.FAINT))
        if state == 'off':                     # 꺼져 있으면 누를 수 있는 단추로 보이게
            self.btn_ai.setText('AI 연결하기')
            self.btn_ai.setIcon(qta.icon('ph.sparkle', color=C.AI))
            self.btn_ai.setIconSize(QSize(_isz(12), _isz(12)))
            self.btn_ai.setStyleSheet(f'QPushButton {{ color: {C.AI}; }}')
            return
        self.btn_ai.setStyleSheet('')
        self.btn_ai.setText(text)
        self.btn_ai.setIcon(qta.icon(icon, color=color))
        self.btn_ai.setIconSize(QSize(_isz(12), _isz(12)) if state == 'legacy' else QSize(_isz(9), _isz(9)))

    def _ai_menu(self):
        from ui import ai_connect
        choice = ai_connect.show_menu(self, self.btn_ai, STYLE)
        if choice == 'none':
            ai_connect.turn_off()
        elif choice:
            ai_connect.connect(self, choice)

    def _on_ai_changed(self):
        try:
            self._apply_ai_btn()
            self._update_ask_enabled()
        except RuntimeError:          # 이미 닫힌 창
            pass

    def _update_ask_enabled(self):
        busy = self._ask_worker is not None and self._ask_worker.isRunning()
        ready = self._ai_ready()
        for w in [self.ask_send] + self.quick_buttons:
            w.setEnabled(ready and not busy)
        self.ask_input.setEnabled(not busy)            # AI가 꺼져 있어도 /clear는 되게
        self.ask_input.setPlaceholderText(
            '예산에 대해 묻거나 지시하세요 — 예: 협의회비 잔액 30만원으로 맞춰줘 · /clear 대화 지우기'
            if ready else 'AI가 꺼져 있어요 — 오른쪽 [AI 연결하기]를 누르면 쓸 수 있어요')

    def _ai_app(self):
        from ui.ai_app import AppAdapter
        return AppAdapter(on_clear=self._clear_ask)

    def _ai_say(self, text, undo=False):
        self.ask_status.setText(text)
        self.btn_undo_apply.setVisible(bool(undo) and self.ask_confirm.can_undo())

    def _ask(self, question):
        q = (question or '').strip()
        if not q or (self._ask_worker is not None and self._ask_worker.isRunning()):
            return
        if q.startswith('/'):                          # 입력칸 명령 (AI에게 보내지 않음)
            self.ask_input.clear()
            if q.lower() == '/clear':
                self._clear_ask()
            else:
                self.ask_status.setText(f'모르는 명령이에요: {q} — /clear(대화 지우기)만 쓸 수 있어요.')
            return
        if not self._ai_ready():
            self.ask_status.setText('AI가 꺼져 있어요 — 오른쪽 [AI 연결하기]를 눌러 연결하세요.')
            return
        import ai_actions
        self._ask_q = q
        self.ask_input.clear()
        self._hide_proposal()
        self._set_answer(f'Q. {q}\n\n생각하는 중…')
        self.ask_status.setText('AI가 보는 중…')
        ctx = ai_actions.build_state(self._ai_app())
        w = ai_actions.AskWorker(q, ctx, self._ask_history)
        w.done.connect(self._on_ask_done)
        w.failed.connect(self._on_ask_failed)
        self._ask_worker = w
        w.finished.connect(self._update_ask_enabled)
        w.start()
        self._update_ask_enabled()

    def _on_ask_done(self, reply, masked):
        answer = reply.get('answer') or ''
        self._ask_history = (self._ask_history + [(self._ask_q, answer)])[-2:]
        text = f'Q. {self._ask_q}\n\n{answer}'
        if masked:
            try:
                from privacy import describe
                text += f'\n\n🛡 개인정보 {describe(masked)}을(를) 가리고 보냈어요.'
            except Exception:
                pass
        self.ask_status.setText('')
        done = self.ask_confirm.show_reply(reply)
        if done:
            text += '\n\n' + ' · '.join(done) + ' 했어요.'
        self._set_answer(text)

    def _on_ask_failed(self, msg):
        self._set_answer(f'Q. {self._ask_q}\n\n⚠ {msg}')
        self.ask_status.setText('')

    def _clear_ask(self):
        """/clear: 답 칸 · 이전 질문 기억 · 넣기 확인 칸 지우기 (넣은 예산은 그대로)."""
        self._ask_history = []
        self._ask_q = ''
        self._hide_proposal()
        self.ask_answer.clear()
        self.ask_answer.hide()
        self.ask_status.setText('대화를 지웠어요.')

    def _set_answer(self, text):
        """답 칸: 글 길이에 맞춰 높이를 정하되 170px까지 (넘으면 스크롤)."""
        a = self.ask_answer
        a.setPlainText(text)
        a.show()
        doc = a.document()
        doc.setTextWidth(max(200, a.viewport().width() or self.width() - 90))
        a.setFixedHeight(int(min(px(170), max(px(52), doc.size().height() + px(20)))))

    # ── 말로 지출 입력: AI가 제안 → [넣기]를 눌러야 반영 ─────────────
    def _hide_proposal(self):
        self.ask_confirm.hide_changes()
        self.ask_confirm.hide_deletes()

    def _undo_apply(self):
        self.ask_confirm.undo()
        self.btn_undo_apply.hide()

    def _make_empty(self):
        card = QFrame()
        card.setObjectName('Card')
        v = QVBoxLayout(card)
        v.setContentsMargins(px(40), px(40), px(40), px(40))
        v.setSpacing(px(10))
        v.addStretch()
        icon = QLabel()
        icon.setPixmap(qta.icon('ph.file-arrow-down', color=C.BORDER_HI).pixmap(_sz(44), _sz(44)))
        icon.setAlignment(Qt.AlignCenter)
        t = QLabel('예산 자료를 가져오세요')
        t.setObjectName('EmptyTitle')
        t.setAlignment(Qt.AlignCenter)
        s = QLabel('사업관리카드 엑셀 파일을 이 창에 끌어다 놓거나,\n'
                   '예산 화면을 캡처해 붙여넣으면([가져오기] → 붙여넣기 또는 Ctrl+V) 세부항목별로 정리해 드려요.')
        s.setObjectName('Muted')
        s.setAlignment(Qt.AlignCenter)
        row = QHBoxLayout()
        row.addStretch()
        for text, icon_name, fn in (('엑셀 파일 열기', 'ph.file-arrow-up', lambda: self._choose_excel()),
                                    ('붙여넣기', 'ph.clipboard-text', lambda: self._paste()),
                                    ('직접 만들기', 'ph.folder-plus', lambda: self._open_category_manager())):
            b = QPushButton(text)
            b.setIcon(qta.icon(icon_name, color=C.MUTED))
            b.setIconSize(QSize(_isz(13), _isz(13)))
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(fn)
            row.addWidget(b)
        row.addStretch()
        for w in (icon, t, s):
            v.addWidget(w)
        v.addSpacing(px(8))
        v.addLayout(row)
        v.addStretch()
        return card

    # ── 메뉴 ───────────────────────────────────────────────────────
    def _menu(self):
        m = QMenu(self)
        m.setStyleSheet(STYLE)
        return m

    @staticmethod
    def _exec_menu(menu, button):
        menu.exec_(button.mapToGlobal(button.rect().bottomLeft()))

    def _import_menu(self):
        m = self._menu()
        m.addAction(qta.icon('ph.file-arrow-up', color=C.MUTED), '엑셀 파일 열기…', lambda: self._choose_excel())
        a = m.addAction(qta.icon('ph.clipboard-text', color=C.MUTED), '붙여넣기 — 엑셀 표 또는 캡처 이미지\tCtrl+V',
                        lambda: self._paste())
        a.setEnabled(self._clipboard_kind() is not None)
        return m

    def _more_menu(self):
        m = self._menu()
        m.addAction(qta.icon('ph.folder-open', color=C.MUTED), '세부항목 관리…', lambda: self._open_category_manager())
        m.addAction('원가통계비목 목록…', lambda: _CostTypeDialog(self).exec_())
        a = m.addAction(qta.icon('ph.file-arrow-up', color=C.MUTED), '엑셀로 내보내기…', lambda: self._export_excel())
        a.setEnabled(bool(self.items))
        m.addSeparator()
        tm = m.addMenu('글자 크기')
        tm.setStyleSheet(STYLE)
        for key, (label, _scale) in TEXT_SIZES.items():
            act = tm.addAction(label, lambda k=key: self.set_text_size(k))
            act.setCheckable(True)
            act.setChecked(key == self.text_size)
        m.addAction('화면 배치 기본값으로', lambda: self.reset_layout())
        m.addSeparator()
        a = m.addAction('전체 지우기…', lambda: self._reset_all())
        a.setEnabled(bool(self.categories or self.items))
        return m

    def set_design(self, name):
        """디자인 바꾸기: 색표를 바꾸고 창 안을 다시 그린다 (보던 세부항목 · 펼침 · 스크롤은 그대로)."""
        if name not in DESIGNS:
            return
        from db import set_setting
        set_setting(DESIGN_KEY, name)
        self.design = apply_design(name)
        self._redraw()

    def set_text_size(self, name):
        """글자 크기 바꾸기 (기본 ~ 아주 크게): 글자와 칸 크기를 다시 재고 창 안을 다시 그린다."""
        if name not in TEXT_SIZES:
            return
        from db import set_setting
        set_setting(TEXT_SIZE_KEY, name)
        self.text_size = apply_text_size(name)
        self._redraw()

    def _redraw(self):
        """창 안을 새로 만든다 (보던 세부항목 · 펼침 · 스크롤 · 적던 질문은 그대로)."""
        pos = self.scroll.verticalScrollBar().value()
        q = self.ask_input.text()
        self.setStyleSheet(STYLE)
        self._init_ui()
        self._apply_ai_btn()
        self.refresh(keep_scroll=False)
        self.ask_input.setText(q)
        keep_light(self)
        from PyQt5.QtCore import QTimer
        QTimer.singleShot(0, lambda: self.scroll.verticalScrollBar().setValue(pos))

    def contextMenuEvent(self, e):
        e.accept()                        # 창 빈 곳 우클릭 메뉴는 없음 (가져오기 · 항목 추가는 위 단추와 [+]로)

    # ── 데이터 새로고침 ────────────────────────────────────────────
    def refresh(self, keep_scroll=True):
        pos = self.scroll.verticalScrollBar().value() if keep_scroll else 0
        self.categories = get_budget_categories()
        self.items = get_budget_items()
        self.groups = get_budget_groups()
        self._items_by_id = {it['id']: it for it in self.items}
        self._expenses_by_item = {}
        for ex in get_budget_expenses():
            self._expenses_by_item.setdefault(ex['item_id'], []).append(ex)
        if not self._tab_exists(self.active_tab):
            self.active_tab = 'ALL'
        has = bool(self.categories)
        self.body.setVisible(has)
        self.empty.setVisible(not has)
        self.ask_card.setVisible(has)
        self._update_ask_enabled()
        self._rebuild_nav()
        self._rebuild_sections()
        self._update_head()
        if keep_scroll:
            self.scroll.verticalScrollBar().setValue(pos)

    def _update_head(self):
        """오른쪽 맨 위(총액 · 잔액 또는 세부항목 원 그래프)와 [초과] [거의 다 씀] 건수."""
        tab = self.active_tab
        home = tab == 'ALL'
        n_ex = len(self._excluded_ids())
        self.lbl_meta.setText('' if self.categories else '세부항목을 가져오거나 직접 만들어 시작하세요')
        self.lbl_total_cap.setText('총액' + (f' (합계 제외 {n_ex}개 뺌)' if n_ex else ''))
        budget, spent = self._sum(self._total_items())
        self.stat['budget'].setText(_won(budget))
        self.stat['remaining'].setText(_won(budget - spent))
        self.stat['remaining'].setStyleSheet(f'color: {C.OVER_TEXT if spent > budget else C.TEXT};')
        for lb in self.stat.values():
            lb.setToolTip(f'집행액 {_fmt(spent)}원')
        if home:
            items = self.items
        else:
            if isinstance(tab, tuple):
                cats = self._group_members(tab[1])
                name = next((g['name'] for g in self.groups if g['id'] == tab[1]), '')
                self.lbl_name.setToolTip('묶인 세부항목: ' + ', '.join(c['name'] for c in cats))
                extra = f'세부항목 {len(cats)}개 묶음'
            else:
                cats = [c for c in self.categories if c['id'] == tab]
                name = cats[0]['name'] if cats else ''
                self.lbl_name.setToolTip('')
                extra = '합계 제외' if cats and cats[0].get('excluded') else ''
            items = self._items_of({c['id'] for c in cats})
            b, s = self._sum(items)
            self.ring.set_values(b, s)
            self.lbl_name.setText(name)
            self.lbl_left.setText(_left_text(b, s))
            self.lbl_left.setStyleSheet(f'color: {C.OVER_TEXT if s > b else C.TEXT};')
            self.lbl_used.setText(f'{_fmt(b)}원 중 {_fmt(s)}원 썼어요' + (f' · {extra}' if extra else ''))
        self.summary.setVisible(home)
        self.detail.setVisible(not home)
        self.btn_leftover.setVisible(home)
        self.btn_add.setVisible(not home)
        for key, text in (('over', '초과'), ('warn', '거의 다 씀')):
            n = sum(1 for it in items if _state(it['budget'], it['spent'], it['completed']) == key)
            self.quick_btns[key].setText(f'{text} {n}건')
            self.quick_btns[key].setChecked(self._quick == key)
            self.quick_btns[key].setVisible(n > 0 or self._quick == key)
        self.head.fit()

    # ── 왼쪽 목록 ──────────────────────────────────────────────────
    def _rebuild_nav(self):
        while self.nav_layout.count():
            w = self.nav_layout.takeAt(0).widget()
            if w:
                w.hide()                  # 숨긴 뒤 떼어야 지우기 전 잠깐 따로 창으로 뜨지 않음
                w.setParent(None)
                w.deleteLater()
        self._nav_refs = {}

        def add(key, nav):
            nav.clicked.connect(lambda k=key: self._set_tab(k))
            nav.menuRequested.connect(lambda pos, k=key: self._nav_menu(k, pos))
            self.nav_layout.addWidget(nav)
            self._nav_refs[key] = nav

        add('ALL', _NavItem('전체', total=True))
        for g in self.groups:
            members = self._group_members(g['id'])
            if not members:
                continue                      # 빈 그룹은 [세부항목 관리]에서만 보임
            gnav = _NavItem(g['name'], group=True, collapsed=bool(g['collapsed']), count=len(members))
            gnav.foldClicked.connect(lambda gid=g['id'], c=bool(g['collapsed']): self._fold_group(gid, not c))
            add(('G', g['id']), gnav)
            if not g['collapsed']:
                for c in members:
                    add(c['id'], _NavItem(c['name'], indent=True, excluded=bool(c.get('excluded'))))
        group_ids = {g['id'] for g in self.groups}
        for c in self.categories:
            if c.get('group_id') not in group_ids:
                add(c['id'], _NavItem(c['name'], excluded=bool(c.get('excluded'))))
        self.nav_layout.addStretch()
        self._update_nav()

    def _update_nav(self):
        for key, nav in self._nav_refs.items():
            if key == 'ALL':
                nav.set_values(*self._sum(self._total_items()))
            elif isinstance(key, tuple):
                ids = {c['id'] for c in self._group_members(key[1])}
                folded = not ids & set(self._nav_refs)             # 접어 두면 안의 점이 안 보이므로 그룹에
                nav.set_values(*self._sum(self._items_of(ids)), over=folded and self._over_count(ids) > 0)
            else:
                nav.set_values(*self._cat_totals(key), over=self._over_count({key}) > 0)
            nav.set_active(key == self.active_tab)

    def _set_tab(self, tab, keep_filter=False):
        """보는 칸 바꾸기. 왼쪽 목록이나 카드를 누르면 찾던 글자 · 모아 보기는 풀고 그 칸을 다 보여 준다."""
        was = self._filtering()
        if not keep_filter:
            self._quick = None
            if self._search:
                self._search = ''
                self.search.blockSignals(True)
                self.search.clear()
                self.search.blockSignals(False)
        if tab == self.active_tab and was == self._filtering():
            return
        self.active_tab = tab
        self._update_nav()
        self._rebuild_sections()
        self._update_head()
        self.scroll.verticalScrollBar().setValue(0)
        self._schedule_save()

    def _show_item(self, item_id):
        """그 항목이 있는 세부항목으로 가서 그 줄이 보이게."""
        item = self._items_by_id.get(item_id)
        if not item:
            return
        self._set_tab(item['category_id'])
        cell = (self._row_refs.get(item_id) or {}).get('desc')
        if cell is not None:
            self.sections_container.adjustSize()
            self.scroll.ensureWidgetVisible(cell)
            cell._table.set_hover_row(cell._row)

    # ── 합계 제외 · 그룹 ───────────────────────────────────────────
    def _tab_exists(self, tab):
        if tab == 'ALL':
            return True
        if isinstance(tab, tuple):
            return bool(self._group_members(tab[1]))
        return tab in {c['id'] for c in self.categories}

    def _excluded_ids(self):
        return {c['id'] for c in self.categories if c.get('excluded')}

    def _total_items(self):
        """전체 합계에 들어가는 항목 (합계에서 뺀 세부항목의 항목은 빼고)."""
        ex = self._excluded_ids()
        return [it for it in self.items if it['category_id'] not in ex]

    def _items_of(self, cat_ids):
        return [it for it in self.items if it['category_id'] in cat_ids]

    @staticmethod
    def _sum(items):
        return sum(it['budget'] for it in items), sum(it['spent'] for it in items)

    def _group_members(self, group_id):
        return [c for c in self.categories if c.get('group_id') == group_id]

    def _fold_group(self, group_id, collapsed):
        set_budget_group_collapsed(group_id, collapsed)
        self.groups = get_budget_groups()
        self._rebuild_nav()

    def _nav_menu(self, key, pos):
        if key == 'ALL':
            return
        m = self._menu()
        if isinstance(key, tuple):
            gid = key[1]
            g = next((g for g in self.groups if g['id'] == gid), None)
            if not g:
                return
            m.addAction('그룹 이름 바꾸기…', lambda: self._rename_group(gid))
            m.addAction('그룹 풀기', lambda: self._delete_group(gid))
        else:
            cat = next((c for c in self.categories if c['id'] == key), None)
            if not cat:
                return
            ex = bool(cat.get('excluded'))
            m.addAction('전체 합계에 넣기' if ex else '전체 합계에서 빼기',
                        lambda: self._set_excluded([key], not ex))
            sub = m.addMenu('그룹으로 옮기기')
            sub.setStyleSheet(STYLE)
            for g in self.groups:
                a = sub.addAction(g['name'], lambda gid=g['id']: self._move_to_group(key, gid))
                a.setCheckable(True)
                a.setChecked(cat.get('group_id') == g['id'])
            if self.groups:
                sub.addSeparator()
            sub.addAction('새 그룹 만들기…', lambda: self._move_to_new_group(key))
            if cat.get('group_id') is not None:
                m.addAction('그룹에서 빼기', lambda: self._move_to_group(key, None))
            m.addSeparator()
            m.addAction('항목 추가…', lambda: self._open_add_item(key))
            m.addAction('세부항목 지우기…', lambda: self._delete_category(key))
        m.exec_(pos)

    def _set_excluded(self, cat_ids, excluded):
        for cid in cat_ids:
            set_budget_category_excluded(cid, excluded)
        self.refresh()

    def _move_to_group(self, cat_id, group_id):
        set_budget_category_group(cat_id, group_id)
        self.refresh()

    def _ask_group_name(self, title, text=''):
        name, ok = QInputDialog.getText(self, title, '그룹 이름', QLineEdit.Normal, text)
        name = (name or '').strip()
        return name if ok and name else None

    def _move_to_new_group(self, cat_id):
        name = self._ask_group_name('새 그룹')
        if not name:
            return
        gid = add_budget_group(name)
        if gid is None:
            gid = next((g['id'] for g in get_budget_groups() if g['name'] == name), None)
        if gid is not None:
            self._move_to_group(cat_id, gid)

    def _rename_group(self, group_id):
        g = next((g for g in self.groups if g['id'] == group_id), None)
        if not g:
            return
        name = self._ask_group_name('그룹 이름 바꾸기', g['name'])
        if not name or name == g['name']:
            return
        if not rename_budget_group(group_id, name):
            QMessageBox.warning(self, '바꾸기 실패', '같은 이름의 그룹이 이미 있어요.')
            return
        self.refresh()

    def _delete_group(self, group_id):
        delete_budget_group(group_id)
        if self.active_tab == ('G', group_id):
            self.active_tab = 'ALL'
        self.refresh()

    # ── 오른쪽 표 ──────────────────────────────────────────────────
    # ── ▦ 비목별 보기 ──────────────────────────────────────────────
    SHOW_COSTS_KEY = 'budget_show_costs'

    @classmethod
    def _load_show_costs(cls):
        try:
            from db import get_setting
            return get_setting(cls.SHOW_COSTS_KEY, '0') == '1'
        except Exception:
            return False

    def _set_show_costs(self, on):
        self._show_costs = bool(on)
        try:
            from db import set_setting
            set_setting(self.SHOW_COSTS_KEY, '1' if on else '0')
        except Exception:
            pass
        if not on:
            self._cost_filter.clear()                # 칩을 숨기면 거르던 것도 풂
        self.refresh()

    def _rebuild_sections(self):
        self._row_refs = {}
        self._sec_refs = {}
        while self.sections_layout.count():
            w = self.sections_layout.takeAt(0).widget()
            if w:
                w.hide()                  # 숨긴 뒤 떼어야 지우기 전 잠깐 따로 창으로 뜨지 않음
                w.setParent(None)
                w.deleteLater()
        self._overview_chips = {}
        self._overview_row = None
        tab = self.active_tab
        self._home = tab == 'ALL' and not self._filtering()
        if tab == 'ALL':
            target = self.categories
            self._overview_scope = None
        elif isinstance(tab, tuple):
            target = self._group_members(tab[1])
            self._overview_scope = {c['id'] for c in target}
        else:
            target = [c for c in self.categories if c['id'] == tab]
        many = tab == 'ALL' or isinstance(tab, tuple)
        if many and self._show_costs and self._overview_items():
            self.sections_layout.addWidget(self._make_cost_overview())
        if self._home:
            self._add_home()
        else:
            for cat in target:
                self.sections_layout.addWidget(self._make_section(cat, self._items_of({cat['id']}), titled=many))
        self.sections_layout.addStretch()
        self._apply_all_filters()

    # ── 전체: 세부항목 카드 + 확인이 필요해요 ──────────────────────
    TODO_SHOW = 5

    def _add_home(self):
        self._cards = {}

        def grid(cats):
            if self._sort_rem:
                cats = sorted(cats, key=lambda c: -(lambda b, s: b - s)(*self._cat_totals(c['id'])))
            cards = []
            for c in cats:
                card = _CatCard(c, self._items_of({c['id']}))
                card.clicked.connect(lambda cid=c['id']: self._set_tab(cid))
                card.menuRequested.connect(lambda pos, cid=c['id']: self._nav_menu(cid, pos))
                self._cards[c['id']] = card
                cards.append(card)
            self.sections_layout.addWidget(_CardGrid(cards))

        def heading(text):
            lb = QLabel(text)
            lb.setObjectName('SectionTitle')
            lb.setContentsMargins(px(4), px(6), 0, 0)
            self.sections_layout.addWidget(lb)
        grouped = set()
        for g in self.groups:
            members = self._group_members(g['id'])
            if members:
                heading(g['name'])
                grid(members)
                grouped |= {c['id'] for c in members}
        rest = [c for c in self.categories if c['id'] not in grouped]
        if rest:
            if grouped:
                heading('그룹 없음')
            grid(rest)
        todo = self._make_todo()
        if todo is not None:
            self.sections_layout.addWidget(todo)

    def _todo_items(self):
        """초과 · 거의 다 쓴 항목 (많이 쓴 것부터)."""
        rows = [it for it in self.items
                if _state(it['budget'], it['spent'], it['completed']) in ('over', 'warn')]
        return sorted(rows, key=lambda it: (it['spent'] <= it['budget'], -_pct(it['spent'], it['budget'])))

    def _make_todo(self):
        rows = self._todo_items()
        if not rows:
            return None
        names = {c['id']: c['name'] for c in self.categories}
        card = QFrame()
        card.setObjectName('Todo')
        v = QVBoxLayout(card)
        v.setContentsMargins(px(12), px(12), px(12), px(10))
        v.setSpacing(0)
        title = QLabel('확인이 필요해요')
        title.setObjectName('CardName')
        title.setContentsMargins(px(8), 0, 0, px(4))
        v.addWidget(title)
        for it in rows if self._todo_all else rows[:self.TODO_SHOW]:
            row = _TodoRow(it, names.get(it['category_id'], ''))
            row.clicked.connect(lambda iid=it['id']: self._show_item(iid))
            v.addWidget(row)
        if len(rows) > self.TODO_SHOW:
            more = QPushButton('접기' if self._todo_all else f'더 보기 ({len(rows) - self.TODO_SHOW}개 더)')
            more.setObjectName('Link')
            more.setCursor(Qt.PointingHandCursor)
            more.setStyleSheet(f'QPushButton {{ padding: {px(5)}px {px(8)}px; }}')
            more.clicked.connect(self._toggle_todo)
            v.addWidget(more, 0, Qt.AlignLeft)
        return card

    def _toggle_todo(self):
        self._todo_all = not self._todo_all
        self.refresh()

    # ── 항목 목록 ──────────────────────────────────────────────────
    def _make_section(self, cat, cat_items, titled):
        """세부항목 하나의 항목 목록. titled면(그룹 · 모아 보기) 위에 이름과 남은 돈 한 줄."""
        card = QFrame()
        card.setObjectName('ListCard')
        card.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)   # 남는 높이로 늘어나지 않게 (찾기로 하나만 남을 때)
        v = QVBoxLayout(card)
        m = 0 if C.OFFICE else px(6)
        v.setContentsMargins(m, m, m, m)
        v.setSpacing(0)
        if titled:
            b, s = self._sum(cat_items)
            hl = QHBoxLayout()
            hl.setContentsMargins(px(12), px(6), px(12), px(4))
            name = QLabel(cat['name'])
            name.setObjectName('SectionTitle')
            name.setWordWrap(True)
            left = QLabel(('합계 제외 · ' if cat.get('excluded') else '') + _left_text(b, s))
            left.setObjectName('Muted')
            left.setToolTip(f'예산 {_fmt(b)}원 · 집행액 {_fmt(s)}원')
            if s > b:
                left.setStyleSheet(f'color: {C.OVER_TEXT}; font-weight: 700;')
            hl.addWidget(name, 1)
            hl.addWidget(left, 0, Qt.AlignVCenter)
            v.addLayout(hl)

        # 원가통계비목이 둘 이상이면 작은 칩 (누르면 그 비목의 줄만 보기)
        chips = {}
        costs = _cost_totals(cat_items)
        if len(costs) > 1 and self._show_costs:
            chip_box = QWidget()
            flow = _FlowLayout(chip_box, spacing=px(5))
            flow.setContentsMargins(px(12), 0 if titled or C.OFFICE else px(8), px(12), px(8))
            for cost, (cb, cs, n) in costs.items():
                b = QPushButton(_cost_chip_text(cost, cb, cs))
                b.setCheckable(True)
                b.setCursor(Qt.PointingHandCursor)
                b.setIcon(_cost_icon(cost))
                b.setIconSize(_cost_icon_size())
                b.setToolTip(_cost_chip_tip(cost, cb, cs, n) + '\n\n누르면 이 비목의 줄만 보여요')
                b.setStyleSheet(_cost_chip_qss(cb, cs))
                b.clicked.connect(lambda _, cid=cat['id'], c=cost: self._toggle_cost_filter(cid, c))
                flow.addWidget(b)
                chips[cost] = b
            v.addWidget(chip_box)

        def note(text):
            lbl = QLabel(text)
            lbl.setObjectName('Muted')
            lbl.setContentsMargins(px(12), px(6), px(12), px(6))
            v.addWidget(lbl)
        tables = []
        active = [it for it in cat_items if not it['completed']]
        if self._sort_rem:                                # 남은 돈 많은 순 (같으면 원래 순서)
            active.sort(key=lambda it: -(it['budget'] - it['spent']))
        done = [it for it in cat_items if it['completed']]
        if not cat_items:
            note('아직 항목이 없어요.' if titled else '아직 항목이 없어요. 오른쪽 위 [항목 추가]로 넣으세요.')
        elif active:
            tables.append(self._make_table(active))
        else:
            note('모든 항목을 완료했어요.')
        if done:                                          # 완료한 항목은 진행 중인 항목 아래에 늘 보이게
            dtable = self._make_table(done)
            if tables:
                dtable.follow = tables[0]
                tables[0].followers.append(dtable)
            tables.append(dtable)
        for t in tables:
            v.addWidget(t)
        self._sec_refs[cat['id']] = {'chips': chips, 'tables': tables, 'card': card}
        self._apply_cost_filter(cat['id'])
        return card

    # ── 원가통계비목 ───────────────────────────────────────────────
    def _toggle_cost_filter(self, cat_id, cost):
        cur = self._cost_filter.get(cat_id)
        self._cost_filter[cat_id] = None if cur == cost else cost
        self._apply_cost_filter(cat_id)
        self._schedule_save()

    def _apply_cost_filter(self, cat_id):
        refs = self._sec_refs.get(cat_id)
        if not refs:
            return
        cost = self._cost_filter.get(cat_id)
        if cost not in refs['chips']:
            cost = self._cost_filter[cat_id] = None
        for c, b in refs['chips'].items():
            b.setChecked(c == cost)
        shown = 0
        for t in refs['tables']:
            for i, rc in enumerate(t.row_costs):
                item = self._items_by_id.get(t.row_items.get(2 * i))
                hidden = (cost is not None and rc != cost) or (item is not None and not self._row_matches(item))
                t.setRowHidden(2 * i, hidden)
                t.setRowHidden(2 * i + 1, hidden or not t.detail_open[i])
                shown += not hidden
            t.sync_geometry()
            t.setVisible(any(not t.isRowHidden(2 * i) for i in range(len(t.row_costs))) or not self._filtering())
        refs['shown'] = shown
        card = refs.get('card')
        if card is not None and card.parentWidget() is not None:   # 화면에 붙은 뒤에만 (안 그러면 따로 창으로 뜸)
            # 찾기 · 빠른 보기로 하나도 안 남으면 세부항목째 숨김
            card.setVisible(shown > 0 or not self._filtering())

    # ── 찾기 · 빠른 보기 · 남은 돈 많은 순 ─────────────────────────
    @staticmethod
    def _load_flag(key):
        try:
            from db import get_setting
            return get_setting(key, '0') == '1'
        except Exception:
            return False

    def _filtering(self):
        return bool(self._search.strip()) or self._quick is not None

    def _row_matches(self, item):
        """찾기 칸 · 빠른 보기에 맞는 항목인가."""
        if self._quick is not None:
            if item['completed']:
                return False
            if _state(item['budget'], item['spent']) != self._quick:
                return False
        q = ''.join(self._search.split()).lower()
        if q:
            hay = [item['description'], item.get('cost_type') or '']
            hay += [e.get('purpose') or '' for e in self._expenses_by_item.get(item['id'], [])]
            if not any(q in ''.join(h.split()).lower() for h in hay):
                return False
        return True

    def _apply_all_filters(self):
        for cid in list(self._sec_refs):
            self._apply_cost_filter(cid)
        n = sum(r.get('shown', 0) for r in self._sec_refs.values())
        for r in self._sec_refs.values():                 # 표를 숨기거나 보인 뒤 카드 높이를 다시 맞춤
            card = r.get('card')
            if card is not None and card.layout() is not None:
                card.layout().invalidate()
        self.sections_layout.invalidate()
        if self._filtering():
            self.lbl_found.setText(f'{n}개' if n else '찾는 항목이 없어요')
        else:
            self.lbl_found.setText('')
        ov = getattr(self, '_overview_row', None)
        if ov is not None:
            try:
                ov.setVisible(not self._filtering())
            except RuntimeError:
                pass

    def _refilter(self):
        """거르기가 바뀜: 전체에서는 카드 ↔ 맞는 항목 목록을 바꿔 그린다."""
        if self.active_tab == 'ALL' and self._home == self._filtering():
            self._rebuild_sections()
            self.scroll.verticalScrollBar().setValue(0)
        else:
            self._apply_all_filters()

    def _on_search(self, text):
        was = bool(self._search.strip())
        self._search = text
        if text.strip() and not was and self.active_tab != 'ALL':
            self._set_tab('ALL', keep_filter=True)        # 찾기는 전체에서
            return
        self._refilter()

    def _focus_search(self):
        self.search.setFocus()
        self.search.selectAll()

    def _set_quick(self, key):
        self._quick = key
        self._refilter()
        self._update_head()

    def _set_sort_rem(self, on):
        self._sort_rem = bool(on)
        try:
            from db import set_setting
            set_setting('budget_sort_rem', '1' if on else '0')
        except Exception:
            pass
        self.refresh()

    def _make_cost_overview(self):
        """'전체'(또는 그룹)를 볼 때 맨 위 한 줄: 원가통계비목별 집행률 칩 ……… 색 범례."""
        row = QWidget()
        hl = QHBoxLayout(row)
        hl.setContentsMargins(px(4), 0, px(4), 0)
        hl.setSpacing(px(6))
        cap = QLabel('원가통계비목별')
        cap.setObjectName('Legend')
        if self._overview_scope is None:
            cap.setToolTip('세부항목을 가리지 않고 같은 비목끼리 합친 집행률이에요.'
                           + (' 합계 제외 세부항목은 뺐어요.' if self._excluded_ids() else ''))
        else:
            cap.setToolTip('이 그룹의 세부항목끼리 같은 비목을 합친 집행률이에요.')
        box = QWidget()
        flow = _FlowLayout(box, spacing=px(5))
        flow.setContentsMargins(0, 0, 0, 0)
        self._overview_chips = {}
        for cost in _cost_totals(self._overview_items()):
            lb = QLabel()
            lb.setObjectName('CostChip')
            flow.addWidget(lb)
            self._overview_chips[cost] = lb
        hl.addWidget(cap)
        hl.addWidget(box, 1)
        self._update_cost_overview()
        self._overview_row = row
        return row

    def _overview_items(self):
        scope = getattr(self, '_overview_scope', None)
        return self._total_items() if scope is None else self._items_of(scope)

    def _update_cost_overview(self):
        totals = _cost_totals(self._overview_items())
        for cost, lb in getattr(self, '_overview_chips', {}).items():
            try:
                b, s, n = totals.get(cost, (0, 0, 0))
                lb.setText(_cost_icon_html(cost) + _cost_chip_text(cost, b, s))
                lb.setToolTip(_cost_chip_tip(cost, b, s, n))
                lb.setStyleSheet(_cost_chip_qss(b, s, 'QLabel'))
            except RuntimeError:          # 이미 지운 칩
                pass

    def _make_table(self, items):
        t = _BudgetTable()
        t.setColumnCount(len(_COLS))
        t.setHorizontalHeaderLabels(list(_COLS))
        t.horizontalHeader().hide()
        t.verticalHeader().setVisible(False)
        t.verticalHeader().setDefaultSectionSize(_sizes()['row_h'])
        t.setSelectionMode(QAbstractItemView.NoSelection)
        t.setEditTriggers(QAbstractItemView.NoEditTriggers)        # 더블클릭 = 항목 수정 창
        t.setFocusPolicy(Qt.ClickFocus)
        t.setShowGrid(C.OFFICE)                          # 사무형: 칸마다 격자선
        t.setWordWrap(False)
        t.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        t.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)   # 창이 아주 좁을 때만 (잘리는 대신)
        hdr = t.horizontalHeader()
        hdr.setHighlightSections(False)
        hdr.setSectionsClickable(False)
        hdr.setMinimumSectionSize(px(40))
        for col in range(len(_COLS)):
            hdr.setSectionResizeMode(col, QHeaderView.Fixed)
        hdr.setStretchLastSection(True)          # 반올림으로 남는 몇 px까지 채움 (오른쪽 끝 틈 없게)
        t.setRowCount(2 * len(items))                               # 항목마다 줄 + 사용 내역 숨은 줄
        t.action_buttons = [None] * (2 * len(items))
        t.row_costs = [it['cost_type'] or '일반' for it in items]     # 비목 칩으로 거를 때
        t.detail_open = [False] * len(items)
        t.blockSignals(True)
        for i, item in enumerate(items):
            self._fill_row(t, 2 * i, item)
        t.blockSignals(False)
        t.rowMenu.connect(self._row_menu)
        t.sync_geometry()
        return t

    def _row_menu(self, item_id, pos):
        """항목 줄 오른쪽 클릭: 쓴 돈 추가 · 수정 · 완료(완료 취소) · (고른 글자 복사) · 삭제.
        산출내역 전체 복사는 비목 꼬리표 옆 복사 단추로."""
        item = self._items_by_id.get(item_id)
        if not item:
            return
        m = QMenu(self)
        m.setStyleSheet(STYLE)
        if not item['completed']:
            m.addAction(qta.icon('ph.plus', color=C.MUTED), '지출 추가', lambda: self._open_spend(item_id))
        m.addAction(qta.icon('ph.pencil-simple', color=C.MUTED), '수정', lambda: self._open_edit_item(item_id))
        if item['completed']:
            m.addAction(qta.icon('ph.arrow-counter-clockwise', color=C.MUTED), '완료 취소', lambda: self._toggle_complete(item_id))
        else:
            m.addAction(qta.icon('ph.check', color=C.MUTED), '완료', lambda: self._toggle_complete(item_id))
        m.addSeparator()
        cell = (self._row_refs.get(item_id) or {}).get('desc')
        if cell is not None and cell.lbl_name.hasSelectedText():
            m.addAction(qta.icon('ph.copy', color=C.MUTED), '고른 글자 복사',
                        lambda: self._copy_desc(item_id, selected_only=True))
        m.addSeparator()
        m.addAction(qta.icon('ph.trash', color=C.NEG), '삭제', lambda: self._delete_item(item_id))
        m.exec_(pos)

    def _delete_item(self, item_id):
        item = self._items_by_id.get(item_id)
        if not item:
            return
        n = len(self._expenses_by_item.get(item_id, []))
        extra = f'\n사용 내역 {n}건도 함께 지워져요.' if n else ''
        if QMessageBox.question(self, '항목 지우기', f'「{item["description"]}」 항목을 지울까요?{extra}',
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        delete_budget_item(item_id)
        self.refresh()

    def _fill_row(self, t, r, item):
        done = bool(item['completed'])
        budget, spent = item['budget'], item['spent']
        state = _state(budget, spent, done)

        # 이름 + 「비목 · 예산」 — 글자는 칸 위젯(_DescCell)이 그린다
        dcell = _DescCell(t, r, item, self._expense_ui.setdefault(item['id'], {}),
                          self._expenses_by_item.get(item['id'], []), self._delete_expense, done,
                          on_edit=lambda ex, iid=item['id']: self._edit_expense(iid, ex),
                          actions={'spend': lambda iid=item['id']: self._open_spend(iid),
                                   'edit': lambda iid=item['id']: self._open_edit_item(iid),
                                   'done': lambda iid=item['id']: self._toggle_complete(iid)})
        t.setCellWidget(r, 0, dcell)
        t.setSpan(r + 1, 0, 1, len(_COLS))                         # 숨은 줄: 모든 칸을 하나로
        t.setCellWidget(r + 1, 0, dcell.detail)

        rem = QTableWidgetItem(_fmt(budget - spent))
        rem.setFlags(Qt.ItemIsEnabled)
        rem.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
        f = QFont(t.font())
        f.setPointSizeF(_pt(12))
        f.setBold(True)
        rem.setFont(f)
        rem.setForeground(QColor(_money_color(state)))
        rem.setToolTip(f'{_left_text(budget, spent)}\n집행액 {_fmt(spent)}원')
        t.setItem(r, _COL_REM, rem)

        wrap = QWidget()
        pl = QHBoxLayout(wrap)
        pl.setContentsMargins(0, 0, 0, 0)
        pl.setSpacing(px(10))
        bar = _Bar(_bar_color(state))
        bar.setFixedHeight(px(8 if C.OFFICE else 12))
        bar.setMinimumWidth(px(_BAR_MIN))
        bar.setValue(100 if done or state == 'over' else int(round(min(_pct(spent, budget), 100))))
        lbl = QLabel('완료' if done else _pct_text(budget, spent))
        lbl.setFixedWidth(_sizes()['pct_lbl'])
        lbl.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        lbl.setStyleSheet(f"color: {C.MUTED if state == 'ok' else _money_color(state)};")
        lbl.setToolTip(f'집행률 {_pct(spent, budget):.1f}%')
        pl.addWidget(bar, 1)
        pl.addWidget(lbl)
        t.setCellWidget(r, _COL_PCT, wrap)
        t.pct_labels.append(lbl)

        for wdg in (dcell, wrap):                        # 칸 속 위젯 위에 있어도 그 줄을 '마우스 올린 줄'로
            t.watch_row(wdg)
        t.row_items[r] = item['id']
        # 줄 단추(✎ 수정 · ＋ 지출 / ↺ 완료 취소)는 마우스를 올린 줄에만 (set_hover_row)
        t.action_buttons[r] = tuple(dcell.row_buttons.values())
        for b in t.action_buttons[r]:
            b.setVisible(r == t._hover_row)
        if C.OFFICE and state == 'warn':                 # 사무형: 거의 다 쓴 줄은 연한 주황 바탕
            t.tint_rows[r] = C.WARN_BG
        t.setRowHeight(r, _sizes()['row_h'])
        self._row_refs[item['id']] = {'rem': rem, 'bar': bar, 'pct': lbl, 'desc': dcell, 'spend': dcell.btn_spend}
        dcell._fit_row()                                   # 펼쳐 둔 줄은 다시 펼친 높이로

    # ── 합계 ───────────────────────────────────────────────────────
    def _cat_totals(self, cat_id):
        budget = spent = 0
        for it in self.items:
            if it['category_id'] == cat_id:
                budget += it['budget']
                spent += it['spent']
        return budget, spent

    def _over_count(self, cat_ids):
        return sum(1 for it in self.items
                   if it['category_id'] in cat_ids and not it['completed'] and it['spent'] > it['budget'])

    # ── 동작: 항목/세부항목 ────────────────────────────────────────
    def _toggle_complete(self, item_id):
        toggle_budget_item_completed(item_id)
        self.refresh()

    def _open_add_item(self, cat_id=None):
        if not self.categories:
            QMessageBox.information(self, '세부항목 필요',
                                    '먼저 세부항목을 만들거나, 엑셀·캡처를 가져오세요.')
            self._open_category_manager()
            return
        tab = self.active_tab
        if isinstance(tab, tuple):                       # 그룹을 보는 중이면 그 그룹의 첫 세부항목
            tab = (self._group_members(tab[1]) or self.categories)[0]['id']
        default_cat = cat_id or (tab if tab != 'ALL' else self.categories[0]['id'])
        dlg = _ItemDialog(self.categories, None, default_cat, self)
        if dlg.exec_() == QDialog.Accepted and dlg.result_data:
            d = dlg.result_data
            add_budget_item(d['category_id'], d['cost_type'], d['description'], d['budget'], d['spent'])
            self.refresh()

    def _open_edit_item(self, item_id):
        item = self._items_by_id.get(item_id)
        if not item:
            return
        dlg = _ItemDialog(self.categories, item, item['category_id'], self)
        if dlg.exec_() != QDialog.Accepted:
            return
        if dlg.deleted:                                  # 수정 창 오른쪽 위 [삭제]
            delete_budget_item(item_id)
            self.refresh()
        elif dlg.result_data:
            d = dlg.result_data
            save_budget_item_edit(item_id, d['category_id'], d['cost_type'],
                                  d['description'], d['budget'], d['spent'], d.get('expense'))
            self.refresh()

    def _open_spend(self, item_id):
        """[쓴 돈 추가]: 쓴 금액을 집행액에 더하고 사용 내역에 남긴다."""
        item = self._items_by_id.get(item_id)
        if not item:
            return
        dlg = _SpendDialog(item, self._expenses_by_item.get(item_id, []), self, suggestions=self._purpose_names())
        if dlg.exec_() != QDialog.Accepted or not dlg.result_data:
            return
        d = dlg.result_data
        eid = add_budget_expense(item_id, d['amount'], d['purpose'], d['spent_on'])
        self._set_undo(('add', eid), f"「{item['description']}」에 {_fmt(d['amount'])}원 지출을 넣었어요")
        self.refresh()

    def _purpose_names(self):
        """전에 적은 내역 이름 (최근 날짜 먼저)."""
        all_ex = [e for es in self._expenses_by_item.values() for e in es]
        all_ex.sort(key=lambda e: (e.get('spent_on') or '', e.get('id') or 0), reverse=True)
        return [e.get('purpose') or '' for e in all_ex]

    def _edit_expense(self, item_id, ex):
        """사용 내역 고치기 (✎ · 줄 더블클릭). 금액이 바뀌면 집행액도 그 차이만큼. 펼쳐 둔 줄은 그대로."""
        item = self._items_by_id.get(item_id)
        if not item:
            return
        dlg = _SpendDialog(item, (), self, expense=ex)
        if dlg.exec_() != QDialog.Accepted or not dlg.result_data:
            return
        d = dlg.result_data
        if ex.get('id') is None:                         # 「명목 없음」 → 기록으로 남기기
            record_unassigned_expense(item_id, int(ex['amount']), d['amount'], d['purpose'], d['spent_on'])
        else:
            update_budget_expense(ex['id'], d['amount'], d['purpose'], d['spent_on'])
        self.refresh()

    def _copy_desc(self, item_id, selected_only=False):
        item = self._items_by_id.get(item_id)
        if not item:
            return
        text = item['description']
        if selected_only:
            cell = (self._row_refs.get(item_id) or {}).get('desc')
            text = cell.lbl_name.selectedText() if cell is not None else ''
        if text:
            QApplication.clipboard().setText(text)

    def _delete_expense(self, expense_id):
        """사용 내역 한 건 지우기 — 집행액도 그만큼 줄어든다. 펼쳐 둔 줄은 그대로 펼쳐 둔다."""
        ex = next((e for es in self._expenses_by_item.values() for e in es if e['id'] == expense_id), None)
        if not ex:
            return
        name = ex['purpose'] or '내역 미입력'
        ans = QMessageBox.question(self, '사용 내역 삭제',
                                   f"'{name}' {_fmt(ex['amount'])}원 기록을 지울까요?\n집행액도 그만큼 줄어듭니다.",
                                   QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ans != QMessageBox.Yes:
            return
        delete_budget_expense(expense_id)
        self._set_undo(('del', dict(ex)), f"{_fmt(ex['amount'])}원 사용 내역을 지웠어요")
        self.refresh()

    # ── Ctrl+Z: 방금 넣은 · 지운 지출 하나 되돌리기 ─────────────────
    def _set_undo(self, action, text):
        self._undo = action
        self.ask_status.setText(f'{text} · Ctrl+Z로 되돌리기')

    def _do_undo(self):
        act, self._undo = self._undo, None
        if act is None:
            return
        kind, data = act
        if kind == 'add':
            delete_budget_expense(data)
            self.ask_status.setText('지출을 되돌렸어요')
        elif kind == 'del':
            add_budget_expense(data['item_id'], int(data['amount']), data.get('purpose') or '',
                               data.get('spent_on') or '')
            self.ask_status.setText('사용 내역을 되살렸어요')
        self.refresh()

    def _delete_category(self, cat_id):
        """세부항목 지우기 — 안의 항목과 사용 내역도 함께 지운다. 항목·금액을 보여 주고 한 번 더 확인."""
        cat = next((c for c in self.categories if c['id'] == cat_id), None)
        if not cat:
            return
        inside = [it for it in self.items if it['category_id'] == cat_id]
        if inside:
            spent = sum(it['spent'] for it in inside)
            detail = (f"안의 항목 {len(inside)}개와 집행액 {_fmt(spent)}원, 사용 내역이 함께 지워집니다.\n"
                      "되돌릴 수 없습니다.")
        else:
            detail = '안에 항목은 없습니다.'
        ans = QMessageBox.question(self, '세부항목 지우기', f"'{cat['name']}' 세부항목을 지울까요?\n{detail}",
                                   QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ans != QMessageBox.Yes:
            return
        delete_budget_category(cat_id)
        self._cost_filter.pop(cat_id, None)
        if self.active_tab == cat_id:
            self.active_tab = 'ALL'
        self.refresh()

    def _open_category_manager(self):
        _CategoryManagerDialog(self, self.refresh).exec_()

    def _reset_all(self):
        if not self.categories and not self.items:
            return
        ans = QMessageBox.question(self, '전체 지우기',
                                   '모든 세부항목과 예산 항목을 지웁니다. 계속할까요?',
                                   QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ans == QMessageBox.Yes:
            clear_budget_data()
            self.active_tab = 'ALL'
            self.refresh(keep_scroll=False)

    # ── 가져오기: 엑셀 파일 · 엑셀 표 붙여넣기 · 캡처 이미지 ─────────
    def _choose_excel(self, parent=None):
        parent = parent or self
        path, _ = QFileDialog.getOpenFileName(parent, '예산 엑셀 파일 선택', '', '엑셀 파일 (*.xls *.xlsx)')
        if path:
            self._import_excel(path, parent=parent)

    def _import_excel(self, path, parent=None):
        try:
            parsed = parse_budget_excel(path)
        except Exception as e:
            QMessageBox.critical(parent or self, '가져오기 실패', f'엑셀 파일을 읽을 수 없습니다.\n\n{e}')
            return
        self._import_parsed(parsed, f'엑셀 파일 · {os.path.basename(path)}', parent=parent)

    @staticmethod
    def _clipboard_kind():
        md = QApplication.clipboard().mimeData()
        if md is None:
            return None
        if md.hasImage():
            return 'image'
        if md.hasUrls() and any(u.toLocalFile().lower().endswith(_IMAGE_EXTS + _EXCEL_EXTS) for u in md.urls()):
            return 'file'
        if md.hasText() and md.text().strip():
            return 'text'
        return None

    def _paste(self):
        cb = QApplication.clipboard()
        md = cb.mimeData()
        kind = self._clipboard_kind()
        if kind == 'image':
            self._import_image(cb.image())
            return
        if kind == 'file':
            for u in md.urls():
                path = u.toLocalFile()
                if path.lower().endswith(_EXCEL_EXTS):
                    self._import_excel(path)
                    return
                if path.lower().endswith(_IMAGE_EXTS):
                    self._import_image(QImage(path))
                    return
        if kind != 'text':
            QMessageBox.information(self, '붙여넣기',
                                    '붙여넣을 내용이 없습니다.\n'
                                    '예산 화면을 캡처하거나, 엑셀에서 셀 범위를 복사한 뒤 다시 시도해 주세요.')
            return
        try:
            parsed = parse_budget_clipboard(md.text())
        except Exception as e:
            QMessageBox.warning(self, '붙여넣기 실패', str(e))
            return
        self._import_parsed(parsed, '엑셀에서 복사한 표')

    def _import_image(self, img):
        if img is None or img.isNull():
            QMessageBox.warning(self, '캡처 정리', '이미지를 읽지 못했습니다.')
            return
        if self._img_worker is not None and self._img_worker.isRunning():
            QMessageBox.information(self, '캡처 정리', '앞의 캡처를 아직 읽는 중이에요. 잠시 뒤 다시 해 주세요.')
            return
        from ai_client import _pixmap_to_base64
        from budget_image import BudgetImageWorker
        b64 = _pixmap_to_base64(QPixmap.fromImage(img))
        ocr_img = img.scaled(img.width() * 2, img.height() * 2, Qt.KeepAspectRatio, Qt.SmoothTransformation) \
            if img.width() < 1800 else img          # 작은 글자는 키워서 읽어야 잘 읽힌다
        buf = QBuffer()
        buf.open(QIODevice.WriteOnly)
        ocr_img.save(buf, 'PNG')
        worker = BudgetImageWorker(b64, bytes(buf.data()))
        prog = QProgressDialog('캡처한 표를 읽는 중…', '취소', 0, 0, self)
        prog.setWindowTitle('캡처 정리')
        prog.setWindowModality(Qt.WindowModal)
        prog.setMinimumDuration(0)
        prog.setAutoClose(False)
        prog.setAutoReset(False)
        prog.setStyleSheet(STYLE)

        def finish():
            prog.reset()
            prog.close()

        def on_done(cats, method):
            finish()
            self._import_parsed(cats, f'캡처 이미지 · {_IMAGE_METHOD.get(method, method)}')

        def on_fail(msg):
            finish()
            QMessageBox.warning(self, '캡처 정리 실패', msg)
        prog.canceled.connect(lambda: setattr(worker, 'cancelled', True))
        worker.progress.connect(prog.setLabelText)
        worker.done.connect(on_done)
        worker.failed.connect(on_fail)
        self._img_worker = worker
        worker.start()
        prog.show()

    def _import_parsed(self, parsed, source_text, parent=None):
        parent = parent or self
        if not parsed or not any(c['items'] for c in parsed):
            QMessageBox.warning(parent, '가져오기 실패',
                                '예산 데이터를 찾지 못했습니다.\n'
                                "사업관리카드(예산) 형식('예산현액', '산출내역' 열)인지 확인해주세요.")
            return
        existing = {c['name'] for c in self.categories}
        dlg = _ImportPreviewDialog(source_text, parsed, bool(self.categories or self.items), existing, parent)
        if dlg.exec_() != QDialog.Accepted:
            return
        if dlg.mode == 'update':                         # 다시 가져오기: 바뀌는 것만 먼저 보여 주기
            changes = self._import_changes(dlg.categories)
            if _ImportChangesDialog(changes, parent).exec_() != QDialog.Accepted:
                return
        self._apply_import(dlg.categories, dlg.mode)
        n_cat = len(dlg.categories)
        n_item = sum(len(c['items']) for c in dlg.categories)
        action = {'replace': '교체했어요', 'update': '반영했어요', 'append': '추가했어요'}[dlg.mode]
        QMessageBox.information(parent, '가져오기 완료', f'세부항목 {n_cat}개, 예산 항목 {n_item}개를 {action}.')

    def _import_changes(self, categories):
        """'같은 이름은 새 내용으로' 가져오기 전에: [(산출내역, 바뀌는 것, 종류)] — 종류: up · new · gone · budget."""
        out = []
        existing = {c['name']: c['id'] for c in self.categories}
        for cat in categories:
            cid = existing.get(cat['name'])
            if cid is None:
                out.append((cat['name'], f"새 세부항목 · 항목 {len(cat['items'])}개", 'new'))
                continue
            olds = [it for it in self.items if it['category_id'] == cid]
            pairs, gone, new = _match_import(olds, cat['items'])
            for old, it in pairs:
                if it['spent'] != old['spent']:
                    d = it['spent'] - old['spent']
                    out.append((old['description'], f"집행액 {'+' if d > 0 else '−'}{_fmt(abs(d))}", 'up'))
                if it['budget'] != old['budget']:
                    out.append((old['description'], f"예산 {_fmt(old['budget'])} → {_fmt(it['budget'])}", 'budget'))
            for it in new:
                out.append((it['description'], '새 항목', 'new'))
            for old in gone:
                out.append((old['description'], '자료에 없음 · 그대로 둬요', 'gone'))
        return out

    def _apply_import(self, categories, mode):
        """mode: append(모두 추가) · update(같은 이름의 세부항목은 새 내용으로 바꿈) · replace(전부 지우고 교체)."""
        # 합계 제외 · 그룹 설정은 세부항목 이름으로 기억해 두었다가 다시 붙인다 (전체 교체여도 유지)
        keep = {c['name']: (c.get('excluded') or 0, c.get('group_id')) for c in get_budget_categories()}
        if mode == 'replace':
            clear_budget_data(keep_groups=True)
        existing = {c['name']: c['id'] for c in get_budget_categories()}
        for cat in categories:
            cid = existing.get(cat['name'])
            if cid is not None and mode == 'update':
                # 같은 산출내역은 그대로 두고 예산 · 집행액만 새 값으로 (사용 내역 · 완료 표시 유지)
                pairs, gone, new = _match_import(get_budget_items(cid), cat['items'])
                for old, it in pairs:
                    update_budget_item(old['id'], cid, it['cost_type'] or old['cost_type'], old['description'],
                                       it['budget'], it['spent'])
                # 새 자료에 없는 항목(gone)은 지우지 않고 그대로 둔다 (직접 넣은 항목 · 사용 내역 보호)
                for it in new:
                    add_budget_item(cid, it['cost_type'], it['description'], it['budget'], it['spent'])
                continue
            if cid is None:
                cid = add_budget_category(cat['name'])
                if cid is None:
                    existing = {c['name']: c['id'] for c in get_budget_categories()}
                    cid = existing.get(cat['name'])
                if cid is None:
                    continue
                existing[cat['name']] = cid
            for it in cat['items']:
                add_budget_item(cid, it['cost_type'], it['description'], it['budget'], it['spent'])
        groups = {g['id'] for g in get_budget_groups()}
        for c in get_budget_categories():
            ex, gid = keep.get(c['name'], (0, None))
            if ex and not c.get('excluded'):
                set_budget_category_excluded(c['id'], True)
            if gid in groups and c.get('group_id') is None:
                set_budget_category_group(c['id'], gid)
        self.active_tab = 'ALL'
        self.refresh(keep_scroll=False)

    # ── 남은 돈 정리 (학기말 소진 계획) ─────────────────────────────
    def _leftover_items(self, min_rem=0):
        """완료하지 않았고 남은 돈이 있는 항목 → 남은 돈 많은 순 (합계 제외 세부항목도 포함)."""
        out = [it for it in self.items if not it['completed'] and it['budget'] - it['spent'] > min_rem]
        out.sort(key=lambda it: -(it['budget'] - it['spent']))
        return out

    def _open_leftover(self):
        dlg = _LeftoverDialog(self)
        dlg.exec_()
        return dlg

    # ── 엑셀로 내보내기 (정산 · 보고) ───────────────────────────────
    def _export_excel(self, path=None):
        """시트 「예산」(세부항목별 항목 + 합계) · 「사용 내역」(날짜 · 내역 · 금액)을 .xlsx로 저장."""
        from datetime import date
        if path is None:
            start = os.path.join(os.path.expanduser('~'), 'Documents', f'예산_{date.today().isoformat()}.xlsx')
            path, _ = QFileDialog.getSaveFileName(self, '엑셀로 내보내기', start, '엑셀 파일 (*.xlsx)')
            if not path:
                return None
            if not path.lower().endswith('.xlsx'):
                path += '.xlsx'
        try:
            write_budget_xlsx(path, self.categories, self.items, self._expenses_by_item)
        except PermissionError:
            QMessageBox.warning(self, '내보내기 실패', '파일이 다른 프로그램(엑셀 등)에서 열려 있어요. 닫고 다시 해 주세요.')
            return None
        except Exception as e:
            QMessageBox.warning(self, '내보내기 실패', f'저장하지 못했어요.\n{e}')
            return None
        self.ask_status.setText(f'엑셀로 저장했어요: {os.path.basename(path)}')
        return path

    # ── 끌어다 놓기 · Ctrl+V ───────────────────────────────────────
    @staticmethod
    def _accepts(md):
        if md.hasImage():
            return True
        return md.hasUrls() and any(u.toLocalFile().lower().endswith(_EXCEL_EXTS + _IMAGE_EXTS) for u in md.urls())

    def dragEnterEvent(self, event):
        if self._accepts(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        self.dragEnterEvent(event)

    def dropEvent(self, event):
        md = event.mimeData()
        if md.hasUrls():
            for url in md.urls():
                path = url.toLocalFile()
                low = path.lower()
                if low.endswith(_EXCEL_EXTS):
                    event.acceptProposedAction()
                    self._import_excel(path)
                    return
                if low.endswith(_IMAGE_EXTS):
                    event.acceptProposedAction()
                    self._import_image(QImage(path))
                    return
        if md.hasImage():
            event.acceptProposedAction()
            self._import_image(QImage(md.imageData()))
            return
        event.ignore()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            if self.search.text():
                self.search.clear()                      # 찾기 글자가 있으면 먼저 지우기만
            elif self.ask_input.hasFocus() and self.ask_input.text():
                self.ask_input.clear()
            else:
                self.close()                             # 예산은 늘 저장돼 있어 닫아도 그대로
            return
        if event.matches(QKeySequence.Paste) and self._can_paste_import():
            self._paste()
            return
        super().keyPressEvent(event)

    def _can_paste_import(self):
        w = QApplication.focusWidget()
        return not isinstance(w, (QLineEdit, QTextEdit, QPlainTextEdit, QComboBox))

    # ── 창 위치/크기 저장·복원 ────────────────────────────────────
    # ── 화면 배치 기억 (창 위치·크기 + 보던 칸·펼침·비목·스크롤) ──────────
    # 바꿀 때마다 잠깐 뒤 budget_state.json에 저장한다 (창을 닫지 않고 앱·PC를 꺼도 남게).
    def _restore_window_state(self):
        self._saved_scroll = 0
        try:
            with open(_STATE_FILE, 'r', encoding='utf-8') as f:
                s = json.load(f)
            from ui.common import fit_to_screen
            # 예전 창 크기가 새 화면(왼쪽 목록·버튼)에 좁으면 넓혀 준다
            self.setGeometry(*fit_to_screen(s['x'], s['y'], max(s['width'], px(1240)), s['height'],
                                            min_w=640, min_h=420))
            self._restore_maximized = bool(s.get('maximized'))
        except Exception:
            from ui.common import default_geometry
            self.setGeometry(*default_geometry(px(1240), px(780), frac_w=0.92))
            return
        try:
            v = s.get('view') or {}
            tab = v.get('tab', 'ALL')
            if isinstance(tab, list) and len(tab) == 2 and tab[0] == 'G':
                tab = ('G', int(tab[1]))
            elif tab != 'ALL':
                tab = int(tab)
            self.active_tab = tab
            self._show_done = {int(c) for c in v.get('show_done') or []}
            self._cost_filter = {int(c): cost for c, cost in (v.get('cost_filter') or {}).items() if cost}
            self._saved_scroll = int(v.get('scroll') or 0)
        except (TypeError, ValueError):
            self.active_tab = 'ALL'

    def _state_dict(self):
        g = self.normalGeometry() if self.isMaximized() else self.geometry()
        tab = self.active_tab
        return {'x': g.x(), 'y': g.y(), 'width': g.width(), 'height': g.height(),
                'maximized': self.isMaximized(),
                'view': {'tab': list(tab) if isinstance(tab, tuple) else tab,
                         'show_done': sorted(self._show_done),
                         'cost_filter': {str(c): cost for c, cost in self._cost_filter.items() if cost},
                         'scroll': self.scroll.verticalScrollBar().value() if hasattr(self, 'scroll') else 0}}

    def _save_state(self):
        if not getattr(self, '_state_ready', False):
            return                       # 처음 그리는 중에는 저장하지 않음 (기억한 값을 덮어쓰지 않게)
        try:
            os.makedirs(os.path.dirname(_STATE_FILE), exist_ok=True)
            tmp = _STATE_FILE + '.tmp'
            with open(tmp, 'w', encoding='utf-8') as f:
                json.dump(self._state_dict(), f, ensure_ascii=False)
            os.replace(tmp, _STATE_FILE)
        except Exception:
            pass

    def _schedule_save(self, *_):
        t = getattr(self, '_state_timer', None)
        if t is None:
            from PyQt5.QtCore import QTimer
            t = self._state_timer = QTimer(self)
            t.setSingleShot(True)
            t.setInterval(800)
            t.timeout.connect(self._save_state)
        t.start()

    def reset_layout(self):
        """「화면 배치 기본값으로」: 창 크기·위치와 보던 칸·펼침을 처음 상태로 (예산 내용은 그대로)."""
        from ui.common import default_geometry
        self.showNormal()
        self.setGeometry(*default_geometry(px(1240), px(780), frac_w=0.92))
        self.active_tab = 'ALL'
        self._show_done = set()
        self._cost_filter = {}
        self._saved_scroll = 0
        self.refresh(keep_scroll=False)
        self._save_state()

    def showEvent(self, event):
        super().showEvent(event)
        self.refresh(keep_scroll=False)
        if not getattr(self, '_state_ready', False):
            if getattr(self, '_restore_maximized', False):
                self.showMaximized()
            pos = getattr(self, '_saved_scroll', 0)
            from PyQt5.QtCore import QTimer

            def ready():
                try:
                    self.scroll.verticalScrollBar().setValue(pos)
                    self._state_ready = True
                except RuntimeError:
                    pass
            QTimer.singleShot(0, lambda: QTimer.singleShot(0, ready))

    def moveEvent(self, event):
        super().moveEvent(event)
        self._schedule_save()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._schedule_save()

    def closeEvent(self, event):
        t = getattr(self, '_state_timer', None)
        if t is not None:
            t.stop()
        self._save_state()
        super().closeEvent(event)


# ── 가져오기 확인 (세부항목별로 보고 고친 뒤 가져오기) ───────────────
def write_budget_xlsx(path, categories, items, expenses_by_item):
    """예산을 엑셀로: 「예산」 시트(세부항목 · 원가통계비목 · 산출내역 · 예산현액 · 집행액 · 잔액 · 집행률 · 완료,
    세부항목마다 합계 줄, 맨 아래 전체 합계) + 「사용 내역」 시트(세부항목 · 산출내역 · 날짜 · 내역 · 금액)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = '예산'
    head = ('세부항목', '원가통계비목', '산출내역', '예산현액', '집행액', '잔액', '집행률', '완료')
    ws.append(head)
    bold = Font(bold=True)
    fill = PatternFill('solid', fgColor='EEF2FF')
    for c in ws[1]:
        c.font = bold
        c.fill = fill
    money = '#,##0'
    by_cat = {}
    for it in items:
        by_cat.setdefault(it['category_id'], []).append(it)
    tb = ts = 0
    for cat in categories:
        rows = by_cat.get(cat['id'], [])
        if not rows:
            continue
        b = s = 0
        for it in rows:
            rem = it['budget'] - it['spent']
            ws.append((cat['name'], it.get('cost_type') or '', it['description'], it['budget'], it['spent'], rem,
                       round(_pct(it['spent'], it['budget']) / 100, 4), '완료' if it['completed'] else ''))
            b += it['budget']
            s += it['spent']
        ws.append((f"{cat['name']} 합계", '', '', b, s, b - s, round(_pct(s, b) / 100, 4), ''))
        for c in ws[ws.max_row]:
            c.font = bold
        if not cat.get('excluded'):
            tb += b
            ts += s
    ws.append(('전체 합계', '', '', tb, ts, tb - ts, round(_pct(ts, tb) / 100, 4), ''))
    for c in ws[ws.max_row]:
        c.font = bold
        c.fill = fill
    for row in ws.iter_rows(min_row=2):
        for c in row[3:6]:
            c.number_format = money
        row[6].number_format = '0.0%'
    for col, wd in zip('ABCDEFGH', (18, 14, 34, 14, 14, 14, 9, 7)):
        ws.column_dimensions[col].width = wd
    ws.freeze_panes = 'A2'

    ex = wb.create_sheet('사용 내역')
    ex.append(('세부항목', '산출내역', '날짜', '내역', '금액'))
    for c in ex[1]:
        c.font = bold
        c.fill = fill
    names = {c['id']: c['name'] for c in categories}
    for it in items:
        for e in sorted(expenses_by_item.get(it['id'], []), key=lambda e: (e.get('spent_on') or '', e.get('id') or 0)):
            ex.append((names.get(it['category_id'], ''), it['description'], e.get('spent_on') or '',
                       e.get('purpose') or '', int(e['amount'])))
            ex.cell(ex.max_row, 5).number_format = money
    for col, wd in zip('ABCDE', (18, 34, 12, 30, 14)):
        ex.column_dimensions[col].width = wd
    ex.freeze_panes = 'A2'
    for sheet in (ws, ex):
        for c in sheet[1]:
            c.alignment = Alignment(horizontal='center')
    wb.save(path)


def _match_import(olds, news):
    """지금 항목(olds)과 새로 가져온 항목(news)을 산출내역으로 짝짓기 → (짝[(old, new)], 빠진 old, 새 new).
    같은 산출내역이 여럿이면 원가통계비목까지 같은 것 먼저, 그다음 차례대로."""
    def key(text):
        return ''.join((text or '').split())
    left = list(olds)
    pairs, new = [], []
    for it in news:
        k = key(it['description'])
        hit = next((o for o in left if key(o['description']) == k
                    and key(o['cost_type']) == key(it['cost_type'])), None)
        if hit is None:
            hit = next((o for o in left if key(o['description']) == k), None)
        if hit is None:
            new.append(it)
        else:
            left.remove(hit)
            pairs.append((hit, it))
    return pairs, left, new


class _ImportChangesDialog(QDialog):
    """다시 가져오기 전 「이렇게 바뀌어요」: 바뀌는 집행액 · 예산, 새 항목, 빠지는 항목."""
    COLORS = {'up': None, 'budget': None, 'new': '#16A34A', 'gone': None}

    def __init__(self, changes, parent=None):
        super().__init__(parent)
        self.setWindowTitle('가져오기 확인')
        self.setStyleSheet(STYLE)
        self.setMinimumWidth(_sz(px(440)))
        v = QVBoxLayout(self)
        v.setContentsMargins(px(22), px(18), px(22), px(18))
        v.setSpacing(px(6))
        t = QLabel('이렇게 바뀌어요')
        t.setObjectName('SectionTitle')
        sub = QLabel('지금 예산과 가져올 자료를 비교했어요')
        sub.setObjectName('SectionMeta')
        v.addWidget(t)
        v.addWidget(sub)
        v.addSpacing(px(6))
        box = QFrame()
        box.setObjectName('Card')
        bl = QVBoxLayout(box)
        bl.setContentsMargins(px(14), px(6), px(14), px(6))
        bl.setSpacing(0)
        self.rows = []
        if not changes:
            none = QLabel('바뀌는 숫자가 없어요.')
            none.setObjectName('Muted')
            none.setContentsMargins(0, px(8), 0, px(8))
            bl.addWidget(none)
        color = {'up': C.OK_TEXT, 'budget': C.BODY, 'new': '#16A34A', 'gone': C.FAINT}
        shown = changes[:12]
        for name, what, kind in shown:
            row = QHBoxLayout()
            row.setContentsMargins(0, px(7), 0, px(7))
            a = QLabel(name)
            a.setStyleSheet(f'color: {C.TEXT};')
            b = QLabel(what)
            b.setStyleSheet(f'color: {color[kind]}; font-weight: 700;')
            row.addWidget(a, 1)
            row.addWidget(b)
            bl.addLayout(row)
            self.rows.append((name, what, kind))
        if len(changes) > len(shown):
            more = QLabel(f'그 밖에 {len(changes) - len(shown)}개')
            more.setObjectName('Muted')
            more.setContentsMargins(0, px(6), 0, px(6))
            bl.addWidget(more)
        v.addWidget(box)
        note = QLabel('✓ 적어 둔 사용 내역과 완료 표시, 자료에 없는 항목은 그대로 둬요')
        note.setStyleSheet(_scale_qss('background: #F0FDF4; color: #166534; border-radius: 8px; padding: 9px 12px;'))
        v.addSpacing(px(6))
        v.addWidget(note)
        btns = QHBoxLayout()
        btns.addStretch()
        ok = QPushButton('가져오기')
        ok.setObjectName('Primary')
        ok.setDefault(True)
        ok.clicked.connect(self.accept)
        cancel = QPushButton('취소')
        cancel.setAutoDefault(False)
        cancel.clicked.connect(self.reject)
        btns.addWidget(ok)
        btns.addWidget(cancel)
        v.addSpacing(px(8))
        v.addLayout(btns)


class _ImportPreviewDialog(QDialog):
    """가져올 내용을 세부항목별로 보여 준다. 칸을 두 번 눌러 고칠 수 있고, 확인이 필요한 줄은 노란색.

    결과: self.categories (고친 내용), self.mode ('append' | 'update' | 'replace')
    """
    _COLS = ('원가통계비목', '산출내역', '예산현액', '집행액', '잔액')

    def __init__(self, source_text, categories, has_existing, existing_names=(), parent=None):
        super().__init__(parent)
        self.setWindowTitle('가져오기 확인')
        self.setStyleSheet(STYLE)
        _set_min(self, 860, 620)
        self.mode = None
        self.categories = []
        self._src = categories
        self._existing = set(existing_names)

        v = QVBoxLayout(self)
        v.setContentsMargins(px(22), px(18), px(22), px(18))
        v.setSpacing(px(8))
        title = QLabel('가져올 내용을 확인하세요')
        title.setObjectName('SectionTitle')
        src = QLabel(source_text)
        src.setObjectName('Meta')
        self.lbl_sum = QLabel()
        self.lbl_sum.setTextFormat(Qt.RichText)
        hint = QLabel('칸을 두 번 눌러 고칠 수 있어요 (세부항목 이름도). 노란 줄은 숫자를 다시 확인해 주세요.')
        hint.setObjectName('Muted')
        for w in (title, src, self.lbl_sum, hint):
            v.addWidget(w)

        t = self.table = QTableWidget()
        t.setColumnCount(len(self._COLS))
        t.setHorizontalHeaderLabels(list(self._COLS))
        t.verticalHeader().setVisible(False)
        t.setShowGrid(False)
        t.setSelectionMode(QAbstractItemView.SingleSelection)
        t.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed
                          | QAbstractItemView.SelectedClicked)
        hdr = t.horizontalHeader()
        hdr.setHighlightSections(False)
        hdr.setSectionsClickable(False)
        for col in range(len(self._COLS)):
            hdr.setSectionResizeMode(col, QHeaderView.Fixed)
            t.horizontalHeaderItem(col).setTextAlignment(
                (Qt.AlignRight if col >= 2 else Qt.AlignLeft) | Qt.AlignVCenter)
        hdr.setSectionResizeMode(1, QHeaderView.Stretch)
        for col, wd in ((0, 150), (2, 112), (3, 112), (4, 112)):
            t.setColumnWidth(col, wd)
        t.setStyleSheet(_scale_qss(f'QTableWidget {{ border: 1px solid {C.BORDER}; border-radius: 10px; }}'))
        self._map = []
        rows = []
        for ci, cat in enumerate(categories):
            rows.append(('cat', ci, None))
            for ii in range(len(cat['items'])):
                rows.append(('item', ci, ii))
        t.setRowCount(len(rows))
        R, L = Qt.AlignRight | Qt.AlignVCenter, Qt.AlignLeft | Qt.AlignVCenter
        for r, (kind, ci, ii) in enumerate(rows):
            self._map.append((kind, ci, ii))
            cat = categories[ci]
            if kind == 'cat':
                it = QTableWidgetItem(cat['name'])
                f = QFont(t.font())
                f.setBold(True)
                it.setFont(f)
                it.setForeground(QColor(C.ACCENT_HI))
                it.setBackground(QColor(C.ACCENT_SOFT))
                it.setToolTip('이미 있는 세부항목이에요' if cat['name'] in self._existing else '새 세부항목')
                t.setItem(r, 0, it)
                t.setSpan(r, 0, 1, len(self._COLS))
                t.setRowHeight(r, 34)
                continue
            item = cat['items'][ii]
            warn = item.get('warn') or []
            vals = (item['cost_type'], item['description'], _fmt(item['budget']), _fmt(item['spent']),
                    _fmt(item['budget'] - item['spent']))
            for col, text in enumerate(vals):
                it = QTableWidgetItem(text)
                it.setTextAlignment(R if col >= 2 else L)
                if col == 4:
                    it.setFlags(Qt.ItemIsEnabled)
                    it.setForeground(QColor(C.NEG if item['budget'] - item['spent'] < 0 else C.MUTED))
                if warn:
                    it.setBackground(QColor(C.WARN_BG))
                    it.setToolTip('\n'.join(warn))
                t.setItem(r, col, it)
            t.setRowHeight(r, 30)
        t.itemChanged.connect(self._on_changed)
        v.addWidget(t, 1)

        self._radios = {}
        box = QVBoxLayout()
        box.setSpacing(px(4))
        if has_existing:
            group = QButtonGroup(self)
            for key, text in (('update', '같은 이름의 세부항목은 숫자만 새로 맞추고, 나머지는 추가 (추천 · 사용 내역 · 항목 유지)'),
                              ('append', '지금 있는 내용은 그대로 두고 모두 추가'),
                              ('replace', '지금 있는 예산을 모두 지우고 이것으로 교체')):
                rb = QRadioButton(text)
                group.addButton(rb)
                box.addWidget(rb)
                self._radios[key] = rb
            self._radios['update'].setChecked(True)
        v.addLayout(box)

        btns = QHBoxLayout()
        btns.addStretch()
        b_ok = QPushButton('가져오기')
        b_ok.setObjectName('Primary')
        b_ok.setDefault(True)
        b_ok.clicked.connect(self._accept)
        b_cancel = QPushButton('취소')
        b_cancel.setAutoDefault(False)
        b_cancel.clicked.connect(self.reject)
        btns.addWidget(b_ok)                              # 가져오기 왼쪽 · 취소 오른쪽
        btns.addWidget(b_cancel)
        v.addLayout(btns)
        self.btn_import, self.btn_cancel = b_ok, b_cancel
        self._update_sum()

    def _read(self):
        """표 → 세부항목 목록 (고친 내용 반영)."""
        cats = []
        for r, (kind, ci, ii) in enumerate(self._map):
            if kind == 'cat':
                cats.append({'name': (self.table.item(r, 0).text() or '').strip() or '미분류', 'items': []})
                continue
            txt = [(self.table.item(r, c).text() if self.table.item(r, c) else '').strip() for c in range(4)]
            if not txt[1] and not _parse_amount(txt[2]):
                continue                     # 내용도 금액도 지운 줄은 뺀다
            cats[-1]['items'].append({'cost_type': txt[0] or '일반', 'description': txt[1] or '(내용 없음)',
                                      'budget': _parse_amount(txt[2]), 'spent': _parse_amount(txt[3])})
        return [c for c in cats if c['items']]

    def _on_changed(self, it):
        r = it.row()
        kind = self._map[r][0] if r < len(self._map) else None
        if kind == 'item' and it.column() in (2, 3):
            t = self.table
            t.blockSignals(True)
            b, s = _parse_amount(t.item(r, 2).text()), _parse_amount(t.item(r, 3).text())
            t.item(r, 2).setText(_fmt(b))
            t.item(r, 3).setText(_fmt(s))
            t.item(r, 4).setText(_fmt(b - s))
            t.item(r, 4).setForeground(QColor(C.NEG if b - s < 0 else C.MUTED))
            t.blockSignals(False)
        self._update_sum()

    def _update_sum(self):
        cats = self._read()
        b = sum(i['budget'] for c in cats for i in c['items'])
        s = sum(i['spent'] for c in cats for i in c['items'])
        n = sum(len(c['items']) for c in cats)
        warn = sum(1 for c in self._src for i in c['items'] if i.get('warn'))
        same = sum(1 for c in cats if c['name'] in self._existing)
        parts = [f'세부항목 <b>{len(cats)}</b>개', f'항목 <b>{n}</b>개', f'예산현액 <b>{_fmt(b)}원</b>',
                 f'집행액 <b>{_fmt(s)}원</b>', f'잔액 <b>{_fmt(b - s)}원</b>']
        if same:
            parts.append(f'이미 있는 세부항목 <b>{same}</b>개')
        if warn:
            parts.append(f'<span style="color:#B45309">확인 필요 <b>{warn}</b>줄</span>')
        self.lbl_sum.setText(' · '.join(parts))

    def _accept(self):
        cats = self._read()
        if not cats:
            QMessageBox.warning(self, '가져오기', '가져올 항목이 없습니다.')
            return
        self.categories = cats
        self.mode = next((k for k, rb in self._radios.items() if rb.isChecked()), 'append')
        self.accept()


# ── 예산 항목 추가/수정 다이얼로그 ────────────────────────────────
class _EntryRow(QWidget):
    """사용 내역 한 줄. 마우스를 올린 동안만 고치기 · 지우기 단추를 보인다."""

    def __init__(self):
        super().__init__()
        self.buttons = []
        self.setAttribute(Qt.WA_StyledBackground, False)

    def show_buttons(self, on):
        for b in self.buttons:
            b.setVisible(on)

    def enterEvent(self, e):
        self.show_buttons(True)
        super().enterEvent(e)

    def leaveEvent(self, e):
        # 줄 안의 단추 · 글자로 옮겨 가도 '떠남'이 오므로, 마우스가 정말 줄 밖으로 나갔을 때만 숨긴다
        from PyQt5.QtGui import QCursor
        if not self.rect().contains(self.mapFromGlobal(QCursor.pos())):
            self.show_buttons(False)
        super().leaveEvent(e)


class _RowIconButton(QPushButton):
    """사용 내역 줄의 작은 선 아이콘 단추 (연필 · 휴지통). 벡터 아이콘이라 화면 배율이 커도 선명.
    평소엔 옅은 회색, 마우스를 올리면 옅은 바탕의 둥근 네모와 진한 색 아이콘."""
    ICON = 15
    SIDE = 26

    @classmethod
    def side(cls):
        return _sz(cls.SIDE)

    def __init__(self, icon, hover_color, hover_bg, tip, icon_px=None, side=None):
        super().__init__()
        # 굵은 선(-bold): 가는 선은 작은 크기에서 1px 회색 선으로 흐릿하게 보였다
        bold = icon + '-bold'
        try:
            qta.icon(bold)
            icon = bold
        except Exception:
            pass
        self._icons = (qta.icon(icon, color=C.MUTED), qta.icon(icon, color=hover_color))
        self.setIcon(self._icons[0])
        # 크기는 화면 배율(px)까지 곱한다: 125%·150%에서도 글자와 같은 비율로 커져서
        # 작은 그림을 늘려 그리지 않고 그 크기로 바로 그린다
        ip = _sz(icon_px or self.ICON)
        self.setIconSize(QSize(ip, ip))
        sd = _sz(side) if side else self.side()
        self.setFixedSize(sd, sd)
        self.setCursor(Qt.PointingHandCursor)
        self.setToolTip(tip)
        self.setFlat(True)
        base = _scale_qss(f'border: none; padding: 0; border-radius: {min(C.R_ICON, 6)}px;')
        self._qss = (f'QPushButton {{ {base} background: transparent; }}',
                     f'QPushButton {{ {base} background: {hover_bg}; }}')
        self.setStyleSheet(self._qss[0])

    def set_hot(self, on):
        """마우스를 올린 모양 (진한 아이콘 + 옅은 바탕)."""
        self.setIcon(self._icons[1 if on else 0])
        self.setStyleSheet(self._qss[1 if on else 0])

    def enterEvent(self, e):
        self.set_hot(True)
        super().enterEvent(e)

    def leaveEvent(self, e):
        self.set_hot(False)
        super().leaveEvent(e)


def _make_selectable(label):
    """글자를 마우스로 드래그해서 고르고 Ctrl+C로 복사할 수 있게. 우클릭은 표의 줄 메뉴로 넘긴다."""
    label.setTextInteractionFlags(Qt.TextSelectableByMouse)
    label.setContextMenuPolicy(Qt.NoContextMenu)
    return label


class _SelectableName(QLabel):
    """산출내역 이름: 드래그하면 글자 고르기, 그냥 한 번 누르면 clicked (펼치기)."""
    clicked = pyqtSignal()

    def __init__(self, text=''):
        super().__init__(text)
        _make_selectable(self)
        self._press = None

    def paintEvent(self, e):
        # 칸이 좁으면 글자를 뚝 자르지 않고 끝을 …로 (글자를 고르는 중이면 원래대로)
        box = self.contentsRect()
        if self.hasSelectedText() or self.fontMetrics().horizontalAdvance(self.text()) <= box.width():
            super().paintEvent(e)
            return
        from PyQt5.QtGui import QPainter
        p = QPainter(self)
        p.setFont(self.font())
        p.setPen(self.palette().color(self.foregroundRole()))
        p.drawText(box, Qt.AlignLeft | Qt.AlignVCenter, self.fontMetrics().elidedText(self.text(), Qt.ElideRight, box.width()))
        p.end()

    def mousePressEvent(self, e):
        self._press = e.pos() if e.button() == Qt.LeftButton else None
        super().mousePressEvent(e)

    def mouseDoubleClickEvent(self, e):
        # 더블클릭: 이름 전체를 고른다 (Ctrl+C로 바로 복사)
        if e.button() == Qt.LeftButton:
            self._press = None
            self._dbl = True
            self.setSelection(0, len(self.text()))
            self.setFocus(Qt.MouseFocusReason)
            return
        super().mouseDoubleClickEvent(e)

    def mouseReleaseEvent(self, e):
        if getattr(self, '_dbl', False):          # 더블클릭 직후 손을 뗄 때는 펼치기 · 선택 해제 없음
            self._dbl = False
            return
        super().mouseReleaseEvent(e)
        start, self._press = self._press, None
        if (start is not None and e.button() == Qt.LeftButton and not self.hasSelectedText()
                and (e.pos() - start).manhattanLength() < QApplication.startDragDistance()):
            self.clicked.emit()


class _DescCell(QWidget):
    """이름 칸: 이름(굵게) + 아래에 「비목 · 예산」. 누르면 명목별 사용 내역이 펼쳐진다.
    펼침·더 보기 상태는 state(창을 여는 동안만 유지)에 둔다."""
    SHOW = 5                                       # 펼쳤을 때 먼저 보여 줄 건수

    def __init__(self, table, row, item, state, expenses, on_delete, done=False, on_edit=None, actions=None):
        super().__init__()
        self._table, self._row, self._item = table, row, item
        self._state, self._on_delete, self._done = state, on_delete, done
        self._on_edit = on_edit                    # 사용 내역 고치기 (기록 dict, 명목 없음이면 id None)
        h = QHBoxLayout(self)
        h.setContentsMargins(px(2), 0, 0, 0)
        h.setSpacing(px(6))
        # 이름: 드래그해서 고를 수 있는 글자 (그냥 한 번 누르면 펼치기) · ▸: 사용 내역이 있을 때만 펼치기/접기
        self.lbl_name = _SelectableName(item['description'])
        self.lbl_name.clicked.connect(self._toggle)
        self.lbl_name.setMinimumWidth(1)               # 좁으면 글자 끝을 자르고, 단추 자리는 지킨다
        self.lbl_name.setToolTip(f"{item['description']}\n드래그 · 더블클릭으로 고른 뒤 Ctrl+C로 복사\n우클릭: 지출 추가 · 수정 · 완료 · 삭제")
        self.lbl_name.setStyleSheet(
            f'QLabel {{ background: transparent; color: {C.FAINT if done else C.TEXT}; '
            f'font-size: {_pt(11)}pt; font-weight: 600; }} QLabel:hover {{ color: {C.ACCENT}; }}')
        name_font = self.lbl_name.font()
        name_font.setStrikeOut(done)
        self.lbl_name.setFont(name_font)
        self.btn_toggle = QPushButton()
        self.btn_toggle.setCursor(Qt.PointingHandCursor)
        self.btn_toggle.setFlat(True)
        self.btn_toggle.setFixedSize(_sz(18), _sz(18))
        self.btn_toggle.setToolTip('사용 내역 펼치기/접기')
        self.btn_toggle.setStyleSheet('QPushButton { border: none; background: transparent; padding: 0; }')
        self.btn_toggle.clicked.connect(self._toggle)
        cost = (item.get('cost_type') or '').strip()
        self.lbl_cost = _ElideLabel()
        self.lbl_cost.setObjectName('Small')
        self.lbl_cost.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Preferred)
        self.lbl_cost.setMinimumWidth(1)
        self.lbl_cost.setText((f'{cost} · ' if cost else '') + f"예산 {_fmt(item['budget'])}")
        self.lbl_sum = QLabel()                        # 「⚠ 기록 초과」 (기록 합계가 집행액보다 클 때만)
        self.lbl_sum.setStyleSheet(f'color: {C.NEG}; font-size: {_pt(10)}pt; background: transparent;')
        text = QVBoxLayout()
        text.setSpacing(px(2))
        text.addStretch(1)
        for pair, gap in (((self.lbl_name, self.btn_toggle), 4), ((self.lbl_cost, self.lbl_sum), 8)):
            line = QHBoxLayout()
            line.setSpacing(px(gap))
            for w in pair:
                line.addWidget(w)
            line.addStretch(1)
            text.addLayout(line)
        text.addStretch(1)
        h.addLayout(text, 1)
        # 이름 칸 오른쪽 끝, 마우스를 올린 줄에만: [✎] [＋ 지출] (완료한 항목은 [↺ 완료 취소]만)
        # 완료 · 삭제는 우클릭 메뉴, 복사는 이름을 드래그(또는 더블클릭)한 뒤 Ctrl+C
        actions = actions or {}
        self.row_buttons = {}
        for key in ('done',) if done else ('edit', 'spend'):
            if key not in actions:
                continue
            if key == 'spend':
                b = QPushButton('＋ 지출')
                b.setObjectName('RowAdd')
                b.setFixedHeight(_sz(27))
                b.setCursor(Qt.PointingHandCursor)
                b.setFocusPolicy(Qt.NoFocus)
                b.setToolTip('지출 추가')
            else:
                icon, tip = {'done': ('ph.arrow-counter-clockwise', '완료 취소'),
                             'edit': ('ph.pencil-simple', '수정')}[key]
                b = _RowIconButton(icon, C.ACCENT, C.ACCENT_SOFT, tip, icon_px=15, side=27)
            b.clicked.connect(lambda _, f=actions[key]: f())
            h.addWidget(b, 0, Qt.AlignVCenter)
            self.row_buttons[key] = b
        self.btn_spend = self.row_buttons.get('spend')   # 완료한 줄은 None

        self.detail = QWidget(self)                 # 항목 줄 아래의 숨은 줄에 들어간다 (_fill_row)
        self.detail.setStyleSheet('background: transparent;')
        self._dv = QVBoxLayout(self.detail)
        self._dv.setContentsMargins(px(2), px(2), 0, px(6))
        self._dv.setSpacing(px(3))
        self.set_expenses(expenses)

    def _open(self):
        return bool(self._state.get('open'))

    def set_expenses(self, expenses):
        """사용 내역이 바뀌면 요약과 펼친 내용을 새로 그린다."""
        self._expenses = list(expenses)
        used = sum(e['amount'] for e in self._expenses)
        unassigned = int(self._item['spent']) - used
        self.lbl_sum.setText('⚠ 기록 초과' if unassigned < 0 else '')
        self.btn_toggle.setVisible(bool(self._expenses) or unassigned != 0)   # 펼칠 것이 있을 때만 ▸
        self.lbl_name.setText(self._item['description'])
        self.btn_toggle.setIcon(qta.icon('ph.caret-down-bold' if self._open() else 'ph.caret-right-bold', color=C.MUTED))
        ip = _sz(12)                          # 화면 배율에 맞는 크기로 바로 그려 선명하게
        self.btn_toggle.setIconSize(QSize(ip, ip))
        self._rebuild_detail(unassigned)
        self.detail.setVisible(self._open())
        self._fit_row()

    @staticmethod
    def _clear_layout(layout):
        while layout.count():
            it = layout.takeAt(0)
            w = it.widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()
            elif it.layout() is not None:
                _DescCell._clear_layout(it.layout())

    def _rebuild_detail(self, unassigned):
        self._clear_layout(self._dv)
        if unassigned > 0:
            self._dv.addWidget(self._entry_row('', '명목 없음', unassigned,
                                               ex={'id': None, 'amount': unassigned, 'purpose': '', 'spent_on': ''}))
        more = bool(self._state.get('more'))
        shown = self._expenses if more else self._expenses[:self.SHOW]
        for ex in shown:
            self._dv.addWidget(self._entry_row(ex['spent_on'] or '-', ex['purpose'], ex['amount'], ex['id'], ex))
        if len(self._expenses) > self.SHOW:
            left = len(self._expenses) - self.SHOW
            btn = QPushButton('접기' if more else f'더 보기 ({left}건 더)')
            btn.setFlat(True)
            btn.setCursor(Qt.PointingHandCursor)
            btn.setStyleSheet(f'QPushButton {{ text-align: left; border: none; background: transparent; '
                              f'padding: 0; color: {C.ACCENT_HI}; font-size: {_pt(10)}pt; }}')
            btn.clicked.connect(self._toggle_more)
            self._dv.addWidget(btn)
        if unassigned < 0:
            warn = QLabel('⚠ 기록 합계가 집행액보다 큽니다. 집행액을 직접 낮췄다면 기록을 확인하세요.')
            warn.setWordWrap(True)
            warn.setStyleSheet(f'color: {C.NEG}; font-size: {_pt(10)}pt; background: transparent;')
            self._dv.addWidget(warn)

    def _entry_row(self, date, purpose, amount, eid=None, ex=None):
        """사용 내역 한 줄: 날짜 · 내역 · [연필] [휴지통] ······ 금액.
        단추는 내역 바로 오른쪽, 그 줄에 마우스를 올렸을 때만. 글자는 드래그해서 복사, 줄을 더블클릭하면 고치기."""
        row_w = _EntryRow()
        row = QHBoxLayout(row_w)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(px(8))
        d = QLabel(date)
        d.setFixedWidth(_sizes()['date_w'])
        d.setStyleSheet(f'color: {C.MUTED}; font-size: {_pt(10)}pt; background: transparent;')
        p = QLabel(purpose or ('(내역 미입력)' if eid is not None else purpose))
        p.setStyleSheet(f'color: {C.TEXT if purpose or eid is None else C.FAINT}; font-size: {_pt(10)}pt; background: transparent;')
        a = QLabel(f"{_fmt(amount)}원")
        a.setStyleSheet(f'color: {C.TEXT}; font-size: {_pt(10)}pt; font-weight: 700; background: transparent;')
        a.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        for lb in (d, p, a):
            _make_selectable(lb)
        row.addWidget(d)
        row.addWidget(p)
        btns = QHBoxLayout()                          # 아이콘 단추 둘은 조금 붙여서
        btns.setSpacing(px(4))
        row.addLayout(btns)
        row.addStretch(1)
        row.addWidget(a)
        if ex is not None and self._on_edit is not None:
            for lb in (d, p, a):
                lb.installEventFilter(self)
                lb.setProperty('expense', ex)
            e = _RowIconButton('ph.pencil-simple', C.ACCENT, C.ACCENT_SOFT,
                               '내역 · 날짜 적기 (기록으로 남겨요)' if eid is None else '이 사용 내역 고치기')
            e.clicked.connect(lambda _, ex=ex: self._on_edit(ex))
            btns.addWidget(e)
            row_w.buttons.append(e)
        if eid is not None:
            x = _RowIconButton('ph.trash', C.NEG, C.OVER_SOFT, '이 사용 내역 지우기 (집행액도 그만큼 줄어요)')
            x.clicked.connect(lambda _, eid=eid: self._on_delete(eid))
            btns.addWidget(x)
            row_w.buttons.append(x)
        h = _RowIconButton.side()                     # 단추가 숨어도 줄 높이는 그대로
        row_w.setMinimumHeight(h)
        row_w.show_buttons(False)
        return row_w

    def eventFilter(self, obj, e):
        # 사용 내역 줄 글자를 더블클릭하면 고치기 (낱말 고르기 대신)
        if e.type() == QEvent.MouseButtonDblClick and e.button() == Qt.LeftButton:
            ex = obj.property('expense')
            if ex is not None and self._on_edit is not None:
                self._on_edit(ex)
                return True
        return super().eventFilter(obj, e)

    def _toggle(self):
        self._state['open'] = not self._open()
        self.set_expenses(self._expenses)

    def _toggle_more(self):
        self._state['more'] = not self._state.get('more')
        self._rebuild_detail(int(self._item['spent']) - sum(e['amount'] for e in self._expenses))
        self._fit_row()

    def _fit_row(self):
        """펼치면 항목 줄 아래의 숨은 줄이 나타나 사용 내역을 보여 주고, 접으면 숨긴다.
        숨은 줄은 항목을 비목 칩으로 거르면 함께 숨는다."""
        t, r = self._table, self._row
        open_ = self._open()
        t.detail_open[r // 2] = open_
        hidden = (not open_) or t.isRowHidden(r)
        t.setRowHidden(r + 1, hidden)
        if not hidden:
            span = sum(t.columnWidth(c) for c in range(t.columnCount()))
            h = self.detail.heightForWidth(span)
            if h < 0:
                h = self.detail.sizeHint().height()
            t.setRowHeight(r + 1, h + px(8))
        t.sync_geometry()


class _SpendDialog(QDialog):
    """[쓴 돈 추가]: 이번에 쓴 금액 · 내역 · 날짜만 적는 작은 창. 넣으면 집행액에 더하고 사용 내역에 남긴다.
    expense를 주면 「사용 내역 수정」: 그 기록 값을 채워 열고, 금액 차이만큼 집행액이 바뀐다.
    (expense['id']가 None이면 「명목 없음」 금액을 기록으로 남기기)"""
    RECENT = 3

    QUICK = ((10000, '+1만'), (50000, '+5만'), (100000, '+10만'))

    def __init__(self, item, expenses=(), parent=None, expense=None, suggestions=()):
        super().__init__(parent)
        from datetime import date
        self._expense = expense
        self._old = int(expense['amount']) if expense else 0      # 고치기 전 금액 (이미 집행액에 들어 있음)
        title_text = '지출 추가' if expense is None else '사용 내역 수정'
        self.setWindowTitle(title_text)
        self.setStyleSheet(STYLE)
        self.setMinimumWidth(_sz(px(400)))
        self._item = item
        self.result_data = None

        v = QVBoxLayout(self)
        v.setContentsMargins(px(20), px(18), px(20), px(18))
        v.setSpacing(px(6))
        title = QLabel(title_text)
        title.setObjectName('SectionTitle')
        sub = QLabel(f"{item['description']} · {item['cost_type'] or '일반'}")
        sub.setObjectName('SectionMeta')
        sub.setWordWrap(True)
        v.addWidget(title)
        v.addWidget(sub)
        v.addSpacing(px(6))

        amount_label = _ItemDialog._label('금액' if expense is None else '사용 금액')   # 내역 칸 아래에 놓음
        self.edit_spend_now = QLineEdit()                 # 왼쪽 정렬 (다른 칸과 같은 방향, 커서가 왼쪽에서 시작)
        _attach_zero_hint(self.edit_spend_now)            # 흐린 0 · 칸을 누르면 사라짐
        self.edit_spend_now.setStyleSheet(_scale_qss(
            f'QLineEdit {{ font-size: {_pt(16)}pt; font-weight: 700; padding: 8px 12px; border: 1px solid {C.ACCENT_LINE}; }}'
            f'QLineEdit:focus {{ border: 1px solid {C.FOCUS}; }}'))
        _attach_amount_format(self.edit_spend_now)
        # 빠른 금액: +1만 · +5만 · +10만 (적은 금액에 더함) · 남은 돈 전부
        quick = QHBoxLayout()
        quick.setSpacing(px(6))
        self.quick_buttons = {}
        for amount, text in self.QUICK:
            b = QPushButton(text)
            b.setObjectName('Chip')
            b.setAutoDefault(False)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(lambda _, a=amount: self._add_amount(a))
            quick.addWidget(b)
            self.quick_buttons[text] = b
        rest = item['budget'] - (item['spent'] - self._old)
        b = QPushButton('남은 돈 전부')
        b.setObjectName('Chip')
        b.setAutoDefault(False)
        b.setCursor(Qt.PointingHandCursor)
        b.setEnabled(rest > 0)
        b.setToolTip(f'{_fmt(max(rest, 0))}원')
        b.clicked.connect(lambda: (self.edit_spend_now.setText(_fmt(max(rest, 0))), self.edit_spend_now.setFocus()))
        quick.addWidget(b)
        self.quick_buttons['남은 돈 전부'] = b
        quick.addStretch(1)

        v.addSpacing(px(4))
        # 맨 위: 왼쪽 「내역」 · 오른쪽 「날짜」 (그 아래 금액)
        labels = QHBoxLayout()
        labels.setSpacing(px(8))
        labels.addWidget(_ItemDialog._label('내역'), 1)
        lbl_date = _ItemDialog._label('날짜')
        lbl_date.setFixedWidth(_sz(120))
        labels.addWidget(lbl_date)
        v.addLayout(labels)
        where = QHBoxLayout()
        where.setSpacing(px(8))
        self.edit_purpose = QLineEdit()
        self.edit_purpose.setPlaceholderText('예: 11월 방과후 강사료')
        names = []                                     # 전에 내역 이름을 이어 주기 (최근 것 먼저, 겹치지 않게)
        for n in suggestions:
            n = (n or '').strip()
            if n and n not in names:
                names.append(n)
        if names:
            comp = QCompleter(names, self.edit_purpose)
            comp.setCaseSensitivity(Qt.CaseInsensitive)
            comp.setFilterMode(Qt.MatchContains)
            comp.setMaxVisibleItems(6)
            comp.popup().setStyleSheet(STYLE)
            self.edit_purpose.setCompleter(comp)
        self.edit_spend_date = QLineEdit(date.today().isoformat())
        self.edit_spend_date.setFixedWidth(_sz(120))
        self.edit_spend_date.setToolTip('사용한 날짜 (예: 2026-11-10)')
        where.addWidget(self.edit_purpose, 1)
        where.addWidget(self.edit_spend_date)
        v.addLayout(where)
        v.addSpacing(px(6))
        v.addWidget(amount_label)                         # 맨 위 내역 · 날짜 → 그 아래 금액
        v.addWidget(self.edit_spend_now)
        v.addLayout(quick)

        self.lbl_spend_preview = QLabel()
        self.lbl_spend_preview.setTextFormat(Qt.RichText)
        self.lbl_spend_preview.setWordWrap(False)            # 한 줄 (잔액만)
        self.lbl_spend_preview.setStyleSheet(_scale_qss(f'background: {C.SURFACE}; border: 1px solid {C.BORDER}; '
                                             f'border-radius: 8px; padding: 9px 12px; color: {C.MUTED}; font-size: {_pt(10)}pt;'))
        self.lbl_spend_preview.ensurePolished()
        _fm = self.lbl_spend_preview.fontMetrics()
        self.lbl_spend_preview.setMinimumHeight(_fm.lineSpacing() + px(24))
        v.addSpacing(px(6))
        v.addWidget(self.lbl_spend_preview)

        if expense is not None:                         # 고치기: 지금 값을 채워 둔다
            self.edit_spend_now.setText(_fmt(self._old))
            self.edit_purpose.setText(expense.get('purpose') or '')
            if expense.get('spent_on'):
                self.edit_spend_date.setText(expense['spent_on'])
        recent = [] if expense is not None else list(expenses)[:self.RECENT]   # 최근 쓴 돈 (참고용)
        if recent:
            v.addSpacing(px(4))
            cap = QLabel('최근 지출')
            cap.setStyleSheet(f'color: {C.FAINT}; font-size: {_pt(10)}pt; font-weight: 600;')
            v.addWidget(cap)
            for ex in recent:
                row = QHBoxLayout()
                d = QLabel(ex.get('spent_on') or '-')
                d.setFixedWidth(_sizes()['date_w'])
                d.setStyleSheet(f'color: {C.FAINT}; font-size: {_pt(10)}pt;')
                pu = QLabel(ex.get('purpose') or '(내역 미입력)')
                pu.setStyleSheet(f'color: {C.BODY}; font-size: {_pt(10)}pt;')
                am = QLabel(f"{_fmt(ex['amount'])}원")
                am.setStyleSheet(f'color: {C.BODY}; font-size: {_pt(10)}pt; font-weight: 600;')
                row.addWidget(d)
                row.addWidget(pu, 1)
                row.addWidget(am)
                v.addLayout(row)

        btns = QHBoxLayout()
        btns.addStretch()
        self.btn_save = QPushButton('저장')
        self.btn_save.setObjectName('Primary')
        self.btn_save.setDefault(True)                    # Enter → 넣기
        self.btn_save.clicked.connect(self._save)
        self.btn_cancel = QPushButton('취소')
        self.btn_cancel.setAutoDefault(False)
        self.btn_cancel.clicked.connect(self.reject)
        btns.addWidget(self.btn_save)
        btns.addWidget(self.btn_cancel)
        v.addSpacing(px(8))
        v.addLayout(btns)

        self.edit_spend_now.textChanged.connect(self._update_spend_preview)
        self._update_spend_preview()
        QWidget.setTabOrder(self.edit_purpose, self.edit_spend_now)   # Tab: 내역 → 금액 → 날짜
        QWidget.setTabOrder(self.edit_spend_now, self.edit_spend_date)
        (self.edit_purpose if expense is None else self.edit_spend_now).setFocus()   # 새 지출은 내역부터

    def _add_amount(self, amount):
        self.edit_spend_now.setText(_fmt(_parse_amount(self.edit_spend_now.text()) + amount))
        self.edit_spend_now.setFocus()

    def _update_spend_preview(self):
        """잔액만: 금액을 적기 전에는 지금 잔액, 적으면 '지금 → 바뀔 잔액'."""
        budget = self._item['budget']
        base = self._item['spent'] - self._old          # 고치기면 원래 금액을 뺀 집행액에서 시작
        add = _parse_amount(self.edit_spend_now.text())
        rem_before = budget - self._item['spent']
        if self._expense is not None:                   # 고치기: 지금 잔액 → 바뀔 잔액 (같으면 지금 잔액만)
            rem_after = budget - base - add
            color = _bal_color(rem_after, pct=_pct(base + add, budget))
            if add <= 0 or rem_after == rem_before:
                self.lbl_spend_preview.setText(f'남은 돈 <b style="color:{color}">{_fmt(rem_before)}원</b>')
            else:
                self.lbl_spend_preview.setText(f'남은 돈 {_fmt(rem_before)} → <b style="color:{color}">{_fmt(rem_after)}원</b>')
            return
        if add <= 0:
            self.lbl_spend_preview.setText(
                f'남은 돈 <b style="color:{_bal_color(rem_before, pct=_pct(base, budget))}">{_fmt(rem_before)}원</b>')
            return
        rem_after = budget - base - add
        color = _bal_color(rem_after, pct=_pct(base + add, budget))
        self.lbl_spend_preview.setText(f'남은 돈 {_fmt(rem_before)} → <b style="color:{color}">{_fmt(rem_after)}원</b>')

    def _save(self):
        from datetime import datetime
        amount = _parse_amount(self.edit_spend_now.text())
        if amount <= 0:
            QMessageBox.warning(self, '넣기 실패', '쓴 금액을 적어 주세요.'
                                + ('\n기록을 없애려면 줄 끝 ✕를 누르세요.' if self._expense is not None else ''))
            self.edit_spend_now.setFocus()
            return
        spent_on = self.edit_spend_date.text().strip()
        try:
            datetime.strptime(spent_on, '%Y-%m-%d')
        except ValueError:
            QMessageBox.warning(self, '넣기 실패', '날짜를 2026-11-10처럼 적어 주세요.')
            return
        self.result_data = {'amount': amount, 'purpose': self.edit_purpose.text().strip(), 'spent_on': spent_on}
        self.accept()


class _ItemDialog(QDialog):
    def __init__(self, categories, item, default_cat_id, parent=None):
        super().__init__(parent)
        self.setWindowTitle('예산 항목 수정' if item else '새 예산 항목 추가')
        self.setStyleSheet(STYLE)
        _set_min(self, 420)
        self.result_data = None
        self.deleted = False
        self._item = item

        v = QVBoxLayout(self)
        v.setContentsMargins(px(20), px(18), px(20), px(18))
        v.setSpacing(px(10))

        head = QHBoxLayout()
        title = QLabel('예산 항목 수정' if item else '새 예산 항목')
        title.setObjectName('SectionTitle')
        head.addWidget(title)
        head.addStretch()
        if item:                                          # 삭제는 표가 아니라 여기서 (실수로 누르지 않게)
            self.btn_delete = QPushButton('삭제')
            self.btn_delete.setObjectName('Danger')
            self.btn_delete.setIcon(qta.icon('ph.trash', color='#E11D48'))
            self.btn_delete.setIconSize(QSize(_isz(11), _isz(11)))
            self.btn_delete.setCursor(Qt.PointingHandCursor)
            self.btn_delete.setAutoDefault(False)         # Enter로 삭제되는 일이 없게
            self.btn_delete.setToolTip('이 예산 항목을 지웁니다')
            self.btn_delete.clicked.connect(self._delete)
            head.addWidget(self.btn_delete)
        v.addLayout(head)
        v.addSpacing(px(4))

        v.addWidget(self._label('세부항목'))
        self.combo_cat = QComboBox()
        for cat in categories:
            self.combo_cat.addItem(cat['name'], cat['id'])
        idx = self.combo_cat.findData(default_cat_id)
        if idx >= 0:
            self.combo_cat.setCurrentIndex(idx)
        v.addWidget(self.combo_cat)

        v.addWidget(self._label('원가통계비목'))
        # 목록에서 고르기만 (직접 입력 없음): (비목 없음) · 자주 쓰는 비목 ─ 나머지 · 지금 쓰는 비목 ─ 목록 관리…
        self.edit_cost = QComboBox()
        self.edit_cost.setMaxVisibleItems(18)
        self._fill_cost_combo((item or {}).get('cost_type', ''))
        self.edit_cost.activated.connect(self._on_cost_picked)
        v.addWidget(self.edit_cost)

        v.addWidget(self._label('산출내역 (내용)'))
        self.edit_desc = QLineEdit()
        self.edit_desc.setPlaceholderText('예: 교과융합캠프 간식비')
        v.addWidget(self.edit_desc)

        # 쓴 돈은 줄의 [쓴 돈 추가] 창에서 따로 넣는다 (이 창은 항목 정보 고치기만)
        self.edit_spend_now = None
        self.edit_purpose = None
        self.edit_spend_date = None

        amount_row = QHBoxLayout()
        amount_row.setSpacing(px(12))
        budget_col = QVBoxLayout()
        budget_col.setSpacing(px(4))
        budget_col.addWidget(self._label('예산현액 (원)'))
        self.edit_budget = QLineEdit()                    # 비워 두고 흐린 0 (진짜 0이 있으면 앞에 숫자가 붙어 10 → 100)
        self.edit_budget.setAlignment(Qt.AlignRight)
        _attach_amount_format(self.edit_budget)
        _attach_zero_hint(self.edit_budget)
        budget_col.addWidget(self.edit_budget)
        spent_col = QVBoxLayout()
        spent_col.setSpacing(px(4))
        spent_col.addWidget(self._label('집행액 (바로잡기)' if item else '집행액 (지출액)'))
        self.edit_spent = QLineEdit()                    # 비워 두고 흐린 0 (진짜 0이 있으면 앞에 숫자가 붙어 10 → 100)
        self.edit_spent.setAlignment(Qt.AlignRight)
        _attach_amount_format(self.edit_spent)
        _attach_zero_hint(self.edit_spent)
        spent_col.addWidget(self.edit_spent)
        amount_row.addLayout(budget_col)
        amount_row.addLayout(spent_col)
        v.addLayout(amount_row)
        if item:
            note = QLabel('집행액은 잘못 넣은 값을 바로잡을 때만 고쳐요. 새로 쓴 돈은 줄의 [쓴 돈 추가]로 넣으면 '
                          '사용 내역에 남아요.')
            note.setWordWrap(True)
            note.setStyleSheet(f'color: {C.FAINT}; font-size: {_pt(10)}pt;')
            note.ensurePolished()
            note.setMinimumHeight(note.heightForWidth(px(380)))   # 줄바꿈 높이를 미리 잡아 금액 칸이 눌리지 않게
            v.addWidget(note)

        btns = QHBoxLayout()
        btns.addStretch()
        self.btn_save = QPushButton('저장')
        self.btn_save.setObjectName('Primary')
        self.btn_save.setDefault(True)                    # 입력 칸에서 Enter → 저장
        self.btn_save.clicked.connect(self._save)
        self.btn_cancel = QPushButton('취소')
        self.btn_cancel.setAutoDefault(False)             # Enter가 취소를 누르는 일이 없게 (취소는 Esc나 직접 클릭)
        self.btn_cancel.clicked.connect(self.reject)
        btns.addWidget(self.btn_save)                     # 저장 왼쪽 · 취소 오른쪽
        btns.addWidget(self.btn_cancel)
        v.addLayout(btns)

        if item:
            self.edit_desc.setText(item['description'])
            self.edit_budget.setText(f'{item["budget"]:,}' if item['budget'] else '')   # 0이면 빈칸 (흐린 0)
            self.edit_spent.setText(f'{item["spent"]:,}' if item['spent'] else '')
        self.edit_desc.setFocus()

    def _final_spent(self):
        return _parse_amount(self.edit_spent.text())

    def _delete(self):
        ans = QMessageBox.question(self, '항목 삭제', f"'{self._item['description']}' 항목을 삭제할까요?",
                                   QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ans == QMessageBox.Yes:
            self.deleted = True
            self.accept()

    _MANAGE = '__manage__'

    def _fill_cost_combo(self, current=''):
        """원가통계비목 고르는 칸 채우기. current가 목록에 없어도(예전에 가져온 비목) 고를 수 있게 넣는다."""
        import budget_types as bt
        cb = self.edit_cost
        cb.blockSignals(True)
        cb.clear()
        cb.addItem('(비목 없음)', '')
        saved = bt.load_saved()
        keys = {n.replace(' ', '') for n in saved}
        pri = [n for n in saved if n in bt.PRIORITY]
        rest = [n for n in saved if n not in bt.PRIORITY]
        extra = [n for n in bt.in_use() if n.replace(' ', '') not in keys]
        cur = ' '.join(str(current or '').split())
        if cur and cur != '일반' and cur.replace(' ', '') not in keys and cur not in extra:
            extra.append(cur)
        for n in pri:
            cb.addItem(n, n)
        if pri and (rest or extra):
            cb.insertSeparator(cb.count())
        for n in rest + extra:
            cb.addItem(n, n)
        cb.insertSeparator(cb.count())
        cb.addItem('목록 관리…', self._MANAGE)
        idx = cb.findData(cur) if cur and cur != '일반' else 0
        if idx < 0:
            idx = next((i for i in range(cb.count())
                        if str(cb.itemData(i) or '').replace(' ', '') == cur.replace(' ', '')), 0)
        cb.setCurrentIndex(idx)
        self._cost_last = cb.currentIndex()
        cb.blockSignals(False)

    def _on_cost_picked(self, idx):
        if self.edit_cost.itemData(idx) != self._MANAGE:
            self._cost_last = idx
            return
        keep = self.edit_cost.itemData(self._cost_last) or ''
        _CostTypeDialog(self).exec_()                # 목록에 더하거나 뺀 뒤 다시 채움
        self._fill_cost_combo(keep)

    def cost_value(self):
        return self.edit_cost.currentData() or ''

    @staticmethod
    def _label(text):
        lbl = QLabel(text)
        lbl.setStyleSheet(f'font-size: {_pt(10)}pt; font-weight: 700; color: {C.MUTED};')
        return lbl

    def _save(self):
        desc = self.edit_desc.text().strip()
        if not desc:
            QMessageBox.warning(self, '저장 실패', '산출내역(내용)을 입력해주세요.')
            return
        cost = self.cost_value() or '일반'
        expense = None
        self.result_data = {
            'category_id': self.combo_cat.currentData(),
            'cost_type': cost,
            'description': desc,
            'budget': _parse_amount(self.edit_budget.text()),
            'spent': self._final_spent(),
            'expense': expense,
        }
        self.accept()


# ── 세부항목(추경) 관리 다이얼로그 ────────────────────────────────
class _CategoryManagerDialog(QDialog):
    def __init__(self, parent, on_changed):
        super().__init__(parent)
        self.setWindowTitle('세부항목(추경) 관리')
        self.setStyleSheet(STYLE)
        _set_min(self, 620, 560)
        self._on_changed = on_changed

        v = QVBoxLayout(self)
        v.setContentsMargins(px(20), px(18), px(20), px(18))
        v.setSpacing(px(10))

        lbl = QLabel('추경 발생 시 세부항목을 새로 추가하거나 명칭 변경, 삭제가 가능합니다.\n'
                     '「합계 포함」을 끄면 전체 합계에서 빠지고, 「그룹」으로 비슷한 세부항목을 묶어 합친 금액을 볼 수 있어요.')
        lbl.setWordWrap(True)
        lbl.setObjectName('Muted')
        v.addWidget(lbl)

        add_row = QHBoxLayout()
        add_row.setSpacing(px(8))
        self.edit_new = QLineEdit()
        self.edit_new.setPlaceholderText('새 세부항목 이름 (예: [목적]신규사업)')
        self.edit_new.returnPressed.connect(self._add_category)
        btn_add = QPushButton('추가')
        btn_add.setObjectName('Primary')
        btn_add.clicked.connect(self._add_category)
        add_row.addWidget(self.edit_new, stretch=1)
        add_row.addWidget(btn_add)
        v.addLayout(add_row)

        self.list_scroll = QScrollArea()
        self.list_scroll.setWidgetResizable(True)
        self.list_scroll.setStyleSheet(
            f'QScrollArea {{ border: 1px solid {C.BORDER}; border-radius: 10px; background: {C.SURFACE}; }}')
        self.list_container = QWidget()
        self.list_layout = QVBoxLayout(self.list_container)
        self.list_layout.setContentsMargins(px(6), px(6), px(6), px(6))
        self.list_layout.setSpacing(px(4))
        self.list_scroll.setWidget(self.list_container)
        v.addWidget(self.list_scroll, stretch=1)

        # 그룹: 만들기 · 이름 바꾸기 · 풀기
        gcap = QLabel('그룹')
        gcap.setObjectName('StatLabel')
        v.addWidget(gcap)
        grow = QHBoxLayout()
        grow.setSpacing(px(8))
        self.edit_group = QLineEdit()
        self.edit_group.setPlaceholderText('새 그룹 이름 (예: 방과후)')
        self.edit_group.returnPressed.connect(self._add_group)
        btn_gadd = QPushButton('그룹 추가')
        btn_gadd.clicked.connect(self._add_group)
        grow.addWidget(self.edit_group, 1)
        grow.addWidget(btn_gadd)
        v.addLayout(grow)
        self.group_box = QWidget()
        self.group_layout = QVBoxLayout(self.group_box)
        self.group_layout.setContentsMargins(0, 0, 0, 0)
        self.group_layout.setSpacing(px(4))
        v.addWidget(self.group_box)

        btns = QHBoxLayout()
        self.btn_import = QPushButton('엑셀 가져오기')
        self.btn_import.setObjectName('Ghost')
        self.btn_import.setIcon(qta.icon('ph.file-arrow-down', color=C.MUTED))
        self.btn_import.setIconSize(QSize(_isz(14), _isz(14)))
        self.btn_import.setToolTip('사업관리카드(예산) 엑셀 파일(.xls/.xlsx)을 가져와 '
                                   '세부항목을 자동 생성합니다.')
        self.btn_import.clicked.connect(lambda: self._import_excel())
        btns.addWidget(self.btn_import)
        btns.addStretch()
        btn_close = QPushButton('닫기')
        btn_close.clicked.connect(self.accept)
        btns.addWidget(btn_close)
        v.addLayout(btns)

        self._rebuild_list()

    def _import_excel(self):
        win = self.parent()
        if win is None or not hasattr(win, '_choose_excel'):
            return
        win._choose_excel(parent=self)
        self._rebuild_list()

    def _rebuild_list(self):
        while self.list_layout.count():
            w = self.list_layout.takeAt(0).widget()
            if w:
                w.hide()                  # 숨긴 뒤 떼어야 지우기 전 잠깐 따로 창으로 뜨지 않음
                w.setParent(None)
                w.deleteLater()

        cats = get_budget_categories()
        if not cats:
            empty = QLabel('등록된 세부항목이 없습니다.\n'
                           '아래 [엑셀 가져오기]로 사업관리카드 파일을 불러오거나,\n'
                           '위에서 직접 추가하세요.')
            empty.setAlignment(Qt.AlignCenter)
            empty.setStyleSheet(_scale_qss(f'color: {C.FAINT}; padding: 20px;'))
            self.list_layout.addWidget(empty)
        groups = get_budget_groups()
        for cat in cats:
            row = QWidget()
            rl = QHBoxLayout(row)
            rl.setContentsMargins(px(2), px(2), px(2), px(2))
            rl.setSpacing(px(6))
            edit = QLineEdit(cat['name'])
            edit.editingFinished.connect(
                lambda cid=cat['id'], e=edit, old=cat['name']: self._rename_category(cid, e, old))
            combo = QComboBox()
            combo.setToolTip('이 세부항목을 넣을 그룹')
            combo.addItem('그룹 없음', None)
            for g in groups:
                combo.addItem(g['name'], g['id'])
            idx = combo.findData(cat.get('group_id'))
            combo.setCurrentIndex(idx if idx >= 0 else 0)
            combo.setMinimumWidth(px(110))
            combo.currentIndexChanged.connect(
                lambda _, cid=cat['id'], cb=combo: self._set_group(cid, cb.currentData()))
            chk = QCheckBox('합계 포함')
            chk.setToolTip('끄면 전체 합계(예산현액·집행액·잔액·집행률)에서 빠져요')
            chk.setChecked(not cat.get('excluded'))
            chk.toggled.connect(lambda on, cid=cat['id']: self._set_included(cid, on))
            btn_del = _icon_btn('ph.trash', '세부항목 삭제', color='#E11D48', size=13)
            btn_del.clicked.connect(lambda _, cid=cat['id']: self._delete_category(cid))
            rl.addWidget(edit, stretch=1)
            rl.addWidget(combo)
            rl.addWidget(chk)
            rl.addWidget(btn_del)
            self.list_layout.addWidget(row)
        self.list_layout.addStretch()
        self._rebuild_groups(groups, cats)

    def _rebuild_groups(self, groups, cats):
        while self.group_layout.count():
            w = self.group_layout.takeAt(0).widget()
            if w:
                w.hide()                  # 숨긴 뒤 떼어야 지우기 전 잠깐 따로 창으로 뜨지 않음
                w.setParent(None)
                w.deleteLater()
        if not groups:
            hint = QLabel('아직 그룹이 없어요. 위에서 만들거나, 왼쪽 목록에서 세부항목을 우클릭 → 그룹으로 옮기기.')
            hint.setObjectName('Muted')
            hint.setWordWrap(True)
            self.group_layout.addWidget(hint)
        for g in groups:
            row = QWidget()
            rl = QHBoxLayout(row)
            rl.setContentsMargins(px(2), 0, px(2), 0)
            rl.setSpacing(px(6))
            edit = QLineEdit(g['name'])
            edit.editingFinished.connect(
                lambda gid=g['id'], e=edit, old=g['name']: self._rename_group(gid, e, old))
            n = sum(1 for c in cats if c.get('group_id') == g['id'])
            cnt = QLabel(f'세부항목 {n}개')
            cnt.setObjectName('Muted')
            btn_del = _icon_btn('ph.x-bold', '그룹 풀기', color=C.MUTED, size=13)
            btn_del.clicked.connect(lambda _, gid=g['id']: self._delete_group(gid))
            rl.addWidget(edit, 1)
            rl.addWidget(cnt)
            rl.addWidget(btn_del)
            self.group_layout.addWidget(row)

    def _set_group(self, cat_id, group_id):
        set_budget_category_group(cat_id, group_id)
        self._on_changed()

    def _set_included(self, cat_id, on):
        set_budget_category_excluded(cat_id, not on)
        self._on_changed()

    def _add_group(self):
        name = self.edit_group.text().strip()
        if not name:
            return
        if add_budget_group(name) is None:
            QMessageBox.warning(self, '추가 실패', '같은 이름의 그룹이 이미 있어요.')
            return
        self.edit_group.clear()
        self._rebuild_list()
        self._on_changed()

    def _rename_group(self, group_id, edit, old_name):
        new_name = edit.text().strip()
        if not new_name or new_name == old_name:
            edit.setText(old_name)
            return
        if not rename_budget_group(group_id, new_name):
            QMessageBox.warning(self, '변경 실패', '같은 이름의 그룹이 이미 있어요.')
            edit.setText(old_name)
            return
        self._rebuild_list()
        self._on_changed()

    def _delete_group(self, group_id):
        delete_budget_group(group_id)
        self._rebuild_list()
        self._on_changed()

    def _add_category(self):
        name = self.edit_new.text().strip()
        if not name:
            return
        if add_budget_category(name) is None:
            QMessageBox.warning(self, '추가 실패', '이미 존재하는 세부항목 이름입니다.')
            return
        self.edit_new.clear()
        self._rebuild_list()
        self._on_changed()

    def _rename_category(self, cat_id, edit, old_name):
        new_name = edit.text().strip()
        if not new_name or new_name == old_name:
            edit.setText(old_name)
            return
        if not rename_budget_category(cat_id, new_name):
            QMessageBox.warning(self, '변경 실패', '이미 존재하는 세부항목 이름입니다.')
            edit.setText(old_name)
            return
        self._on_changed()

    def _delete_category(self, cat_id):
        cats = {c['id']: c for c in get_budget_categories()}
        cat = cats.get(cat_id)
        if not cat:
            return
        count = len([it for it in get_budget_items(cat_id)])
        if count > 0:
            ans = QMessageBox.question(
                self, '세부항목 삭제',
                f"'{cat['name']}' 세부항목에 속한 예산 항목이 {count}개 있습니다.\n"
                '정말 함께 삭제하시겠습니까?',
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if ans != QMessageBox.Yes:
                return
        delete_budget_category(cat_id)
        self._rebuild_list()
        self._on_changed()


# ── 원가통계비목 목록 ──────────────────────────────────────────────
def fiscal_year_end(today=None):
    """학교회계연도 끝 날 (3월 1일 ~ 다음 해 2월 말일)."""
    from datetime import date, timedelta
    today = today or date.today()
    year = today.year + 1 if today.month >= 3 else today.year
    return date(year, 3, 1) - timedelta(days=1)


class _LeftoverDialog(QDialog):
    """「남은 돈 정리」: 다 쓰지 않은 항목을 남은 돈 많은 순으로 — 세부항목 · 산출내역 · 남은 돈 · 남은 비율,
    줄마다 [＋ 지출 추가] · [완료]. 위에 남은 돈 합계와 회계연도 끝까지 남은 날."""
    SMALL = 10000

    def __init__(self, win):
        super().__init__(win)
        from datetime import date
        self.win = win
        self.setWindowTitle('남은 돈 정리')
        self.setStyleSheet(STYLE)
        self.setMinimumSize(_sz(760), _sz(520))
        v = QVBoxLayout(self)
        v.setContentsMargins(px(22), px(18), px(22), px(18))
        v.setSpacing(px(8))
        title = QLabel('남은 돈 정리')
        title.setObjectName('SectionTitle')
        v.addWidget(title)
        self.lbl_sum = QLabel()
        self.lbl_sum.setTextFormat(Qt.RichText)
        v.addWidget(self.lbl_sum)
        end = fiscal_year_end()
        days = (end - date.today()).days
        self.lbl_days = QLabel(f'회계연도 끝({end.month}월 {end.day}일)까지 <b>{days}일</b> 남았어요')
        self.lbl_days.setTextFormat(Qt.RichText)
        self.lbl_days.setObjectName('Muted')
        v.addWidget(self.lbl_days)
        opt = QHBoxLayout()
        self.chk_small = QCheckBox(f'{_fmt(self.SMALL)}원 미만 남은 항목은 빼고 보기')
        self.chk_small.setChecked(True)
        self.chk_small.toggled.connect(lambda _: self.reload())
        opt.addWidget(self.chk_small)
        opt.addStretch(1)
        v.addLayout(opt)
        t = self.table = QTableWidget()
        cols = ('세부항목', '산출내역', '예산', '남은 돈', '남은 비율', '')
        t.setColumnCount(len(cols))
        t.setHorizontalHeaderLabels(list(cols))
        t.verticalHeader().setVisible(False)
        t.setShowGrid(False)
        t.setSelectionMode(QAbstractItemView.NoSelection)
        t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        t.setFocusPolicy(Qt.NoFocus)
        t.setWordWrap(False)
        hdr = t.horizontalHeader()
        hdr.setHighlightSections(False)
        hdr.setSectionsClickable(False)
        for c in range(len(cols)):
            hdr.setSectionResizeMode(c, QHeaderView.ResizeToContents)
            t.horizontalHeaderItem(c).setTextAlignment(
                (Qt.AlignRight if c in (2, 3, 4) else Qt.AlignLeft) | Qt.AlignVCenter)
        hdr.setSectionResizeMode(1, QHeaderView.Stretch)
        t.setStyleSheet(_scale_qss(f'QTableWidget {{ border: 1px solid {C.BORDER}; border-radius: 10px; }}'
                        f'QTableWidget::item {{ padding: 0 10px; border-bottom: 1px solid {C.LINE}; }}'))
        v.addWidget(t, 1)
        self.lbl_empty = QLabel('남은 돈이 있는 항목이 없어요. 모두 잘 썼어요!')
        self.lbl_empty.setObjectName('Muted')
        self.lbl_empty.setAlignment(Qt.AlignCenter)
        v.addWidget(self.lbl_empty)
        btns = QHBoxLayout()
        btns.addStretch()
        close = QPushButton('닫기')
        close.setObjectName('Primary')
        close.clicked.connect(self.accept)
        btns.addWidget(close)
        v.addLayout(btns)
        self.reload()

    def reload(self):
        win = self.win
        items = win._leftover_items(self.SMALL - 1 if self.chk_small.isChecked() else 0)
        names = {c['id']: c['name'] for c in win.categories}
        total = sum(it['budget'] - it['spent'] for it in win._leftover_items())
        n_all = len(win._leftover_items())
        self.lbl_sum.setText(f'다 쓰지 않은 돈 <b style="color:{C.OK_TEXT}">{_fmt(total)}원</b> · 항목 <b>{n_all}</b>개')
        t = self.table
        t.setRowCount(len(items))
        self.rows = []
        R, L = Qt.AlignRight | Qt.AlignVCenter, Qt.AlignLeft | Qt.AlignVCenter
        for r, it in enumerate(items):
            rem = it['budget'] - it['spent']
            left = 100 - _pct(it['spent'], it['budget']) if it['budget'] else 0
            vals = ((names.get(it['category_id'], ''), L, C.MUTED), (it['description'], L, C.TEXT),
                    (_fmt(it['budget']), R, C.BODY), (_fmt(rem), R, C.OK_TEXT), (f'{left:.0f}%', R, C.BODY))
            for c, (text, al, color) in enumerate(vals):
                cell = QTableWidgetItem(text)
                cell.setTextAlignment(al)
                cell.setForeground(QColor(color))
                if c == 3:
                    f = QFont(t.font())
                    f.setBold(True)
                    cell.setFont(f)
                if c == 1:
                    cell.setToolTip(f"{it['description']} · {it.get('cost_type') or '일반'}")
                t.setItem(r, c, cell)
            box = QWidget()
            hl = QHBoxLayout(box)
            hl.setContentsMargins(px(6), px(2), px(6), px(2))
            hl.setSpacing(px(6))
            sp = _SpendButton()
            sp.clicked.connect(lambda _, iid=it['id']: self._spend(iid))
            dn = QPushButton('완료')
            dn.setObjectName('Chip')
            dn.setCursor(Qt.PointingHandCursor)
            dn.setToolTip('더 쓰지 않을 항목이면 완료로 (목록에서 빠져요)')
            dn.clicked.connect(lambda _, iid=it['id']: self._done(iid))
            hl.addWidget(sp)
            hl.addWidget(dn)
            t.setCellWidget(r, 5, box)
            t.setRowHeight(r, max(_sz(38), sp.height() + px(10)))
            self.rows.append((it['id'], sp, dn))
        if self.rows:                                     # 단추 칸은 단추가 다 보이게 (칸 안쪽 여백까지)
            box = t.cellWidget(0, 5)
            t.horizontalHeader().setSectionResizeMode(5, QHeaderView.Fixed)
            t.setColumnWidth(5, box.sizeHint().width() + px(24))
        t.setVisible(bool(items))
        self.lbl_empty.setVisible(not items)

    def _spend(self, item_id):
        self.win._open_spend(item_id)
        self.reload()

    def _done(self, item_id):
        self.win._toggle_complete(item_id)
        self.reload()


class _CostTypeDialog(QDialog):
    """캡처를 읽을 때 흐린 글자를 바로잡고, 항목을 입력할 때 고를 수 있는 원가통계비목 목록."""

    def __init__(self, parent=None):
        super().__init__(parent)
        import budget_types
        self._bt = budget_types
        self.setWindowTitle('원가통계비목 목록')
        self.setStyleSheet(STYLE)
        _set_min(self, 420, 460)
        v = QVBoxLayout(self)
        v.setContentsMargins(px(20), px(18), px(20), px(18))
        v.setSpacing(px(10))
        hint = QLabel('캡처를 읽을 때 한두 글자 틀린 비목 이름을 이 목록에 맞춰 고치고,\n'
                      '항목을 입력할 때 목록에서 고를 수 있어요.')
        hint.setObjectName('Muted')
        hint.setWordWrap(True)
        v.addWidget(hint)
        row = QHBoxLayout()
        self.edit_new = QLineEdit()
        self.edit_new.setPlaceholderText('새 원가통계비목 (예: 업무추진비)')
        self.edit_new.returnPressed.connect(self._add)
        b_add = QPushButton('추가')
        b_add.setObjectName('Primary')
        b_add.clicked.connect(self._add)
        row.addWidget(self.edit_new, 1)
        row.addWidget(b_add)
        v.addLayout(row)
        self.list_box = QWidget()
        self.list_layout = QVBoxLayout(self.list_box)
        self.list_layout.setContentsMargins(px(6), px(6), px(6), px(6))
        self.list_layout.setSpacing(px(2))
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setWidget(self.list_box)
        sc.setStyleSheet(_scale_qss(f'QScrollArea {{ border: 1px solid {C.BORDER}; border-radius: 10px; background: {C.SURFACE}; }}'))
        v.addWidget(sc, 1)
        self.lbl_auto = QLabel()
        self.lbl_auto.setObjectName('Muted')
        self.lbl_auto.setWordWrap(True)
        v.addWidget(self.lbl_auto)
        b_close = QPushButton('닫기')
        b_close.clicked.connect(self.accept)
        btns = QHBoxLayout()
        btns.addStretch()
        btns.addWidget(b_close)
        v.addLayout(btns)
        self._rebuild()

    def _rebuild(self):
        while self.list_layout.count():
            w = self.list_layout.takeAt(0).widget()
            if w:
                w.hide()                  # 숨긴 뒤 떼어야 지우기 전 잠깐 따로 창으로 뜨지 않음
                w.setParent(None)
                w.deleteLater()
        saved = self._bt.load_saved()
        for name in saved:
            r = QWidget()
            rl = QHBoxLayout(r)
            rl.setContentsMargins(px(8), px(2), px(2), px(2))
            lb = QLabel(name)
            b = _icon_btn('ph.trash', '목록에서 빼기', color='#E11D48', size=12)
            b.clicked.connect(lambda _, n=name: self._remove(n))
            rl.addWidget(lb, 1)
            rl.addWidget(b)
            self.list_layout.addWidget(r)
        self.list_layout.addStretch()
        auto = [n for n in self._bt.in_use() if n.replace(' ', '') not in {s.replace(' ', '') for s in saved}]
        self.lbl_auto.setText('지금 예산에 쓰이고 있어 자동으로 함께 쓰는 비목: ' + ', '.join(auto) if auto else '')
        self.lbl_auto.setVisible(bool(auto))

    def _add(self):
        name = self.edit_new.text().strip()
        if not name:
            return
        self._bt.save(self._bt.load_saved() + [name])
        self.edit_new.clear()
        self._rebuild()

    def _remove(self, name):
        self._bt.save([n for n in self._bt.load_saved() if n != name])
        self._rebuild()


# ── 싱글턴 창 열기 ────────────────────────────────────────────────
_instance = None


def _on_destroyed(*_args):
    global _instance
    _instance = None


def open_budget_window():
    global _instance
    if _instance is None:
        _instance = BudgetWindow()
        _instance.destroyed.connect(_on_destroyed)
    _instance.show()
    _instance.raise_()
    _instance.activateWindow()
