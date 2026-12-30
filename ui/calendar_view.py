"""ui/calendar_view.py — 월간 달력 / 날짜별 상세 / 업무 편집 대화상자."""
import os
from datetime import date
from PyQt5.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QLineEdit, QApplication,
    QScrollArea, QFrame, QDateEdit, QMessageBox, QDialog, QGridLayout, QPlainTextEdit, QSizePolicy
)
from PyQt5.QtCore import Qt, QDate, QEvent, QPoint, QPointF, QRectF, QSettings, QSize, QTimer, pyqtSignal
from PyQt5.QtGui import QFont, QFontMetrics, QMouseEvent
from .common import load_jua, _load_pretendard, px, icon_png
from . import calendar_themes as ct

from .theme import DARK as _DARK


class P:
    """달력 색 (라이트/다크)."""
    if _DARK:
        BG, SURFACE, LINE = '#191919', '#202020', '#2F2F2F'
        TEXT, TEXT2, MUTED, FAINT = '#E3E3E1', '#B5B5B3', '#8A8A88', '#5A5A58'
        HOVER, CHIP, CHIP_HOVER = '#232323', '#2A2A2A', '#333333'
        SUN, SAT, TODAY = '#E06C67', '#5B9BD5', '#EB5757'
        PRIMARY, PRIMARY_TEXT, PRIMARY_HOVER = '#E3E3E1', '#191919', '#FFFFFF'
        DOT, DOT_PRIORITY, DANGER = '#9A7BD8', '#E9A23B', '#FF6B6B'
    else:
        BG, SURFACE, LINE = '#FFFFFF', '#FBFBFA', '#EDEDEC'
        TEXT, TEXT2, MUTED, FAINT = '#37352F', '#5F5E5B', '#9B9A97', '#C7C6C3'
        HOVER, CHIP, CHIP_HOVER = '#F7F7F5', '#F1F1EF', '#E9E9E7'
        SUN, SAT, TODAY = '#D44C47', '#337EA9', '#EB5757'
        PRIMARY, PRIMARY_TEXT, PRIMARY_HOVER = '#2F3437', '#FFFFFF', '#1F2224'
        DOT, DOT_PRIORITY, DANGER = '#9A6DD7', '#E9A23B', '#D93025'


class CR:
    """달력 창 색. 달마다 다른 수채화 색표(calendar_themes)를 use_theme()가 채운다."""
    CARD = '#FFFFFF'
    DANGER = '#96203F'
    # 뜻이 있는 업무 색은 열두 달 모두 같다: (바탕, 글자, 점)
    CHIP = {
        'soon': ('#FCE4D5', '#7C3B17', '#EB955F'),
        'over': ('#FAD9E0', '#8C2542', '#DB627F'),
        'star': ('#FBF1C9', '#5F4800', '#DFB443'),
    }


def use_theme(month: int):
    """그 달의 색을 CR에 채운다 (다음에 만드는 칸 · 줄부터 쓰인다)."""
    t = ct.THEMES[month]
    CR.MONTH = month
    CR.TEXT = CR.TEXT2 = t['ink']
    CR.MUTED = ct.mix(t['ink'], '#FFFFFF', .16)          # 그림 위에서도 읽히게 조금만 옅게
    CR.FAINT = ct.mix(t['ink'], '#FFFFFF', .27)
    CR.LINE, CR.WKEND, CR.SUN, CR.SAT = t['line'], t['weekend'], t['sun'], t['sat']
    CR.TODAY_BG, CR.TODAY_LINE, CR.BLOB, CR.BLOB_TEXT = t['today'], t['today_line'], t['blob'], t['blob_text']
    CR.ACCENT = t['accent']
    CR.SEL_LINE = ct.mix(t['accent'], t['ink'], .15)
    CR.HOVER = ct.mix('#FFFFFF', t['line'], .28)
    CR.CHIP['norm'] = (t['chip'], t['ink'], t['dot'])
    CR.CHIP['done'] = (None, ct.mix(t['ink'], '#FFFFFF', .36), t['line'])


use_theme(date.today().month)


def chip_kind(task, today=None) -> str:
    """달력 알약 색 종류: 완료 · 지운 업무 → done, 기한 지남 → over, ★ → star, 3일 안 → soon, 나머지 norm."""
    if task.get('_source') == 'history' or task.get('strikethrough'):
        return 'done'
    today = today or date.today()
    try:
        d = date.fromisoformat((task.get('deadline') or '')[:10])
    except ValueError:
        return 'star' if task.get('priority') else 'norm'
    days = (d - today).days
    if days < 0:
        return 'over'
    if task.get('priority'):
        return 'star'
    return 'soon' if days <= 3 else 'norm'


TEXT_SCALE_KEY = 'calendar_text_scale'     # 달력 「날짜 · 요일 글자」 크기 (업무창과 따로)
TASK_SCALE_KEY = 'calendar_task_scale'     # 달력 「업무 글자」 크기 (없으면 위 값을 이어받음)
TEXT_SIZES = (('기본', 1.0), ('크게', 1.1), ('더 크게', 1.2), ('더더 크게', 1.35), ('아주 크게', 1.5))   # 업무 글자
OTHER_SIZES = (('기본', 1.0), ('크게', 1.2), ('아주 크게', 1.5))                                        # 날짜 · 요일 글자
WRAP_FROM = 1.2                             # 업무 글자가 이 배율 이상이면 칸 안 업무 이름을 두 줄까지
_TEXT_SCALE = [1.0]                         # 날짜 숫자 · 요일 · +N개 더 · 패널 날짜 제목 등
_TASK_SCALE = [1.0]                         # 칸 안 업무 알약 · 패널 할 일 줄


def _valid_scale(v):
    try:
        v = float(v)
    except (TypeError, ValueError):
        return None
    return v if any(abs(v - x) < 0.01 for _, x in TEXT_SIZES) else None


def _snap_other(v):
    """날짜 · 요일 글자는 3단계: 예전 5단계 값(1.1 · 1.35)은 가장 가까운 단계로."""
    return min((x for _, x in OTHER_SIZES), key=lambda x: (round(abs(x - v), 3), x))   # 가운데면 작은 쪽


def load_text_scale() -> float:
    try:
        from db import get_setting
        v = _valid_scale(get_setting(TEXT_SCALE_KEY, '1.0'))
        return _snap_other(v) if v else 1.0
    except Exception:
        return 1.0


def load_task_scale() -> float:
    try:
        from db import get_setting
        v = _valid_scale(get_setting(TASK_SCALE_KEY, ''))
        if v:
            return v
        return _valid_scale(get_setting(TEXT_SCALE_KEY, '1.0')) or 1.0   # 예전 하나짜리 크기를 그대로
    except Exception:
        return 1.0


def _cf(pt, weight=QFont.Normal):
    """달력 날짜 · 요일 · 패널 머리 글자 (Aa → 날짜 · 요일 글자)."""
    return _ui_font(pt * _TEXT_SCALE[0], weight)


def _tf(pt, weight=QFont.Normal):
    """달력 업무 글자: 칸 안 알약 · 패널 할 일 줄 (Aa → 업무 글자)."""
    return _ui_font(pt * _TASK_SCALE[0], weight)


def _jf(pt):
    """달력의 둥근 글꼴(주아): 연도 · 달 · 요일 · 날짜 숫자 · 단추."""
    load_jua()
    f = QFont('Jua')
    f.setFamilies(['Jua', 'Pretendard GOV', 'Malgun Gothic'])
    f.setPointSizeF(pt)
    return f


def _cjf(pt):
    """둥근 글꼴 + Aa → 날짜 · 요일 글자 크기."""
    return _jf(pt * _TEXT_SCALE[0])


def _ui_font(pt, weight=QFont.Normal):
    _load_pretendard()                                  # 다른 창이 먼저 안 불러왔어도 앱에 넣은 글꼴로
    f = QFont('Pretendard GOV', 10)
    f.setFamilies(['Pretendard GOV', 'Pretendard', 'Malgun Gothic'])
    f.setPointSizeF(pt)
    f.setWeight(weight)
    return f


def _icon_button(icon, tip, size=30):
    import qtawesome as qta
    b = QPushButton()
    b.setIcon(qta.icon(icon, color=P.TEXT2))
    b.setIconSize(QSize(16, 16))
    b.setFixedSize(size, size)
    b.setToolTip(tip)
    b.setCursor(Qt.PointingHandCursor)
    b.setStyleSheet(f"QPushButton {{ background: transparent; border: none; border-radius: 6px; }}"
                    f"QPushButton:hover {{ background: {P.CHIP}; }}"
                    f"QPushButton:pressed {{ background: {P.CHIP_HOVER}; }}")
    return b


def _ghost_button(text):
    b = QPushButton(text)
    b.setFont(_ui_font(10, QFont.DemiBold))
    b.setCursor(Qt.PointingHandCursor)
    b.setStyleSheet(f"QPushButton {{ background: transparent; border: 1px solid {P.LINE}; border-radius: 7px;"
                    f" padding: 5px 12px; color: {P.TEXT}; }}"
                    f"QPushButton:hover {{ background: {P.HOVER}; }}"
                    f"QPushButton:pressed {{ background: {P.CHIP}; }}")
    return b


def _primary_button(text):
    b = QPushButton(text)
    b.setFont(_ui_font(10, QFont.DemiBold))
    b.setCursor(Qt.PointingHandCursor)
    b.setStyleSheet(f"QPushButton {{ background: {P.PRIMARY}; border: none; border-radius: 7px;"
                    f" padding: 6px 14px; color: {P.PRIMARY_TEXT}; }}"
                    f"QPushButton:hover {{ background: {P.PRIMARY_HOVER}; }}")
    return b


def _plain_tip(text):
    """풍선말에서도 업무 이름의 <…>가 서식으로 읽혀 사라지지 않게."""
    if not Qt.mightBeRichText(text):
        return text
    import html
    return html.escape(text).replace('\n', '<br>')


def chip_height(lines=1):
    fm = QFontMetrics(_tf(10, QFont.Medium))
    return fm.height() * (2 if lines == 2 else 1) + px(8)


def split_two_lines(text, fm, width):
    """두 줄로 나눌 첫 줄 · 나머지. 띄어쓰기에서 끊을 수 있으면 거기서, 아니면 글자 단위로."""
    if fm.horizontalAdvance(text) <= width:
        return text, ''
    cut = 1
    for i in range(1, len(text) + 1):
        if fm.horizontalAdvance(text[:i]) > width:
            break
        cut = i
    sp = text.rfind(' ', 0, cut + 1)
    if sp > 0 and sp >= cut // 2:
        return text[:sp], text[sp + 1:]
    return text[:cut], text[cut:]


class TaskButton(QPushButton):
    """칸 안의 할 일 한 줄: 옅은 회색 알약 + 왼쪽 작은 점 (중요는 주황 점)."""

    def __init__(self, task_id, task_text, strikethrough=False, priority=False, past=False, parent=None, kind=None,
                 faded=False, lines=1):
        super().__init__(parent)
        self.lines = 2 if lines == 2 else 1  # 업무 글자를 크게 하면 이름이 두 줄까지 (잘리지 않게)
        self.faded = faded                 # 다른 달 칸: 색을 옅게 직접 그림 (반투명 효과는 글자를 흐리게 해서 안 씀)
        self.kind = kind or ('done' if (past or strikethrough) else ('star' if priority else 'norm'))
        self.task_id = task_id
        self.full_text = task_text
        self._strikethrough = strikethrough
        self._priority = priority
        self._past = past                  # 업무 목록에서 지운 업무 (지난 기록) → 회색
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.setCursor(Qt.PointingHandCursor)
        f = _tf(10, QFont.Medium)                       # 작은 칸 글씨도 또렷하게 (9pt 보통 → 10pt 중간)
        f.setStrikeOut(strikethrough)
        self.setFont(f)
        self.setFixedHeight(chip_height(self.lines))
        self.setToolTip(_plain_tip(f'{task_text}\n(지운 업무 · 지난 기록)' if past else task_text))
        self._hover = False

    def enterEvent(self, e):
        self._hover = True
        self.update()
        super().enterEvent(e)

    def leaveEvent(self, e):
        self._hover = False
        self.update()
        super().leaveEvent(e)

    def paintEvent(self, e):
        from PyQt5.QtGui import QPainter, QColor, QPolygonF
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        r = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        bg, fg, dot = CR.CHIP[self.kind]

        def fade(col, k=0.5):              # 다른 달: 흰 바탕 쪽으로 섞어 옅게 (글자는 그대로 선명)
            c = QColor(col)
            if self.faded:
                c = QColor(int(c.red() + (255 - c.red()) * k), int(c.green() + (255 - c.green()) * k),
                           int(c.blue() + (255 - c.blue()) * k))
            return c
        p.setPen(Qt.NoPen)
        if bg:
            c = fade(bg)
            if self._hover:
                c = c.darker(104)
            ct.paint_wash(p, r, c, dot, self.full_text, radius=px(8), edge=.5)
            p.setPen(Qt.NoPen)
        elif self._hover:
            p.setBrush(QColor(CR.HOVER))
            p.drawRoundedRect(r, px(8), px(8))
        p.setBrush(fade(dot))
        cy, cx, k = r.center().y(), float(px(10)), px(10) / 10
        if self.kind == 'star':                          # ★ 중요: 작은 마름모
            p.drawPolygon(QPolygonF([QPointF(cx, cy - 4.5 * k), QPointF(cx + 4.5 * k, cy), QPointF(cx, cy + 4.5 * k), QPointF(cx - 4.5 * k, cy)]))
        else:
            p.drawEllipse(QPointF(cx, cy), 3.2 * k, 3.2 * k)
        f = QFont(self.font())
        if self.kind != 'done':
            f.setWeight(QFont.DemiBold)
        f.setStrikeOut(self.kind == 'done')
        p.setFont(f)
        p.setPen(fade(fg, 0.25))
        fm = QFontMetrics(f)
        text_rect = self.rect().adjusted(px(18), 0, -px(4), 0)
        tw = max(10, text_rect.width())
        if self.lines == 2:
            first, rest = split_two_lines(self.full_text, fm, tw)
            lh = fm.height()
            top = (self.height() - 2 * lh) // 2
            p.drawText(QRectF(text_rect.left(), top, tw, lh), Qt.AlignLeft | Qt.AlignVCenter, first)
            p.drawText(QRectF(text_rect.left(), top + lh, tw, lh), Qt.AlignLeft | Qt.AlignVCenter,
                       fm.elidedText(rest, Qt.ElideRight, tw))
        else:
            p.drawText(text_rect, Qt.AlignLeft | Qt.AlignVCenter, fm.elidedText(self.full_text, Qt.ElideRight, tw))
        p.end()


class TaskIndicatorRow(QWidget):
    """할 일 알약 한 줄 (예전 이름 유지)."""
    def __init__(self, task, parent=None, faded=False, lines=1):
        super().__init__(parent)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        self._btn = TaskButton(
            task['id'], task['name'],
            strikethrough=bool(task.get('strikethrough', 0)),
            priority=bool(task.get('priority', 0)),
            past=task.get('_source') == 'history',
            kind=chip_kind(task),
            faded=faded,
            lines=lines,
        )
        layout.addWidget(self._btn, 1)

    def button(self):
        return self._btn


class DayCellWidget(QFrame):
    clicked = pyqtSignal(str)
    overflow_clicked = pyqtSignal(str)

    MAX_VISIBLE = 3

    def __init__(self, date_str, day_number, is_today=False, col=None, is_other_month=False):
        super().__init__()
        self.date_str = date_str
        self._hidden_count = 0
        self._overflow_label = None
        self._other = is_other_month
        self._today = is_today
        self._weekend = col in (0, 6)
        self._selected = False
        self.setObjectName('DayCell')
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Ignored)   # 내용과 상관없이 칸 크기를 똑같이
        self.setMinimumSize(0, 0)
        self.setCursor(Qt.ArrowCursor if is_other_month else Qt.PointingHandCursor)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(px(6), px(6), px(6), px(7))
        layout.setSpacing(px(3))

        top = QHBoxLayout()
        top.setContentsMargins(0, 0, 0, 0)
        self.day_label = QLabel(str(day_number))
        self.day_label.setFont(_cjf(13))
        self.day_label.setAlignment(Qt.AlignCenter)
        d = QFontMetrics(self.day_label.font()).height() + px(6)
        color = (CR.BLOB_TEXT if is_today else CR.FAINT if is_other_month
                 else CR.SUN if col == 0 else CR.SAT if col == 6 else CR.TEXT)
        self.day_label.setFixedHeight(d)
        if is_today:                                     # 오늘: 물감 번짐 위에 숫자 (paintEvent)
            self.day_label.setFixedWidth(d + px(2))
        self.day_label.setStyleSheet(f"QLabel {{ color: {color}; background: transparent;"
                                     f" padding: {px(3)}px {0 if is_today else px(5)}px 0 {0 if is_today else px(5)}px; }}")
        top.addWidget(self.day_label, 0, Qt.AlignLeft | Qt.AlignTop)
        top.addStretch()
        layout.addLayout(top)

        self.task_layout = QVBoxLayout()
        self.task_layout.setSpacing(px(3))
        layout.addLayout(self.task_layout)
        layout.addStretch()
        self._hover = False

    def paintEvent(self, e):
        """물감이 번진 종이 칸. 주말은 옅은 색, 오늘은 진한 테두리와 숫자 뒤 번짐, 고른 날은 강조색 테두리, 다른 달은 바탕 없이."""
        if self._other:
            return
        from PyQt5.QtGui import QPainter
        p = QPainter(self)
        seed = self.date_str
        if self._today:
            ct.paint_wash(p, self.rect(), CR.TODAY_BG, CR.TODAY_LINE, seed, base=px(3), edge=1.5,
                          border=CR.TODAY_LINE, border_w=px(10) / 10 * 2.2)
            ct.paint_wash(p, self.day_label.geometry(), CR.BLOB, CR.TODAY_LINE, 'blob' + seed,
                          radius=self.day_label.height() / 2, amp=px(10) / 10 * .7)
        else:
            fill = ct.alpha(CR.WKEND, 208) if self._weekend else ct.alpha(CR.CARD, 214)
            if self._hover:
                fill = ct.alpha(CR.HOVER, 240)
            ct.paint_wash(p, self.rect(), fill, CR.LINE, seed, base=px(3),
                          border=CR.SEL_LINE if self._selected else None,
                          border_w=px(10) / 10 * 2 if self._selected else 0)
        p.end()

    def enterEvent(self, e):
        self._hover = True
        self.update()
        super().enterEvent(e)

    def leaveEvent(self, e):
        self._hover = False
        self.update()
        super().leaveEvent(e)

    def set_selected(self, on: bool):
        if self._selected != on:
            self._selected = on
            self.update()

    def clear_tasks(self):
        self._tasks = []
        self._clear_widgets()

    def _clear_widgets(self):
        while self.task_layout.count():
            item = self.task_layout.takeAt(0)
            if item.widget():
                item.widget().hide()
                item.widget().deleteLater()
        self._hidden_count = 0
        self._overflow_label = None

    def _visible_btn_count(self):
        return sum(
            1 for i in range(self.task_layout.count())
            if isinstance(self.task_layout.itemAt(i).widget(), TaskIndicatorRow)
        )

    def _make_overflow_label(self, n):
        lbl = QLabel(f'+{n}개 더')
        lbl.setCursor(Qt.PointingHandCursor)
        lbl.setFont(_cf(8.5, QFont.DemiBold))
        lbl.setStyleSheet(f"QLabel {{ color: {CR.TEXT}; background: {CR.CHIP['norm'][0]}; border-radius: {px(8)}px;"
                          f" padding: 1px {px(8)}px; }}"
                          f"QLabel:hover {{ background: {CR.LINE}; }}")
        lbl.setSizePolicy(QSizePolicy.Maximum, QSizePolicy.Fixed)
        lbl.mousePressEvent = lambda e: self.overflow_clicked.emit(self.date_str)
        return lbl

    def _plan(self):
        """지금 칸 크기에 넣을 업무와 각 줄 수 [(task, lines), ...]. 다 안 들어가면 마지막에 '+N개 더' 자리를 남긴다.
        업무 글자가 WRAP_FROM 이상이면 한 줄에 안 들어가는 이름은 두 줄로."""
        tasks = getattr(self, '_tasks', [])
        if not tasks:
            return []
        fm = QFontMetrics(_tf(10, QFont.Medium))
        wrap = _TASK_SCALE[0] >= WRAP_FROM - 1e-6
        text_w = max(10, self.width() - px(12) - px(22))                 # 칸 여백 · 점 자리 빼고
        avail = self.height() - (self.day_label.height() + px(6) + px(7) + px(3))
        more_h = QFontMetrics(_cf(8.5)).height() + px(5)
        plan, used = [], 0
        for i, t in enumerate(tasks):
            lines = 2 if (wrap and fm.horizontalAdvance(t.get('name', '')) > text_w) else 1
            h = chip_height(lines) + px(3)
            last = i == len(tasks) - 1
            need = used + h + (0 if last else more_h)
            if len(plan) >= self.MAX_VISIBLE or (need > avail and plan):
                break
            if need > avail and lines == 2 and used + chip_height(1) + px(3) + (0 if last else more_h) <= avail:
                lines, h = 1, chip_height(1) + px(3)                  # 두 줄은 안 들어가면 한 줄로라도
            elif need > avail:                                       # 첫 업무부터 빠듯한 칸 (글자를 아주 크게)
                lines, h = 1, chip_height(1) + px(3)
                if not last and h + more_h > avail + px(5):
                    break                                            # 겹쳐 보이느니 「+N개 더」만
            plan.append((t, lines))
            used += h
        return plan

    def _relayout(self):
        """할 일을 칸 크기에 맞춰 다시 배치: 다 안 들어가면 마지막 자리에 '+N개 더'."""
        self._clear_widgets()
        tasks = getattr(self, '_tasks', [])
        plan = self._plan()
        self._shown_plan = [(t.get('id'), n) for t, n in plan]
        if not tasks:
            return
        for task, lines in plan:
            row = TaskIndicatorRow(task, faded=self._other, lines=lines)   # 다른 달 칸은 옅은 색 (선명도는 그대로)
            row.button().clicked.connect(lambda checked: self.clicked.emit(self.date_str))
            self.task_layout.addWidget(row)
        rest = len(tasks) - len(plan)
        if rest:
            self._hidden_count = rest
            self._overflow_label = self._make_overflow_label(rest)
            self.task_layout.addWidget(self._overflow_label, 0, Qt.AlignLeft)

    def add_task(self, task):
        self._tasks = getattr(self, '_tasks', []) + [task]
        self._relayout()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if getattr(self, '_tasks', None) and \
                [(t.get('id'), n) for t, n in self._plan()] != getattr(self, '_shown_plan', None):
            self._relayout()                             # 넣을 업무 · 줄 수가 바뀔 때만 다시 만든다

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.clicked.emit(self.date_str)
        super().mousePressEvent(event)


class DetailTaskRow(QWidget):
    """옆 패널의 업무 한 줄: 흰 카드 · ★ · 이름 · 시간/메모 · D-day 알약 · (마우스를 올리면) 편집 · 삭제."""
    edit_requested = pyqtSignal()
    delete_requested = pyqtSignal()

    def __init__(self, task, parent=None):
        super().__init__(parent)
        self.setObjectName('DetailTaskRow')
        past = task.get('_source') == 'history'
        done = past or bool(task.get('strikethrough'))
        self._past, self._hover, self._seed = past, False, f"{task.get('id')}{task.get('name')}"
        layout = QHBoxLayout(self)
        layout.setContentsMargins(px(14), px(11), px(10), px(14))
        layout.setSpacing(px(9))

        name_font = _tf(10.5, QFont.DemiBold)
        star = QLabel('★' if task.get('priority') else '☆')
        star.setFont(_tf(11.5))
        star.setFixedHeight(QFontMetrics(name_font).height())
        star.setStyleSheet(f"color: {'#DDAF35' if (task.get('priority') and not done) else CR.FAINT}; background: transparent; border: none;")
        layout.addWidget(star, 0, Qt.AlignTop)

        text_col = QVBoxLayout()
        text_col.setSpacing(3)
        if done:
            name_font.setStrikeOut(True)
        name = task['name']
        name_lbl = QLabel(name if len(name) <= 40 else name[:40] + '…')
        name_lbl.setTextFormat(Qt.PlainText)             # 이름의 <…>를 서식으로 읽어 숨기지 않게
        name_lbl.setFont(name_font)
        self._full_name = name
        name_lbl.setToolTip(_plain_tip(name))
        name_lbl.setStyleSheet(f"color: {CR.MUTED if done else CR.TEXT}; background: transparent; border: none;")
        name_lbl.setMinimumWidth(1)
        name_lbl.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        self._name_lbl = name_lbl
        text_col.addWidget(name_lbl)
        sub = []
        dl = task.get('deadline') or ''
        if len(dl) > 10:
            sub.append(dl[11:16])
        notes = (task.get('notes') or '').strip()
        if notes:
            first = notes.splitlines()[0]
            sub.append(first if len(first) <= 30 else first[:30] + '…')
        if sub:
            notes_lbl = QLabel(' · '.join(sub))
            notes_lbl.setTextFormat(Qt.PlainText)
            notes_lbl.setFont(_tf(9))
            notes_lbl.setStyleSheet(f"color: {CR.MUTED}; background: transparent; border: none;")
            text_col.addWidget(notes_lbl)
        if past:                                         # 지운 업무: 보기 전용 (고치려면 지난 기록에서)
            tag = QLabel('지난 업무')
            tag.setFont(_tf(8.5, QFont.Medium))
            tag.setToolTip('업무 목록에서 지운 업무예요. 지난 기록에서 되살리거나 완전히 지울 수 있어요.')
            tag.setStyleSheet(f"color: {CR.MUTED}; background: {CR.CHIP['norm'][0]}; border-radius: {px(6)}px; padding: 2px {px(6)}px; border: none;")
            layout.addLayout(text_col, 1)
            layout.addWidget(tag, 0, Qt.AlignTop)
            return
        layout.addLayout(text_col, 1)

        right = QVBoxLayout()
        right.setSpacing(4)
        if dl and not done:
            from .dates import calc_dday
            dd = calc_dday(dl)
            kind = chip_kind(task)
            near = dd == 'D-day'
            bg, fg = {'over': ('#C93A5C', '#FFFFFF'), 'soon': ('#C9571F', '#FFFFFF'),
                      'star': ('#C9571F', '#FFFFFF') if near else ('#F6DE92', '#5F4800')}.get(kind, (CR.CHIP['norm'][0], CR.TEXT))
            pill = QLabel(dd.replace('D+', 'D+') + (' 지남' if dd.startswith('D+') else ''))
            pill.setFont(_jf(9.5 * _TASK_SCALE[0]))
            ph = QFontMetrics(pill.font()).height() + px(5)
            pill.setFixedHeight(ph)
            pill.setStyleSheet(f"color: {fg}; background: {bg}; border-radius: {ph // 2}px;"
                               f" padding: {px(2)}px {px(9)}px 0 {px(9)}px; border: none;")
            right.addWidget(pill, 0, Qt.AlignRight)
        btns = QHBoxLayout()
        btns.setSpacing(0)
        self._btn_edit = _icon_button('ph.pencil-simple', '편집', px(26))
        self._btn_edit.clicked.connect(self.edit_requested)
        self._btn_del = _icon_button('ph.trash', '삭제', px(26))
        self._btn_del.clicked.connect(self.delete_requested)
        for b_ in (self._btn_edit, self._btn_del):
            b_.setStyleSheet(b_.styleSheet().replace(f"background: {P.CHIP}", f"background: {CR.HOVER}"))
            b_.setVisible(False)                         # 마우스를 올렸을 때만
            btns.addWidget(b_)
        right.addLayout(btns)
        layout.addLayout(right)
        self.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        lbl = getattr(self, '_name_lbl', None)
        if lbl is not None:
            lbl.setText(QFontMetrics(lbl.font()).elidedText(self._full_name, Qt.ElideRight, max(20, lbl.width())))

    def paintEvent(self, e):
        from PyQt5.QtGui import QPainter
        p = QPainter(self)
        fill = ct.alpha(CR.CARD, 150 if self._past else 236)
        ct.paint_wash(p, self.rect(), fill, CR.LINE, self._seed, base=0 if self._past else px(3),
                      border=CR.SEL_LINE if self._hover else None, border_w=px(10) / 10 * 1.5 if self._hover else 0)
        p.end()

    def enterEvent(self, e):
        self._hover = True
        self.update()
        for b_ in (getattr(self, '_btn_edit', None), getattr(self, '_btn_del', None)):
            if b_ is not None:
                b_.setVisible(True)
        super().enterEvent(e)

    def leaveEvent(self, e):
        self._hover = False
        self.update()
        for b_ in (getattr(self, '_btn_edit', None), getattr(self, '_btn_del', None)):
            if b_ is not None:
                b_.setVisible(False)
        super().leaveEvent(e)


class _AddButton(QPushButton):
    """[＋ 이 날에 업무 추가]: 글자를 눈에 보이는 높이로 재서 위아래 한가운데에 그린다.
    글꼴의 줄 높이로 맞추면 위아래로 치우치고, 글꼴에 없는 '＋'는 다른 글꼴이 섞여 줄이 밀렸다 → ＋는 선으로 그림."""

    def paintEvent(self, e):
        from PyQt5.QtCore import QPointF
        from PyQt5.QtGui import QColor, QPainter, QPen
        from PyQt5.QtWidgets import QStyle, QStyleOptionButton
        opt = QStyleOptionButton()
        self.initStyleOption(opt)
        opt.text = ''
        p = QPainter(self)
        self.style().drawControl(QStyle.CE_PushButton, opt, p, self)      # 바탕 · 점선 테두리 · 마우스 올림
        ink = self.ink_rect()
        x, cy, arm = px(16), self.height() / 2, ink.height() * .36
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(QPen(QColor(CR.TEXT), max(1.5, ink.height() * .13), Qt.SolidLine, Qt.RoundCap))
        p.drawLine(QPointF(x, cy), QPointF(x + arm * 2, cy))
        p.drawLine(QPointF(x + arm, cy - arm), QPointF(x + arm, cy + arm))
        p.setPen(QColor(CR.TEXT))
        p.setFont(self.font())
        p.drawText(int(round(x + arm * 2 + ink.height() * .7)), self.baseline(), self.text())
        p.end()

    def ink_rect(self):
        return self.fontMetrics().tightBoundingRect(self.text())

    def baseline(self) -> int:
        """글자 획의 위 · 아래 끝이 단추 한가운데에서 같은 거리가 되는 기준선."""
        r = self.ink_rect()
        return int(round((self.height() - r.height()) / 2 - r.top()))


class DayDetailPanel(QWidget):
    """달력 오른쪽 옆 패널: 고른 날의 할 일 (추가 · 편집 · 삭제)."""
    task_edited = pyqtSignal()
    task_deleted = pyqtSignal()
    close_requested = pyqtSignal()

    def __init__(self, open_windows, parent=None):
        super().__init__(parent)
        self._open_windows = open_windows
        self.current_date_str = None
        self._build_ui()

    def _build_ui(self):
        self.setObjectName('DayDetailPanel')
        layout = QVBoxLayout(self)
        layout.setContentsMargins(px(18), px(12), px(12), px(14))
        layout.setSpacing(px(6))

        # 맨 위 줄: (창 단추 자리 ─ ✕) — 달력 창이 채운다
        self.top_bar = QHBoxLayout()
        self.top_bar.setContentsMargins(0, 0, 0, 0)
        self.top_bar.setSpacing(2)
        self.top_bar.addStretch()
        layout.addLayout(self.top_bar)

        self._kicker = QLabel()
        layout.addWidget(self._kicker)
        self._date_label = QLabel()
        layout.addWidget(self._date_label)
        self._count_label = QLabel()
        layout.addWidget(self._count_label)
        layout.addSpacing(px(4))

        scroll = self._scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self._task_container = QWidget()
        self._task_container.setStyleSheet("background: transparent;")
        self._task_list_layout = QVBoxLayout(self._task_container)
        self._task_list_layout.setSpacing(px(6))
        self._task_list_layout.setContentsMargins(0, 0, px(4), 0)
        self._btn_add = _AddButton('이 날에 업무 추가')
        self._btn_add.setCursor(Qt.PointingHandCursor)
        self._btn_add.clicked.connect(self._on_add_task)
        self._task_list_layout.addWidget(self._btn_add)
        self._task_list_layout.addStretch()
        scroll.setWidget(self._task_container)
        layout.addWidget(scroll, 1)

        self.apply_fonts()
        self.restyle()

    def paintEvent(self, e):
        from PyQt5.QtGui import QColor, QPainter
        p = QPainter(self)
        ct.paint_art(p, self, CR.MONTH, 'side')
        p.fillRect(0, 0, 1, self.height(), QColor(CR.LINE))
        p.end()

    def restyle(self):
        """달의 색이 바뀐 뒤: 머리 글자 · 추가 단추 · 스크롤 막대 색 (할 일 줄은 load에서 새로 만듦)."""
        plain = 'background: transparent; border: none;'
        self._date_label.setStyleSheet(f"color: {CR.TEXT}; {plain}")
        self._count_label.setStyleSheet(f"color: {CR.TEXT}; {plain}")
        self._kicker.setStyleSheet(f"color: {CR.TEXT}; {plain}")
        self._scroll.setStyleSheet(
            "QScrollArea { background: transparent; border: none; }"
            f"QScrollBar:vertical {{ width: {px(6)}px; background: transparent; }}"
            f"QScrollBar::handle:vertical {{ background: {CR.LINE}; border-radius: {px(6) // 2}px; min-height: {px(30)}px; }}"
            "QScrollBar::add-line, QScrollBar::sub-line { height: 0; }")
        self._btn_add.setStyleSheet(
            f"QPushButton {{ text-align: left; padding: {px(12)}px {px(14)}px; color: {CR.TEXT};"
            f" background: rgba(255,255,255,190); border: {px(2)}px dashed {CR.ACCENT}; border-radius: {px(12)}px; }}"
            f"QPushButton:hover {{ background: rgba(255,255,255,225); }}")
        self.update()

    def apply_fonts(self):
        """글자 크기(Aa)를 바꾼 뒤: 머리 글자와 [＋ 추가] 단추를 다시 (할 일 줄은 load에서 새로 만듦)."""
        self._kicker.setFont(_cjf(11.5))
        self._date_label.setFont(_cjf(19))
        self._count_label.setFont(_cf(9.5, QFont.Medium))
        self._btn_add.setFont(_cf(10.5, QFont.DemiBold))     # 주아는 획 틈이 좁아 작은 글자에서 ㄹ 받침이 뭉개짐

    def load(self, date_str, tasks):
        self.current_date_str = date_str
        try:
            d = date.fromisoformat(date_str)
            weekday = ['월', '화', '수', '목', '금', '토', '일'][d.weekday()]
            self._date_label.setText(f'{d.month}월 {d.day}일 ({weekday})')
            diff = (d - date.today()).days
            self._kicker.setText({0: '오늘', 1: '내일', -1: '어제'}.get(diff, f'{diff}일 뒤' if diff > 0 else f'{-diff}일 전'))
        except (ValueError, AttributeError):
            self._date_label.setText(date_str)
            self._kicker.setText('')
        live = [t for t in tasks if t.get('_source') != 'history']
        past = len(tasks) - len(live)
        parts = [f'할 일 {len(live)}개'] if live else ([] if past else ['할 일 없음'])
        if past:
            parts.append(f'지난 업무 {past}개')
        self._count_label.setText(' · '.join(parts))

        while self._task_list_layout.count() > 2:          # [＋ 추가] 단추와 끝 여백만 남기고 비움
            item = self._task_list_layout.takeAt(0)
            if item.widget():
                item.widget().hide()                     # 지우기 전 줄이 새 줄과 겹쳐 보이지 않게 바로 숨김
                item.widget().deleteLater()

        for i, task in enumerate(tasks):
            row = DetailTaskRow(task)
            row.edit_requested.connect(lambda t=task: self._on_edit_task(t))
            row.delete_requested.connect(lambda t=task: self._on_delete_task(t))
            self._task_list_layout.insertWidget(i, row)

    def _on_add_task(self):
        if not self._open_windows:
            QMessageBox.information(self, '알림', '열린 노트가 없습니다.\n노트를 먼저 열어주세요.')
            return
        dlg = TaskEditDialog(task=None, default_date=self.current_date_str or '',
                             open_windows=self._open_windows, parent=self)
        if dlg.exec_() == QDialog.Accepted:
            self.task_edited.emit()

    def _on_edit_task(self, task):
        dlg = TaskEditDialog(task=task, parent=self)
        if dlg.exec_() == QDialog.Accepted:
            self.task_edited.emit()

    def _on_delete_task(self, task):
        """업무 목록에서 지울 때와 같이 지난 기록에 남기고 지운다 (달력에는 회색으로 남음)."""
        import db
        db.add_task_history(task['window_id'], task['name'], task.get('deadline', ''),
                            strikethrough=task.get('strikethrough', 0), priority=task.get('priority', 0),
                            recurrence=task.get('recurrence', ''), notes=task.get('notes', ''),
                            related_no=task.get('related_no', ''), draft=db.get_task_draft(task['id']))
        db.delete_task(task['id'])
        self.task_deleted.emit()


class TaskEditDialog(QDialog):
    def __init__(self, task=None, default_date='', open_windows=None, parent=None):
        super().__init__(parent, Qt.Dialog | Qt.WindowCloseButtonHint)
        self.setModal(True)
        self._task = task
        self._is_new = (task is None)
        self._open_windows = open_windows or []
        self.setWindowTitle('새 할 일' if task is None else '할 일 편집')
        field = (f"border: 1px solid {P.LINE}; border-radius: 8px; padding: 7px 10px;"
                 f" background: {P.BG}; color: {P.TEXT}; selection-background-color: {P.CHIP_HOVER};"
                 f" selection-color: {P.TEXT};")
        self.setStyleSheet(
            f"QDialog {{ background: {P.BG}; }} QLabel {{ background: transparent; }}"
            f"QLineEdit, QPlainTextEdit, QDateEdit {{ {field} }}"
            f"QLineEdit:focus, QPlainTextEdit:focus, QDateEdit:focus {{ border: 1px solid {P.TEXT2}; }}"
            f"QDateEdit::drop-down {{ border: none; width: 26px; }}"
            f"QDateEdit::down-arrow {{ image: url({icon_png('ph.caret-down', P.MUTED, 14)}); width: 12px; height: 12px; }}"
        )
        self._build_ui(default_date)

    def _build_ui(self, default_date):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 16)
        layout.setSpacing(8)

        title = QLabel('새 할 일' if self._is_new else '할 일 편집')
        title.setFont(_ui_font(13, QFont.Bold))
        title.setStyleSheet(f"color: {P.TEXT};")
        layout.addWidget(title)
        layout.addSpacing(4)

        def label(text):
            lb = QLabel(text)
            lb.setFont(_ui_font(9, QFont.DemiBold))
            lb.setStyleSheet(f"color: {P.MUTED};")
            return lb

        layout.addWidget(label('이름'))
        self._name_edit = QLineEdit()
        self._name_edit.setPlaceholderText('할 일 이름')
        self._name_edit.setFont(_ui_font(10.5))
        if self._task:
            self._name_edit.setText(self._task['name'])
        layout.addWidget(self._name_edit)

        t = self._time_part().strip()
        layout.addWidget(label(f'마감일  ·  {t}까지' if t else '마감일'))
        self._date_edit = QDateEdit()
        self._date_edit.setCalendarPopup(True)
        from .widgets import CustomCalendarWidget
        self._date_edit.setCalendarWidget(CustomCalendarWidget())     # 미니멀 날짜 고르기
        self._date_edit.setFont(_ui_font(10.5))
        self._date_edit.setDisplayFormat('yyyy. M. d. (ddd)')
        from PyQt5.QtCore import QLocale
        self._date_edit.setLocale(QLocale(QLocale.Korean, QLocale.SouthKorea))
        if self._task and self._task.get('deadline'):
            self._date_edit.setDate(QDate.fromString(self._task['deadline'][:10], 'yyyy-MM-dd'))
        elif default_date:
            self._date_edit.setDate(QDate.fromString(default_date, 'yyyy-MM-dd'))
        else:
            self._date_edit.setDate(QDate.currentDate())
        layout.addWidget(self._date_edit)

        layout.addWidget(label('메모'))
        self._memo_edit = QPlainTextEdit()
        self._memo_edit.setPlaceholderText('메모 (선택)')
        self._memo_edit.setFont(_ui_font(10))
        self._memo_edit.setFixedHeight(px(90))
        if self._task:
            from db import get_task_notes
            self._memo_edit.setPlainText(get_task_notes(self._task['id']))
        layout.addWidget(self._memo_edit)
        layout.addSpacing(6)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        hint = QLabel('Ctrl+Enter 저장')
        hint.setFont(_ui_font(8.5))
        hint.setStyleSheet(f"color: {P.FAINT};")
        btn_row.addWidget(hint)
        btn_row.addStretch()
        btn_cancel = _ghost_button('취소')
        btn_cancel.clicked.connect(self.reject)
        btn_ok = _primary_button('저장')
        btn_ok.setDefault(True)
        btn_ok.clicked.connect(self._on_save)
        btn_row.addWidget(btn_cancel)
        btn_row.addWidget(btn_ok)
        layout.addLayout(btn_row)

        self.setFixedWidth(px(380))

    def _time_part(self) -> str:
        """고치는 업무에 정해 둔 마감 시간 (' 14:30'). 없으면 ''."""
        return ((self._task or {}).get('deadline') or '')[10:]

    def _on_save(self):
        from db import update_task as _upd, set_task_notes, add_task as _add
        name = self._name_edit.text().strip()
        if not name:
            self._name_edit.setFocus()
            return
        deadline = self._date_edit.date().toString('yyyy-MM-dd') + self._time_part()     # 정해 둔 시간은 그대로
        strike = int(self._task.get('strikethrough', 0)) if self._task else 0
        priority = int(self._task.get('priority', 0)) if self._task else 0
        notes = self._memo_edit.toPlainText()

        if self._is_new:
            from db import get_first_window_id
            window_id = get_first_window_id()
            if window_id is None:
                QMessageBox.information(self, '알림', '노트가 없습니다.\n노트를 먼저 만들어주세요.')
                return
            new_id = _add(window_id, name, deadline, strike, priority)
            if new_id and notes:
                set_task_notes(new_id, notes)
        else:
            _upd(self._task['id'], name, deadline, strike, priority,
                 recurrence=self._task.get('recurrence', ''))
            set_task_notes(self._task['id'], notes)
        self.accept()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.reject()
        elif event.modifiers() & Qt.ControlModifier and event.key() in (Qt.Key_Return, Qt.Key_Enter):
            self._on_save()
        else:
            super().keyPressEvent(event)


class DayDetailDialog(QDialog):
    task_edited = pyqtSignal()
    task_deleted = pyqtSignal()

    def __init__(self, open_windows, date_str, tasks, parent=None):
        super().__init__(parent)
        self.setWindowFlags(Qt.Dialog | Qt.WindowCloseButtonHint | Qt.WindowMinMaxButtonsHint)
        self._date_str = date_str
        self._set_title(date_str)
        self.setMinimumSize(px(340), px(400))
        self.setStyleSheet(f"QDialog {{ background: {P.BG}; }}")

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        self._panel = DayDetailPanel(open_windows, self)
        self._panel.load(date_str, tasks)
        self._panel.task_edited.connect(self.task_edited)
        self._panel.task_deleted.connect(self.task_deleted)
        self._panel.close_requested.connect(self.close)
        layout.addWidget(self._panel)

        _qs = QSettings('SSNnote', 'SSNnote')
        geo = _qs.value('day_detail_dlg/geometry')
        if geo:
            self.restoreGeometry(geo)
        self.finished.connect(lambda: QSettings('SSNnote', 'SSNnote').setValue('day_detail_dlg/geometry', self.saveGeometry()))

        QApplication.instance().installEventFilter(self)

    def _set_title(self, date_str):
        try:
            d = date.fromisoformat(date_str)
            weekday = ['월', '화', '수', '목', '금', '토', '일'][d.weekday()]
            self.setWindowTitle(f'{d.month}월 {d.day}일 ({weekday})')
        except (ValueError, AttributeError):
            self.setWindowTitle(date_str)

    def reload(self):
        from db import get_calendar_items
        self._panel.load(self._date_str, get_calendar_items(self._date_str))

    def eventFilter(self, obj, event):
        if event.type() == QEvent.MouseButtonPress and self.isVisible():
            modal = QApplication.activeModalWidget()
            if modal is not None and modal is not self:
                return False
            if isinstance(event, QMouseEvent):
                w = QApplication.widgetAt(event.globalPos())
                if w is not None:
                    if w.window() is self:
                        return False
                    anc = w
                    while anc is not None:
                        if isinstance(anc, DayCellWidget):
                            return False
                        anc = anc.parent()
                self.close()
        return super().eventFilter(obj, event)

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.close()
        else:
            super().keyPressEvent(event)

    def closeEvent(self, event):
        QApplication.instance().removeEventFilter(self)
        super().closeEvent(event)


PANEL_FRAC = 0.264                          # 옆 패널 폭 ÷ 창 폭
GEOMETRY_KEY = 'calendar_dlg/geometry'
PIN_KEY = 'calendar_pin'                    # 'none' · 'top'(항상 위에) · 'desktop'(바탕화면에 붙이기)
STARTUP_KEY = 'calendar_on_startup'         # '1'이면 서서니 노트를 켤 때 달력도 연다
PIN_MODES = (('none', '고정 안 함', '보통 창처럼'),
             ('top', '항상 위에', '다른 창보다 늘 위에 떠 있어요'),
             ('desktop', '바탕화면에 붙이기', '다른 창 아래에서 위젯처럼 · 위치 잠금'))
PIN_LABEL = {'none': '고정', 'top': '항상 위에', 'desktop': '바탕화면'}


def load_pin() -> str:
    try:
        from db import get_setting
        v = get_setting(PIN_KEY, 'none')
    except Exception:
        v = 'none'
    return v if v in PIN_LABEL else 'none'


def startup_enabled() -> bool:
    try:
        from db import get_setting
        return get_setting(STARTUP_KEY, '0') == '1'
    except Exception:
        return False


def set_startup(on: bool):
    from db import set_setting
    set_setting(STARTUP_KEY, '1' if on else '0')


def _btn_qss(bg='rgba(255,255,255,222)', line=None, color=None, hover=None, pad=0):
    """통통한 물감 단추: 옅은 선 + 아래쪽만 두껍게."""
    line = line or CR.LINE
    return (f"QPushButton {{ background: {bg}; border: 1px solid {line}; border-bottom: {px(3)}px solid {line};"
            f" border-radius: {px(16)}px; padding: {px(3)}px {pad}px 0 {pad}px; color: {color or CR.TEXT}; }}"
            f"QPushButton:hover {{ background: {hover or CR.HOVER}; }}"
            f"QPushButton:pressed {{ border-bottom-width: 1px; margin-top: {px(2)}px; }}")


def _round_button(text, tip=''):
    b = QPushButton(text)
    b.setFont(_jf(11.5))
    b.setCursor(Qt.PointingHandCursor)
    b.setToolTip(tip)
    b.setFixedHeight(px(35))
    return b


def _arrow_button(icon, tip):
    b = QPushButton()
    b._icon_name = icon
    b.setIconSize(QSize(px(16), px(16)))
    b.setFixedSize(px(35), px(35))
    b.setToolTip(tip)
    b.setCursor(Qt.PointingHandCursor)
    return b


def _window_button(icon, tip, danger=False):
    import qtawesome as qta
    b = QPushButton()
    b.setIconSize(QSize(px(14), px(14)))
    b.setFixedSize(px(38), px(30))
    b.setToolTip(tip)
    b.setCursor(Qt.PointingHandCursor)
    hover = '#C93A5C' if danger else 'rgba(255,255,255,170)'
    b.setStyleSheet(f"QPushButton {{ background: transparent; border: none; border-radius: {px(8)}px; }}"
                    f"QPushButton:hover {{ background: {hover}; }}")

    def recolor():
        b._icons = (qta.icon(icon, color=CR.TEXT), qta.icon(icon, color='#FFFFFF'))
        b.setIcon(b._icons[0])
    b.recolor = recolor
    recolor()
    if danger:
        b.enterEvent = lambda e, b=b: b.setIcon(b._icons[1])
        b.leaveEvent = lambda e, b=b: b.setIcon(b._icons[0])
    return b


class _PinButton(QPushButton):
    """📌 고정 ▾ 단추. 핀 · 꺾쇠는 이모지 글자 대신 벡터 아이콘을 직접 그려 화면 배율에서도 또렷하게.
    고정 중이면 꽉 찬 핀 · 그 달의 오늘 색 바탕."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.label = '고정'
        self.on = False
        self.setFont(_jf(11.5))

    def set_state(self, label, on):
        self.label, self.on = label, on
        self.updateGeometry()
        self.update()

    def _icon_px(self):
        return px(15)

    def sizeHint(self):
        fm = QFontMetrics(self.font())
        ic = self._icon_px()
        return QSize(px(14) + ic + px(6) + fm.horizontalAdvance(self.label) + px(6) + px(10) + px(14), px(35))

    def minimumSizeHint(self):
        return self.sizeHint()

    def paintEvent(self, e):
        super().paintEvent(e)                            # 바탕 · 테두리 (스타일시트)
        import qtawesome as qta
        from PyQt5.QtGui import QPainter, QColor
        from PyQt5.QtCore import QRect
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setRenderHint(QPainter.TextAntialiasing)
        color = CR.BLOB_TEXT if self.on else CR.TEXT
        ic = self._icon_px()
        x = px(14)
        cy = self.height() // 2
        qta.icon('ph.push-pin-fill' if self.on else 'ph.push-pin-bold', color=color).paint(
            p, QRect(x, cy - ic // 2, ic, ic))
        x += ic + px(6)
        p.setFont(self.font())
        p.setPen(QColor(color))
        fm = QFontMetrics(self.font())
        tw = fm.horizontalAdvance(self.label)
        p.drawText(QRect(x, px(2), tw + 2, self.height() - px(3)), Qt.AlignVCenter | Qt.AlignLeft, self.label)
        x += tw + px(6)
        cs = px(10)
        qta.icon('ph.caret-down-bold', color=color).paint(p, QRect(x, cy - cs // 2, cs, cs))
        p.end()


class _HeaderBar(QWidget):
    """달력 머리줄: 왼쪽(연도 · 업무 수) | 가운데(‹ 11월 ›, 창 가운데에 딱) | 오른쪽([오늘] · 📌 고정 · 가ᴬ 글자 크기)."""

    def __init__(self, left: QWidget, center: QWidget, right: QWidget, parent=None):
        super().__init__(parent)
        self._left, self._center, self._right = left, center, right
        for w in (left, center, right):
            w.setParent(self)
        self.setFixedHeight(max(px(44), center.sizeHint().height()))

    def resizeEvent(self, e):
        super().resizeEvent(e)
        h = self.height()
        lw = self._left.sizeHint()
        self._left.setGeometry(0, (h - lw.height()) // 2, lw.width(), lw.height())
        rw = self._right.sizeHint()
        self._right.setGeometry(self.width() - rw.width(), (h - rw.height()) // 2, rw.width(), rw.height())
        cw = self._center.sizeHint()
        x = (self.width() - cw.width()) // 2
        lo, hi = lw.width(), self.width() - rw.width() - cw.width()
        if x < lo + px(12) or x > hi - px(12):             # 창이 좁으면 왼쪽 · 오른쪽 사이 한가운데로 (겹치지 않게)
            x = max(lo, (lo + hi) // 2)
        self._center.setGeometry(x, (h - cw.height()) // 2, cw.width(), cw.height())

    def _place(self):
        """글이 바뀐 뒤(달 · 업무 수 · 고정 이름) 다시 배치."""
        from PyQt5.QtGui import QResizeEvent
        self.resizeEvent(QResizeEvent(self.size(), self.size()))


class _ArtPane(QWidget):
    """달력 쪽 바탕: 그 달의 수채화를 창 크기에 맞춰 그린다."""

    def paintEvent(self, e):
        from PyQt5.QtGui import QPainter
        p = QPainter(self)
        ct.paint_art(p, self, CR.MONTH, 'main')
        p.end()


class NativeCalendarDialog(QDialog):
    """월간 달력 창 (달마다 바뀌는 수채화 디자인). Windows 제목표시줄 없이 머리줄이 대신하고, 오른쪽에 고른 날의 할 일 패널.
    📌 고정: 고정 안 함 · 항상 위에 · 바탕화면에 붙이기(다른 창 아래 · 위치 잠금)."""

    def __init__(self, open_windows, parent=None):
        super().__init__(parent)
        from .native_frame import CAPTION_HIDDEN
        self._caption_hidden = CAPTION_HIDDEN
        self.setWindowTitle('달력')
        self._open_windows = open_windows
        self._current_date = date.today()
        self._selected = date.today().isoformat()
        self._task_data = None                           # 아직 안 읽음
        self._pin = load_pin()
        _TEXT_SCALE[0] = load_text_scale()
        _TASK_SCALE[0] = load_task_scale()
        self._lock_frame = False
        self._theme_mode = ct.load_mode()                # 'auto' 매달 바뀌기 · '1'~'12' 하나로 고정
        use_theme(ct.theme_month(self._theme_mode, self._current_date.month))
        self.setMinimumSize(px(900), px(600))
        self._build_ui()
        self._apply_pin(self._pin, save=False)
        self._load_tasks()
        # 업무창 · 빠른 추가 · AI가 업무를 바꾸거나 날짜가 넘어가면 누르지 않아도 따라간다 (고정해 둔 달력)
        self._watch_timer = QTimer(self)
        self._watch_timer.timeout.connect(self._tick)
        self._watch_timer.start(1500)

    # ── 화면 ─────────────────────────────────────────────────
    def _build_ui(self):
        self.setObjectName('CalWin')
        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        main = self._main = _ArtPane()
        mv = QVBoxLayout(main)
        mv.setContentsMargins(px(26), px(18), px(22), px(18))
        mv.setSpacing(px(10))

        # 왼쪽: 2026 업무 10 · 지남 1
        left = QWidget()
        lh = QHBoxLayout(left)
        lh.setContentsMargins(0, 0, 0, 0)
        lh.setSpacing(px(10))
        self._year_label = QLabel()
        self._year_label.setFont(_jf(19.5))
        lh.addWidget(self._year_label)
        self._info_label = QLabel()
        self._info_label.setTextFormat(Qt.RichText)
        self._info_label.setFont(_ui_font(10, QFont.DemiBold))
        lh.addWidget(self._info_label)

        # 가운데: ‹ 11월 ›
        center = QWidget()
        ch = QHBoxLayout(center)
        ch.setContentsMargins(0, 0, 0, 0)
        ch.setSpacing(px(8))
        self.btn_prev = _arrow_button('ph.caret-left-bold', '지난 달')
        self.btn_prev.clicked.connect(self._prev_month)
        self._month_title = QLabel()
        self._month_title.setFont(_jf(25))
        self._month_title.setAlignment(Qt.AlignCenter)
        self._month_title.setFixedWidth(QFontMetrics(self._month_title.font()).horizontalAdvance('12월') + px(24))
        self.btn_next = _arrow_button('ph.caret-right-bold', '다음 달')
        self.btn_next.clicked.connect(self._next_month)
        ch.addWidget(self.btn_prev)
        ch.addWidget(self._month_title)
        ch.addWidget(self.btn_next)

        # 오른쪽: [오늘] 📌 고정 ▾
        right = QWidget()
        rh = QHBoxLayout(right)
        rh.setContentsMargins(0, 0, 0, 0)
        rh.setSpacing(px(8))
        self.btn_today = _round_button('오늘', '이번 달 · 오늘로')
        self.btn_today.clicked.connect(self._go_today)
        rh.addWidget(self.btn_today)
        self.btn_pin = _PinButton()
        self.btn_pin.setCursor(Qt.PointingHandCursor)
        self.btn_pin.setFixedHeight(px(35))
        self.btn_pin.setToolTip('달력 고정: 고정 안 함 · 항상 위에 · 바탕화면에 붙이기')
        self.btn_pin.clicked.connect(self._show_pin_menu)
        rh.addWidget(self.btn_pin)
        self.btn_size = _arrow_button('ph.text-aa-bold', '달력 그림 · 글자 크기')
        self.btn_size.clicked.connect(self._show_size_menu)
        rh.addWidget(self.btn_size)

        self._header = _HeaderBar(left, center, right)
        mv.addWidget(self._header)

        # 요일
        dow = QHBoxLayout()
        dow.setContentsMargins(2, px(4), 2, 0)
        dow.setSpacing(px(6))
        self._dow_labels = []
        for name in ['일', '월', '화', '수', '목', '금', '토']:
            lbl = QLabel(name)
            self._dow_labels.append(lbl)
            lbl.setFont(_cjf(11.5))
            dow.addWidget(lbl, 1)
        mv.addLayout(dow)

        self._grid = QGridLayout()
        self._grid.setSpacing(px(6))
        self._grid.setContentsMargins(0, 0, 0, 0)
        mv.addLayout(self._grid, 1)
        root.addWidget(main, 1)

        # 오른쪽 패널 (맨 위에 창 단추 ─ ✕)
        self._panel = DayDetailPanel(self._open_windows, self)
        self._panel.setFixedWidth(px(300))
        self._panel.task_edited.connect(self._on_task_changed)
        self._panel.task_deleted.connect(self._on_task_changed)
        self.btn_win_min = _window_button('ph.minus', '내리기')
        self.btn_win_min.clicked.connect(self.showMinimized)
        self.btn_win_min.hide()          # 작업 표시줄에 없는 창이라 내리기 대신 닫기만 (다시 열기: [달력] · Alt+숫자)
        self.btn_win_close = _window_button('ph.x', '닫기', danger=True)
        self.btn_win_close.clicked.connect(self.close)
        self._panel.top_bar.addWidget(self.btn_win_min)
        self._panel.top_bar.addWidget(self.btn_win_close)
        root.addWidget(self._panel)
        self._restyle()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        w = max(px(300), min(px(420), int(self.width() * PANEL_FRAC)))   # 옆 패널은 창 폭의 비율로
        if self._panel.width() != w:
            self._panel.setFixedWidth(w)

    # ── 달마다 바뀌는 그림 · 색 ───────────────────────────────
    def _restyle(self):
        """머리줄 · 요일 · 패널을 지금 달의 색으로 (칸 · 할 일 줄은 새로 만들 때 저절로)."""
        import qtawesome as qta
        for lbl in (self._year_label, self._month_title, self._info_label):
            lbl.setStyleSheet(f"color: {CR.TEXT}; background: transparent;")
        self._year_label.setStyleSheet(self._year_label.styleSheet() + f"padding-top: {px(4)}px;")
        self._month_title.setStyleSheet(self._month_title.styleSheet() + f"padding-top: {px(5)}px;")
        for i, lbl in enumerate(self._dow_labels):
            color = CR.SUN if i == 0 else (CR.SAT if i == 6 else CR.TEXT)
            lbl.setStyleSheet(f"color: {color}; background: transparent; padding-left: {px(12)}px;")
        for b in (self.btn_prev, self.btn_next, self.btn_size):
            b.setIcon(qta.icon(b._icon_name, color=CR.TEXT))
            b.setStyleSheet(_btn_qss())
        self.btn_today.setStyleSheet(_btn_qss(CR.BLOB, CR.TODAY_LINE, CR.BLOB_TEXT, CR.TODAY_BG, pad=px(15)))
        for b in (self.btn_win_min, self.btn_win_close):
            b.recolor()
        self._update_pin_button()
        self._panel.restyle()
        self._main.update()

    def _sync_theme(self):
        """보고 있는 달(또는 고정한 달)의 그림으로. 바뀌었으면 True."""
        m = ct.theme_month(self._theme_mode, self._current_date.month)
        if m == CR.MONTH:
            return False
        use_theme(m)
        self._restyle()
        return True

    def set_theme_mode(self, mode):
        """달력 그림: 'auto' 매달 바뀌기 · '1'~'12' 하나로 고정. 고른 것을 기억한다."""
        mode = str(mode)
        if mode != 'auto' and mode not in {str(m) for m in ct.THEMES}:
            return
        self._theme_mode = mode
        from db import set_setting
        set_setting(ct.THEME_KEY, mode)
        self._render_calendar()

    def _update_pin_button(self):
        on = self._pin != 'none'
        self.btn_pin.set_state(PIN_LABEL[self._pin], on)
        self.btn_pin.setAccessibleName(f'고정: {PIN_LABEL[self._pin]}')
        qss = _btn_qss(CR.BLOB, CR.TODAY_LINE, CR.BLOB_TEXT, CR.TODAY_BG) if on else _btn_qss()
        self.btn_pin.setStyleSheet(qss)
        self.btn_win_min.setVisible(False)                       # 작업 표시줄에 없는 창: 내리기 없음 (✕로 닫기)
        self._header._place()

    def _show_pin_menu(self):
        from . import menu_style as ms
        menu = ms.make_menu(self)
        ms.add_header(menu, '달력 고정')
        for key, label, desc in PIN_MODES:
            ms.add_action(menu, f'{label}  ·  {desc}', lambda k=key: self._apply_pin(k), checked=self._pin == key)
        menu.addSeparator()
        on = startup_enabled()
        ms.add_action(menu, '서서니 노트를 켤 때 달력도 열기', lambda: set_startup(not on), checked=on)
        menu.exec_(self.btn_pin.mapToGlobal(self.btn_pin.rect().bottomLeft()))

    def _show_size_menu(self):
        from . import menu_style as ms
        menu = ms.make_menu(self)
        sub = ms.add_submenu(menu, '달력 그림', icon='ph.palette')
        ms.add_action(sub, '매달 바뀌기', lambda: self.set_theme_mode('auto'), checked=self._theme_mode == 'auto')
        sub.addSeparator()
        ms.add_header(sub, '하나로 고정')
        for m, t in ct.THEMES.items():
            ms.add_action(sub, f"{m}월  ·  {t['name']}", lambda k=m: self.set_theme_mode(k),
                          checked=self._theme_mode == str(m))
        menu.addSeparator()
        ms.add_header(menu, '업무 글자')
        for label, val in TEXT_SIZES:
            ms.add_action(menu, label, lambda v=val: self.set_task_scale(v),
                          checked=abs(_TASK_SCALE[0] - val) < 0.01)
        menu.addSeparator()
        ms.add_header(menu, '날짜 · 요일 글자')
        for label, val in OTHER_SIZES:
            ms.add_action(menu, label, lambda v=val: self.set_text_scale(v),
                          checked=abs(_TEXT_SCALE[0] - val) < 0.01)
        menu.exec_(self.btn_size.mapToGlobal(self.btn_size.rect().bottomLeft()))

    def set_task_scale(self, scale):
        """업무 글자(칸 안 알약 · 패널 할 일 줄) 크기를 바꾸고 기억한다."""
        if _valid_scale(scale) is None:
            return
        _TASK_SCALE[0] = scale
        try:
            from db import set_setting
            set_setting(TASK_SCALE_KEY, str(scale))
        except Exception:
            pass
        self._refresh_fonts()

    def set_text_scale(self, scale):
        """날짜 · 요일 글자(날짜 숫자 · 요일 · +N개 더 · 패널 날짜 제목 등) 크기를 바꾸고 기억한다 (머리줄은 그대로)."""
        if not any(abs(scale - x) < 0.01 for _, x in OTHER_SIZES):
            return
        _TEXT_SCALE[0] = scale
        try:
            from db import set_setting
            set_setting(TEXT_SCALE_KEY, str(scale))
        except Exception:
            pass
        self._refresh_fonts()

    def _refresh_fonts(self):
        for lbl in self._dow_labels:
            lbl.setFont(_cjf(11.5))
        self._panel.apply_fonts()
        self._render_calendar()
        self._panel.load(self._selected, self._task_data.get(self._selected, []))

    # ── 고정 (항상 위에 · 바탕화면에 붙이기) ─────────────────────
    def _apply_pin(self, mode, save=True):
        mode = mode if mode in PIN_LABEL else 'none'
        self._pin = mode
        if save:
            from db import set_setting
            set_setting(PIN_KEY, mode)
        visible, zoomed = self.isVisible(), self.isMaximized()
        geo = self.normalGeometry() if zoomed else self.geometry()      # 최대화 중이면 원래 크기를 잃지 않게
        # Tool: 작업 표시줄 · Alt+Tab에 뜨지 않음 (업무창처럼 — 달력은 [달력] 단추 · Alt+숫자로 열고 닫음)
        flags = Qt.Window | Qt.Tool | Qt.WindowCloseButtonHint | Qt.WindowMinMaxButtonsHint
        if self._caption_hidden:
            flags |= Qt.FramelessWindowHint
        if mode == 'top':
            flags |= Qt.WindowStaysOnTopHint
        elif mode == 'desktop':
            flags |= Qt.WindowStaysOnBottomHint               # 다른 창 아래 (위젯처럼)
        self._lock_frame = mode == 'desktop'
        if self.windowFlags() != flags:
            self.setWindowFlags(flags)
            if self._caption_hidden:
                from .native_frame import setup_native_frame
                self.winId()
                setup_native_frame(self)
            if visible:
                self.setWindowState(self.windowState() & ~Qt.WindowMaximized)
                self.setGeometry(geo)
                self.showMaximized() if zoomed else self.show()
        self._update_pin_button()
        if mode == 'desktop':
            self._send_to_bottom()
        for w in (self._open_windows or []):              # 아래 줄 [달력] 단추의 보라 핀도 바로
            f = getattr(w, '_refresh_bottom_active', None)
            if f is not None:
                try:
                    f()
                except RuntimeError:
                    pass

    def _send_to_bottom(self):
        import sys
        if sys.platform != 'win32':
            return
        try:
            import ctypes
            ctypes.windll.user32.SetWindowPos(int(self.winId()), 1, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0010)  # HWND_BOTTOM
        except Exception:
            pass

    def nativeEvent(self, event_type, message):
        if event_type == b'windows_generic_MSG':
            try:
                import ctypes
                from ctypes import wintypes
                msg = wintypes.MSG.from_address(int(message))
                if msg.message == 0x0046 and self._pin == 'desktop' and msg.lParam:   # WM_WINDOWPOSCHANGING
                    class WINDOWPOS(ctypes.Structure):
                        _fields_ = [('hwnd', wintypes.HWND), ('hwndInsertAfter', wintypes.HWND),
                                    ('x', ctypes.c_int), ('y', ctypes.c_int), ('cx', ctypes.c_int),
                                    ('cy', ctypes.c_int), ('flags', ctypes.c_uint)]
                    wp = WINDOWPOS.from_address(msg.lParam)
                    wp.hwndInsertAfter = 1               # 늘 맨 아래 (눌러도 다른 창 위로 올라오지 않음)
                    wp.flags &= ~0x0004                  # SWP_NOZORDER 끔
                if self._caption_hidden:
                    from .native_frame import caption_native_event
                    r = caption_native_event(self, message)
                    if r is not None:
                        return True, r
            except Exception:
                pass
        return super().nativeEvent(event_type, message)

    def _is_caption_point(self, pos) -> bool:
        """머리줄 줄(창 맨 위 ~ 머리줄 아래) 또는 옆 패널 맨 윗줄의 빈 곳이면 Windows 제목표시줄처럼 (끌기 · 더블클릭 최대화)."""
        hdr_bottom = self._header.mapTo(self, self._header.rect().bottomLeft()).y()
        panel_x = self._panel.mapTo(self, self._panel.rect().topLeft()).x()
        panel_top_bottom = self._panel.mapTo(self, QPoint(0, self._panel.top_bar.geometry().bottom())).y() + px(6)
        in_main = pos.x() < panel_x and pos.y() <= hdr_bottom
        in_panel = pos.x() >= panel_x and pos.y() <= panel_top_bottom
        if not (in_main or in_panel):
            return False
        w = self.childAt(pos)
        while w is not None and w is not self:
            if isinstance(w, QPushButton):
                return False
            w = w.parentWidget()
        return True

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape and self._pin == 'desktop':
            return                                       # 바탕화면 위젯은 Esc로 닫지 않음
        super().keyPressEvent(event)

    # ── 데이터 ───────────────────────────────────────────────
    def _load_tasks(self):
        self._db_stamp = self._stamp()
        self._show_data(self._read_tasks())

    @staticmethod
    def _read_tasks():
        from db import get_calendar_data
        return get_calendar_data()

    @staticmethod
    def _stamp():
        """업무 파일이 마지막으로 바뀐 때 (안 바뀌었으면 읽지도 않는다)."""
        import db
        try:
            return os.stat(db.DB_PATH).st_mtime_ns
        except OSError:
            return None

    def _show_data(self, data):
        self._task_data = data
        self._shown_day = date.today()
        self._render_calendar()
        self._panel.load(self._selected, self._task_data.get(self._selected, []))

    def _refresh_if_changed(self):
        """업무나 오늘 날짜가 바뀌었을 때만 다시 그린다.
        그대로인데 다시 그리면 뒤에 있던 달력을 처음 누를 때 칸이 새로 만들어지는 중이라 그 클릭이 사라졌다."""
        today, old = date.today(), self._shown_day
        if today != old:                                 # 자정이 지남: 오늘 · 이번 달을 보고 있었으면 같이 넘어간다
            if self._selected == old.isoformat():
                self._selected = today.isoformat()
                if (self._current_date.year, self._current_date.month) == (old.year, old.month):
                    self._current_date = today.replace(day=1)
        stamp = self._stamp()
        if today == old and stamp is not None and stamp == self._db_stamp:
            return
        data = self._read_tasks()
        self._db_stamp = stamp
        if today != old or data != self._task_data:
            self._show_data(data)

    def _tick(self):
        if not self.isVisible() or self.isMinimized():
            return
        if QApplication.activeModalWidget() or QApplication.activePopupWidget() or QApplication.mouseButtons():
            return                                       # 편집 창 · 메뉴 · 끌기 중에는 건드리지 않음
        try:
            self._refresh_if_changed()
        except Exception as e:                           # 업무 파일이 잠깐 잠겨 있으면 다음 번에
            print(f'[calendar] 새로고침 미룸: {e}')
        self.save_geometry()

    def save_geometry(self):
        """창 자리 · 크기를 기억한다 (바뀌었을 때만). 달력을 열어 둔 채 앱 · Windows를 꺼도 남도록 닫을 때만 저장하지 않는다."""
        geo = self.saveGeometry()
        if geo != getattr(self, '_saved_geo', None):
            self._saved_geo = geo
            QSettings('SSNnote', 'SSNnote').setValue(GEOMETRY_KEY, geo)

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() == QEvent.ActivationChange and self.isActiveWindow() and self._task_data is not None:
            self._refresh_if_changed()

    def _month_info(self, y, m):
        prefix = f'{y:04d}-{m:02d}'
        today = date.today().isoformat()
        live = [t for d, ts in self._task_data.items() if d.startswith(prefix)
                for t in ts if t.get('_source') != 'history']
        over = [t for t in live if not t.get('strikethrough') and (t.get('deadline') or '')[:10] < today]
        txt = f'업무 {len(live)}'
        if over:
            txt += f" · <span style='color:{CR.DANGER}; font-weight:600;'>지남 {len(over)}</span>"
        return txt

    def _render_calendar(self):
        from datetime import timedelta
        y, m = self._current_date.year, self._current_date.month
        if self._sync_theme() and self._panel.current_date_str:           # 할 일 줄도 새 색으로
            self._panel.load(self._panel.current_date_str, self._task_data.get(self._panel.current_date_str, []))
        self._year_label.setText(str(y))
        self._month_title.setText(f'{m}월')
        self._info_label.setText(self._month_info(y, m))
        self._header._place()

        while self._grid.count():
            item = self._grid.takeAt(0)
            if item.widget():
                item.widget().hide()                     # 지우기 전 칸이 새 칸과 겹쳐 보이지 않게 바로 숨김
                item.widget().deleteLater()

        first = date(y, m, 1)
        start = first - timedelta(days=(first.weekday() + 1) % 7)      # 일요일부터
        today_str = date.today().isoformat()
        last = (date(y + (m == 12), m % 12 + 1, 1) - timedelta(days=1))
        weeks = ((last - start).days // 7) + 1                           # 그달이 걸친 주 수 (4~6)
        for i in range(weeks * 7):
            d = start + timedelta(days=i)
            d_str = d.isoformat()
            other = d.month != m
            cell = DayCellWidget(d_str, d.day, is_today=(d_str == today_str), col=i % 7, is_other_month=other)
            cell.set_selected(d_str == self._selected and not other)
            self._add_cell_tasks(cell, d_str)
            self._grid.addWidget(cell, i // 7, i % 7)
        for r in range(6):
            self._grid.setRowStretch(r, 1 if r < weeks else 0)
        for c in range(7):
            self._grid.setColumnStretch(c, 1)

    def _add_cell_tasks(self, cell, date_str, connect_signals=True):
        for task in self._task_data.get(date_str, []):
            cell.add_task(task)
        if connect_signals:
            cell.clicked.connect(self._on_cell_clicked)
            cell.overflow_clicked.connect(self._on_cell_clicked)

    def _on_cell_clicked(self, date_str):
        """날짜를 누르면 오른쪽 패널에 그날 할 일 (다른 달 칸이면 그 달로 넘어감)."""
        self._selected = date_str
        d = date.fromisoformat(date_str)
        if (d.year, d.month) != (self._current_date.year, self._current_date.month):
            self._current_date = d.replace(day=1)
            self._render_calendar()
        else:
            for c in self.findChildren(DayCellWidget):
                c.set_selected(c.date_str == date_str and not c._other)
        self._panel.load(date_str, self._task_data.get(date_str, []))

    def _on_task_changed(self):
        self._load_tasks()
        for win in self._open_windows:
            win._refresh_tasks()

    def _prev_month(self):
        y, m = self._current_date.year, self._current_date.month
        self._current_date = date(y - 1, 12, 1) if m == 1 else date(y, m - 1, 1)
        self._render_calendar()

    def _next_month(self):
        y, m = self._current_date.year, self._current_date.month
        self._current_date = date(y + 1, 1, 1) if m == 12 else date(y, m + 1, 1)
        self._render_calendar()

    def _go_today(self):
        self._current_date = date.today().replace(day=1)
        self._selected = date.today().isoformat()
        self._load_tasks()
