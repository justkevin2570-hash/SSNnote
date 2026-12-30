"""ui/intake_drop.py — 업무창에 공문 · 붙임 파일을 끌어다 놓기.

공문(.odt)이나 폴더가 들어 있으면 창 어디에 놓아도 「공문 정리」, 그 밖의 파일은 지금처럼 업무 줄에 놓아 붙임으로.
"""
import os

from PyQt5.QtCore import QEvent, QObject, QThread, QRect, QRectF, Qt, QTimer
from PyQt5.QtGui import QColor, QPainter, QPen
from PyQt5.QtWidgets import QMessageBox, QWidget

from .common import pr_font, px
from .theme import T, qcolor


def local_paths(mime) -> list:
    if mime is None or not mime.hasUrls():
        return []
    return [u.toLocalFile() for u in mime.urls() if u.isLocalFile() and u.toLocalFile()]


def has_official(mime) -> bool:
    return any(p.lower().endswith('.odt') or os.path.isdir(p) for p in local_paths(mime))


class _Overlay(QWidget):
    """「여기에 놓으면 공문을 정리해요」 — 끌고 있는 동안만 창 위에."""

    def __init__(self, parent):
        super().__init__(parent)
        self.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.head = self.sub = ''
        self.accent = '#B49B35'
        self.hide()

    def paintEvent(self, e):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        m = px(7)
        r = QRectF(self.rect()).adjusted(m, m, -m, -m)
        p.setPen(QPen(QColor(self.accent), px(2), Qt.DashLine))
        bg = QColor(T.INPUT_BG) if QColor(T.INPUT_BG).isValid() else QColor('#FFFDF2')
        bg.setAlpha(240)
        p.setBrush(bg)
        p.drawRoundedRect(r, px(14), px(14))
        f1, f2 = pr_font(14), pr_font(10)
        f1.setBold(True)
        box = r.toRect().adjusted(px(10), 0, -px(10), 0)
        p.setFont(f1)
        h1 = p.boundingRect(box, Qt.AlignHCenter | Qt.TextWordWrap, self.head).height()
        p.setFont(f2)
        h2 = p.boundingRect(box, Qt.AlignHCenter | Qt.TextWordWrap, self.sub).height()
        y = box.center().y() - (h1 + px(8) + h2) // 2
        p.setPen(qcolor('#000000', 200))
        p.setFont(f1)
        p.drawText(QRect(box.left(), y, box.width(), h1), Qt.AlignHCenter | Qt.TextWordWrap, self.head)
        p.setPen(qcolor('#000000', 140))
        p.setFont(f2)
        p.drawText(QRect(box.left(), y + h1 + px(8), box.width(), h2), Qt.AlignHCenter | Qt.TextWordWrap, self.sub)
        p.end()


_ALIVE = set()                                           # 창이 먼저 닫혀도 읽는 일이 끝날 때까지 붙잡아 둠


class _Reader(QThread):
    """붙임 파일들을 차례로 읽는다 → got {경로: 줄 목록 또는 못 읽은 까닭}."""

    def __init__(self, files):
        super().__init__()
        self._files, self.got = files, {}

    def run(self):
        import time
        import attach_read
        until = time.monotonic() + 30                    # 모두 합쳐 30초까지만
        for i, f in enumerate(self._files):
            if i >= 20 or time.monotonic() > until:
                self.got[f] = '파일이 많아서 읽지 않았어요'
                continue
            try:
                self.got[f] = attach_read.read(f)
            except attach_read.CantRead as e:
                self.got[f] = str(e)
            except Exception:
                self.got[f] = '파일 내용을 읽을 수 없어요'


class IntakeDrop(QObject):
    def __init__(self, win):
        super().__init__(win)
        self._win = win
        self.dialog = None
        self._reader = None
        self.overlay = _Overlay(win)
        win.setAcceptDrops(True)
        win.installEventFilter(self)

    def _usable(self):
        return not self._win._memo_mode

    def eventFilter(self, obj, e):
        t = e.type()
        if t in (QEvent.DragEnter, QEvent.DragMove):
            paths = local_paths(e.mimeData())
            if not paths or not self._usable():
                return False
            if t == QEvent.DragEnter or self.overlay.isHidden():
                self._show_overlay(paths, has_official(e.mimeData()))
            e.setDropAction(Qt.CopyAction)               # 원본 파일을 옮기거나 지우지 않는다
            e.accept()
            return True
        if t == QEvent.DragLeave:
            self.overlay.hide()
        elif t == QEvent.Drop:
            self.overlay.hide()
            paths = local_paths(e.mimeData())
            if paths and self._usable():
                e.setDropAction(Qt.CopyAction)
                e.accept()
                QTimer.singleShot(0, lambda: self.open(paths))    # 파일 탐색기를 붙잡아 두지 않게 놓은 뒤에
                return True
        return False

    def _show_overlay(self, paths, official):
        o = self.overlay
        if official:
            n = sum(not p.lower().endswith('.odt') and not os.path.isdir(p) for p in paths)
            o.head = '여기에 놓으면\n공문을 정리해요'
            o.sub = (f'붙임 {n}개와 함께\n' if n else '') + '제목 · 기한 · 낼 곳을 찾아 드려요'
        else:
            o.head = '공문(.odt)도 함께 놓아 주세요'
            o.sub = '붙임만 넣으려면 업무 줄 위에 놓으세요'
        o.accent = getattr(self._win, '_accent', None) or '#B49B35'
        self._place_overlay()

    def _place_overlay(self):
        o = self.overlay
        top = self._win.title_bar.height()
        o.setGeometry(1, top, self._win.width() - 2, max(px(60), self._win.height() - top - 1))
        o.show()
        o.raise_()

    def open(self, paths):
        import doc_intake
        if self.dialog is not None:
            try:
                if self.dialog.isVisible():              # 정리하던 공문이 있으면 그것부터
                    self.dialog.raise_()
                    self.dialog.activateWindow()
                    return
            except RuntimeError:
                pass
        if self._reader is not None:
            return                                       # 붙임을 읽는 중
        try:
            path, doc, files = doc_intake.split_files(paths)
            result = doc_intake.analyze(doc, files)
        except doc_intake.IntakeError as e:
            QMessageBox.information(self._win, '공문 정리', str(e))
            return
        except Exception as e:                           # 문서 내용이 새지 않게 오류 종류만
            print(f'[intake] 읽기 실패: {type(e).__name__}')
            QMessageBox.information(self._win, '공문 정리', '이 공문은 읽지 못했어요.')
            return
        if not files:
            self._show(doc, result, path, files, {})
            return
        # 붙임은 뒤에서 읽는다 (큰 파일이 있어도 창이 멈추지 않게)
        o = self.overlay
        o.head, o.sub = '붙임을 읽고 있어요', '이 PC 안에서만 읽어요'
        self._place_overlay()
        r = self._reader = _Reader(files)
        _ALIVE.add(r)
        r.finished.connect(lambda: _ALIVE.discard(r))

        def done():
            self._reader = None
            self.overlay.hide()
            self._show(doc, result, path, files, r.got)
        r.finished.connect(done)
        r.start()

    def _show(self, doc, result, path, files, got):
        import intake_items
        from .intake_dialog import IntakeDialog
        try:
            plan = intake_items.build(doc, result, path, got)
            got.clear()                                  # 붙임의 글은 여기서 버린다
        except Exception as e:
            print(f'[intake] 정리 실패: {type(e).__name__}')
            plan = intake_items.build(doc, result, path)
            plan.unread = [(os.path.basename(f), '내용을 정리하지 못했어요') for f in files]
        self.dialog = IntakeDialog(result, path, files, self._win, plan)
        self.dialog.show()
        self.dialog.raise_()
        self.dialog.activateWindow()
