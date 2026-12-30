"""ui/intake_drop.py — 업무창에 공문 · 붙임 파일을 끌어다 놓기.

공문(.odt)이나 폴더가 들어 있으면 창 어디에 놓아도 「공문 처리」 (버튼을 누른 것과 같은 창), 그 밖의 파일은 지금처럼 업무 줄에 놓아 붙임으로.
"""
import os

from PyQt5.QtCore import QEvent, QObject, QThread, QRect, QRectF, Qt, QTimer, pyqtSignal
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
    """「여기에 놓으면 공문을 처리해요」 — 끌고 있는 동안만 창 위에."""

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


def _read_all(files) -> dict:
    """한 공문의 붙임들을 차례로 읽는다 → {경로: 줄 목록 또는 못 읽은 까닭}."""
    import time
    import attach_read
    got = {}
    until = time.monotonic() + 30                        # 모두 합쳐 30초까지만
    for i, f in enumerate(files):
        if i >= 20 or time.monotonic() > until:
            got[f] = '파일이 많아서 읽지 않았어요'
            continue
        try:
            got[f] = attach_read.read(f)
        except attach_read.CantRead as e:
            got[f] = str(e)
        except Exception:
            got[f] = '파일 내용을 읽을 수 없어요'
    return got


class _Reader(QThread):
    """공문들을 뒤에서 차례로 읽는다 (큰 파일이 있어도 창이 멈추지 않게) → entries."""
    step = pyqtSignal(int)

    def __init__(self, groups, done_dir):
        super().__init__()
        self._groups, self._done_dir, self.entries, self.stop = groups, done_dir, [], False

    def run(self):
        import doc_folder
        for i, g in enumerate(self._groups):
            if self.stop:
                return
            self.step.emit(i + 1)
            try:
                self.entries += doc_folder.load(g, _read_all, self._done_dir)
            except Exception as e:                       # 문서 내용이 새지 않게 오류 종류만
                print(f'[intake] 읽기 실패: {type(e).__name__}')
                self.entries.append(doc_folder.Entry(g.prefix, g.files[0], g.files[1:], error='이 공문은 읽지 못했어요.'))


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
            import doc_folder
            groups, _ = doc_folder.group(paths)
            n = sum(len(g.files) for g in groups)
            o.head = '여기에 놓으면\n공문을 처리해요'
            o.sub = f'공문 {len(groups)}건 · 파일 {n}개' if groups else '폴더에 공문(.odt)이 없어요'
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

    def busy(self):
        """처리하던 창이 있으면 그것부터 보여 준다."""
        try:
            if self.dialog is not None and self.dialog.isVisible():
                self.dialog.raise_()
                self.dialog.activateWindow()
                return True
        except RuntimeError:                             # 이미 닫혀 지워진 창
            self.dialog = None
        return self._reader is not None

    def open(self, paths):
        """끌어다 놓은 파일들."""
        import doc_folder
        from .intake_folder import ensure_folder
        if self.busy():
            return
        groups, left = doc_folder.group(paths)
        if not groups:
            zipped = any(p.lower().endswith('.zip') for p in paths)
            QMessageBox.information(self._win, '공문 처리', '압축 파일이에요. 압축을 푼 다음 공문(.odt)과 붙임을 놓아 주세요.' if zipped
                                    else '공문 본문 파일(.odt)이 없어요. 공문과 붙임을 함께 놓아 주세요.')
            return
        root = ensure_folder(self._win)
        if root:
            self.start(groups, left, root)

    def start(self, groups, left, root):
        import doc_folder
        o = self.overlay
        r = self._reader = _Reader(groups, os.path.join(root, doc_folder.DONE))
        _ALIVE.add(r)

        def step(i):
            o.head = '공문을 읽고 있어요' + (f'\n{i} / {len(groups)}' if len(groups) > 1 else '')
            o.sub = '이 PC 안에서만 읽어요'
            self._place_overlay()
            o.update()

        def done():
            _ALIVE.discard(r)
            try:
                self._reader = None
                o.hide()
                if not r.stop:
                    self._show(r.entries, left, root)
            except RuntimeError:                         # 읽는 동안 업무창이 닫힘
                pass
        step(1)
        r.step.connect(step)
        r.finished.connect(done)
        self._win.destroyed.connect(lambda: setattr(r, 'stop', True))
        r.start()

    def _show(self, entries, left, root):
        from .intake_dialog import IntakeDialog
        if len(entries) == 1 and entries[0].error and not left:
            QMessageBox.information(self._win, '공문 처리', entries[0].error)
            return
        d = self.dialog = IntakeDialog(entries, self._win, root, left)
        d.accepted.connect(lambda: self._finished(d.result_text, d.failed))
        d.show()
        d.raise_()
        d.activateWindow()

    def _finished(self, text, failed):
        from .intake_folder import refresh_buttons, show_toast
        refresh_buttons()
        if text:
            show_toast(self._win, text)
        if failed:
            QTimer.singleShot(0, lambda: QMessageBox.warning(
                self._win, '공문 처리', '처리하지 못한 공문이 있어요. 파일은 그대로 있어요.\n\n' + '\n'.join(failed[:8])))
