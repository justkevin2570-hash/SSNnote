import asyncio

from PyQt5.QtCore import Qt, QRect, QPoint, pyqtSignal, QThread
from PyQt5.QtGui import QPainter, QColor, QPen, QPixmap
from PyQt5.QtWidgets import QApplication, QWidget


async def _winrt_recognize_async(png_bytes: bytes):
    """Windows 내장 OCR 결과(OcrResult). 글자와 위치(단어별 사각형)를 모두 담고 있다."""
    from winrt.windows.media.ocr import OcrEngine
    from winrt.windows.globalization import Language
    from winrt.windows.graphics.imaging import BitmapDecoder
    from winrt.windows.storage.streams import InMemoryRandomAccessStream, DataWriter

    stream = InMemoryRandomAccessStream()
    writer = DataWriter(stream)
    writer.write_bytes(png_bytes)
    await writer.store_async()
    writer.detach_stream()
    stream.seek(0)

    decoder = await BitmapDecoder.create_async(stream)
    bmp = await decoder.get_software_bitmap_async()

    eng = OcrEngine.try_create_from_language(Language('ko'))
    if not eng:
        eng = OcrEngine.try_create_from_user_profile_languages()
    if not eng:
        raise RuntimeError('OCR 언어팩이 없습니다.')

    return await eng.recognize_async(bmp)


async def _winrt_ocr_async(png_bytes: bytes) -> str:
    """winrt 패키지를 통해 Windows 내장 OCR로 텍스트 인식."""
    result = await _winrt_recognize_async(png_bytes)
    return '\n'.join(line.text for line in result.lines)


async def _winrt_ocr_words_async(png_bytes: bytes) -> list:
    result = await _winrt_recognize_async(png_bytes)
    words = []
    for line in result.lines:
        for w in line.words:
            r = w.bounding_rect
            words.append((w.text, float(r.x), float(r.y), float(r.width), float(r.height)))
    return words


def _winrt_ocr(png_bytes: bytes) -> str:
    """동기 래퍼: 새 이벤트 루프에서 WinRT OCR 실행."""
    return asyncio.run(_winrt_ocr_async(png_bytes))


def ocr_words(png_bytes: bytes) -> list:
    """Windows OCR로 단어와 위치를 읽는다: [(글자, x, y, 폭, 높이)]. 표를 칸별로 나눌 때 쓴다.
    Windows가 아니거나 OCR 언어팩이 없으면 예외."""
    return asyncio.run(_winrt_ocr_words_async(png_bytes))


class ScreenCaptureOverlay(QWidget):
    """전체화면 캡처 화면. 드래그로 영역을 고르면 region_captured(그림) 시그널.

    adjust=True(기본): 놓아도 바로 캡처하지 않고 멈춘다. 노란 네모가 실제로 캡처될 영역 —
      손잡이 8개로 크기, 안쪽을 끌어 옮기기, 바깥을 드래그하면 새로 그리기.
      Enter · 네모 안 두 번 클릭 · [캡처]로 캡처, Esc · [취소]로 그만두기.
    adjust=False: 예전처럼 놓자마자 캡처 (그린 네모보다 사방 5픽셀 넓게).
    preset: 미리 띄울 네모 (데스크톱 논리 좌표, 지난번 영역).
    캡처하면 chosen_rect = 캡처한 영역 (데스크톱 논리 좌표).
    """

    region_captured = pyqtSignal(QPixmap)
    cancelled = pyqtSignal()

    HANDLE = 5            # 손잡이 반지름 (논리 픽셀)
    PAD = 5               # 놓자마자 캡처할 때 사방 여백

    def __init__(self, screenshot: QPixmap, banner=None, adjust=False, preset=None, tip=None):
        super().__init__(None, Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.Tool)
        self._screenshot = screenshot
        self._banner = banner          # (큰 글, 작은 글)
        self._adjust = adjust
        self._tip = tip
        self._start: QPoint | None = None
        self._end: QPoint | None = None
        self._sel: QRect | None = None          # 다듬는 중인 네모 (adjust)
        self._drag = None                        # ('new',) · ('move', 처음 자리, 처음 네모) · ('resize', 손잡이, 처음 네모)
        self._captured = False
        self.chosen_rect = None
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setCursor(Qt.CrossCursor)
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.StrongFocus)

        virtual = QRect()
        for screen in QApplication.screens():
            virtual = virtual.united(screen.geometry())
        self.setGeometry(virtual)
        if adjust and preset is not None:
            r = QRect(preset).translated(-virtual.x(), -virtual.y())
            if QRect(0, 0, virtual.width(), virtual.height()).contains(r) and r.width() > 5 and r.height() > 5:
                self._sel = r
        # showFullScreen()은 외부에서 시그널 연결 후 호출

    # ── 그리기 ──
    def _current(self):
        if self._sel is not None:
            return self._sel
        if self._start and self._end:
            return QRect(self._start, self._end).normalized()
        return None

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.drawPixmap(self.rect(), self._screenshot)
        painter.fillRect(self.rect(), QColor(0, 0, 0, 100))
        sel = self._current()
        if sel is not None:
            painter.drawPixmap(sel, self._screenshot, sel)
            painter.setPen(QPen(QColor('#f7c948'), 2))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(sel)
            if self._sel is not None:
                self._paint_handles(painter, sel)
            self._paint_size(painter, sel)
            if self._sel is not None and self._drag is None:
                self._paint_buttons(painter, sel)
        if self._banner:
            self._paint_banner(painter, self._banner)
        elif self._adjust and (self._sel is not None or self._tip):
            tip = ('손잡이로 크기 · 안쪽을 끌어 옮기기 · 바깥을 드래그하면 새로 · Enter 또는 두 번 클릭으로 캡처'
                   if self._sel is not None else self._tip)
            self._paint_banner(painter, (tip, ''))

    def _handles(self, sel):
        """손잡이 자리: {이름: 점}. 이름은 l · r · t · b 조합."""
        cx, cy = sel.center().x(), sel.center().y()
        L, R, T, B = sel.left(), sel.right(), sel.top(), sel.bottom()
        return {'lt': QPoint(L, T), 't': QPoint(cx, T), 'rt': QPoint(R, T), 'r': QPoint(R, cy),
                'rb': QPoint(R, B), 'b': QPoint(cx, B), 'lb': QPoint(L, B), 'l': QPoint(L, cy)}

    def _paint_handles(self, painter, sel):
        painter.setPen(QPen(QColor('#f7c948'), 2))
        painter.setBrush(QColor('white'))
        h = self.HANDLE
        for pt in self._handles(sel).values():
            painter.drawRect(QRect(pt.x() - h, pt.y() - h, 2 * h, 2 * h))

    def _phys_k(self, sel):
        for geo, pix in getattr(self._screenshot, 'screens_raw', None) or []:
            if geo.contains(sel.center()) and geo.width():
                return pix.width() / geo.width()
        return 1.0

    def _paint_size(self, painter, sel):
        """네모 아래에 실제로 캡처될 크기 (원래 해상도 픽셀)."""
        from PyQt5.QtGui import QFont
        if sel.width() < 6 or sel.height() < 6:
            return
        pad = 0 if self._adjust else 2 * self.PAD
        k = self._phys_k(sel)
        text = f'{round((sel.width() + pad) * k)} × {round((sel.height() + pad) * k)}'
        f = QFont()
        f.setPointSize(9)
        f.setBold(True)
        painter.setFont(f)
        fm = painter.fontMetrics()
        box = QRect(sel.left(), sel.bottom() + 8, fm.horizontalAdvance(text) + 12, fm.height() + 4)
        if box.bottom() > self.height() - 2:
            box.moveBottom(sel.top() - 8)
        painter.setPen(Qt.NoPen)
        painter.fillRect(box, QColor('#f7c948'))
        painter.setPen(QColor('#3A2E12'))
        painter.drawText(box, Qt.AlignCenter, text)

    def _button_rects(self, sel):
        """[취소 Esc] [캡처 Enter] — 네모 오른쪽 아래 (자리가 없으면 위)."""
        from PyQt5.QtGui import QFont, QFontMetrics
        f = QFont()
        f.setPointSize(9)
        fm = QFontMetrics(f)
        h = fm.height() + 12
        wc, wo = fm.horizontalAdvance('취소 Esc') + 22, fm.horizontalAdvance('캡처 Enter') + 22
        y = sel.bottom() + 8
        if y + h > self.height() - 2:
            y = sel.top() - 8 - h
        y = max(2, y)
        x2 = min(sel.right(), self.width() - 2)
        ok = QRect(x2 - wo, y, wo, h)
        cancel = QRect(ok.left() - 6 - wc, y, wc, h)
        return cancel, ok, f

    def _paint_buttons(self, painter, sel):
        cancel, ok, f = self._button_rects(sel)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setFont(f)
        painter.setPen(QPen(QColor('#D1D5DB'), 1))
        painter.setBrush(QColor('white'))
        painter.drawRoundedRect(cancel, 6, 6)
        painter.setPen(QColor('#1E293B'))
        painter.drawText(cancel, Qt.AlignCenter, '취소 Esc')
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor('#3A2E12'))
        painter.drawRoundedRect(ok, 6, 6)
        f.setBold(True)
        painter.setFont(f)
        painter.setPen(QColor('white'))
        painter.drawText(ok, Qt.AlignCenter, '캡처 Enter')
        painter.setRenderHint(QPainter.Antialiasing, False)

    def _paint_banner(self, painter, banner):
        """주 모니터 위쪽 가운데에 노란 안내 상자."""
        from PyQt5.QtGui import QFont
        big, small = banner
        prim = QApplication.primaryScreen().geometry().translated(-self.geometry().x(), -self.geometry().y())
        f1, f2 = QFont(), QFont()
        f1.setPointSize(11 if small else 10)
        f1.setBold(bool(small))
        f2.setPointSize(10)
        painter.setFont(f1)
        w1, h1 = painter.fontMetrics().horizontalAdvance(big), painter.fontMetrics().height()
        painter.setFont(f2)
        w2, h2 = (painter.fontMetrics().horizontalAdvance(small), painter.fontMetrics().height()) if small else (0, 0)
        w = max(w1, w2) + 36
        h = h1 + (h2 + 4 if small else 0) + 18
        box = QRect(prim.center().x() - w // 2, prim.top() + 24, w, h)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(QPen(QColor('#E9C74A'), 1))
        painter.setBrush(QColor('#FFF8DC'))
        painter.drawRoundedRect(box, 10, 10)
        painter.setPen(QColor('#3A2E12'))
        painter.setFont(f1)
        painter.drawText(QRect(box.x(), box.y() + 9, w, h1), Qt.AlignCenter, big)
        if small:
            painter.setPen(QColor('#6B561A'))
            painter.setFont(f2)
            painter.drawText(QRect(box.x(), box.y() + 13 + h1, w, h2), Qt.AlignCenter, small)
        painter.setRenderHint(QPainter.Antialiasing, False)

    # ── 마우스 · 키 ──
    def _hit_handle(self, pos):
        if self._sel is None:
            return None
        h = self.HANDLE + 4
        for name, pt in self._handles(self._sel).items():
            if abs(pos.x() - pt.x()) <= h and abs(pos.y() - pt.y()) <= h:
                return name
        return None

    _CURSORS = {'lt': Qt.SizeFDiagCursor, 'rb': Qt.SizeFDiagCursor, 'rt': Qt.SizeBDiagCursor,
                'lb': Qt.SizeBDiagCursor, 'l': Qt.SizeHorCursor, 'r': Qt.SizeHorCursor,
                't': Qt.SizeVerCursor, 'b': Qt.SizeVerCursor}

    def mousePressEvent(self, event):
        if event.button() != Qt.LeftButton:
            return
        pos = event.pos()
        if self._sel is not None and self._drag is None:
            cancel, ok, _f = self._button_rects(self._sel)
            if ok.contains(pos):
                self._finish(self._sel)
                return
            if cancel.contains(pos):
                self.close()
                return
            hit = self._hit_handle(pos)
            if hit:
                self._drag = ('resize', hit, QRect(self._sel))
                return
            if self._sel.contains(pos):
                self._drag = ('move', pos, QRect(self._sel))
                return
        self._sel = None                       # 바깥: 새로 그리기
        self._drag = ('new',)
        self._start = pos
        self._end = pos
        self.update()

    def mouseMoveEvent(self, event):
        pos = event.pos()
        if self._drag is None:
            if self._sel is not None:
                hit = self._hit_handle(pos)
                self.setCursor(self._CURSORS[hit] if hit else
                               (Qt.SizeAllCursor if self._sel.contains(pos) else Qt.CrossCursor))
            return
        kind = self._drag[0]
        if kind == 'new':
            self._end = pos
        elif kind == 'move':
            start, orig = self._drag[1], self._drag[2]
            r = orig.translated(pos - start)
            r.moveLeft(max(0, min(r.left(), self.width() - r.width())))
            r.moveTop(max(0, min(r.top(), self.height() - r.height())))
            self._sel = r
        else:
            name, orig = self._drag[1], self._drag[2]
            L, T, R, B = orig.left(), orig.top(), orig.right(), orig.bottom()
            if 'l' in name:
                L = min(pos.x(), R - 6)
            if 'r' in name:
                R = max(pos.x(), L + 6)
            if 't' in name:
                T = min(pos.y(), B - 6)
            if 'b' in name:
                B = max(pos.y(), T + 6)
            self._sel = QRect(QPoint(max(0, L), max(0, T)), QPoint(min(R, self.width() - 1), min(B, self.height() - 1)))
        self.update()

    def mouseReleaseEvent(self, event):
        if event.button() != Qt.LeftButton or self._drag is None:
            return
        kind = self._drag[0]
        self._drag = None
        if kind != 'new':
            self.update()
            return
        self._end = event.pos()
        sel = QRect(self._start, self._end).normalized()
        self._start = self._end = None
        if sel.width() <= 5 or sel.height() <= 5:
            self.update()
            if not self._adjust:
                self.close()
            return
        if self._adjust:
            self._sel = sel                    # 멈추고 다듬기
            self.update()
            return
        pad = self.PAD                         # 놓자마자: 그린 네모보다 사방 5픽셀만 넓게
        self._finish(sel.adjusted(-pad, -pad, pad, pad))

    def mouseDoubleClickEvent(self, event):
        if self._sel is not None and self._sel.contains(event.pos()):
            self._finish(self._sel)

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.close()
        elif event.key() in (Qt.Key_Return, Qt.Key_Enter) and self._sel is not None:
            self._finish(self._sel)

    def _finish(self, sel):
        if self._captured:
            return
        sel = sel.intersected(QRect(0, 0, self._screenshot.width(), self._screenshot.height()))
        if sel.isEmpty():
            self.close()
            return
        cropped = hires_crop(self._screenshot, sel) or self._screenshot.copy(sel)
        self._captured = True
        self.chosen_rect = sel.translated(self.geometry().topLeft())   # 데스크톱 논리 좌표
        self.region_captured.emit(cropped)  # emit 먼저, close 나중
        self.close()

    def closeEvent(self, event):
        if not self._captured:
            self.cancelled.emit()
        super().closeEvent(event)


class OcrWorker(QThread):
    """별도 스레드에서 OCR을 실행하고 결과를 시그널로 메인 스레드에 전달."""

    # 결과 신호 이름을 QThread.finished와 다르게: 예전에는 같은 이름이라 「스레드가 완전히 끝났다」는
    # 신호를 덮어써서, 결과를 받자마자 스레드를 지우다 아직 돌고 있는 스레드를 지워 앱이 멈출 수 있었다
    result = pyqtSignal(str, str)  # (text, error_msg)

    def __init__(self, png_bytes):
        super().__init__()
        # 한 장 또는 여러 판(크기 · 흑백을 달리한 같은 그림) — 여러 판이면 모두 읽고 가장 그럴듯한 글을 고른다
        self._variants = list(png_bytes) if isinstance(png_bytes, (list, tuple)) else [png_bytes]

    def run(self):
        texts, error_msg = [], ''
        for png in self._variants:
            try:
                t = _winrt_ocr(png).strip()
            except Exception as e:
                error_msg = f'OCR 오류: {e}'
                continue
            if t:
                texts.append(t)
        text = best_ocr_text(texts)
        if text:
            error_msg = ''
        elif not error_msg:
            error_msg = 'OCR 텍스트를 인식하지 못했습니다.'
        self.result.emit(text, error_msg)


_OCR_ALIVE = set()     # 끝날 때까지 스레드 객체를 붙잡아 둔다 (중간에 지워지지 않게)


def _ocr_score(text: str) -> float:
    """글자 인식 결과가 얼마나 그럴듯한지: 공문번호 · 날짜 모양이 있으면 크게, 한글이 많을수록, 이상한 기호가 많을수록 깎음."""
    import re
    score = 0.0
    if re.search(r'[가-힣A-Za-z]{2,}\s*-\s*\d{1,7}', text):
        score += 100
    if re.search(r'(19|20)\d{2}\s*[.,]\s*\d{1,2}\s*[.,]\s*\d{1,2}', text):
        score += 40
    score += len(re.findall(r'[가-힣]', text))
    score -= 3 * len(re.findall(r'[^\w\s가-힣().,\-:·/\[\]「」『』~%"\'※○●□■]', text))
    return score


def best_ocr_text(texts) -> str:
    """여러 판을 읽은 결과 중 가장 그럴듯한 글 (점수가 같으면 앞의 것)."""
    best, best_score = '', None
    for t in texts:
        if not t:
            continue
        sc = _ocr_score(t)
        if best_score is None or sc > best_score:
            best, best_score = t, sc
    return best


_OCR_MAX = 4000            # 너무 크면 Windows 글자 인식이 느려지고 거절함


def _scaled(img, k):
    w, h = img.width(), img.height()
    k = min(k, _OCR_MAX / max(w, 1), _OCR_MAX / max(h, 1))
    if k <= 1.01:
        return img
    return img.scaled(round(w * k), round(h * k), Qt.KeepAspectRatio, Qt.SmoothTransformation)


def _bw(img):
    """흑백 · 대비를 또렷하게 (흐린 회색 글자 · 색 바탕 공문용). numpy가 없으면 회색조만."""
    from PyQt5.QtGui import QImage
    g = img.convertToFormat(QImage.Format_Grayscale8)
    try:
        import numpy as np
        w, h, bpl = g.width(), g.height(), g.bytesPerLine()
        ptr = g.constBits()
        ptr.setsize(bpl * h)
        a = np.frombuffer(ptr, np.uint8).reshape(h, bpl)[:, :w].astype(np.float32)
        lo, hi = np.percentile(a, 2), np.percentile(a, 98)
        if hi - lo < 10:
            return g
        a = np.clip((a - lo) * (255.0 / (hi - lo)), 0, 255)
        a = np.where(a < 160, a * 0.6, 255.0)          # 글자는 더 진하게, 바탕은 하얗게
        out = np.ascontiguousarray(a.astype(np.uint8))
        res = QImage(out.data, w, h, w, QImage.Format_Grayscale8)
        return res.copy()
    except Exception:
        return g


def ocr_variants(pixmap: QPixmap) -> list:
    """같은 캡처를 여러 판으로: 3배 · 3배 흑백 · 4배 · 2배 (작은 글자는 판마다 다르게 틀려서 여럿 읽고 고름)."""
    img = pixmap.toImage()
    img.setDevicePixelRatio(1.0)
    small = max(img.width(), img.height()) <= 2100      # 아주 큰 캡처는 3배 한 판만 (시간 · 200% 배율 캡처는 두 배라 넉넉히)
    out = [_scaled(img, 3)]
    if small:
        out += [_bw(_scaled(img, 3)), _scaled(img, 4), _scaled(img, 2)]
    return [_image_to_png_bytes(x) for x in out]


def _image_to_png_bytes(img) -> bytes:
    from PyQt5.QtCore import QBuffer, QIODevice
    buf = QBuffer()
    buf.open(QIODevice.WriteOnly)
    img.save(buf, 'PNG')
    buf.close()
    return bytes(buf.data())


def run_ocr(pixmap: QPixmap, callback, error_callback=None):
    """pixmap을 OCR하여 결과를 callback(text)으로 전달. 에러 시 error_callback(msg) 호출.
    작은 글자도 잘 읽게 크기 · 흑백을 달리한 여러 판을 모두 읽고 가장 그럴듯한 결과를 고른다."""
    worker = OcrWorker(ocr_variants(pixmap))

    def _on_result(text, error_msg):
        try:
            if error_msg:
                if error_callback:
                    error_callback(error_msg)
            else:
                callback(text)
        except RuntimeError:          # 결과를 받을 창이 이미 닫힘
            pass

    def _on_thread_done():            # 스레드가 완전히 끝난 뒤에만 지운다
        _OCR_ALIVE.discard(worker)
        worker.deleteLater()

    _OCR_ALIVE.add(worker)
    worker.result.connect(_on_result)
    worker.finished.connect(_on_thread_done)
    worker.start()
    return worker  # 호출자가 참조를 유지할 수 있도록 반환


def _pixmap_to_png_bytes(pixmap: QPixmap) -> bytes:
    from PyQt5.QtCore import QBuffer, QIODevice
    buf = QBuffer()
    buf.open(QIODevice.WriteOnly)
    pixmap.save(buf, 'PNG')
    buf.close()
    return bytes(buf.data())


def find_doc_number(text: str) -> str:
    """캡처 글자에서 공문번호 줄을 찾아 「부서명-번호(날짜)」로 (못 찾으면 '').
    줄마다 찾고, 앞에 붙은 「관련 · 시행 · 접수 · 문서번호」 이름표는 뺀다. (공문 캡처 · 업무 메모 캡처가 같이 씀)"""
    import re
    lines = [re.sub(r'\s+', ' ', l).strip() for l in (text or '').splitlines()]
    for l in lines:
        if not l:
            continue
        m = re.search(r'[가-힣](?:\s?[가-힣])+\s*[-—–]\s*[\dOolI|SBZ][\dOolI|SBZ ]+', l)
        if m:
            head = re.sub(r'^(?:시\s?행|관\s?련|접\s?수|문\s?서\s?번\s?호)\s+', '', l[m.start():])
            cand = _normalize_doc_number(head)
            if re.search(r'-\d', cand):
                return cand
    return ''


def _normalize_doc_number(text: str) -> str:
    """
    공문번호 정규화: 부서명-번호(YYYY. MM. DD.)

    패턴: 한글부서명 + '-' + 숫자번호 + '(' + YYYY. MM. DD. + ')'
    OCR 오인식 보정(O→0, l→1 등) 및 유연한 구분자 인식 포함.
    """
    import re

    # 0) 공백 정규화
    text = re.sub(r'\s+', ' ', text).strip()

    # WinRT OCR이 한글 자모 사이에 공백 삽입 → 제거 (예: '중 등 교 육 과' → '중등교육과')
    text = re.sub(r'(?<=[가-힣]) (?=[가-힣])', '', text)

    # 숫자 오인식: 두 자리 숫자가 한자/특수문자로 오인식될 때 보정
    text = text.replace('田', '99')  # '99' → 한자 '田'으로 오인식

    # 전각 괄호 → 반각
    text = text.translate(str.maketrans('（）【】〔〕', '()()()'))
    # 대시 변형 → 하이픈
    for ch in '—–‑−_':
        text = text.replace(ch, '-')
    # 쉼표/중간점 → 온점 (날짜 구분자 오인식 대비)
    for ch in '·。,、':
        text = text.replace(ch, '.')

    # OCR 숫자 오인식 보정 (숫자 위치에 알파벳이 올 때)
    _digit_fix = str.maketrans({'O': '0', 'o': '0', 'I': '1', 'l': '1',
                                 '|': '1', 'S': '5', 'B': '8', 'Z': '2'})

    # 1) 한글 부서명 추출
    m = re.match(r'([가-힣]+)', text)
    if not m:
        return text.strip()
    dept = m.group(1)
    rest = text[m.end():].lstrip()

    # 2) 하이픈
    hm = re.match(r'-\s*', rest)
    if not hm:
        return dept
    rest = rest[hm.end():]

    # 3) 번호(숫자) — OCR 보정 후 추출 (WinRT OCR이 숫자 사이에 공백 삽입 가능)
    # '(' 이전까지의 모든 숫자를 수집 (공백 무시)
    rest_fixed = rest.translate(_digit_fix)
    m_paren = re.search(r'[\(\[\{（]', rest_fixed)
    num_end = m_paren.start() if m_paren else len(rest_fixed)
    number = ''.join(re.findall(r'\d', rest_fixed[:num_end]))
    if not number:
        return dept
    rest = rest_fixed[num_end:].strip()

    # 4) 여는 괄호 (없어도 진행, 전각·대괄호 허용)
    rest = re.sub(r'^[\(\[\{（]\s*', '', rest)

    # 5) 날짜 숫자 3개 추출 (년·월·일)
    nums = re.findall(r'\d+', rest.translate(_digit_fix))
    if len(nums) >= 3:
        y  = nums[0].zfill(4)
        mo = int(nums[1])     # 공문 표기: '2026. 11. 3.' (월·일 앞에 0을 붙이지 않음)
        d  = int(nums[2])
        # 연도 보정: OCR이 '2'를 'O'→'0'으로 오인식하면 20xx 범위 벗어남
        y_int = int(y)
        if y_int < 1990 or y_int > 2099:
            y = '20' + y[2:]
        return f'{dept}-{number}({y}. {mo}. {d}.)'

    # 날짜 없으면 부서명-번호만 반환
    return f'{dept}-{number}'


def _clean_prefix(text: str) -> str:
    """부서명-번호 부분의 공백을 정리한다."""
    import re
    # 한글 사이 공백 제거
    text = re.sub(r'(?<=[\uAC00-\uD7A3])\s+(?=[\uAC00-\uD7A3])', '', text)
    # 한글과 영숫자 사이 공백 제거
    text = re.sub(r'(?<=[\uAC00-\uD7A3])\s+(?=[A-Za-z0-9])', '', text)
    text = re.sub(r'(?<=[A-Za-z0-9])\s+(?=[\uAC00-\uD7A3])', '', text)
    # 하이픈 주변 공백 제거
    text = re.sub(r'\s*-\s*', '-', text)
    return text.strip()


def grab_fullscreen() -> QPixmap:
    """현재 가상 데스크탑 전체를 QPixmap으로 캡처. (v3.60에서 배율에 맞춰 바꿨다가 노트북에서 영역이 어긋나 되돌림)

    화면에 띄우고 영역을 고르는 그림은 예전처럼 논리 크기 한 장. 다만 화면마다 원래 해상도 그림도
    screens_raw = [(그 화면의 논리 영역, 원래 해상도 그림)]로 붙여 두어, 고른 영역을 원래 해상도로
    잘라 쓸 수 있게 한다 (200% 배율 노트북에서 글자가 반으로 줄어 흐려지지 않게 — ScreenCaptureOverlay).
    """
    virtual = QRect()
    for screen in QApplication.screens():
        virtual = virtual.united(screen.geometry())
    result = QPixmap(virtual.size())
    result.fill(Qt.black)
    raw = []
    painter = QPainter(result)
    for screen in QApplication.screens():
        geo = screen.geometry()
        pix = screen.grabWindow(0)
        painter.drawPixmap(geo.x() - virtual.x(), geo.y() - virtual.y(), pix)
        raw.append((geo.translated(-virtual.x(), -virtual.y()), pix))
    painter.end()
    result.screens_raw = raw
    return result


def hires_crop(screenshot: QPixmap, sel: QRect):
    """고른 영역(논리 좌표)을 그 화면의 원래 해상도 그림에서 잘라 준다. 원래 해상도가 더 크지 않거나
    여러 화면에 걸치면 None (그때는 예전처럼 논리 크기 그림에서 자른다)."""
    raw = getattr(screenshot, 'screens_raw', None) or []
    center = sel.center()
    for geo, pix in raw:
        if not geo.contains(center) or geo.width() <= 0 or geo.height() <= 0:
            continue
        part = sel.intersected(geo)
        if part.width() * part.height() < 0.9 * sel.width() * sel.height():
            return None                                   # 여러 화면에 걸친 영역
        rx, ry = pix.width() / geo.width(), pix.height() / geo.height()   # 실제 픽셀 / 논리 크기
        if rx < 1.05 and ry < 1.05:
            return None                                   # 배율 1배: 이미 원래 해상도
        r = QRect(round((part.x() - geo.x()) * rx), round((part.y() - geo.y()) * ry),
                  round(part.width() * rx), round(part.height() * ry))
        r = r.intersected(QRect(0, 0, pix.width(), pix.height()))
        if r.isEmpty():
            return None
        out = pix.copy(r)
        out.setDevicePixelRatio(1.0)
        return out
    return None



def screen_rects():
    """지금 화면들의 논리 영역 [(x, y, w, h)]."""
    return [s.geometry().getRect() for s in QApplication.screens()]



def open_overlay(kind):
    """캡처 화면을 설정(메뉴 → 설정 → 캡처 영역)대로 만든다. kind: 'doc'(공문) · 'memo' · 'shot'(업무 메모 스크린샷).
    캡처하면 그 영역을 기억해 두고, 다음번에 미리 띄운다 (지난 영역 미리 띄우기가 켜져 있을 때)."""
    import capture_area
    cfg = capture_area.load()
    preset = None
    if cfg['adjust'] and cfg['remember']:
        r = cfg['rects'].get(kind)
        if r and capture_area.fits_screens(r, screen_rects()):
            preset = QRect(*r)
    tip = '캡처할 곳을 드래그하세요 · 놓은 뒤 크기를 다듬을 수 있어요 · Esc 취소' if cfg['adjust'] else None
    ov = ScreenCaptureOverlay(grab_fullscreen(), adjust=cfg['adjust'], preset=preset, tip=tip)

    def _remember(_pm):
        if ov.chosen_rect is not None:
            try:
                capture_area.save_rect(kind, ov.chosen_rect)
            except Exception:
                pass
    ov.region_captured.connect(_remember)
    return ov
