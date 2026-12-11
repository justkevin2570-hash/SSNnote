"""캡처 글자 인식 개선: 화면 배율과 관계없이 실제 픽셀로 자르기 · 여러 판을 읽고 가장 그럴듯한 결과 고르기."""
import pytest

pytest.importorskip('PyQt5')
_APP = None


@pytest.fixture
def app():
    global _APP
    from PyQt5.QtWidgets import QApplication
    _APP = QApplication.instance() or QApplication([])
    return _APP


def test_best_text_prefers_doc_number():
    from capture import best_ocr_text
    texts = ['교무기획부 -1Z34 (2O26 . 3 , 4.)', '교무기획부-1234(2026. 3. 4.)', '']
    assert best_ocr_text(texts) == '교무기획부-1234(2026. 3. 4.)'
    assert best_ocr_text(['가나다', '가나다라마']) == '가나다라마'      # 한글을 더 많이 읽은 쪽
    assert best_ocr_text(['가나 다', '가나@#$ 다']) == '가나 다'          # 이상한 기호가 많으면 깎음
    assert best_ocr_text([]) == ''


def test_variants(app):
    from PyQt5.QtGui import QPixmap
    from capture import ocr_variants
    v = ocr_variants(QPixmap(200, 40))
    assert len(v) == 4 and all(isinstance(b, bytes) and b[:4] == b'\x89PNG' for b in v)
    assert len(ocr_variants(QPixmap(2400, 300))) == 1                 # 큰 캡처는 한 판만


def test_worker_picks_best(app, monkeypatch):
    import capture
    outs = iter(['교무기획부 -1Z34', '교무기획부-1234(2026. 3. 4.)', '', '흐림'])
    monkeypatch.setattr(capture, '_winrt_ocr', lambda png: next(outs))
    got = []
    w = capture.OcrWorker([b'a', b'b', b'c', b'd'])
    w.result.connect(lambda t, e: got.append((t, e)))
    w.run()
    assert got == [('교무기획부-1234(2026. 3. 4.)', '')]


def test_worker_error_when_nothing(app, monkeypatch):
    import capture

    def boom(png):
        raise RuntimeError('언어팩 없음')
    monkeypatch.setattr(capture, '_winrt_ocr', boom)
    got = []
    w = capture.OcrWorker(b'a')
    w.result.connect(lambda t, e: got.append((t, e)))
    w.run()
    assert got[0][0] == '' and '언어팩 없음' in got[0][1]


def test_overlay_crops_exactly_what_was_drawn(app):
    from PyQt5.QtCore import QPoint, Qt, QEvent
    from PyQt5.QtGui import QPixmap, QMouseEvent
    from capture import ScreenCaptureOverlay
    ov = ScreenCaptureOverlay(QPixmap(800, 600))
    got = []
    ov.region_captured.connect(got.append)
    ov.mousePressEvent(QMouseEvent(QEvent.MouseButtonPress, QPoint(100, 100), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
    ov.mouseReleaseEvent(QMouseEvent(QEvent.MouseButtonRelease, QPoint(160, 130), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
    assert (got[0].width(), got[0].height()) == (61, 31)               # 그린 네모 그대로 (여백 없음)


def _raw_shot(app, ratio=2):
    """논리 800x600 화면, 원래 해상도는 ratio배. 원래 그림의 논리 (100,100)~(160,130) 자리에 빨간 네모."""
    from PyQt5.QtCore import QRect
    from PyQt5.QtGui import QPixmap, QColor, QPainter
    shot = QPixmap(800, 600)
    shot.fill(QColor('white'))
    raw = QPixmap(800 * ratio, 600 * ratio)
    raw.fill(QColor('white'))
    p = QPainter(raw)
    p.fillRect(100 * ratio, 100 * ratio, 60 * ratio, 30 * ratio, QColor('red'))
    p.end()
    shot.screens_raw = [(QRect(0, 0, 800, 600), raw)]
    return shot


def test_overlay_crops_at_native_resolution(app):
    from PyQt5.QtCore import QPoint, Qt, QEvent
    from PyQt5.QtGui import QMouseEvent, QColor
    from capture import ScreenCaptureOverlay
    ov = ScreenCaptureOverlay(_raw_shot(app))
    got = []
    ov.region_captured.connect(got.append)
    ov.mousePressEvent(QMouseEvent(QEvent.MouseButtonPress, QPoint(100, 100), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
    ov.mouseReleaseEvent(QMouseEvent(QEvent.MouseButtonRelease, QPoint(160, 130), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
    pm = got[0]
    assert (pm.width(), pm.height()) == (2 * 61, 2 * 31)              # 두 배 해상도 그대로 (여백 없음)
    img = pm.toImage()
    assert img.pixelColor(0, 0) == QColor('red')                      # 네모가 딱 같은 자리에서 시작
    assert img.pixelColor(119, 59) == QColor('red')                   # 같은 자리에서 끝
    assert img.pixelColor(120, 60) == QColor('white')
    assert pm.devicePixelRatio() == 1.0


def test_hires_crop_falls_back(app):
    from PyQt5.QtCore import QRect
    from PyQt5.QtGui import QPixmap
    from capture import hires_crop
    assert hires_crop(_raw_shot(app, ratio=1), QRect(10, 10, 50, 50)) is None     # 1배 화면
    assert hires_crop(QPixmap(800, 600), QRect(10, 10, 50, 50)) is None           # 원래 그림 없음
    shot = _raw_shot(app)
    from PyQt5.QtGui import QPixmap as P
    shot.screens_raw.append((QRect(800, 0, 800, 600), P(1600, 1200)))
    assert hires_crop(shot, QRect(700, 10, 200, 50)) is None                      # 두 화면에 걸침
    assert hires_crop(shot, QRect(900, 10, 50, 50)).width() == 100                # 둘째 화면


def test_grab_fullscreen_keeps_raw(app):
    from capture import grab_fullscreen
    shot = grab_fullscreen()
    assert shot.screens_raw and all(g.width() > 0 for g, _ in shot.screens_raw)


def test_overlay_releases_immediately_with_size_label(app):
    from PyQt5.QtCore import QPoint, Qt, QEvent
    from PyQt5.QtGui import QMouseEvent
    from capture import ScreenCaptureOverlay, open_overlay
    ov = ScreenCaptureOverlay(_raw_shot(app))
    got = []
    ov.region_captured.connect(got.append)
    ov.mousePressEvent(QMouseEvent(QEvent.MouseButtonPress, QPoint(100, 100), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
    ov.mouseMoveEvent(QMouseEvent(QEvent.MouseMove, QPoint(200, 150), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
    ov.grab()                                                          # 크기 글자 그리기
    ov.mouseReleaseEvent(QMouseEvent(QEvent.MouseButtonRelease, QPoint(200, 150), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
    assert len(got) == 1 and (got[0].width(), got[0].height()) == (202, 102)   # 놓자마자 · 두 배 해상도
    o2 = open_overlay('doc')
    assert isinstance(o2, ScreenCaptureOverlay)
    o2.close()
