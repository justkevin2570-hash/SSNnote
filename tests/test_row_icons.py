"""업무 줄의 메모·붙임 버튼: 같은 크기, 줄 높이는 그대로."""
import pytest

pytest.importorskip('PyQt5')
from PyQt5.QtWidgets import QApplication

from ui.common import pr_font
from ui.task_row import _AttachButton, _NoteButton

_APP = QApplication.instance() or QApplication([])


@pytest.mark.parametrize('line_h', [28, 33, 42])
def test_same_icon_size_and_line_height(line_h):
    note, clip = _NoteButton(line_h), _AttachButton(line_h, pr_font(11))
    clip.set_count(1)
    assert note._icon_px == clip._icon_px == round(line_h * 0.84)
    assert note.height() == clip.height() == line_h             # 줄이 높아지지 않음
    one = clip.width()
    clip.set_count(12)
    assert clip.width() > one                                   # 개수가 들어갈 자리
    for b in (note, clip):
        b.set_note_color(True, False)
        img = b.grab().toImage()
        assert len({img.pixel(x, y) for x in range(img.width()) for y in range(img.height())}) > 3   # 아이콘이 그려짐
