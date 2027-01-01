"""업무 줄의 메모 아이콘 · 붙임 개수 동그라미: 줄 높이에 맞추고 줄은 높아지지 않는다."""
import pytest

pytest.importorskip('PyQt5')
from PyQt5.QtWidgets import QApplication

from ui.task_row import _AttachButton, _NoteButton

_APP = QApplication.instance() or QApplication([])


@pytest.mark.parametrize('line_h', [28, 33, 42])
def test_sizes_follow_line_height(line_h):
    note, att = _NoteButton(line_h), _AttachButton(line_h)
    att.set_count(1)
    assert note._icon_px == round(line_h * 0.84)
    assert note.height() == att.height() == line_h              # 줄이 높아지지 않음
    one = att._pill()
    assert one.width() == one.height() and att.width() == line_h     # 한 자리는 동그라미
    att.set_count(12)
    assert att._pill().width() > one.width() and att.width() > line_h   # 두 자리는 옆으로 길게
    assert att.rect().contains(att._pill().toAlignedRect())
    assert att.toolTip().startswith('붙임파일 12개')
    for b in (note, att):
        b.set_note_color(True, False)
        img = b.grab().toImage()
        assert len({img.pixel(x, y) for x in range(img.width()) for y in range(img.height())}) > 3   # 그려짐
