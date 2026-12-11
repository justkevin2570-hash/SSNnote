"""항목 기호 자동 입력 (doc_items) — Enter · Tab · Shift+Tab · 뒤 번호 다시 매기기."""
import doc_items as d


def at_end(text, line_no):
    lines = text.split('\n')
    return sum(len(x) + 1 for x in lines[:line_no]) + len(lines[line_no])


def test_enter_adds_next_marker():
    t = '2. 운영합니다.\n  가. 일시: 12. 10.'
    new, pos = d.enter(t, len(t))
    assert new == t + '\n  나. '
    assert pos == len(new)


def test_enter_inserts_and_renumbers_following():
    t = '  가. 하나\n  나. 둘\n  다. 셋'
    new, pos = d.enter(t, at_end(t, 0))
    assert new == '  가. 하나\n  나. \n  다. 둘\n  라. 셋'
    assert new[:pos].endswith('  나. ')


def test_enter_splits_line_mid_text():
    t = '  가. 일시 장소'
    new, pos = d.enter(t, t.index(' 장소'))
    assert new == '  가. 일시\n  나. 장소'
    assert new[pos:] == '장소'


def test_enter_on_empty_item_ends_list():
    t = '  가. 하나\n  나. '
    new, pos = d.enter(t, len(t))
    assert new == '  가. 하나\n'
    assert pos == len(new)


def test_enter_outside_items_or_before_marker_is_normal():
    assert d.enter('그냥 문장', 3) is None
    assert d.enter('  가. 하나', 1) is None
    t = '1. 가\n붙임  1. 계획서 1부.'
    assert d.enter(t, len(t)) is None


def test_tab_goes_down_and_renumbers():
    t = '  가. 하나\n  나. 둘\n  다. 셋'
    new, pos = d.shift_level(t, at_end(t, 1), +1)
    assert new == '  가. 하나\n    1) 둘\n  나. 셋'
    assert new[:pos].endswith('1) 둘')


def test_tab_on_empty_new_item():
    t = '  가. 하나\n  나. '
    new, pos = d.shift_level(t, len(t), +1)
    assert new == '  가. 하나\n    1) '
    assert pos == len(new)


def test_shift_tab_goes_up():
    t = '  가. 하나\n    1) 일\n    2) 이\n    3) 삼\n  나. 둘'
    new, pos = d.shift_level(t, at_end(t, 2), -1)
    assert new == '  가. 하나\n    1) 일\n  나. 이\n    1) 삼\n  다. 둘'
    assert new[:pos].endswith('나. 이')


def test_level_limits_keep_text():
    t = '1. 하나'
    assert d.shift_level(t, len(t), -1) == (t, len(t))
    assert d.shift_level('문장', 1, +1) is None


def test_renumber_after_delete():
    t = '  가. 하나\n  다. 셋\n  라. 넷'
    new, pos = d.renumber_around(t, 3)
    assert new == '  가. 하나\n  나. 셋\n  다. 넷'
    assert d.renumber_around(new, 3) is None
