"""화면에 안 나온 날짜와 읽지 못한 붙임을 「직접 볼 것」에서 알린다."""
from datetime import date

import pytest

import attach_read as A
import date_check as D
import doc_intake as I
import intake_items as M

S = '△△고등학교-77'


def run(body, att=None, title='체험 주간 계획 제출 안내'):
    doc = I.Official(title, '1. 관련: 가람과-900(2026. 12. 1.)\n' + body, '가람과-1234(2026. 12. 28.)', '○○교육청', date(2026, 12, 28))
    r = I.analyze(doc, list(att or {}), S)
    p = M.build(doc, r, '', att or {})
    return D.missed(r, doc, p, att or {}), p


DUE = '2. 계획을 제출하여 주시기 바랍니다.\n  가. 제출기한: 2027. 1. 15.(금)까지\n'


def test_note_in_brackets_is_told():
    got, _ = run(DUE + '[※ 변동사항은 1. 22.(금) 오전까지 담당자(061-123-4567)에게 연락 바람]\n끝.')
    (x,) = got
    assert x.head.startswith('1. 22.(금)') and x.when.startswith('2027-01-22') and '123-4567' not in x.text + str(x.ev)
    assert x.name == '체험 주간 계획 제출 (1월 22일 연락)'


@pytest.mark.parametrize('line', ['2026. 12. 31. 기준으로 작성', '2027. 3. 1.자 발령 교사', '운영 기간: 2027. 3. 2. ~ 2027. 12. 30.', '(예시) 2027. 2. 3.까지 제출', '나래과-31(2026. 12. 30.) 참고',
                                  '시설과는 2027. 1. 20.(수)까지 재무과로 통보하여 주시기 바랍니다.', '2026. 11. 3.에 안내한 내용'])
def test_dates_with_a_reason_are_quiet(line):
    assert run(DUE + '  나. ' + line + '\n끝.')[0] == []


@pytest.mark.parametrize('line, head', [('3. 명단은 다음 주 금요일까지 제출하여 주시기 바랍니다.', '다음 주 금요일'), ('3. 시행일로부터 7일 이내 회신하여 주시기 바랍니다.', '시행일로부터 7일 이내')])
def test_deadline_in_words(line, head):
    (x,), _ = run(DUE + line + '\n끝.')
    assert x.head == head and x.when == ''


def test_attachment_dates():
    f = '/x/붙임1. 계획.hwpx'
    assert [x.when for x in run(DUE + '끝.', {f: ['학교에서는 2027. 2. 3.(수)까지 결과를 입력', '위원회 심사 2027. 2. 9.(화)', '교육지원청은 2027. 2. 10.(수)까지 도교육청에 제출']})[0]] == ['2027-02-03']
    body = '2. 제출하여 주시기 바랍니다.\n  가. 학교 → 교육지원청: 2027. 1. 15.(금)까지\n  나. 교육지원청 → 도교육청: 2027. 1. 20.(수)까지\n끝.'
    assert run(body, {f: ['제출기한: 2027. 1. 20.(수)까지']})[0] == []               # 본문에서 다른 기관의 것으로 뺀 날짜


def test_hidden_deadline_is_always_told():
    """앱이 기한을 놓쳤다고 쳐도 그 날짜를 알린다."""
    for s in ('제출기한: 2027. 1. 15.(금)', '일시: 2027. 1. 15.(금) 14:00 ~', '설문 기간: 2027. 1. 11.(월) ~ 1. 15.(금)', '2027. 1. 15.(금)까지 등록하여 주시기 바랍니다.'):
        doc = I.Official('안내', f'2. 안내합니다.\n  가. {s}\n끝.', '가람과-1(2026. 12. 28.)', '○○교육청', date(2026, 12, 28))
        r = I.analyze(doc, [], S)
        p = M.build(doc, r, '', {})
        p.items, r.options = [], []
        assert [x.when[:10] for x in D.missed(r, doc, p, {})] == ['2027-01-15'], s


def test_partly_read_file(tmp_path):
    got = A.Lines(['가'])
    got.note = '3쪽은 그림이라 읽지 못했어요'
    assert run(DUE + '끝.', {'/x/붙임1. 일정.pdf': got})[1].unread == [('붙임1. 일정.pdf', '3쪽은 그림이라 읽지 못했어요')]
    (tmp_path / 'a.png').write_bytes(b'x')
    with pytest.raises(A.CantRead, match='그림 파일'):
        A.read(str(tmp_path / 'a.png'))


def test_scanned_pages_are_named(tmp_path):
    from io import BytesIO

    from PIL import Image
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject
    b = BytesIO()
    Image.new('RGB', (40, 40), 'red').save(b, 'PDF')
    b.seek(0)
    w = PdfWriter()
    text = w.add_blank_page(300, 300)
    s = DecodedStreamObject()
    s.set_data(b'BT /F1 12 Tf 20 200 Td (Plan for the spring term 2027 in text) Tj ET')
    text[NameObject('/Contents')] = w._add_object(s)
    text[NameObject('/Resources')] = DictionaryObject({NameObject('/Font'): DictionaryObject({NameObject('/F1'): DictionaryObject(
        {NameObject('/Type'): NameObject('/Font'), NameObject('/Subtype'): NameObject('/Type1'), NameObject('/BaseFont'): NameObject('/Helvetica')})})})
    w.add_page(PdfReader(b).pages[0])
    w.write(str(tmp_path / 'a.pdf'))
    assert A.read(str(tmp_path / 'a.pdf')).note == '2쪽은 그림이라 읽지 못했어요'


@pytest.mark.parametrize('name, out', [('○○고등학교-7_첨부_○○교육청_가람과_붙임2. 세부 일정.pdf', '붙임2. 세부 일정.pdf'), ('붙임1_안내문.zip', '붙임1. 안내문.zip')])
def test_file_label(name, out):
    assert M.file_label(name) == out
