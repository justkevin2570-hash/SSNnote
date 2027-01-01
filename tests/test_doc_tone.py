"""공문 말투 — '~하고자 합니다' 대신 '~합니다'."""
import pytest

pytest.importorskip('PyQt5')
import ai_client
import document_editor as E
import intake_items


@pytest.mark.parametrize('before, after', [
    ('박람회를 다음과 같이 운영하고자 합니다.', '박람회를 다음과 같이 운영합니다.'),
    ('결과를 붙임과 같이 제출하고자합니다.', '결과를 붙임과 같이 제출합니다.'),
    ('교무회의를 개최하고자 함', '교무회의를 개최함'),
    ('현황을 파악하고자 하오니 회신하여 주시기 바랍니다.', '현황을 파악하고자 하오니 회신하여 주시기 바랍니다.'),
    ('운영하고자 함께 모여', '운영하고자 함께 모여'),
    ('의견을 수렴하고자 설문조사를 실시합니다.', '의견을 수렴하고자 설문조사를 실시합니다.'),
])
def test_plain_ending(before, after):
    assert E.plain_ending(before) == after


def test_ai_answer_is_corrected():
    assert '다음과 같이 운영합니다.' in E._correct_document_format('1. 관련: 학교교육계획\n2. 캠프를 다음과 같이 운영하고자 합니다.\n\n붙임  계획 1부.  끝.')


def test_templates_and_examples_use_plain_ending():
    for name in dir(ai_client):
        if name.startswith('FEWSHOT'):
            assert '고자 합니다.' not in getattr(ai_client, name), name
    src = open(E.__file__, encoding='utf-8').read()
    assert '같이 운영합니다.' in src and '고자 합니다.\\n"' not in src
    for name in ('동아리 운영 결과 보고', '정보공시 자료 제출', '지원 신청'):
        assert '고자' not in intake_items.make_draft(name, '교육과-1')['body']
