"""학교 공문 예시: 서식이 맞는지, AI 예시로 채우는지, [저장한 공문] 창의 「공문 예시」 칸."""
import doc_examples
import doc_format
import doc_style


def test_examples_pass_format_check():
    assert len(doc_examples.EXAMPLES) >= 10
    for e in doc_examples.EXAMPLES:
        assert set(e) == {'종류', '제목', '기관', '날짜', '본문', '출처'}
        assert e['종류'] in doc_examples.KINDS
        assert '고등학교' in e['기관'] and e['출처'].startswith('https://')
        assert doc_format.check(e['본문']) == [], e['제목']
        assert e['본문'].rstrip().endswith('  끝.')


def test_with_samples_fills_only_when_short():
    mine = [{'title': '내 공문 1', 'content': '1. 관련', 'doc_type': 'general'},
            {'title': '내 공문 2', 'content': '1. 관련', 'doc_type': 'general'}]
    assert doc_style.with_samples('진로체험 안내', mine, 'general') == mine          # 넉넉하면 그대로
    got = doc_style.with_samples('여름방학 진로체험 안내', mine[:1], 'general')
    assert len(got) == 2 and got[1].get('sample') and '진로체험' in got[1]['title']
    got = doc_style.with_samples('수능 성적 통지 안내', [], 'general')
    assert len(got) == 2 and all(d['sample'] for d in got)
    p = doc_style.examples_prompt(mine[:1] + got[:1])
    assert '작성자가 예전에 쓴 공문' in p and '다른 학교의 공문 예시' in p and '[다른 학교 예시 2]' in p

