"""작년 이맘때 공문 (doc_recall)."""
import datetime

import doc_recall as r

TODAY = datetime.date(2026, 12, 11)


def doc(title, created, i=0):
    return {'id': i, 'title': title, 'created_at': created + ' 10:00:00', 'content': '', 'doc_number': ''}


def test_picks_last_year_window_and_dedups():
    docs = [doc('2025학년도 겨울방학 방과후학교 운영 계획', '2025-12-05', 1),
            doc('2025학년도 겨울방학 방과후학교 운영 계획', '2025-12-08', 2),     # 같은 제목
            doc('졸업식 운영 계획', '2026-01-05', 3),                            # +25일
            doc('수학여행 계획', '2025-10-01', 4),                               # 너무 이름
            doc('신입생 배정', '2026-01-20', 5),                                 # 너무 늦음
            doc('2024학년도 겨울방학 계획', '2024-12-10', 6)]                     # 재작년
    got = [d['id'] for d in r.last_year_docs(docs, TODAY)]
    assert got == [1, 3]


def test_skips_titles_already_written_this_year():
    docs = [doc('2025학년도 겨울방학 방과후학교 운영 계획', '2025-12-05', 1),
            doc('2026학년도 겨울방학 방과후학교 운영 계획', '2026-12-01', 2)]
    assert r.last_year_docs(docs, TODAY) == []


def test_limit_and_empty():
    docs = [doc(f'공문 {k}', '2025-12-%02d' % (k + 1), k) for k in range(6)]
    assert len(r.last_year_docs(docs, TODAY)) == r.LIMIT
    assert r.last_year_docs([], TODAY) == []


def test_to_this_year_dates_and_weekdays():
    t = ('2025학년도 겨울방학 운영 계획\n'
         '  가. 기간: 2025. 12. 22.(월) ~ 2026. 1. 9.(금)\n'
         '  나. 2025년 예산, 교무부-2025호 그대로, 학생 2025명')
    got = r.to_this_year(t, 2025, 2026)
    assert got == ('2026학년도 겨울방학 운영 계획\n'
                   '  가. 기간: 2026. 12. 22.(화) ~ 2027. 1. 9.(토)\n'
                   '  나. 2026년 예산, 교무부-2025호 그대로, 학생 2025명')


def test_to_this_year_same_year_is_noop():
    assert r.to_this_year('2026. 1. 2.', 2026, 2026) == '2026. 1. 2.'
