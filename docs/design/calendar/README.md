# 달력 수채화 디자인 시안 (2026-12-27)

앱의 달력에 들어간 디자인의 원본이다 (`ui/calendar_themes.py` · `assets/calendar`).

| 파일 | 이름 | 색감 |
|---|---|---|
| 1_moon_mountain.jpg | 달빛 산수 | 연보라 · 남색 · 옅은 분홍, 보름달과 토끼 |
| 2_petal_pond.jpg | 꽃비 연못 | 벚꽃 분홍 · 옥색, 연꽃과 잉어 |
| 3_cloud_island.jpg | 구름 섬 | 하늘 · 연보라 · 살구, 떠 있는 섬과 고래 |

- `paint.js`: 수채화 붓(번짐 · 물감 얼룩 · 산 · 구름 · 별 · 토끼)
- `gen.js`: 시안마다 색표와 그림. Playwright가 있는 곳에서 `node gen.js` 를 실행하면 `out/` 에 HTML과 PNG(2배)가 생긴다.

## 12달 배정 (all_months.jpg)

1 눈 마을 · 2 매화와 동박새 · 3 새싹 언덕 · 4 꽃비 연못 · 5 초록 들판 · 6 수국과 개구리 ·
7 바닷속 · 8 구름 섬 · 9 달빛 산수 · 10 단풍 숲 · 11 유자밭과 유주 · 12 오로라와 북극곰

- `months.js`: 새로 그린 9달의 그림. `gen12.js`: 색표와 화면 틀. `node gen12.js 11` 처럼 달을 골라 만들 수 있다.
- 유주는 `assets/yuju/hello.png` 를 그대로 쓴다.
- 앱 그림 다시 뽑기: `node export_app.js && python3 export_app.py` → `assets/calendar/NN_main.jpg` · `NN_side.jpg`
- 수채화풍 유주 시안 (`yuju.js` · `yuju_wash.py`): `YV=1|2|3 node gen12.js 11` (1번은 먼저 `mkdir -p out && python3 yuju_wash.py`). 고른 뒤 앱 그림을 다시 뽑는다.
