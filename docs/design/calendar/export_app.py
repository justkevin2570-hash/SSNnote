"""out/ 의 배경을 앱 그림(assets/calendar/NN_main.jpg · NN_side.jpg)으로 자른다."""
import os
from PIL import Image
here = os.path.dirname(os.path.abspath(__file__))
dst = os.path.join(here, '..', '..', '..', 'assets', 'calendar')
os.makedirs(dst, exist_ok=True)
for m in range(1, 13):
    im = Image.open(os.path.join(here, 'out', f'bg_{m:02d}.png')).convert('RGB')
    im.crop((0, 0, 1668, 1520)).save(os.path.join(dst, f'{m:02d}_main.jpg'), quality=86, optimize=True)      # 패널 그림이 넘어온 끝자락은 뺀다
    im.crop((1738, 0, 2360, 1520)).save(os.path.join(dst, f'{m:02d}_side.jpg'), quality=88, optimize=True)
