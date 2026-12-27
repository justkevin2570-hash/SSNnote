"""1번: 원본 유주의 진한 외곽선을 옅게 하고 물감 농도 얼룩을 입힌다 → out/yuju_wash.png"""
import os
import sys
import numpy as np
from PIL import Image, ImageFilter
H = os.path.dirname(os.path.abspath(__file__))
PICK = 'pick' in sys.argv                                         # 유자 따는 유주 (yuju_pick.js 다음에)
SIT = 'sit' in sys.argv                                           # 앉은 유주 (yuju_sit.js 다음에)
im = Image.open(H + ('/out/yuju_pick.png' if PICK else '/out/yuju_sit.png' if SIT else '/../../../assets/yuju/hello.png')).convert('RGBA')
al = np.asarray(im.split()[3]).astype(float) / 255
bg = Image.new('RGBA', im.size, '#E9DCC4'); bg.alpha_composite(im); rgb = bg.convert('RGB')
soft = np.asarray(rgb.filter(ImageFilter.MaxFilter(3)).filter(ImageFilter.MedianFilter(3 if PICK or SIT else 5)).filter(ImageFilter.GaussianBlur(.6))).astype(float)
a = np.asarray(rgb).astype(float)
lum = a @ [.3, .59, .11]
line = np.clip((125 - lum) / 70, 0, 1)
yy, xx = np.mgrid[:im.height, :im.width]
xx = xx - (100 if SIT else 0)
face = (((xx - 222) / 62) ** 2 + ((yy - 152) / 40) ** 2 < 1) | ((yy > 262) & (yy < 325) & (xx > 172) & (xx < 285))   # 눈 · 입 · 배지는 또렷하게
if PICK:
    face |= (xx < 136) & (yy > 353) & (yy < 396)                   # 바구니 결
line = np.asarray(Image.fromarray((line * 255).astype('uint8')).filter(ImageFilter.GaussianBlur(.7))).astype(float) / 255
out = soft + (255 - soft) * (.13 if PICK or SIT else .20)                                   # 물 탄 색
g = out @ [.3, .59, .11]; out = g[..., None] + (out - g[..., None]) * .92
tint = np.array([188, 132, 84.])                                  # 외곽선 → 옅은 갈색 물감
k = (line * .62)[..., None]
out = out * (1 - k) + tint * k
f = np.asarray(Image.fromarray((face * 255).astype('uint8')).filter(ImageFilter.GaussianBlur(5))).astype(float)[..., None] / 255
out = out * (1 - f) + (a * .88 + 255 * .12) * f
rng = np.random.default_rng(3)
n = sum(np.asarray(Image.fromarray((rng.random((max(2, im.height // s), max(2, im.width // s))) * 255).astype('uint8')).resize(im.size, 3)).astype(float) / 255 * w
        for s, w in ((70, .55), (26, .3), (3, .15)))
out = 255 - (255 - out) * (.70 + .66 * n)[..., None]
# 안쪽 가장자리로 물감이 모이는 느낌
ed = al - np.asarray(im.split()[3].filter(ImageFilter.GaussianBlur(9))).astype(float) / 255
out *= (1 - np.clip(ed, 0, 1)[..., None] * np.array([.10, .16, .22]))
Image.fromarray(np.dstack([np.clip(out, 0, 255), al * 246]).astype('uint8'), 'RGBA').save(H + ('/out/yuju_pick_wash.png' if PICK else '/out/yuju_sit_wash.png' if SIT else '/out/yuju_wash.png'))
