"""원본 유주에서 헬멧 없는 머리(유자 얼굴 · 꼭지 · 잎)만 오려 낸다 → out/yuju_head.png"""
import os
import numpy as np
from PIL import Image, ImageDraw, ImageFilter
H = os.path.dirname(os.path.abspath(__file__))
im = Image.open(H + '/../../../assets/yuju/hello.png').convert('RGBA')
a = np.asarray(im).astype(int)
rgb = a[..., :3]
mx, mn = rgb.max(-1), rgb.min(-1)
warm = (mx - mn > .38 * np.maximum(mx, 1)) & (mx > 90) & (rgb[..., 2] < rgb[..., 1]) & (a[..., 3] > 200)
yy, xx = np.mgrid[:im.height, :im.width]
warm &= (yy < 236) & (((yy < 225) | (np.abs(xx - 221) < 62)))
m = Image.fromarray((warm * 255).astype('uint8'))
sel = np.zeros(warm.shape, bool)
for seed in ((222, 110), (300, 90), (226, 35)):               # 얼굴 · 잎 · 꼭지
    f = m.copy()
    if f.getpixel(seed) == 255:
        ImageDraw.floodfill(f, seed, 128)
        sel |= np.asarray(f) == 128
f = Image.new('L', (im.width + 2, im.height + 2), 0)          # 눈 · 입 같은 구멍 메우기
f.paste(Image.fromarray((sel * 255).astype('uint8')), (1, 1))
ImageDraw.floodfill(f, (0, 0), 77)
sel = np.asarray(f)[1:-1, 1:-1] != 77
near = np.asarray(Image.fromarray((sel * 255).astype('uint8')).filter(ImageFilter.MaxFilter(11))) > 0
sel |= near & (rgb.sum(-1) < 330)                             # 둘레의 갈색 외곽선까지
al = np.asarray(Image.fromarray((sel * 255).astype('uint8')).filter(ImageFilter.GaussianBlur(.6)))
Image.fromarray(np.dstack([rgb, np.minimum(al, a[..., 3])]).astype('uint8'), 'RGBA').save(H + '/out/yuju_head.png')
