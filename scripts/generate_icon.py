#!/usr/bin/env python3
"""ING Viewer 데스크톱 앱 아이콘 생성기
- build/icon.png (512x512)
- build/icon.ico (16, 32, 48, 64, 128, 256 멀티사이즈)
디자인: 아주 연한 스노우 화이트 둥근 사각 배경 + 중앙 상단 '잉!' 로고 + 아래 'viewer' 네이비 텍스트
"""
import os
from PIL import Image, ImageDraw, ImageFont, ImageFilter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LOGO = os.path.join(os.path.dirname(BASE), 'ing-viewer', 'ing-logo.png')
BUILD = os.path.join(BASE, 'build')

CANVAS = 512
SS = 4  # supersampling
W = CANVAS * SS

NAVY = (11, 53, 104)        # #0B3568
BG_TOP = (255, 255, 255)
BG_BOTTOM = (235, 241, 249)
BORDER = (207, 219, 234)

FONT_CANDIDATES = [
    '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf',
    '/usr/share/fonts/truetype/freefont/FreeSansBold.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
]


def pick_font():
    for p in FONT_CANDIDATES:
        if os.path.exists(p):
            return p
    raise SystemExit('사용 가능한 볼드 산세리프 폰트를 찾지 못했습니다.')


def rounded_mask(size, radius):
    m = Image.new('L', (size, size), 0)
    d = ImageDraw.Draw(m)
    d.rounded_rectangle((0, 0, size - 1, size - 1), radius=radius, fill=255)
    return m


def vertical_gradient(size, top, bottom):
    g = Image.new('RGB', (1, size))
    px = g.load()
    for y in range(size):
        t = y / max(1, size - 1)
        px[0, y] = tuple(int(round(top[i] + (bottom[i] - top[i]) * t)) for i in range(3))
    return g.resize((size, size))


def build_icon():
    # ---- 배경 (둥근 사각 + 은은한 세로 그라데이션 + 얇은 테두리) ----
    canvas = Image.new('RGBA', (W, W), (0, 0, 0, 0))
    margin = int(10 * SS)
    radius = int(112 * SS)
    box = (margin, margin, W - margin, W - margin)
    bw = box[2] - box[0]

    bg = vertical_gradient(bw, BG_TOP, BG_BOTTOM).convert('RGBA')
    mask = Image.new('L', (bw, bw), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, bw - 1, bw - 1), radius=radius, fill=255)
    canvas.paste(bg, (box[0], box[1]), mask)

    # 아주 옅은 안쪽 테두리 (흰 바탕 위에서도 아이콘 윤곽이 보이도록)
    d = ImageDraw.Draw(canvas)
    d.rounded_rectangle(box, radius=radius, outline=BORDER, width=int(2.5 * SS))

    # ---- 로고 (투명 여백 잘라내고 상단 중앙 배치) ----
    logo = Image.open(LOGO).convert('RGBA')
    alpha = logo.split()[3]
    bbox = alpha.point(lambda v: 255 if v > 10 else 0).getbbox()
    logo = logo.crop(bbox)

    logo_w = int(332 * SS)
    logo_h = int(round(logo_w * logo.height / logo.width))
    logo_r = logo.resize((logo_w, logo_h), Image.LANCZOS)
    logo_x = (W - logo_w) // 2
    logo_y = int(34 * SS)
    canvas.alpha_composite(logo_r, (logo_x, logo_y))

    # ---- 'viewer' 텍스트 ----
    font_path = pick_font()
    text = 'viewer'
    font_size = int(116 * SS)
    font = ImageFont.truetype(font_path, font_size)
    td = ImageDraw.Draw(canvas)
    tb = td.textbbox((0, 0), text, font=font)
    tw = tb[2] - tb[0]
    th = tb[3] - tb[1]
    target_w = int(320 * SS)
    # 글자 폭이 목표 폭을 넘지 않게 미세 조정
    while tw > target_w and font_size > 10:
        font_size -= int(1 * SS)
        font = ImageFont.truetype(font_path, font_size)
        tb = td.textbbox((0, 0), text, font=font)
        tw = tb[2] - tb[0]
        th = tb[3] - tb[1]

    area_top = logo_y + logo_h + int(6 * SS)
    area_bottom = W - margin - int(20 * SS)
    ty = area_top + ((area_bottom - area_top) - th) // 2 - tb[1]
    tx = (W - tw) // 2 - tb[0]
    td.text((tx, ty), text, font=font, fill=NAVY + (255,))

    # ---- 512 다운스케일 ----
    out = canvas.resize((CANVAS, CANVAS), Image.LANCZOS)
    return out


def main():
    os.makedirs(BUILD, exist_ok=True)
    icon = build_icon()
    png_path = os.path.join(BUILD, 'icon.png')
    icon.save(png_path, 'PNG')

    # ICO: 16, 32, 48, 64, 128, 256
    sizes = [16, 32, 48, 64, 128, 256]
    icon.save(os.path.join(BUILD, 'icon.ico'), format='ICO', sizes=[(s, s) for s in sizes])
    print('saved', png_path, os.path.getsize(png_path))

    # 미리보기 시트 (검증용)
    prev = Image.new('RGB', (780, 560), (243, 246, 250))
    prev.paste(icon.resize((256, 256), Image.LANCZOS), (20, 20), icon.resize((256, 256), Image.LANCZOS))
    prev.paste(icon.resize((128, 128), Image.LANCZOS), (300, 20), icon.resize((128, 128), Image.LANCZOS))
    prev.paste(icon.resize((64, 64), Image.LANCZOS), (450, 20), icon.resize((64, 64), Image.LANCZOS))
    prev.paste(icon.resize((48, 48), Image.LANCZOS), (530, 20), icon.resize((48, 48), Image.LANCZOS))
    prev.paste(icon.resize((32, 32), Image.LANCZOS), (590, 20), icon.resize((32, 32), Image.LANCZOS))
    prev.paste(icon.resize((16, 16), Image.LANCZOS), (640, 20), icon.resize((16, 16), Image.LANCZOS))
    # 실제 크기 그대로 크게 확대해서 확인 (32 -> 4x, 48 -> 3x)
    for i, (s, z, y) in enumerate([(32, 6, 300), (48, 4, 300), (64, 3, 300)]):
        im = icon.resize((s, s), Image.LANCZOS).resize((s * z, s * z), Image.NEAREST)
        prev.paste(im, (20 + i * 250 if i == 0 else (20 + 250 if i == 1 else 20 + 250 + 200), y), im)
    prev.save(os.path.join(BASE, 'scripts', 'icon-preview.png'))
    print('saved preview')


if __name__ == '__main__':
    main()
