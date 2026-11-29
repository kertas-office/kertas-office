"""Draws file-type icons in the style of build/filetypes/ (page, folded corner, coloured label):
python3 scripts/make-filetype-icons.py pptx ppt odp
Writes <type>.png (1024), .ico (16-256) and .icns next to the others."""
import os, sys
from PIL import Image, ImageDraw, ImageFilter, ImageFont

HERE = os.path.dirname(__file__)
OUT = os.path.join(HERE, '..', 'build', 'filetypes')
FONT = os.path.join(HERE, 'templates', 'fonts', 'Inter-Bold.ttf')
# type: (label colour from, to, light tint, glyph)
STYLES = {
    'pptx': ('#F97316', '#EA580C', '#FFEDD5', 'slide'),
    'ppt': ('#F97316', '#EA580C', '#FFEDD5', 'slide'),
    'odp': ('#F97316', '#EA580C', '#FFEDD5', 'slide'),
}
S = 4  # drawn at 4x, then reduced, for smooth edges


def hexrgb(h, a=255):
    h = h.lstrip('#')
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4)) + (a,)


def gradient(size, a, b, vertical=False):
    w, h = size
    g = Image.linear_gradient('L').resize((w, h)) if vertical else Image.linear_gradient('L').rotate(-90).resize((w, h)).transpose(Image.FLIP_LEFT_RIGHT)
    return Image.composite(Image.new('RGBA', size, hexrgb(b)), Image.new('RGBA', size, hexrgb(a)), g)


def icon(kind):
    c1, c2, tint, glyph = STYLES[kind]
    W = 1024 * S
    img = Image.new('RGBA', (W, W), (0, 0, 0, 0))
    p = lambda v: int(v * S)
    # soft shadow under the page
    sh = Image.new('RGBA', (W, W), (0, 0, 0, 0))
    ImageDraw.Draw(sh).rounded_rectangle([p(190), p(130), p(830), p(930)], p(50), fill=(30, 27, 75, 60))
    img.alpha_composite(sh.filter(ImageFilter.GaussianBlur(p(22))))
    # the page with its folded corner cut away
    page = gradient((W, W), '#FBFCFD', '#EEF2F7', vertical=True)
    mask = Image.new('L', (W, W), 0)
    md = ImageDraw.Draw(mask)
    md.rounded_rectangle([p(185), p(110), p(828), p(912)], p(50), fill=255)
    md.polygon([(p(632), p(100)), (p(840), p(100)), (p(840), p(308))], fill=0)
    img.paste(page, (0, 0), mask)
    d = ImageDraw.Draw(img)
    d.polygon([(p(632), p(110)), (p(632), p(258)), (p(828), p(308))], fill=hexrgb('#DCE3EC'))
    d.rounded_rectangle([p(632), p(110), p(828), p(308)], p(50), fill=hexrgb('#DCE3EC'))
    d.polygon([(p(632), p(110)), (p(828), p(110)), (p(828), p(308))], fill=(0, 0, 0, 0))
    # what is on the page: a slide with a little chart
    if glyph == 'slide':
        d.rounded_rectangle([p(300), p(300), p(720), p(560)], p(26), fill=hexrgb(tint), outline=hexrgb(c1), width=p(14))
        for i, hgt in enumerate((70, 120, 170)):
            x = p(380 + i * 95)
            d.rounded_rectangle([x, p(505 - hgt), x + p(60), p(505)], p(10), fill=hexrgb(c2))
    # the label
    lab = gradient((p(560), p(200)), c1, c2)
    lm = Image.new('L', lab.size, 0)
    ImageDraw.Draw(lm).rounded_rectangle([0, 0, lab.size[0] - 1, lab.size[1] - 1], p(50), fill=255)
    img.paste(lab, (p(140), p(640)), lm)
    font = ImageFont.truetype(FONT, p(150 if len(kind) > 3 else 160))
    text = kind.upper()
    box = d.textbbox((0, 0), text, font=font)
    tx = p(140) + (p(560) - (box[2] - box[0])) // 2 - box[0]
    ty = p(640) + (p(200) - (box[3] - box[1])) // 2 - box[1]
    d.text((tx, ty), text, font=font, fill=(255, 255, 255, 255))
    return img.resize((1024, 1024), Image.LANCZOS)


if __name__ == '__main__':
    for kind in sys.argv[1:] or list(STYLES):
        im = icon(kind)
        base = os.path.join(OUT, kind)
        im.save(base + '.png')
        im.save(base + '.ico', sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
        im.save(base + '.icns')
        print(kind, 'done')
