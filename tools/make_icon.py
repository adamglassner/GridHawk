"""Generates the GridHawk icon: src/GridHawk.Desktop/Assets/gridhawk.ico + .png and assets/gridhawk-256.png.
Run: python tools/make_icon.py   (needs Pillow)

A green tile holding a white spreadsheet (green header row and row-number column, grid lines, a selected cell), with a
small chart card (amber and green columns) tucked in front of its lower right corner.
"""
from PIL import Image, ImageDraw, ImageFilter
import os

S = 1024
here = os.path.dirname(os.path.abspath(__file__))
root = os.path.dirname(here)


def lerp(a, b, t):
    t = max(0.0, min(1.0, t))
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(len(a)))


def grad(box, c0, c1, vertical=0.65):
    x0, y0, x1, y1 = box
    g = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    px = g.load()
    for y in range(max(0, int(y0)), min(S, int(y1))):
        for x in range(max(0, int(x0)), min(S, int(x1))):
            t = (x - x0) / (x1 - x0) * (1 - vertical) + (y - y0) / (y1 - y0) * vertical
            px[x, y] = lerp(c0, c1, t)
    return g


def mask_of(draw_fn):
    m = Image.new("L", (S, S), 0)
    draw_fn(ImageDraw.Draw(m))
    return m


def shadow(m, color, blur, offset):
    sh = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    sh.paste(color, (0, 0), m)
    img.alpha_composite(sh.filter(ImageFilter.GaussianBlur(blur)), offset)


img = Image.new("RGBA", (S, S), (0, 0, 0, 0))

# Tile
tile = [96, 96, 928, 928]
tile_mask = mask_of(lambda d: d.rounded_rectangle(tile, radius=196, fill=255))
shadow(mask_of(lambda d: d.rounded_rectangle([110, 130, 914, 934], radius=190, fill=255)), (0, 44, 20, 130), 34, (0, 0))
img.paste(grad(tile, (52, 196, 112, 255), (10, 92, 52, 255)), (0, 0), tile_mask)

hl = Image.new("RGBA", (S, S), (0, 0, 0, 0))
ImageDraw.Draw(hl).ellipse([60, -260, 964, 360], fill=(255, 255, 255, 40))
hl = hl.filter(ImageFilter.GaussianBlur(40))
img.paste(hl, (0, 0), Image.composite(hl.split()[3], Image.new("L", (S, S), 0), tile_mask))

# Spreadsheet sheet
sx0, sy0, sx1, sy1 = 196, 214, 720, 756
sheet = mask_of(lambda d: d.rounded_rectangle([sx0, sy0, sx1, sy1], radius=44, fill=255))
shadow(sheet, (0, 44, 20, 150), 24, (0, 18))
img.paste(grad([sx0, sy0, sx1, sy1], (255, 255, 255, 255), (226, 242, 232, 255), vertical=0.3), (0, 0), sheet)
d = ImageDraw.Draw(img)
hh, cw = 82, 92            # header row height, row-number column width
head = Image.composite(mask_of(lambda m: m.rectangle([sx0, sy0, sx1, sy0 + hh], fill=255)), Image.new("L", (S, S), 0), sheet)
img.paste(grad([sx0, sy0, sx1, sy0 + hh], (40, 170, 96, 255), (16, 120, 64, 255)), (0, 0), head)
side = Image.composite(mask_of(lambda m: m.rectangle([sx0, sy0 + hh, sx0 + cw, sy1], fill=255)), Image.new("L", (S, S), 0), sheet)
img.paste(Image.new("RGBA", (S, S), (204, 232, 214, 255)), (0, 0), side)
d = ImageDraw.Draw(img)
line = (170, 208, 184, 255)
cols = [sx0 + cw, sx0 + cw + 144, sx0 + cw + 288]
for x in cols:
    d.line([(x, sy0 + hh), (x, sy1 - 10)], fill=line, width=8)
rows = [sy0 + hh + 86 * i for i in range(1, 6)]
for y in rows:
    d.line([(sx0 + 8, y), (sx1 - 8, y)], fill=line, width=8)
# header labels as little bars
for x in cols:
    d.rounded_rectangle([x + 46, sy0 + 32, x + 98, sy0 + 50], radius=9, fill=(255, 255, 255, 210))
# selected cell
cx0, cy0 = cols[0], rows[0]
d.rectangle([cx0 - 2, cy0 - 2, cx0 + 146, cy0 + 88], outline=(16, 124, 66, 255), width=12)
d.rectangle([cx0 + 132, cy0 + 74, cx0 + 156, cy0 + 98], fill=(16, 124, 66, 255))
# values
for i, y in enumerate(rows[:-1]):
    for j, x in enumerate(cols):
        if i == 0 and j == 0:
            continue
        w = [70, 92, 58, 84][(i + j) % 4]
        d.rounded_rectangle([x + 24, y + 33, x + 24 + w, y + 53], radius=10, fill=(150, 186, 164, 255))

# Chart card in front, lower right
gx0, gy0, gx1, gy1 = 548, 520, 868, 820
card = mask_of(lambda m: m.rounded_rectangle([gx0, gy0, gx1, gy1], radius=40, fill=255))
shadow(card, (0, 40, 18, 170), 22, (0, 14))
img.paste(grad([gx0, gy0, gx1, gy1], (255, 255, 255, 255), (236, 246, 240, 255)), (0, 0), card)
d = ImageDraw.Draw(img)
base = gy1 - 54
d.line([(gx0 + 40, base), (gx1 - 40, base)], fill=(176, 206, 188, 255), width=8)
bars = [(110, (255, 196, 70)), (170, (30, 150, 84)), (130, (255, 196, 70)), (200, (30, 150, 84))]
bw, gap = 44, 22
x = gx0 + 48
for h, col in bars:
    d.rounded_rectangle([x, base - h, x + bw, base], radius=12, fill=col + (255,))
    x += bw + gap

out_dir = os.path.join(root, "src", "GridHawk.Desktop", "Assets")
os.makedirs(out_dir, exist_ok=True)
os.makedirs(os.path.join(root, "assets"), exist_ok=True)
small = img.resize((256, 256), Image.LANCZOS)
small.save(os.path.join(out_dir, "gridhawk.png"))
small.save(os.path.join(root, "assets", "gridhawk-256.png"))
img.save(os.path.join(out_dir, "gridhawk.ico"), sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
print("icon written")
