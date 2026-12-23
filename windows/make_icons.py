"""Draw the Local Office icons (needs Pillow): windows/<app>.ico and mac/<app>.png for docs, sheets and slides,
plus windows/office.ico for the program itself (the three tiles together).

    python windows/make_icons.py
"""
import pathlib
from PIL import Image, ImageDraw

K = 4                      # draw at 4x and scale down for smooth edges
S = 512 * K
def s(*v): return [round(x * K) for x in v]
WHITE = (255, 255, 255, 255)

def tile(top, bottom):
    grad = Image.new("RGBA", (1, S))
    for y in range(S):
        t = y / (S - 1)
        grad.putpixel((0, y), tuple(round(a + (b - a) * t) for a, b in zip(top, bottom)) + (255,))
    grad = grad.resize((S, S))
    mask = Image.new("L", (S, S), 0)
    ImageDraw.Draw(mask).rounded_rectangle(s(0, 0, 511, 511), radius=114 * K, fill=255)
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    im.paste(grad, (0, 0), mask)
    return im, ImageDraw.Draw(im)

def docs():
    im, d = tile((0x3B, 0x82, 0xF6), (0x1D, 0x4E, 0xD8))
    d.polygon(s(136, 80, 312, 80, 384, 152, 384, 432, 136, 432), fill=WHITE)
    d.polygon(s(312, 80, 384, 152, 312, 152), fill=(191, 219, 254, 255))
    for y, x2 in [(210, 336), (262, 336), (314, 336), (366, 280)]:
        d.rounded_rectangle(s(184, y - 12, x2, y + 12), radius=12 * K, fill=(37, 99, 235, 255))
    return im

def sheets():
    im, d = tile((0x22, 0xC5, 0x5E), (0x15, 0x80, 0x3D))
    d.rounded_rectangle(s(104, 104, 408, 408), radius=28 * K, fill=WHITE)
    d.rectangle(s(104, 104 + 28, 408, 190), fill=(187, 247, 208, 255))
    d.rounded_rectangle(s(104, 104, 408, 190), radius=28 * K, fill=(187, 247, 208, 255))
    d.rectangle(s(104, 160, 408, 190), fill=(187, 247, 208, 255))
    g = (22, 163, 74, 255)
    for y in (190, 262, 334):
        d.rectangle(s(104, y - 5, 408, y + 5), fill=g)
    for x in (208, 304):
        d.rectangle(s(x - 5, 104, x + 5, 408), fill=g)
    return im

def slides():
    im, d = tile((0xF9, 0x73, 0x16), (0xC2, 0x41, 0x0C))
    d.rounded_rectangle(s(80, 112, 432, 352), radius=22 * K, fill=WHITE)
    d.rounded_rectangle(s(244, 352, 268, 420), radius=8 * K, fill=WHITE)
    d.rounded_rectangle(s(184, 408, 328, 432), radius=12 * K, fill=WHITE)
    c = (217, 72, 15, 255)
    d.line(s(140, 300, 210, 228, 262, 270, 312, 210, 372, 272), fill=c, width=26 * K, joint="curve")
    for x, y in [(140, 300), (372, 272)]:
        d.ellipse(s(x - 13, y - 13, x + 13, y + 13), fill=c)
    return im

def office(parts):
    """The three tiles overlapping, for the program file itself."""
    out = Image.new("RGBA", (512, 512), (0, 0, 0, 0))
    for i, im in enumerate(parts):
        small = im.resize((300, 300), Image.LANCZOS)
        out.alpha_composite(small, (i * 106, i * 106))
    return out

root = pathlib.Path(__file__).resolve().parent.parent
(root / "mac").mkdir(exist_ok=True)
SIZES = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
made = {}
for name, fn in [("docs", docs), ("sheets", sheets), ("slides", slides)]:
    big = fn().resize((512, 512), Image.LANCZOS)
    made[name] = big
    big.save(root / "mac" / f"{name}.png")
    big.save(root / "windows" / f"{name}.ico", sizes=SIZES)
office([made["docs"], made["sheets"], made["slides"]]).save(root / "windows" / "office.ico", sizes=SIZES)
print("icons written")
