"""The look of the video: brand colours, fonts, the background, the laptop, the cursor, captions and
title cards. Everything is drawn with Pillow (raqm for right-to-left Hebrew)."""
import math
import os
import shutil
from functools import lru_cache

from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))   # tools/video
FFMPEG = os.environ.get('FFMPEG') or shutil.which('ffmpeg') or 'ffmpeg'
ASSETS = os.path.join(ROOT, 'assets')

W, H = 1080, 1920
DARK = (27, 38, 49)        # #1b2631
TEAL = (79, 184, 208)      # #4fb8d0
TEAL_DEEP = (22, 96, 118)
WHITE = (255, 255, 255)
INK = (16, 24, 32)

# The laptop's screen in scene coordinates (the scene is the 1080x1920 frame at zoom 1).
SCREEN = (70.0, 600.0, 940.0, 587.5)   # x, y, w, h  (16:10, matches the 1280x800 recording)
BEZEL = 22.0
LAPTOP_F = 3                           # laptop body drawn at 3 px per scene px (sharp up to zoom 3)


def font(weight=900, size=60, family='Heebo'):
    return _font(family, weight, size)


@lru_cache(maxsize=64)
def _font(family, weight, size):
    return ImageFont.truetype(os.path.join(ASSETS, f'{family}-{weight}.ttf'), size, layout_engine=ImageFont.Layout.RAQM)


def mix(a, b, t):
    return tuple(int(round(a[i] + (b[i] - a[i]) * t)) for i in range(len(a)))


def ease(t):
    t = max(0.0, min(1.0, t))
    return t * t * (3 - 2 * t)


def ease_out(t):
    t = max(0.0, min(1.0, t))
    return 1 - (1 - t) ** 3


def ease_out_back(t, s=1.4):
    t = max(0.0, min(1.0, t))
    t -= 1
    return t * t * ((s + 1) * t + s) + 1


# ---------- background ----------

@lru_cache(maxsize=1)
def background():
    """The brand gradient: dark top, a deep teal middle, soft teal glows."""
    img = Image.new('RGB', (W, H))
    px = img.load()
    top, mid, bot = (17, 26, 35), DARK, (15, 52, 64)
    for y in range(H):
        t = y / (H - 1)
        c = mix(top, mid, t / 0.45) if t < 0.45 else mix(mid, bot, (t - 0.45) / 0.55)
        for x in range(W):
            px[x, y] = c
    glow = Image.new('L', (W, H), 0)
    d = ImageDraw.Draw(glow)
    d.ellipse((-300, 1150, 900, 2250), fill=120)
    d.ellipse((520, -320, 1400, 560), fill=90)
    glow = glow.filter(ImageFilter.GaussianBlur(160))
    teal = Image.new('RGB', (W, H), TEAL)
    img = Image.composite(teal, img, glow.point(lambda v: int(v * 0.55)))
    # a faint dot grid for texture
    d = ImageDraw.Draw(img)
    for y in range(40, H, 48):
        for x in range(28, W, 48):
            d.point((x, y), fill=mix(img.getpixel((x, y)), WHITE, 0.08))
    return img


# ---------- laptop ----------

@lru_cache(maxsize=1)
def laptop():
    """The laptop body (bezel and base) as RGBA at LAPTOP_F px per scene px, with a hole for the
    screen. Returns (image, scene rect of the image)."""
    f = LAPTOP_F
    sx, sy, sw, sh = SCREEN
    pad = 60
    rx, ry = sx - BEZEL - pad, sy - BEZEL - pad
    rw, rh = sw + 2 * BEZEL + 2 * pad, sh + 2 * BEZEL + 40 + 2 * pad
    img = Image.new('RGBA', (int(rw * f), int(rh * f)), (0, 0, 0, 0))
    to = lambda x, y: ((x - rx) * f, (y - ry) * f)

    # soft shadow under the whole laptop
    shadow = Image.new('L', img.size, 0)
    sd = ImageDraw.Draw(shadow)
    a = to(sx - 40, sy + sh + 30)
    b = to(sx + sw + 40, sy + sh + 80)
    sd.ellipse((*a, *b), fill=170)
    shadow = shadow.filter(ImageFilter.GaussianBlur(18 * f))
    img.paste((0, 0, 0, 255), (0, 0), shadow)

    d = ImageDraw.Draw(img)
    # lid / bezel
    x0, y0 = to(sx - BEZEL, sy - BEZEL)
    x1, y1 = to(sx + sw + BEZEL, sy + sh + BEZEL)
    d.rounded_rectangle((x0 - 2 * f, y0 - 2 * f, x1 + 2 * f, y1 + 2 * f), radius=30 * f, fill=(70, 82, 94, 255))
    d.rounded_rectangle((x0, y0, x1, y1), radius=28 * f, fill=(12, 17, 22, 255))
    cx = (x0 + x1) / 2
    d.ellipse((cx - 4 * f, y0 + 9 * f, cx + 4 * f, y0 + 17 * f), fill=(40, 52, 62, 255))
    # base (deck), wider than the lid, aluminium
    bx0, by0 = to(sx - BEZEL - 34, sy + sh + BEZEL - 2)
    bx1, by1 = to(sx + sw + BEZEL + 34, sy + sh + BEZEL + 26)
    base = Image.new('RGBA', (int(bx1 - bx0), int(by1 - by0)))
    bp = ImageDraw.Draw(base)
    for y in range(base.size[1]):
        t = y / max(1, base.size[1] - 1)
        bp.line((0, y, base.size[0], y), fill=mix((214, 222, 229), (120, 132, 145), t) + (255,))
    mask = Image.new('L', base.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, -40 * f, base.size[0], base.size[1]), radius=16 * f, fill=255)
    img.paste(base, (int(bx0), int(by0)), mask)
    # the notch to open the lid
    d.rounded_rectangle((cx - 70 * f, by0, cx + 70 * f, by0 + 8 * f), radius=5 * f, fill=(150, 160, 171, 255))
    # punch the screen hole (content is drawn below this layer)
    hole = Image.new('L', img.size, 255)
    hx0, hy0 = to(sx, sy)
    hx1, hy1 = to(sx + sw, sy + sh)
    ImageDraw.Draw(hole).rounded_rectangle((hx0, hy0, hx1, hy1), radius=6 * f, fill=0)
    alpha = Image.composite(img.getchannel('A'), Image.new('L', img.size, 0), hole)
    img.putalpha(alpha)
    return img, (rx, ry, rw, rh)


# ---------- placing a layer under the camera ----------

class Camera:
    """z: zoom; (fx, fy): the scene point shown at the anchor (ax, ay) of the frame."""

    def __init__(self, z, fx, fy, ax=W / 2, ay=900.0):
        self.z, self.fx, self.fy, self.ax, self.ay = z, fx, fy, ax, ay

    def out(self, x, y):
        return self.ax + self.z * (x - self.fx), self.ay + self.z * (y - self.fy)


def paste_layer(canvas, layer, rect, cam, resample=Image.LANCZOS):
    """Draws `layer` (covering scene rect `rect`) onto the canvas through the camera, with subpixel
    accuracy (a float source box for each whole output pixel)."""
    rx, ry, rw, rh = rect
    ox0, oy0 = cam.out(rx, ry)
    ox1, oy1 = cam.out(rx + rw, ry + rh)
    ix0, iy0 = max(0, math.ceil(ox0)), max(0, math.ceil(oy0))
    ix1, iy1 = min(canvas.size[0], math.floor(ox1)), min(canvas.size[1], math.floor(oy1))
    if ix1 <= ix0 or iy1 <= iy0:
        return
    sxk = layer.size[0] / (ox1 - ox0)
    syk = layer.size[1] / (oy1 - oy0)
    box = ((ix0 - ox0) * sxk, (iy0 - oy0) * syk, (ix1 - ox0) * sxk, (iy1 - oy0) * syk)
    part = layer.resize((ix1 - ix0, iy1 - iy0), resample, box=box, reducing_gap=None)
    if part.mode == 'RGBA':
        canvas.paste(part, (ix0, iy0), part)
    else:
        canvas.paste(part, (ix0, iy0))


def screen_to_scene(px, py, view=(1280, 800)):
    sx, sy, sw, sh = SCREEN
    return sx + px * sw / view[0], sy + py * sh / view[1]


# ---------- cursor ----------

@lru_cache(maxsize=8)
def cursor_img(size):
    """An arrow pointer, white with a dark outline, its tip at (0, 0) of the returned image + offset."""
    f = 4
    pts = [(0, 0), (0, 17), (4.2, 13.2), (7.2, 20), (10, 18.8), (7.1, 12.3), (12.6, 12.3)]
    s = size / 20.0 * f
    m = 3 * f
    img = Image.new('RGBA', (int(14 * s + 2 * m), int(22 * s + 2 * m)), (0, 0, 0, 0))
    poly = [(m + x * s, m + y * s) for x, y in pts]
    sh = Image.new('L', img.size, 0)
    ImageDraw.Draw(sh).polygon([(x + 1.5 * f, y + 2.5 * f) for x, y in poly], fill=110)
    sh = sh.filter(ImageFilter.GaussianBlur(2 * f))
    img.paste((0, 0, 0, 255), (0, 0), sh)
    d = ImageDraw.Draw(img)
    d.polygon(poly, fill=(20, 26, 32, 255))
    inner = [(m + x * s, m + y * s) for x, y in [(1.4, 3.4), (1.4, 13.8), (4.6, 10.9), (7.8, 17.8), (8.6, 17.4), (5.6, 10.6), (9.6, 10.6)]]
    d.polygon(inner, fill=(255, 255, 255, 255))
    img = img.resize((img.size[0] // f, img.size[1] // f), Image.LANCZOS)
    return img, m / f


def draw_cursor(canvas, x, y, size=30, press=0.0):
    img, off = cursor_img(int(round(size * (1 - 0.12 * press))))
    canvas.paste(img, (int(round(x - off)), int(round(y - off))), img)


def draw_ripple(canvas, x, y, t):
    """A click: a teal ring growing and fading, t in 0..1."""
    if not 0 <= t <= 1:
        return
    r = 14 + 46 * ease_out(t)
    a = int(230 * (1 - t))
    ov = Image.new('RGBA', canvas.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(ov)
    d.ellipse((x - r, y - r, x + r, y + r), outline=TEAL + (a,), width=6)
    d.ellipse((x - 12, y - 12, x + 12, y + 12), fill=TEAL + (int(a * 0.5),))
    canvas.alpha_composite(ov) if canvas.mode == 'RGBA' else canvas.paste(ov, (0, 0), ov)


# ---------- text ----------

def text_width(txt, fnt):
    return fnt.getlength(txt, direction='rtl', language='he')


def draw_rtl_parts(d, right, y, parts, fnt, colors):
    """Draws parts [(text, style)] right to left from x=`right`; style picks a colour."""
    x = right
    for txt, style in parts:
        w = text_width(txt, fnt)
        d.text((x - w, y), txt, font=fnt, fill=colors[style], direction='rtl', language='he')
        x -= w


def wrap_parts(parts, fnt, max_w):
    """Splits the parts into lines (at spaces) no wider than max_w; '\n' forces a break. A part
    that starts with no space joins the word before it ("ל" + "טיוטה")."""
    words = []  # (word, style, space_before)
    pending = False
    for txt, style in parts:
        for i, chunk in enumerate(txt.split('\n')):
            if i:
                words.append(('\n', style, False)); pending = False
            for j, w in enumerate(chunk.split(' ')):
                if j:
                    pending = True
                if w:
                    words.append((w, style, pending)); pending = False
    lines, cur, cur_w = [], [], 0.0
    space = text_width(' ', fnt)
    for w, style, sp in words:
        if w == '\n':
            lines.append(cur); cur, cur_w = [], 0.0; continue
        ww = text_width(w, fnt)
        if cur and sp and cur_w + space + ww > max_w:
            lines.append(cur); cur, cur_w = [], 0.0
        if cur and sp:
            cur.append((' ', cur[-1][1])); cur_w += space
        cur.append((w, style)); cur_w += ww
    if cur:
        lines.append(cur)
    # merge neighbours of one style
    out = []
    for line in lines:
        merged = []
        for w, style in line:
            if merged and merged[-1][1] == style:
                merged[-1] = (merged[-1][0] + w, style)
            else:
                merged.append((w, style))
        out.append(merged)
    return out


def caption_card(parts, step=None, size=66, max_w=880):
    """The caption: a dark rounded card with a teal edge on the right (RTL), white bold text,
    highlighted words in teal. Returns an RGBA image."""
    fnt = font(900, size)
    lines = wrap_parts(parts, fnt, max_w)
    lh = int(size * 1.28)
    widths = [sum(text_width(t, fnt) for t, _ in line) for line in lines]
    pad_x, pad_y = 54, 34
    w = int(max(widths) + 2 * pad_x + 14)
    h = int(len(lines) * lh + 2 * pad_y)
    m = 40
    img = Image.new('RGBA', (w + 2 * m, h + 2 * m), (0, 0, 0, 0))
    sh = Image.new('L', img.size, 0)
    ImageDraw.Draw(sh).rounded_rectangle((m, m + 12, m + w, m + h + 12), radius=34, fill=150)
    img.paste((0, 0, 0, 255), (0, 0), sh.filter(ImageFilter.GaussianBlur(18)))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((m, m, m + w, m + h), radius=34, fill=(14, 22, 30, 246), outline=(79, 184, 208, 120), width=3)
    d.rounded_rectangle((m + w - 14, m + 22, m + w - 4, m + h - 22), radius=5, fill=TEAL + (255,))
    colors = {0: WHITE, 1: (110, 214, 236)}
    for i, line in enumerate(lines):
        lw = widths[i]
        right = m + w - pad_x - 14 - (max(widths) - lw) / 2
        draw_rtl_parts(d, right, m + pad_y + i * lh - int(size * 0.08), line, fnt, colors)
    return img


def pill(text, size=40, fill=TEAL, color=INK, weight=900, pad=(30, 14)):
    fnt = font(weight, size)
    tw = text_width(text, fnt)
    w, h = int(tw + 2 * pad[0]), int(size * 1.25 + 2 * pad[1] * 0.6)
    img = Image.new('RGBA', (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((0, 0, w - 1, h - 1), radius=h // 2, fill=fill + (255,) if len(fill) == 3 else fill)
    d.text((pad[0], (h - size * 1.25) / 2 - size * 0.02), text, font=fnt, fill=color, direction='rtl', language='he')
    return img


@lru_cache(maxsize=1)
def logo(size=88):
    img = Image.open(os.path.join(ASSETS, 'logo-icon.png')).convert('RGBA')
    return img.resize((size, int(size * img.size[1] / img.size[0])), Image.LANCZOS)


@lru_cache(maxsize=1)
def brand_row():
    """'CalGraphSync' with the icon, for the header: Cal + teal Graph + Sync."""
    fnt = font(700, 44, 'Rubik')
    parts = [('Cal', WHITE), ('Graph', TEAL), ('Sync', WHITE)]
    tw = sum(fnt.getlength(t) for t, _ in parts)
    ic = logo(64)
    w, h = int(ic.size[0] + 16 + tw), max(ic.size[1], 60)
    img = Image.new('RGBA', (w, h), (0, 0, 0, 0))
    x = 0
    d = ImageDraw.Draw(img)
    for t, c in parts:
        d.text((x, (h - 52) / 2), t, font=fnt, fill=c)
        x += fnt.getlength(t)
    img.paste(ic, (int(x + 16), (h - ic.size[1]) // 2), ic)
    return img


def paste_alpha(canvas, img, x, y, alpha=1.0):
    if alpha <= 0:
        return
    if alpha < 1:
        img = img.copy()
        img.putalpha(img.getchannel('A').point(lambda v: int(v * alpha)))
    canvas.paste(img, (int(round(x)), int(round(y))), img)
