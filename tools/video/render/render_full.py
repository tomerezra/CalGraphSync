"""Renders the FULL 1.7 video spec (compose/full.py) - the sample's look (render.py / look.py), with:
an opening card, a title card at every feature (the screen fades to the background under it and the
laptop rises again after it), the header chip naming the current feature, step dots per feature,
an optional screenless card ("מהיר יותר") and the closing card with the two notices.

    python3 render/render_full.py build/spec-full.json out.mp4 [--music wav] [--frames 30,300]
"""
import argparse
import json
import math
import os
import subprocess
import sys
from functools import lru_cache

from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import look as L  # noqa: E402
from render import Scene, interp_keys  # noqa: E402

ROOT = L.ROOT
# A colour emoji font for the closing notices: EMOJI_FONT if set, else the usual places
# (Noto Color Emoji on Linux, Apple Color Emoji on a Mac). Without one, the notices show no mark.
EMOJI_FONTS = [p for p in [os.environ.get('EMOJI_FONT'),
                           '/usr/share/fonts/truetype/noto/NotoColorEmoji.ttf',
                           '/usr/share/fonts/noto/NotoColorEmoji.ttf',
                           '/System/Library/Fonts/Apple Color Emoji.ttc'] if p and os.path.exists(p)]
FADE = 0.4

CAP_COLORS = {0: L.WHITE, 1: (110, 214, 236), 2: (110, 222, 140), 3: (255, 176, 84), 4: (255, 120, 120)}


@lru_cache(maxsize=8)
def emoji(ch, size):
    f = None
    for path in EMOJI_FONTS:
        for px in (109, 160):  # bitmap emoji fonts load only at their own sizes (Noto 109, Apple 160)
            try:
                f = ImageFont.truetype(path, px)
                break
            except OSError:
                continue
        if f:
            break
    if f is None:
        return Image.new('RGBA', (1, 1), (0, 0, 0, 0))
    im = Image.new('RGBA', (220, 220), (0, 0, 0, 0))
    ImageDraw.Draw(im).text((10, 10), ch, font=f, embedded_color=True)
    im = im.crop(im.getbbox())
    return im.resize((size, int(size * im.size[1] / im.size[0])), Image.LANCZOS)


def caption_card(parts, size=66, max_w=880):
    """look.caption_card with more highlight colours (2 green, 3 orange, 4 red)."""
    from PIL import ImageFilter
    fnt = L.font(900, size)
    lines = L.wrap_parts(parts, fnt, max_w)
    lh = int(size * 1.28)
    widths = [sum(L.text_width(t, fnt) for t, _ in line) for line in lines]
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
    d.rounded_rectangle((m + w - 14, m + 22, m + w - 4, m + h - 22), radius=5, fill=L.TEAL + (255,))
    for i, line in enumerate(lines):
        right = m + w - pad_x - 14 - (max(widths) - widths[i]) / 2
        L.draw_rtl_parts(d, right, m + pad_y + i * lh - int(size * 0.08), line, fnt, CAP_COLORS)
    return img


def wrap_text(text, fnt, max_w):
    words, lines, cur = text.split(' '), [], ''
    for w in words:
        trial = (cur + ' ' + w).strip()
        if cur and L.text_width(trial, fnt) > max_w:
            lines.append(cur)
            cur = w
        else:
            cur = trial
    if cur:
        lines.append(cur)
    return lines


class FullScene(Scene):
    def __init__(self, spec):
        super().__init__(spec)
        self.titles = spec['titles']          # every card: opening, features, "מהיר יותר"
        self.sections = spec['sections']      # screen spans: {lap, end, title (index into titles)}
        self._chips = {}

    # ---------- which section / title is on ----------
    def section_at(self, t):
        for s in self.sections:
            if s['lap'] <= t < s['end']:
                return s
        return None

    def caption_img(self, c):
        key = json.dumps(c['parts'], ensure_ascii=False)
        if key not in self._cap_cache:
            self._cap_cache[key] = caption_card([tuple(p) for p in c['parts']])
        return self._cap_cache[key]

    def draw(self, t):
        canvas = L.background().copy().convert('RGBA')
        sec = self.section_at(t)
        if sec:
            self.draw_screen(canvas, t, sec)
            # the next card (or the closing card) starts: the screen fades to the background
            fade = L.ease((t - (sec['end'] - FADE)) / FADE)
            if fade > 0:
                L.paste_alpha(canvas, L.background().convert('RGBA'), 0, 0, fade)
            self.draw_header(canvas, t, sec)
            self.draw_captions(canvas, t)
        for ttl in self.titles:
            if ttl['t0'] <= t <= ttl['t1']:
                self.draw_title(canvas, t, ttl)
        if 'outro' in self.s:
            self.draw_outro(canvas, t)
        return canvas.convert('RGB')

    def camera(self, t, sec):
        z, fx, fy = interp_keys(self.s['cam'], t, ['z', 'fx', 'fy'])
        sx, sy = L.screen_to_scene(fx, fy, self.view)
        u = L.ease_out((t - sec['lap']) / 0.75)
        z *= 0.86 + 0.14 * u
        return L.Camera(z, sx, sy - (1 - u) * 380 / z)

    def draw_screen(self, canvas, t, sec):
        cam = self.camera(t, sec)
        L.paste_layer(canvas, self.frame_img(self.frame_at(t)), L.SCREEN, cam)
        lap, rect = L.laptop()
        L.paste_layer(canvas, lap, rect, cam)
        cs = self.s['cursor']
        if cs and t >= cs[0]['t']:
            x, y = interp_keys(cs, t, ['x', 'y'])
            ox, oy = cam.out(*L.screen_to_scene(x, y, self.view))
            press = 0.0
            for c in self.s['clicks']:
                if c - 0.12 <= t <= c + 0.12:
                    press = 1 - abs(t - c) / 0.12
                L.draw_ripple(canvas, ox, oy, (t - c) / 0.45)
            for a, b in self.s.get('press', []):
                if a <= t <= b:
                    press = 1.0
            L.draw_cursor(canvas, ox, oy, size=26 * math.sqrt(cam.z), press=press)

    def draw_header(self, canvas, t, sec):
        a = L.ease((t - sec['lap'] - 0.2) / 0.5) * (1 - L.ease((t - (sec['end'] - FADE)) / FADE))
        if a <= 0:
            return
        band = Image.new('RGBA', (L.W, 300), (0, 0, 0, 0))
        d = ImageDraw.Draw(band)
        for y in range(300):
            d.line((0, y, L.W, y), fill=(14, 20, 27, int(235 * (1 - (y / 300) ** 2.2))))
        br = L.brand_row()
        band.paste(br, ((L.W - br.size[0]) // 2, 70), br)
        chip = self.feature_chip_for(self.titles[sec['title']])
        band.paste(chip, ((L.W - chip.size[0]) // 2, 160), chip)
        L.paste_alpha(canvas, band, 0, -int((1 - a) * 40), a)

    def feature_chip_for(self, ttl):
        key = ttl['title']
        if key not in self._chips:
            fnt, fnt2 = L.font(900, 46), L.font(700, 34)
            name = ttl.get('short', ttl['title']).replace('\n', ' ')
            w1, w2 = L.text_width(name, fnt), L.text_width(ttl['chip'], fnt2)
            w, h = int(w1 + w2 + 110), 76
            img = Image.new('RGBA', (w, h), (0, 0, 0, 0))
            d = ImageDraw.Draw(img)
            d.rounded_rectangle((0, 0, w - 1, h - 1), radius=38, fill=(255, 255, 255, 22), outline=L.TEAL + (170,), width=2)
            d.text((w - 30 - w1, 6), name, font=fnt, fill=L.WHITE, direction='rtl', language='he')
            d.rounded_rectangle((12, 12, 12 + w2 + 34, h - 12), radius=26, fill=L.TEAL + (255,))
            d.text((29, 14), ttl['chip'], font=fnt2, fill=L.INK, direction='rtl', language='he')
            self._chips[key] = img
        return self._chips[key]

    def draw_captions(self, canvas, t):
        for c in self.s['captions']:
            if not (c['t0'] - 0.01 <= t <= c['t1'] + 0.01):
                continue
            img = self.caption_img(c)
            a_in = L.ease_out((t - c['t0']) / 0.38)
            a_out = L.ease((c['t1'] - t) / 0.28)
            a = min(a_in, a_out)
            x = (L.W - img.size[0]) / 2 + (1 - a_in) * 120
            y = 1440 + (1 - a_out) * 30
            L.paste_alpha(canvas, img, x, y, a)
            if c.get('step'):
                total = max(x.get('step') or 0 for x in self.s['captions'] if x.get('sec') == c.get('sec'))
                d = ImageDraw.Draw(canvas)
                cx = L.W / 2 + (total - 1) * 13
                yy = 1440 + img.size[1] - 2
                for i in range(1, total + 1):
                    on = i == c['step']
                    r = 7 if on else 5
                    col = L.TEAL + (int(255 * a),) if on else (255, 255, 255, int(90 * a))
                    xx = cx - (i - 1) * 26
                    d.ellipse((xx - r, yy - r, xx + r, yy + r), fill=col)

    def draw_title(self, canvas, t, ttl):
        tt = t - ttl['t0']
        dur = ttl['t1'] - ttl['t0']
        out = L.ease((tt - (dur - 0.5)) / 0.5) if not ttl.get('hold') else 0.0
        lay = Image.new('RGBA', (L.W, L.H), (0, 0, 0, 0))
        d = ImageDraw.Draw(lay)
        lines = ttl['title'].split('\n')
        size = 168
        while size > 90 and max(L.text_width(x, L.font(900, size)) for x in lines) > 980:
            size -= 4
        fnt = L.font(900, size)
        lh = int(size * 1.12)
        block = lh * len(lines)
        top = 900 - (block - lh) / 2       # the block stays centred around the single-line place
        a0 = L.ease_out((tt - 0.05) / 0.5)
        lg = L.logo(150)
        L.paste_alpha(lay, lg, (L.W - lg.size[0]) / 2, top - 340 - (1 - a0) * 40, a0)
        a1 = L.ease_out_back((tt - 0.25) / 0.5)
        chip = L.pill(ttl['chip'], size=50)
        if a1 > 0:
            sc = max(0.01, a1)
            ch = chip.resize((max(1, int(chip.size[0] * sc)), max(1, int(chip.size[1] * sc))), Image.LANCZOS)
            L.paste_alpha(lay, ch, (L.W - ch.size[0]) / 2, top - 110 + (chip.size[1] - ch.size[1]) / 2, min(1, a1 * 1.5))
        a2 = L.ease_out((tt - 0.45) / 0.55)
        tw = 0
        for i, line in enumerate(lines):
            w = L.text_width(line, fnt)
            tw = max(tw, w)
            im = Image.new('RGBA', (int(w + 40), int(size * 1.45)), (0, 0, 0, 0))
            ImageDraw.Draw(im).text((20, 0), line, font=fnt, fill=L.WHITE, direction='rtl', language='he')
            L.paste_alpha(lay, im, (L.W - im.size[0]) / 2, top + i * lh + (1 - a2) * 70, a2)
        uy = top + block + 240 - lh - (168 - size) * 1.2
        a3 = L.ease_out((tt - 0.8) / 0.5)
        if a3 > 0:
            x1 = L.W / 2 + tw / 2
            d.rounded_rectangle((x1 - tw * a3, uy, x1, uy + 12), radius=6, fill=L.TEAL + (255,))
        a4 = L.ease_out((tt - 1.0) / 0.5)
        fnt2 = L.font(700, 54)
        sub = ttl['sub']
        sw = L.text_width(sub, fnt2)
        if sw > 980:
            fnt2 = L.font(700, int(54 * 980 / sw))
            sw = L.text_width(sub, fnt2)
        st = Image.new('RGBA', (int(sw + 20), 90), (0, 0, 0, 0))
        ImageDraw.Draw(st).text((10, 0), sub, font=fnt2, fill=(196, 230, 240), direction='rtl', language='he')
        L.paste_alpha(lay, st, (L.W - st.size[0]) / 2, uy + 50 + (1 - a4) * 40, a4)
        if out > 0:
            lay = lay.transform(lay.size, Image.AFFINE, (1, 0, 0, 0, 1, out * 260), resample=Image.BILINEAR)
        L.paste_alpha(canvas, lay, 0, 0, 1 - out)

    @lru_cache(maxsize=1)
    def outro_layer(self):
        ov = L.background().copy().convert('RGBA')
        d = ImageDraw.Draw(ov)
        lg = L.logo(150)
        ov.paste(lg, ((L.W - lg.size[0]) // 2, 300), lg)
        fnt = L.font(700, 76, 'Rubik')
        parts = [('Cal', L.WHITE), ('Graph', L.TEAL), ('Sync', L.WHITE)]
        x = (L.W - sum(fnt.getlength(p) for p, _ in parts)) / 2
        for p, c in parts:
            d.text((x, 490), p, font=fnt, fill=c)
            x += fnt.getlength(p)
        v = L.pill('גרסה 1.7', size=44)
        ov.paste(v, ((L.W - v.size[0]) // 2, 610), v)
        return ov

    def notice_card(self, mark, text):
        fnt = L.font(700, 50)
        lines = wrap_text(text, fnt, 780)
        lh = 70
        w, h = 940, len(lines) * lh + 76
        img = Image.new('RGBA', (w, h), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        d.rounded_rectangle((0, 0, w - 1, h - 1), radius=34, fill=(14, 22, 30, 240), outline=(79, 184, 208, 120), width=3)
        d.rounded_rectangle((w - 14, 22, w - 4, h - 22), radius=5, fill=L.TEAL + (255,))
        em = emoji(mark, 60)
        img.paste(em, (w - 46 - em.size[0], 34), em)
        right = w - 46 - em.size[0] - 22
        for i, line in enumerate(lines):
            lw = L.text_width(line, fnt)
            d.text((right - lw, 30 + i * lh), line, font=fnt, fill=L.WHITE, direction='rtl', language='he')
        return img

    def draw_outro(self, canvas, t):
        o = self.s['outro']
        if t < o['t0']:
            return
        a = L.ease((t - o['t0']) / 0.5)
        L.paste_alpha(canvas, self.outro_layer(), 0, 0, a)
        if not hasattr(self, '_notices'):
            self._notices = [self.notice_card(m, txt) for m, txt in o['notices']]
        y = 820
        for i, card in enumerate(self._notices):
            ai = L.ease_out((t - o['t0'] - 0.6 - 0.35 * i) / 0.5)
            L.paste_alpha(canvas, card, (L.W - card.size[0]) / 2 + (1 - ai) * 100, y, ai)
            y += card.size[1] + 40


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('spec')
    ap.add_argument('out')
    ap.add_argument('--music')
    ap.add_argument('--frames')
    args = ap.parse_args()
    spec = json.load(open(args.spec))
    scene = FullScene(spec)
    fps = spec['fps']
    n = int(round(spec['end'] * fps))
    if args.frames:
        os.makedirs(os.path.join(ROOT, 'build', 'check'), exist_ok=True)
        for i in [int(x) for x in args.frames.split(',')]:
            scene.draw(i / fps).save(os.path.join(ROOT, 'build', 'check', f'f{i:04d}.png'))
        return
    silent = args.out + '.video.mp4'
    cmd = [L.FFMPEG, '-y', '-loglevel', 'error', '-f', 'rawvideo', '-pix_fmt', 'rgb24', '-s', f'{L.W}x{L.H}', '-r', str(fps), '-i', '-',
           '-c:v', 'libx264', '-preset', 'slow', '-crf', '18', '-pix_fmt', 'yuv420p', '-movflags', '+faststart', silent]
    p = subprocess.Popen(cmd, stdin=subprocess.PIPE)
    for i in range(n):
        p.stdin.write(scene.draw(i / fps).tobytes())
        if i % 300 == 0:
            print(f'frame {i}/{n}', flush=True)
    p.stdin.close()
    p.wait()
    if args.music:
        subprocess.run([L.FFMPEG, '-y', '-loglevel', 'error', '-i', silent, '-i', args.music, '-map', '0:v', '-map', '1:a',
                        '-c:v', 'copy', '-c:a', 'aac', '-b:a', '192k', '-shortest', args.out], check=True)
        os.remove(silent)
    else:
        os.replace(silent, args.out)
    print('wrote', args.out)


if __name__ == '__main__':
    main()
