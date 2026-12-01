"""Renders a scene spec (from compose/) to a vertical 1080x1920 video, with music.

    python3 render/render.py build/spec-occupancy.json out.mp4 [--music music/out.wav] [--frames 0,90,300]

--frames writes those frame numbers as PNGs to build/check/ instead of a video (for checking).
"""
import argparse
import bisect
import json
import math
import os
import subprocess
import sys

from PIL import Image, ImageDraw

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import look as L  # noqa: E402

ROOT = L.ROOT


def interp_keys(keys, t, fields, linear=False):
    """Eased (smoothstep) interpolation between neighbouring keys; held before the first and after the last."""
    times = [k['t'] for k in keys]
    i = bisect.bisect_right(times, t)
    if i == 0:
        return [keys[0][f] for f in fields]
    if i >= len(keys):
        return [keys[-1][f] for f in fields]
    a, b = keys[i - 1], keys[i]
    span = b['t'] - a['t']
    u = 0 if span <= 0 else (t - a['t']) / span
    if not (linear or b.get('lin')):
        u = L.ease(u)
    out = []
    for f in fields:
        if f == 'z':  # zoom moves feel even in log space
            out.append(math.exp(math.log(a[f]) + (math.log(b[f]) - math.log(a[f])) * u))
        else:
            out.append(a[f] + (b[f] - a[f]) * u)
    return out


class Scene:
    def __init__(self, spec):
        self.s = spec
        self.rec = os.path.join(ROOT, spec['rec'])
        tl = json.load(open(os.path.join(self.rec, 'timeline.json')))
        self.files = [f['file'] for f in tl['frames']]
        self.view = (spec['view']['width'], spec['view']['height'])
        self._cache = {}
        self._cap_cache = {}

    def frame_img(self, idx):
        if idx not in self._cache:
            if len(self._cache) > 6:
                self._cache.clear()
            self._cache[idx] = Image.open(os.path.join(self.rec, self.files[idx])).convert('RGB')
        return self._cache[idx]

    def frame_at(self, t):
        fr = self.s['frames']
        times = [f['t'] for f in fr]
        i = max(0, bisect.bisect_right(times, t) - 1)
        return fr[i]['frame']

    def caption_img(self, c):
        key = json.dumps(c['parts'], ensure_ascii=False)
        if key not in self._cap_cache:
            self._cap_cache[key] = L.caption_card([tuple(p) for p in c['parts']])
        return self._cap_cache[key]

    # ---------- drawing ----------
    def draw(self, t):
        s = self.s
        canvas = L.background().copy().convert('RGBA')
        lt = s.get('laptop_in', 0)
        if t >= lt:
            self.draw_screen(canvas, t)
        self.draw_header(canvas, t)
        self.draw_captions(canvas, t)
        if 'title' in s:
            self.draw_title(canvas, t)
        if 'outro' in s:
            self.draw_outro(canvas, t)
        return canvas.convert('RGB')

    def camera(self, t):
        z, fx, fy = interp_keys(self.s['cam'], t, ['z', 'fx', 'fy'])
        sx, sy = L.screen_to_scene(fx, fy, self.view)
        # the laptop rises in: from 380 px lower, slightly smaller
        u = L.ease_out((t - self.s.get('laptop_in', 0)) / 0.75)
        z *= 0.86 + 0.14 * u
        return L.Camera(z, sx, sy - (1 - u) * 380 / z)

    def draw_screen(self, canvas, t):
        cam = self.camera(t)
        img = self.frame_img(self.frame_at(t))
        L.paste_layer(canvas, img, L.SCREEN, cam)
        lap, rect = L.laptop()
        L.paste_layer(canvas, lap, rect, cam)
        # cursor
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

    def draw_header(self, canvas, t):
        """Brand row and the feature chip, on top while the screen is shown."""
        lt = self.s.get('laptop_in', 0)
        a = L.ease((t - lt - 0.2) / 0.5)
        if 'outro' in self.s:
            a *= 1 - L.ease((t - self.s['outro']['t0']) / 0.4)
        if a <= 0:
            return
        band = Image.new('RGBA', (L.W, 300), (0, 0, 0, 0))
        d = ImageDraw.Draw(band)
        for y in range(300):  # a dark fade so the header reads over a zoomed screen
            d.line((0, y, L.W, y), fill=(14, 20, 27, int(235 * (1 - (y / 300) ** 2.2))))
        br = L.brand_row()
        band.paste(br, ((L.W - br.size[0]) // 2, 70), br)
        chip = self.feature_chip()
        band.paste(chip, ((L.W - chip.size[0]) // 2, 160), chip)
        L.paste_alpha(canvas, band, 0, -int((1 - a) * 40), a)

    def feature_chip(self):
        if not hasattr(self, '_chip'):
            ttl = self.s['title']
            fnt = L.font(900, 46)
            fnt2 = L.font(700, 34)
            w1 = L.text_width(ttl['title'], fnt)
            w2 = L.text_width(ttl['chip'], fnt2)
            w, h = int(w1 + w2 + 110), 76
            img = Image.new('RGBA', (w, h), (0, 0, 0, 0))
            d = ImageDraw.Draw(img)
            d.rounded_rectangle((0, 0, w - 1, h - 1), radius=38, fill=(255, 255, 255, 22), outline=L.TEAL + (170,), width=2)
            d.text((w - 30 - w1, 6), ttl['title'], font=fnt, fill=L.WHITE, direction='rtl', language='he')
            px0 = 12
            d.rounded_rectangle((px0, 12, px0 + w2 + 34, h - 12), radius=26, fill=L.TEAL + (255,))
            d.text((px0 + 17, 14), ttl['chip'], font=fnt2, fill=L.INK, direction='rtl', language='he')
            self._chip = img
        return self._chip

    def draw_captions(self, canvas, t):
        for c in self.s['captions']:
            if not (c['t0'] - 0.01 <= t <= c['t1'] + 0.01):
                continue
            img = self.caption_img(c)
            a_in = L.ease_out((t - c['t0']) / 0.38)
            a_out = L.ease((c['t1'] - t) / 0.28)
            a = min(a_in, a_out)
            x = (L.W - img.size[0]) / 2 + (1 - a_in) * 120  # slides in from the right (RTL start)
            y = 1440 + (1 - a_out) * 30
            L.paste_alpha(canvas, img, x, y, a)
            # step dots under the caption
            if c.get('step'):
                total = max(x.get('step') or 0 for x in self.s['captions'])
                d = ImageDraw.Draw(canvas)
                cx = L.W / 2 + (total - 1) * 13
                for i in range(1, total + 1):
                    on = i == c['step']
                    r = 7 if on else 5
                    col = L.TEAL + (int(255 * a),) if on else (255, 255, 255, int(90 * a))
                    xx = cx - (i - 1) * 26  # first step on the right
                    d.ellipse((xx - r, 1440 + img.size[1] - 2 - r, xx + r, 1440 + img.size[1] - 2 + r), fill=col)

    def draw_title(self, canvas, t):
        ttl = self.s['title']
        if t > ttl['t1']:
            return
        out = L.ease((t - (ttl['t1'] - 0.5)) / 0.5)
        lay = Image.new('RGBA', (L.W, L.H), (0, 0, 0, 0))
        if out > 0:  # the dark card behind fades with the title
            pass
        d = ImageDraw.Draw(lay)
        # logo
        a0 = L.ease_out((t - 0.05) / 0.5)
        lg = L.logo(150)
        L.paste_alpha(lay, lg, (L.W - lg.size[0]) / 2, 560 - (1 - a0) * 40, a0)
        # chip
        a1 = L.ease_out_back((t - 0.25) / 0.5)
        chip = L.pill(ttl['chip'], size=50)
        if a1 > 0:
            sc = max(0.01, a1)
            ch = chip.resize((max(1, int(chip.size[0] * sc)), max(1, int(chip.size[1] * sc))), Image.LANCZOS)
            L.paste_alpha(lay, ch, (L.W - ch.size[0]) / 2, 790 + (chip.size[1] - ch.size[1]) / 2, min(1, a1 * 1.5))
        # big title
        a2 = L.ease_out((t - 0.45) / 0.55)
        fnt = L.font(900, 168)
        tw = L.text_width(ttl['title'], fnt)
        tl = Image.new('RGBA', (int(tw + 40), 240), (0, 0, 0, 0))
        ImageDraw.Draw(tl).text((20, 0), ttl['title'], font=fnt, fill=L.WHITE, direction='rtl', language='he')
        L.paste_alpha(lay, tl, (L.W - tl.size[0]) / 2, 900 + (1 - a2) * 70, a2)
        # underline sweep (teal), right to left
        a3 = L.ease_out((t - 0.8) / 0.5)
        if a3 > 0:
            x1 = L.W / 2 + tw / 2
            d.rounded_rectangle((x1 - tw * a3, 1140, x1, 1152), radius=6, fill=L.TEAL + (255,))
        # subtitle
        a4 = L.ease_out((t - 1.0) / 0.5)
        fnt2 = L.font(700, 54)
        sw = L.text_width(ttl['sub'], fnt2)
        st = Image.new('RGBA', (int(sw + 20), 90), (0, 0, 0, 0))
        ImageDraw.Draw(st).text((10, 0), ttl['sub'], font=fnt2, fill=(196, 230, 240), direction='rtl', language='he')
        L.paste_alpha(lay, st, (L.W - st.size[0]) / 2, 1190 + (1 - a4) * 40, a4)
        if out > 0:  # exit: up and away
            lay = lay.transform(lay.size, Image.AFFINE, (1, 0, 0, 0, 1, out * 260), resample=Image.BILINEAR)
        L.paste_alpha(canvas, lay, 0, 0, 1 - out)

    def draw_outro(self, canvas, t):
        o = self.s['outro']
        if t < o['t0']:
            return
        a = L.ease((t - o['t0']) / 0.5)
        ov = L.background().copy().convert('RGBA')
        lg = L.logo(170)
        ov.paste(lg, ((L.W - lg.size[0]) // 2, 720), lg)
        fnt = L.font(700, 76, 'Rubik')
        d = ImageDraw.Draw(ov)
        parts = [('Cal', L.WHITE), ('Graph', L.TEAL), ('Sync', L.WHITE)]
        tw = sum(fnt.getlength(p) for p, _ in parts)
        x = (L.W - tw) / 2
        for p, c in parts:
            d.text((x, 930), p, font=fnt, fill=c)
            x += fnt.getlength(p)
        v = L.pill('גרסה 1.7', size=44)
        ov.paste(v, ((L.W - v.size[0]) // 2, 1060), v)
        L.paste_alpha(canvas, ov, 0, 0, a)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('spec')
    ap.add_argument('out')
    ap.add_argument('--music')
    ap.add_argument('--frames')
    args = ap.parse_args()
    spec = json.load(open(args.spec))
    scene = Scene(spec)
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
        if i % 60 == 0:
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
