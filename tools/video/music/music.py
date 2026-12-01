"""Self-made background music, numpy only. Warm and organic rather than "digital" (user, after the
1.6 sample: "מוזיקה קצת אחרת, פחות נקרא לזה דיגיטלית, יותר קצב"):

  - plucked nylon-like guitar strums (Karplus-Strong string model), a soft marimba hook,
    a quiet electric-piano bed, a light round bass (kept low in level: "less bass", 23.11)
  - a real-sounding groove: soft kick, woody rim-shot, brushed snare tail, swung shaker
  - a small room reverb (convolution with a synthetic impulse)
  - soft wooden ticks at the video's clicks (from the spec)

    python3 music/music.py build/spec-occupancy.json build/music-occupancy.wav [--lufs -18]

Chords C - G - Am - F at 100 BPM; the length follows the spec's `end`.
"""
import argparse
import json
import os
import shutil
import subprocess
import wave

import numpy as np

SR = 44100
BPM = 100
BEAT = 60 / BPM
rng = np.random.default_rng(7)


def midi(n):
    return 440.0 * 2 ** ((n - 69) / 12)


NOTE = {'C': 0, 'D': 2, 'E': 4, 'F': 5, 'G': 7, 'A': 9, 'B': 11}


def nn(name):  # 'C4' -> 60
    return 12 * (int(name[-1]) + 1) + NOTE[name[0]] + (1 if '#' in name else 0)


def onepole_lp(x, fc):
    a = np.exp(-2 * np.pi * fc / SR)
    y = np.empty_like(x)
    acc = 0.0
    for i in range(len(x)):  # short signals only
        acc = (1 - a) * x[i] + a * acc
        y[i] = acc
    return y


def lp_fft(x, fc, order=2):
    """A gentle low-pass done in the frequency domain (for long signals)."""
    X = np.fft.rfft(x)
    f = np.fft.rfftfreq(len(x), 1 / SR)
    X *= 1 / np.sqrt(1 + (f / fc) ** (2 * order))
    return np.fft.irfft(X, len(x))


def hp_fft(x, fc, order=2):
    X = np.fft.rfft(x)
    f = np.fft.rfftfreq(len(x), 1 / SR)
    with np.errstate(divide='ignore'):
        X *= 1 / np.sqrt(1 + (fc / np.maximum(f, 1e-3)) ** (2 * order))
    return np.fft.irfft(X, len(x))


# ---------- instruments ----------

def pluck(freq, dur, bright=0.5, decay=0.9965):
    """Karplus-Strong string: a filtered noise burst in a delay loop (vectorised per period)."""
    n = int(dur * SR)
    p = max(2, int(round(SR / freq)))
    y = np.zeros(n + p + 1)
    burst = rng.uniform(-1, 1, p)
    burst = lp_fft(burst, 1200 + 5000 * bright)  # a softer pick
    y[:p] = burst / (np.abs(burst).max() + 1e-9)
    s = p
    while s < len(y):
        e = min(s + p, len(y))
        prev = y[s - p:e - p]
        prev2 = y[s - p - 1:e - p - 1] if s - p - 1 >= 0 else np.concatenate([[0.0], y[s - p:e - p - 1]])
        y[s:e] = decay * 0.5 * (prev + prev2)
        s = e
    y = y[:n]
    # a little body: soft low-mid lift, and a fade at the end
    env = np.ones(n)
    tail = int(0.04 * SR)
    env[-tail:] = np.linspace(1, 0, tail)
    return y * env


def marimba(freq, dur=1.2, vel=1.0):
    t = np.arange(int(dur * SR)) / SR
    y = (np.sin(2 * np.pi * freq * t) * np.exp(-t / 0.45)
         + 0.35 * np.sin(2 * np.pi * freq * 3.93 * t) * np.exp(-t / 0.07)
         + 0.12 * np.sin(2 * np.pi * freq * 9.2 * t) * np.exp(-t / 0.025))
    att = np.minimum(1, t / 0.002)
    return vel * y * att


def epiano(freq, dur, vel=1.0):
    """A soft Rhodes-like tine: sine + bell partial, slow tremolo."""
    t = np.arange(int(dur * SR)) / SR
    y = np.sin(2 * np.pi * freq * t + 0.6 * np.sin(2 * np.pi * freq * t) * np.exp(-t / 0.3))
    y += 0.18 * np.sin(2 * np.pi * freq * 7.0 * t) * np.exp(-t / 0.05)
    env = np.minimum(1, t / 0.006) * np.exp(-t / 1.8)
    rel = int(0.15 * SR)
    env[-rel:] *= np.linspace(1, 0, rel)
    trem = 1 + 0.12 * np.sin(2 * np.pi * 4.5 * t)
    return vel * y * env * trem


def bass(freq, dur, vel=1.0):
    t = np.arange(int(dur * SR)) / SR
    y = np.sin(2 * np.pi * freq * t) + 0.25 * np.sin(2 * np.pi * 2 * freq * t) + 0.08 * np.sin(2 * np.pi * 3 * freq * t)
    env = np.minimum(1, t / 0.008) * np.exp(-t / 0.5)
    rel = int(0.05 * SR)
    env[-rel:] *= np.linspace(1, 0, rel)
    return vel * y * env


def kick(vel=1.0):
    t = np.arange(int(0.45 * SR)) / SR
    f = 46 + 80 * np.exp(-t / 0.035)
    ph = 2 * np.pi * np.cumsum(f) / SR
    y = np.sin(ph) * np.exp(-t / 0.22)
    click = lp_fft(rng.uniform(-1, 1, len(t)), 2500) * np.exp(-t / 0.004) * 0.35
    return vel * (y + click)


def rim(vel=1.0):
    """A woody rim-shot / cross-stick."""
    t = np.arange(int(0.25 * SR)) / SR
    y = 0.8 * np.sin(2 * np.pi * 410 * t) * np.exp(-t / 0.035) + 0.45 * np.sin(2 * np.pi * 820 * t + 1) * np.exp(-t / 0.02)
    n = hp_fft(rng.uniform(-1, 1, len(t)), 1800) * np.exp(-t / 0.012) * 0.6
    return vel * (y + n)


def brush(vel=1.0):
    """A soft brushed-snare tail under the rim-shot."""
    t = np.arange(int(0.35 * SR)) / SR
    n = lp_fft(hp_fft(rng.uniform(-1, 1, len(t)), 1500), 7000)
    env = np.minimum(1, t / 0.01) * np.exp(-t / 0.11)
    return vel * n * env


def shaker(vel=1.0):
    t = np.arange(int(0.12 * SR)) / SR
    n = hp_fft(rng.uniform(-1, 1, len(t)), 5000)
    env = np.minimum(1, t / 0.012) * np.exp(-t / 0.035)
    return vel * n * env


def tick(vel=1.0):
    """A soft wooden UI tick for the clicks on screen."""
    t = np.arange(int(0.08 * SR)) / SR
    return vel * (np.sin(2 * np.pi * 1900 * t) * np.exp(-t / 0.008) + 0.5 * np.sin(2 * np.pi * 950 * t) * np.exp(-t / 0.012))


def room_ir(seconds=1.4):
    t = np.arange(int(seconds * SR)) / SR
    l = rng.normal(0, 1, len(t)) * np.exp(-t / 0.32)
    r = rng.normal(0, 1, len(t)) * np.exp(-t / 0.32)
    l, r = lp_fft(l, 5000), lp_fft(r, 4600)
    pre = int(0.018 * SR)
    l[:pre] = 0; r[:pre] = 0
    return l / np.abs(l).sum() * 18, r / np.abs(r).sum() * 18


def conv(x, ir):
    n = len(x) + len(ir) - 1
    m = 1 << (n - 1).bit_length()
    return np.fft.irfft(np.fft.rfft(x, m) * np.fft.rfft(ir, m), m)[:len(x)]


# ---------- the arrangement ----------

def build(length, clicks):
    n = int((length + 0.5) * SR)
    dry = np.zeros((2, n))
    send = np.zeros((2, n))

    def add(sig, t, gain=1.0, pan=0.0, rev=0.15):
        i = int(t * SR)
        if i >= n or i < 0:
            return
        sig = sig[: n - i]
        l, r = np.cos((pan + 1) * np.pi / 4), np.sin((pan + 1) * np.pi / 4)
        dry[0, i:i + len(sig)] += sig * gain * l * 1.414
        dry[1, i:i + len(sig)] += sig * gain * r * 1.414
        send[0, i:i + len(sig)] += sig * gain * rev * l
        send[1, i:i + len(sig)] += sig * gain * rev * r

    chords = [  # guitar voicing, bass root, e-piano voicing
        (['C3', 'G3', 'C4', 'E4', 'G4'], 'C2', ['E4', 'G4', 'C5']),
        (['G2', 'D3', 'G3', 'B3', 'D4'], 'G1', ['D4', 'G4', 'B4']),
        (['A2', 'E3', 'A3', 'C4', 'E4'], 'A1', ['C4', 'E4', 'A4']),
        (['F2', 'C3', 'F3', 'A3', 'C4'], 'F1', ['C4', 'F4', 'A4']),
    ]
    hook = [  # marimba, 8ths per bar (None = rest)
        ['E5', None, 'G5', None, 'A5', 'G5', 'E5', None],
        ['D5', None, 'G5', None, 'B4', None, 'D5', None],
        ['C5', None, 'E5', None, 'A5', 'G5', 'E5', None],
        ['F5', None, 'E5', None, 'C5', None, 'A4', None],
        ['E5', None, 'G5', None, 'C6', None, 'B5', 'G5'],
        ['D5', None, 'B4', None, 'D5', 'G5', None, None],
        ['C5', None, 'E5', 'A5', None, 'G5', 'E5', None],
        ['F5', None, 'A5', None, 'G5', None, 'E5', 'D5'],
    ]
    bar = 4 * BEAT
    swing = 0.06 * BEAT
    bars = int(np.ceil(length / bar)) + 1
    end_bar = int(length // bar)  # the bar the video ends in: only a last chord there
    strum = [(0, 1.0, 'D'), (1, 0.55, 'D'), (1.5, 0.45, 'U'), (2.5, 0.5, 'U'), (3, 0.65, 'D'), (3.5, 0.45, 'U')]

    for b in range(bars):
        t0 = b * bar
        if t0 > length:
            break
        g, root, ep = chords[b % 4]
        last = b >= end_bar
        intro = b == 0
        # guitar strums
        pattern = [(0, 1.0, 'D')] if last else strum if not intro else [(0, 0.8, 'D'), (2, 0.5, 'D'), (3, 0.45, 'D'), (3.5, 0.4, 'U')]
        for beat, vel, way in pattern:
            notes = g if way == 'D' else list(reversed(g[1:]))
            for k, name in enumerate(notes):
                dt = k * (0.011 if way == 'D' else 0.008)
                sw = swing if (beat % 1) else 0
                dur = (3.2 if last else 1.3)
                add(pluck(midi(nn(name)), dur, bright=0.35 + 0.2 * vel), t0 + beat * BEAT + sw + dt, 0.16 * vel, pan=-0.25 + 0.12 * k, rev=0.25)
        # electric piano bed (quiet)
        for name in ep:
            add(epiano(midi(nn(name)), bar * (1.6 if last else 1.02)), t0, 0.045, pan=0.3, rev=0.4)
        if intro:
            # intro: marimba arpeggio + shaker only
            for k, name in enumerate(['C5', 'E5', 'G5', 'C6', 'G5', 'E5', 'D5', 'E5']):
                add(marimba(midi(nn(name))), t0 + k * BEAT / 2 + (swing if k % 2 else 0), 0.2 * (0.7 + 0.3 * (k % 2 == 0)), pan=0.2, rev=0.3)
            for k in range(8):
                add(shaker(), t0 + k * BEAT / 2 + (swing if k % 2 else 0), 0.05 if k % 2 else 0.035, pan=0.45, rev=0.1)
            continue
        if last:
            add(marimba(midi(nn('C6')), 2.5), t0, 0.2, pan=0.2, rev=0.45)
            add(marimba(midi(nn('E5')), 2.5), t0 + 0.01, 0.14, pan=0.2, rev=0.45)
            add(bass(midi(nn(root)), 2.0), t0, 0.18, rev=0.0)
            add(kick(0.8), t0, 0.38, rev=0.03)
            continue
        # bass: root on 1, the fifth/root on the and of 2, root on 4
        for beat, dur, step in [(0, 1.3, 0), (1.5, 0.45, 7), (3, 0.9, 0)]:
            add(bass(midi(nn(root) + step), dur), t0 + beat * BEAT + (swing if beat % 1 else 0), 0.13, rev=0.0)
        # drums
        for beat, vel in [(0, 1.0), (1.5, 0.55), (2, 0.85)]:
            add(kick(vel), t0 + beat * BEAT + (swing if beat % 1 else 0), 0.27, rev=0.03)
        for beat in (1, 3):
            add(rim(), t0 + beat * BEAT, 0.16, pan=-0.1, rev=0.2)
            add(brush(), t0 + beat * BEAT, 0.07, pan=-0.1, rev=0.25)
        add(rim(0.5), t0 + 3.75 * BEAT, 0.07, pan=-0.1, rev=0.2)  # a ghost note before the next bar
        for k in range(8):
            add(shaker(), t0 + k * BEAT / 2 + (swing if k % 2 else 0), 0.055 if k % 2 else 0.035, pan=0.45, rev=0.1)
        # hook
        line = hook[(b - 1) % len(hook)]
        for k, name in enumerate(line):
            if name:
                add(marimba(midi(nn(name))), t0 + k * BEAT / 2 + (swing if k % 2 else 0), 0.19, pan=0.2, rev=0.3)

    for c in clicks:
        add(tick(), c, 0.07, pan=0.0, rev=0.1)

    ir = room_ir()
    wet = np.stack([conv(send[0], ir[0]), conv(send[1], ir[1])])
    mix = dry + wet
    # less bass: a gentle high-pass, and a soft top
    mix = np.stack([lp_fft(hp_fft(ch, 85), 11000, 1) for ch in mix])
    # fades: in over the title, out at the end
    t = np.arange(n) / SR
    fade = np.minimum(1, t / 0.25) * np.clip((length + 0.05 - t) / 1.0, 0, 1)
    mix *= fade
    # gentle bus saturation for glue
    peak = np.abs(mix).max()
    mix = np.tanh(mix / peak * 1.2) / np.tanh(1.2)
    return mix[:, : int(length * SR)]


def write_wav(path, x):
    x = np.clip(x, -1, 1)
    data = (x.T * 32767).astype('<i2').tobytes()
    with wave.open(path, 'wb') as w:
        w.setnchannels(2); w.setsampwidth(2); w.setframerate(SR); w.writeframes(data)


FFMPEG = os.environ.get('FFMPEG') or shutil.which('ffmpeg') or 'ffmpeg'


def loudness(path):
    out = subprocess.run([FFMPEG, '-hide_banner', '-nostats', '-i', path, '-af', 'ebur128=peak=true', '-f', 'null', '-'],
                         capture_output=True, text=True).stderr
    summ = out[out.rfind('Summary:'):]
    i = float(summ.split('I:')[1].split('LUFS')[0])
    tp = float(summ.split('Peak:')[1].split('dBFS')[0])
    return i, tp


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('spec')
    ap.add_argument('out')
    ap.add_argument('--lufs', type=float, default=-18.0)
    args = ap.parse_args()
    spec = json.load(open(args.spec))
    mix = build(spec['end'], spec.get('clicks', []))
    write_wav(args.out, mix * 0.5)
    i, tp = loudness(args.out)
    gain = 10 ** ((args.lufs - i) / 20)
    gain = min(gain, 10 ** ((-2.0 - tp) / 20) * 1.0 if tp + 20 * np.log10(gain) > -2 else gain)
    write_wav(args.out, mix * 0.5 * gain)
    print('loudness before %.1f LUFS, after:' % i, loudness(args.out))


if __name__ == '__main__':
    main()
