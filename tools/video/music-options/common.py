"""Shared, self-made instruments and mastering for the 1.7 music options (numpy + ffmpeg only).

Every sound is synthesised here: Karplus-Strong strings, additive piano / marimba / congas,
filtered-noise claps, hats and shakers. No samples, nothing downloaded.
"""
import os
import shutil
import subprocess
import wave

import numpy as np

SR = 44100
FFMPEG = os.environ.get('FFMPEG') or shutil.which('ffmpeg') or 'ffmpeg'
rng = np.random.default_rng(11)

NOTE = {'C': 0, 'D': 2, 'E': 4, 'F': 5, 'G': 7, 'A': 9, 'B': 11}


def midi(n):
    return 440.0 * 2 ** ((n - 69) / 12)


def nn(name):  # 'C4' -> 60, 'F#3' -> 54, 'Bb2' -> 46
    acc = 1 if '#' in name else (-1 if 'b' in name[1:] else 0)
    return 12 * (int(name[-1]) + 1) + NOTE[name[0]] + acc


def hz(name):
    return midi(nn(name))


def T(dur):
    return np.arange(int(dur * SR)) / SR


def noise(n):
    return rng.uniform(-1, 1, n)


# ---------- filters (frequency domain, fine for these lengths) ----------

def lp(x, fc, order=2):
    X = np.fft.rfft(x)
    f = np.fft.rfftfreq(len(x), 1 / SR)
    X *= 1 / np.sqrt(1 + (f / fc) ** (2 * order))
    return np.fft.irfft(X, len(x))


def hp(x, fc, order=2):
    X = np.fft.rfft(x)
    f = np.fft.rfftfreq(len(x), 1 / SR)
    X *= 1 / np.sqrt(1 + (fc / np.maximum(f, 1e-3)) ** (2 * order))
    return np.fft.irfft(X, len(x))


def bp(x, lo, hi, order=2):
    return lp(hp(x, lo, order), hi, order)


def peak_eq(x, fc, gain_db, q=1.0):
    """A bell boost/cut, in the frequency domain."""
    X = np.fft.rfft(x)
    f = np.fft.rfftfreq(len(x), 1 / SR)
    bw = fc / q
    bell = np.exp(-0.5 * ((f - fc) / (bw / 2)) ** 2)
    X *= 10 ** (gain_db * bell / 20)
    return np.fft.irfft(X, len(x))


def low_shelf(x, fc, gain_db):
    """Turn everything below fc down by gain_db (smooth transition): keeps the bass light."""
    X = np.fft.rfft(x)
    f = np.fft.rfftfreq(len(x), 1 / SR)
    w = 1 / (1 + (f / fc) ** 4)
    X *= 10 ** (gain_db * w / 20)
    return np.fft.irfft(X, len(x))


def svf_bandpass(x, fc_curve, q=4.0):
    """Time-varying resonant band-pass (state-variable filter) - the 'wah'. Short signals only."""
    y = np.zeros_like(x)
    low = band = 0.0
    damp = 1.0 / q
    for i in range(len(x)):
        f = 2 * np.sin(np.pi * min(fc_curve[i], SR / 6) / SR)
        high = x[i] - low - damp * band
        band += f * high
        low += f * band
        y[i] = band
    return y


# ---------- strings ----------

def ks(freq, dur, bright=0.5, decay=0.996, pick=None):
    """Karplus-Strong string, vectorised per period."""
    n = int(dur * SR)
    p = max(2, int(round(SR / freq)))
    y = np.zeros(n + p + 1)
    burst = noise(p) if pick is None else pick(p)
    burst = lp(burst, 900 + 7000 * bright)
    y[:p] = burst / (np.abs(burst).max() + 1e-9)
    s = p
    while s < len(y):
        e = min(s + p, len(y))
        prev = y[s - p:e - p]
        prev2 = y[s - p - 1:e - p - 1] if s - p - 1 >= 0 else np.concatenate([[0.0], y[s - p:e - p - 1]])
        y[s:e] = decay * 0.5 * (prev + prev2)
        s = e
    y = y[:n]
    tail = min(n, int(0.03 * SR))
    y[-tail:] *= np.linspace(1, 0, tail)
    return y


def steel(freq, dur, vel=1.0, muted=False):
    """Steel-string acoustic: brighter pick, a body resonance; 'muted' = palm-muted short note."""
    if muted:
        y = ks(freq, min(dur, 0.14), bright=0.45, decay=0.975)
    else:
        y = ks(freq, dur, bright=0.55 + 0.25 * vel, decay=0.9975)
    return vel * y


def chuck(vel=1.0):
    """The percussive 'chk' of a muted strum on 2 and 4."""
    t = T(0.07)
    n = bp(noise(len(t)), 300, 3200) * np.exp(-t / 0.012)
    body = np.sin(2 * np.pi * 180 * t) * np.exp(-t / 0.015) * 0.4
    return vel * (n + body)


def guitar_body(x):
    """Acoustic body colour on a whole guitar bus: low-mid warmth, a little presence."""
    x = peak_eq(x, 220, 2.5, 0.8)
    x = peak_eq(x, 2800, 2.0, 1.0)
    return x


# ---------- keys / mallets ----------

def piano(freq, dur, vel=1.0):
    """Additive piano: slightly stretched partials, faster decay for upper ones, hammer knock."""
    t = T(dur)
    y = np.zeros_like(t)
    B = 0.0004
    for k in range(1, 9):
        fk = freq * k * np.sqrt(1 + B * k * k)
        if fk > 12000:
            break
        amp = (1 / k ** 1.1) * (0.6 + 0.4 * vel)
        dec = 1.6 / (1 + 0.55 * (k - 1)) * (220 / max(freq, 110)) ** 0.3
        y += amp * np.sin(2 * np.pi * fk * t + rng.uniform(0, 6.28)) * (0.75 * np.exp(-t / (dec * 0.25)) + 0.25 * np.exp(-t / dec))
    # two strings a hair apart: a gentle chorus
    y += 0.35 * np.sin(2 * np.pi * freq * 1.0015 * t) * np.exp(-t / 1.2)
    knock = lp(noise(len(t)), 1800) * np.exp(-t / 0.006) * 0.25
    env = np.minimum(1, t / 0.002)
    rel = min(len(t), int(0.08 * SR))
    env[-rel:] *= np.linspace(1, 0, rel)
    return vel * (y + knock) * env


def marimba(freq, dur=1.0, vel=1.0):
    t = T(dur)
    y = (np.sin(2 * np.pi * freq * t) * np.exp(-t / 0.4)
         + 0.35 * np.sin(2 * np.pi * freq * 3.93 * t) * np.exp(-t / 0.06)
         + 0.1 * np.sin(2 * np.pi * freq * 9.2 * t) * np.exp(-t / 0.02))
    mallet = lp(noise(len(t)), 3000) * np.exp(-t / 0.003) * 0.15
    return vel * (y + mallet) * np.minimum(1, t / 0.0015)


# ---------- bass (kept light everywhere) ----------

def pluck_bass(freq, dur, vel=1.0, slap=False):
    """A finger/slap-style bass from a string model, with the thump kept small."""
    y = ks(freq, dur, bright=0.65 if slap else 0.3, decay=0.997)
    t = T(dur)
    if slap:
        y += 0.35 * hp(noise(len(t)), 1500) * np.exp(-t / 0.006)
        y = peak_eq(y, 900, 4, 1.2)  # the 'pop' lives in the mids, not the lows
    return vel * y


def round_bass(freq, dur, vel=1.0):
    t = T(dur)
    y = np.sin(2 * np.pi * freq * t) + 0.35 * np.sin(4 * np.pi * freq * t) + 0.12 * np.sin(6 * np.pi * freq * t)
    env = np.minimum(1, t / 0.006) * np.exp(-t / 0.35)
    rel = min(len(t), int(0.04 * SR))
    env[-rel:] *= np.linspace(1, 0, rel)
    return vel * y * env


# ---------- drums & hand percussion ----------

def kick(vel=1.0, tight=True):
    t = T(0.3 if tight else 0.45)
    f = 58 + 110 * np.exp(-t / 0.025)
    y = np.sin(2 * np.pi * np.cumsum(f) / SR) * np.exp(-t / (0.11 if tight else 0.2))
    beater = bp(noise(len(t)), 1500, 6000) * np.exp(-t / 0.003) * 0.5
    return vel * (y + beater)


def snare(vel=1.0):
    t = T(0.3)
    tone = 0.55 * np.sin(2 * np.pi * 195 * t) * np.exp(-t / 0.04) + 0.25 * np.sin(2 * np.pi * 330 * t) * np.exp(-t / 0.03)
    wires = bp(noise(len(t)), 1800, 9000) * np.exp(-t / 0.09)
    return vel * (tone + 0.8 * wires) * np.minimum(1, t / 0.001)


def clap(vel=1.0):
    """Hand clap: three quick slaps and a short room tail, band-limited like real hands."""
    t = T(0.35)
    env = np.zeros_like(t)
    for d in (0.0, 0.009, 0.019):
        i = int(d * SR)
        env[i:] += np.exp(-(t[i:] - d) / 0.005)
    i = int(0.026 * SR)
    env[i:] += 0.8 * np.exp(-(t[i:] - 0.026) / 0.07)
    y = bp(noise(len(t)), 900, 5200) * env
    y = peak_eq(y, 1400, 4, 1.0)
    return vel * y * 0.7


def stomp(vel=1.0):
    """A foot stomp on a wooden stage: a short low thud + floor boards, no long sub tail."""
    t = T(0.35)
    f = 95 + 60 * np.exp(-t / 0.02)
    thud = np.sin(2 * np.pi * np.cumsum(f) / SR) * np.exp(-t / 0.07)
    boards = lp(noise(len(t)), 1400) * np.exp(-t / 0.035) * 0.9
    knock = np.sin(2 * np.pi * 240 * t) * np.exp(-t / 0.03) * 0.4
    return vel * (thud + boards + knock) * np.minimum(1, t / 0.002)


def hat(vel=1.0, open_=False):
    t = T(0.4 if open_ else 0.09)
    n = hp(noise(len(t)), 6500)
    # a few inharmonic metal partials for 'cymbal' rather than plain hiss
    metal = sum(np.sign(np.sin(2 * np.pi * f * t)) for f in (3140, 4410, 5930, 7650)) * 0.05
    metal = hp(metal, 5000)
    env = np.exp(-t / (0.12 if open_ else 0.022)) * np.minimum(1, t / 0.0008)
    return vel * (n + metal) * env * 0.8


def shaker(vel=1.0):
    t = T(0.11)
    n = bp(noise(len(t)), 4500, 12000)
    env = np.minimum(1, t / 0.01) * np.exp(-t / 0.03)
    return vel * n * env


def tambourine(vel=1.0):
    t = T(0.22)
    jingles = sum(np.sin(2 * np.pi * f * t + rng.uniform(0, 6)) for f in (5200, 6900, 8400, 9800)) * 0.15
    n = hp(noise(len(t)), 6000) * 0.8
    env = np.minimum(1, t / 0.002) * np.exp(-t / 0.06)
    return vel * (n + jingles) * env


def conga(kind='open', vel=1.0, pitch=1.0):
    """Hand drum: open tone, slap, muted tone, low tumba; membrane modes + a skin noise."""
    base = {'open': 330, 'mute': 330, 'slap': 360, 'low': 225, 'bass': 170}[kind] * pitch
    dec = {'open': 0.16, 'mute': 0.04, 'slap': 0.05, 'low': 0.2, 'bass': 0.09}[kind]
    t = T(0.45)
    f = base * (1 + 0.06 * np.exp(-t / 0.015))
    ph = 2 * np.pi * np.cumsum(f) / SR
    y = np.sin(ph) * np.exp(-t / dec) + 0.3 * np.sin(1.59 * ph) * np.exp(-t / (dec * 0.5)) + 0.15 * np.sin(2.14 * ph) * np.exp(-t / (dec * 0.4))
    skin = bp(noise(len(t)), 800, 6000) * np.exp(-t / (0.012 if kind == 'slap' else 0.004))
    y += skin * (1.2 if kind == 'slap' else 0.3)
    return vel * y * np.minimum(1, t / 0.0008)


def clave(vel=1.0):
    t = T(0.12)
    y = np.sin(2 * np.pi * 2450 * t) * np.exp(-t / 0.025) + 0.2 * np.sin(2 * np.pi * 5200 * t) * np.exp(-t / 0.01)
    return vel * y


def roll(t0, beat, mixer, n=8, start_vel=0.3, end_vel=1.0, pan=0.0):
    """A snare build into the next bar."""
    for k in range(n):
        v = start_vel + (end_vel - start_vel) * k / max(1, n - 1)
        mixer.add(snare(v), t0 + k * beat / 4, 0.18, pan=pan, rev=0.25)


# ---------- the mixer & master ----------

def room_ir(seconds=1.2, tau=0.28):
    t = T(seconds)
    l = rng.normal(0, 1, len(t)) * np.exp(-t / tau)
    r = rng.normal(0, 1, len(t)) * np.exp(-t / tau)
    l, r = lp(l, 5500), lp(r, 5000)
    pre = int(0.015 * SR)
    l[:pre] = 0
    r[:pre] = 0
    return l / np.abs(l).sum() * 16, r / np.abs(r).sum() * 16


def conv(x, ir):
    n = len(x) + len(ir) - 1
    m = 1 << (n - 1).bit_length()
    return np.fft.irfft(np.fft.rfft(x, m) * np.fft.rfft(ir, m), m)[:len(x)]


class Mixer:
    def __init__(self, length):
        self.length = length
        self.n = int((length + 1.5) * SR)
        self.dry = np.zeros((2, self.n))
        self.send = np.zeros((2, self.n))
        self.buses = {}

    def add(self, sig, t, gain=1.0, pan=0.0, rev=0.15, bus=None, humanize=0.004):
        t += rng.normal(0, humanize) if humanize else 0  # played, not quantised to the sample
        gain *= 1 + rng.normal(0, 0.05)
        i = int(max(0, t) * SR)
        if i >= self.n:
            return
        sig = sig[: self.n - i]
        l, r = np.cos((pan + 1) * np.pi / 4) * 1.414, np.sin((pan + 1) * np.pi / 4) * 1.414
        if bus is not None:
            b = self.buses.setdefault(bus, [np.zeros((2, self.n)), rev])
            b[0][0, i:i + len(sig)] += sig * gain * l
            b[0][1, i:i + len(sig)] += sig * gain * r
            return
        self.dry[0, i:i + len(sig)] += sig * gain * l
        self.dry[1, i:i + len(sig)] += sig * gain * r
        self.send[0, i:i + len(sig)] += sig * gain * rev * l
        self.send[1, i:i + len(sig)] += sig * gain * rev * r

    def bus_fx(self, bus, fn):
        if bus in self.buses:
            b = self.buses[bus]
            b[0] = np.stack([fn(ch) for ch in b[0]])

    def mixdown(self, hp_hz=80, shelf_db=-4.0, presence_db=0.0, fade_in=0.6, fade_out=1.8):
        for sig, rev in self.buses.values():
            self.dry += sig
            self.send += sig * rev
        ir = room_ir()
        wet = np.stack([conv(self.send[0], ir[0]), conv(self.send[1], ir[1])])
        mix = self.dry + wet
        # not bass-heavy: high-pass, a small dip in the low-mids' mud, soft top
        mix = np.stack([lp(peak_eq(low_shelf(hp(ch, hp_hz, 2), 140, shelf_db), 250, -1.5, 0.9), 13000, 1) for ch in mix])
        if presence_db:
            mix = np.stack([peak_eq(ch, 3200, presence_db, 0.7) for ch in mix])
        t = np.arange(self.n) / SR
        fade = np.minimum(1, t / fade_in) * np.clip((self.length - t) / fade_out, 0, 1)
        mix *= fade
        return mix[:, : int(self.length * SR)]


def limiter(x, ceiling_db=-2.0, release=0.08):
    """Peak limiter on 1 ms blocks with look-ahead and smooth release (no scipy)."""
    c = 10 ** (ceiling_db / 20)
    blk = int(0.001 * SR)
    n = len(x[0])
    nb = int(np.ceil(n / blk))
    pk = np.abs(x).max(axis=0)
    pk = np.pad(pk, (0, nb * blk - n)).reshape(nb, blk).max(axis=1)
    need = np.minimum(1, c / np.maximum(pk, 1e-9))
    la = 3  # look-ahead blocks
    need = np.array([need[max(0, i - 1):i + la + 1].min() for i in range(nb)])
    g = np.empty(nb)
    acc = 1.0
    a = np.exp(-0.001 / release)
    for i in range(nb):
        acc = need[i] if need[i] < acc else a * acc + (1 - a) * need[i]
        acc = min(acc, need[i])
        g[i] = acc
    gs = np.interp(np.arange(n), np.arange(nb) * blk + blk / 2, g)
    return np.clip(x * gs, -c, c)


def write_wav(path, x):
    x = np.clip(x, -1, 1)
    with wave.open(path, 'wb') as w:
        w.setnchannels(2)
        w.setsampwidth(2)
        w.setframerate(SR)
        w.writeframes((x.T * 32767).astype('<i2').tobytes())


def loudness(path):
    out = subprocess.run([FFMPEG, '-hide_banner', '-nostats', '-i', path, '-af', 'ebur128=peak=true', '-f', 'null', '-'],
                         capture_output=True, text=True).stderr
    s = out[out.rfind('Summary:'):]
    return float(s.split('I:')[1].split('LUFS')[0]), float(s.split('Peak:')[1].split('dBFS')[0])


def master(mix, out_mp3, lufs=-16.0, tp_max=-1.2):
    """Bring to the target loudness with a gentle bus glue + limiter, encode MP3 192k, verify."""
    wav = out_mp3[:-4] + '.wav'
    mix = mix / np.abs(mix).max() * 0.5
    mix = np.tanh(mix * 1.6) / np.tanh(0.8)  # light glue
    mix = mix / np.abs(mix).max() * 0.5
    write_wav(wav, mix)
    i, _ = loudness(wav)
    gain = 10 ** ((lufs - i) / 20)
    ceiling = -2.0
    for _ in range(6):
        y = limiter(mix * gain, ceiling)
        write_wav(wav, y)
        subprocess.run([FFMPEG, '-y', '-hide_banner', '-loglevel', 'error', '-i', wav, '-c:a', 'libmp3lame', '-b:a', '192k', out_mp3], check=True)
        i, tp = loudness(out_mp3)
        if abs(i - lufs) <= 0.3 and tp <= tp_max:
            break
        gain *= 10 ** ((lufs - i) / 20)
        if tp > tp_max:
            ceiling -= (tp - tp_max) + 0.2
    return i, tp
