"""'Listen' by numbers: loudness, true peak, spectrum balance, beat strength and tempo.

    python3 analyze.py option-1.mp3 option-2.mp3 ...
"""
import subprocess
import sys

import numpy as np

from common import FFMPEG, SR, loudness


def decode(path):
    raw = subprocess.run([FFMPEG, '-v', 'error', '-i', path, '-f', 'f32le', '-ac', '1', '-ar', str(SR), '-'],
                         capture_output=True, check=True).stdout
    return np.frombuffer(raw, np.float32).astype(float)


def bands(x):
    X = np.abs(np.fft.rfft(x)) ** 2
    f = np.fft.rfftfreq(len(x), 1 / SR)
    edges = [(20, 120, 'sub/bass <120'), (120, 500, 'low-mid'), (500, 2000, 'mid'), (2000, 6000, 'presence'), (6000, 20000, 'air')]
    tot = X[(f >= 20)].sum()
    return [(name, 100 * X[(f >= a) & (f < b)].sum() / tot) for a, b, name in edges]


def onset_env(x, hop=512, win=2048):
    n = (len(x) - win) // hop
    w = np.hanning(win)
    frames = np.stack([x[i * hop:i * hop + win] * w for i in range(n)])
    S = np.log1p(100 * np.abs(np.fft.rfft(frames, axis=1)))
    flux = np.maximum(0, np.diff(S, axis=0)).sum(axis=1)
    flux -= np.convolve(flux, np.ones(16) / 16, mode='same')  # remove the slow trend
    return np.maximum(flux, 0), SR / hop


def tempo(env, fps):
    e = env - env.mean()
    ac = np.correlate(e, e, 'full')[len(e) - 1:]
    ac /= ac[0]
    lags = np.arange(len(ac)) / fps
    ok = (lags > 60 / 180) & (lags < 60 / 70)
    # a listener's tempo prior (log-normal around 120 BPM, as in common beat trackers)
    prior = np.exp(-0.5 * (np.log2(np.maximum(lags, 1e-3) / 0.5) / 1.0) ** 2)
    i = np.argmax(np.where(ok, ac * prior, -9))
    bpm = 60 / lags[i]
    # pulse clarity: autocorrelation at the beat period vs the typical value off it
    clarity = ac[i] / (np.abs(ac[ok]).mean() + 1e-9)
    return bpm, ac[i], clarity


def beat_contrast(env, fps, bpm):
    """How much stronger the onsets are on the beat grid than between it (on-grid / off-grid)."""
    period = fps * 60 / bpm
    best = 0
    for ph in np.linspace(0, period, 24, endpoint=False):
        idx = np.arange(ph, len(env) - 1, period).astype(int)
        on = np.mean([env[max(0, i - 1):i + 2].max() for i in idx])
        best = max(best, on)
    return best / (env.mean() + 1e-9)


def flatness(x):
    """Spectral flatness of the whole track's mid band: tonal-synthetic tracks sit very low."""
    X = np.abs(np.fft.rfft(x[: SR * 8])) + 1e-12
    f = np.fft.rfftfreq(SR * 8, 1 / SR)
    m = (f > 300) & (f < 8000)
    return np.exp(np.mean(np.log(X[m]))) / X[m].mean()


for path in sys.argv[1:]:
    x = decode(path)
    i, tp = loudness(path)
    env, fps = onset_env(x)
    bpm, acp, clar = tempo(env, fps)
    print('\n== %s  (%.1f s)' % (path, len(x) / SR))
    print('  loudness %.1f LUFS, true peak %.1f dBFS' % (i, tp))
    print('  spectrum: ' + ', '.join('%s %.0f%%' % b for b in bands(x)))
    print('  tempo %.1f BPM, beat autocorrelation %.2f, pulse clarity %.1f, on-beat/average onset %.1f, flatness %.3f'
          % (bpm, acp, clar, beat_contrast(env, fps, bpm), flatness(x)))
    head, tail = x[: int(0.6 * SR)], x[-int(1.5 * SR):]
    print('  fade-in first 0.1 s rms %.4f vs 0.5-0.6 s %.4f; last 0.1 s rms %.4f'
          % (np.sqrt(np.mean(head[:4410] ** 2)), np.sqrt(np.mean(head[-4410:] ** 2)), np.sqrt(np.mean(tail[-4410:] ** 2))))
