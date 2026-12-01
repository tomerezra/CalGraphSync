"""Option 2 - funky groove, 108 BPM.
E9 - A13 vamp: wah-style muted guitar chops on the 16ths, a light pluck/slap bass with octave
pops, crisp 16th hi-hats with an open hat, snare with ghost notes, syncopated kick, and a
plucked clav-like riff answering from bar 5.
"""
import sys

from common import *

BPM = 108
B = 60 / BPM
S16 = B / 4
BAR = 4 * B
LEN = 20.5

m = Mixer(LEN)
chop_chords = [['G#3', 'D4', 'F#4', 'B4'], ['G3', 'C#4', 'F#4', 'B4']]  # E9, A13 (upper voicings)
roots = ['E2', 'A2']


def wah_chop(names, dur, vel, sweep_up=True):
    sig = sum(steel(hz(n), dur, vel, muted=True) for n in names)
    t = T(len(sig) / SR)
    a, b = (450, 2200) if sweep_up else (2000, 600)
    curve = a + (b - a) * np.minimum(1, t / (dur * 0.7))
    w = svf_bandpass(sig, curve, q=3.5)
    return 0.7 * w + 0.3 * sig


# guitar: 16th chops; (16th, vel, sweep-up?)
chops = [(1, 0.6, True), (2, 0.9, True), (4, 0.5, False), (6, 0.6, True), (7, 0.5, False), (9, 0.6, True),
         (10, 0.9, True), (12, 0.5, False), (13, 0.7, True), (14, 0.85, True)]
# bass: (16th, interval, dur in 16ths, slap/pop?)
bassline = [(0, 0, 3, True), (3, 0, 1, False), (4, 12, 1, True), (6, 0, 2, False), (8, 10, 1, False),
            (10, 12, 1, True), (11, 7, 2, False), (14, 0, 1, True)]
riff = [(0, 'B4'), (3, 'D5'), (6, 'E5'), (8, 'D5'), (10, 'B4'), (11, 'G4'), (14, 'A4')]

n_bars = int(LEN // BAR) + 1
for b in range(n_bars):
    t0 = b * BAR
    last = t0 + BAR > LEN - 0.3
    ci = (b // 2) % 2 if b < 4 else b % 2  # slower change in the intro, every bar after
    if last:
        m.add(wah_chop(chop_chords[0], 1.2, 1.0), t0, 0.32, pan=-0.3, rev=0.35)
        m.add(pluck_bass(hz('E2'), 1.5, slap=True), t0, 0.13, rev=0)
        m.add(kick(0.9), t0, 0.32)
        m.add(hat(0.8, open_=True), t0, 0.12, pan=0.3, rev=0.3)
        m.add(snare(0.9), t0, 0.2, rev=0.3)
        continue
    for s, vel, up in chops:
        m.add(wah_chop(chop_chords[ci], 0.16, vel, up), t0 + s * S16, 0.2 * vel, pan=-0.35, rev=0.2)
    # hats from bar 1 (the intro has guitar + hats), drums from bar 2
    for s in range(16):
        if s == 14 and b >= 1:
            m.add(hat(0.9, open_=True), t0 + s * S16, 0.12, pan=0.3, rev=0.15)
            continue
        if s == 15 and b >= 1:
            continue
        acc = 1.0 if s % 4 == 0 else (0.75 if s % 2 == 0 else 0.45)
        m.add(hat(acc), t0 + s * S16 + (0.012 if s % 2 else 0), 0.15, pan=0.3, rev=0.08, humanize=0.003)
    if b == 0:
        continue
    for s in (0, 3, 8, 10):
        m.add(kick(1.0 if s in (0, 8) else 0.65), t0 + s * S16, 0.32, rev=0.02)
    if b % 2:
        m.add(kick(0.7), t0 + 15 * S16, 0.24, rev=0.02)
    for s in (4, 12):
        m.add(snare(1.0), t0 + s * S16, 0.38, rev=0.22)
    for s in (6, 9, 15):
        m.add(snare(0.25), t0 + s * S16, 0.08, rev=0.1)  # ghost notes
    root = hz(roots[ci])
    for s, iv, d, slap in bassline:
        m.add(pluck_bass(root * 2 ** (iv / 12), d * S16 + 0.05, slap=slap), t0 + s * S16, 0.13 if slap else 0.11, pan=0.0, rev=0)
    if b >= 4:
        shift = 0 if ci == 0 else 5
        for s, name in riff:
            f = hz(name) * 2 ** (shift / 12)
            m.add(ks(f, 0.22, bright=0.85, decay=0.992), t0 + s * S16, 0.17, pan=0.35, rev=0.2)

mix = m.mixdown(hp_hz=85)
out = sys.argv[1] if len(sys.argv) > 1 else 'option-2.mp3'
print(out, 'LUFS %.1f  TP %.1f' % master(mix, out))
