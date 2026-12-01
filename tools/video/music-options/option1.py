"""Option 1 - upbeat acoustic pop, 118 BPM.
Driving 16th-note steel-guitar strums (G - D - Em - C), hand claps on 2 and 4, a tight kick,
tambourine, a light finger bass and a plucked high-string hook from bar 5.
"""
import sys

from common import *

BPM = 118
B = 60 / BPM
BAR = 4 * B
LEN = 20.5

m = Mixer(LEN)
chords = [
    (['G2', 'B2', 'D3', 'G3', 'B3', 'G4'], 'G2'),
    (['D3', 'A3', 'D4', 'F#4'], 'D3'),
    (['E2', 'B2', 'E3', 'G3', 'B3', 'E4'], 'E2'),
    (['C3', 'E3', 'G3', 'C4', 'E4'], 'C3'),
]
# 16th strum pattern: (16th index, velocity, down/up, muted 'chk')
strum = [(0, 1.0, 'D'), (2, 0.55, 'D'), (3, 0.5, 'U'), (4, 0.0, 'X'), (6, 0.5, 'U'), (7, 0.55, 'D'),
         (8, 0.85, 'D'), (10, 0.5, 'D'), (11, 0.5, 'U'), (12, 0.0, 'X'), (14, 0.55, 'U'), (15, 0.5, 'U')]
hook = [  # 8ths per bar, from bar 5
    ['D5', None, 'B4', 'D5', None, 'E5', 'D5', None],
    ['A4', None, 'F#4', 'A4', None, 'D5', None, 'A4'],
    ['B4', None, 'G4', 'B4', None, 'E5', 'D5', 'B4'],
    ['C5', None, 'E5', None, 'D5', None, 'B4', None],
]
n_bars = int(LEN // BAR) + 1
for b in range(n_bars):
    t0 = b * BAR
    last = t0 + BAR > LEN - 0.3
    g, root = chords[b % 4]
    pattern = [(0, 1.0, 'D')] if last else strum
    for s16, vel, way in pattern:
        t = t0 + s16 * B / 4
        if way == 'X':
            m.add(chuck(), t, 0.22, pan=-0.2, rev=0.1)
            continue
        notes = g if way == 'D' else list(reversed(g[2:]))
        for k, name in enumerate(notes):
            dur = 2.5 if last else 0.6
            m.add(steel(hz(name), dur, vel), t + k * (0.009 if way == 'D' else 0.007), 0.14 * vel,
                  pan=-0.35 + 0.1 * k, bus='gtr', humanize=0)
        # a second, quieter guitar on the other side for width (doubled strums)
        for k, name in enumerate(notes[:4]):
            m.add(steel(hz(name) * 2, 0.4, vel * 0.7), t + 0.012 + k * 0.008, 0.06 * vel, pan=0.4, bus='gtr', humanize=0)
    if b == 0:
        continue  # intro: guitar alone for one bar
    if last:
        m.add(kick(0.9), t0, 0.5, rev=0.05)
        m.add(clap(), t0, 0.35, rev=0.35)
        m.add(round_bass(hz(root), 1.5), t0, 0.12, rev=0)
        continue
    # drums: tight kick on 1, 2&, 3 (and 4& on even bars), claps 2 and 4
    kicks = [0, 6, 8] + ([14] if b % 2 else [])
    for s in kicks:
        m.add(kick(1.0 if s in (0, 8) else 0.7), t0 + s * B / 4, 0.34, rev=0.03)
    if b >= 2:
        for beat in (1, 3):
            m.add(clap(), t0 + beat * B, 0.42, pan=0.05, rev=0.3)
            m.add(clap(0.6), t0 + beat * B + 0.012, 0.18, pan=-0.3, rev=0.3, humanize=0.002)  # a second pair of hands
        for k in range(8):
            m.add(tambourine(1.0 if k % 2 else 0.6), t0 + k * B / 2, 0.08, pan=0.5, rev=0.15)
    else:
        for beat in (1, 3):
            m.add(snare(0.4), t0 + beat * B, 0.1, rev=0.2)
    # light finger bass following the kick
    for s, d in [(0, 0.7), (6, 0.25), (8, 0.6), (14, 0.25)]:
        m.add(pluck_bass(hz(root), d), t0 + s * B / 4, 0.12, rev=0)
    if b >= 4:
        for k, name in enumerate(hook[(b - 4) % 4]):
            if name:
                m.add(ks(hz(name), 0.7, bright=0.7, decay=0.9985), t0 + k * B / 2, 0.2, pan=0.25, rev=0.3)

m.bus_fx('gtr', guitar_body)
mix = m.mixdown(hp_hz=85)
out = sys.argv[1] if len(sys.argv) > 1 else 'option-1.mp3'
print(out, 'LUFS %.1f  TP %.1f' % master(mix, out))
