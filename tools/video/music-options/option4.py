"""Option 4 - Latin / afro-pop percussion, 110 BPM.
C - F - G - F: a syncopated marimba riff, congas in a tumbao (slaps, open tones, low tumba),
16th shaker, son clave (3-2), a soft kick, a light bass and a high-life style picked guitar.
"""
import sys

from common import *

BPM = 110
B = 60 / BPM
S16 = B / 4
BAR = 4 * B
LAST = 8
LEN = LAST * BAR + 2.4

m = Mixer(LEN)
chords = [  # guitar triad (high), bass root
    (['C5', 'E5', 'G5'], 'C3'),
    (['C5', 'F5', 'A5'], 'F2'),
    (['B4', 'D5', 'G5'], 'G2'),
    (['C5', 'F5', 'A5'], 'F2'),
]
# marimba riff in 16ths (syncopated 3+3+2 feel); two bars, repeated
riff = [
    [(0, 'E5'), (3, 'G5'), (6, 'C6'), (8, 'G5'), (10, 'A5'), (12, 'G5'), (14, 'E5')],
    [(0, 'F5'), (3, 'A5'), (6, 'C6'), (8, 'A5'), (11, 'G5'), (14, 'F5')],
    [(0, 'D5'), (3, 'G5'), (6, 'B5'), (8, 'G5'), (10, 'A5'), (12, 'B5'), (14, 'D6')],
    [(0, 'C6'), (3, 'A5'), (6, 'F5'), (8, 'A5'), (11, 'G5'), (13, 'E5'), (14, 'D5')],
]
# tumbao: (16th, stroke, conga pitch)
tumbao = [(0, 'mute', 1.0), (2, 'mute', 1.0), (4, 'slap', 1.0), (6, 'mute', 1.0), (8, 'mute', 1.0),
          (10, 'mute', 1.0), (12, 'open', 1.0), (14, 'open', 1.0)]
clave_pat = [[0, 6, 12], [4, 8]]  # son clave 3-2, in 16ths per bar

for b in range(LAST + 1):
    t0 = b * BAR
    tri, root = chords[b % 4]
    if b == LAST:
        for name in ['C5', 'E5', 'G5', 'C6']:
            m.add(marimba(hz(name), 2.2), t0 + rng.uniform(0, 0.02), 0.2, pan=0.2, rev=0.45)
        m.add(conga('open'), t0, 0.35, pan=-0.3, rev=0.3)
        m.add(conga('low'), t0 + 0.01, 0.3, pan=-0.4, rev=0.3)
        m.add(kick(0.8), t0, 0.26)
        m.add(round_bass(hz('C3'), 1.4), t0, 0.12, rev=0)
        m.add(shaker(), t0, 0.1, pan=0.45)
        continue
    # shaker 16ths throughout (accent on the 'e' and 'a' for the forward lean)
    for s in range(16):
        acc = 1.0 if s % 4 in (1, 3) else 0.55
        m.add(shaker(acc), t0 + s * S16 + (0.008 if s % 2 else 0), 0.5, pan=0.45, rev=0.1, humanize=0.003)
    # congas from the first bar
    for s, stroke, p in tumbao:
        g = {'mute': 0.24, 'slap': 0.42, 'open': 0.34}[stroke]
        m.add(conga(stroke, pitch=p), t0 + s * S16, g, pan=-0.3, rev=0.2)
    if b % 2:
        m.add(conga('low'), t0 + 15 * S16, 0.3, pan=-0.45, rev=0.2)  # low tumba answer
    if b == 0:
        continue
    for s in clave_pat[(b - 1) % 2]:
        m.add(clave(), t0 + s * S16, 0.12, pan=0.25, rev=0.25)
    # soft kick and light bass
    for s, v in [(0, 1.0), (6, 0.6), (8, 0.9)]:
        m.add(kick(v), t0 + s * S16, 0.3, rev=0.02)
    for s, iv, d in [(0, 0, 0.45), (6, 7, 0.25), (10, 12, 0.2), (12, 0, 0.35)]:
        m.add(round_bass(hz(root) * 2 ** (iv / 12), d), t0 + s * S16, 0.11, rev=0)
    # marimba riff from bar 1
    for s, name in riff[(b - 1) % 4]:
        m.add(marimba(hz(name), 0.9), t0 + s * S16, 0.14, pan=0.2, rev=0.3)
        if b >= 5:
            m.add(marimba(hz(name) / 2, 0.9, 0.7), t0 + s * S16 + 0.003, 0.09, pan=0.25, rev=0.3)
    # high-life picked guitar from bar 3: 16th arpeggio on the off-beats
    if b >= 3:
        order = [None, 0, 1, 2, None, 1, 2, 0, None, 0, 1, 2, None, 2, 1, 0]
        for s, k in enumerate(order):
            if k is not None:
                m.add(ks(hz(tri[k]), 0.35, bright=0.6, decay=0.993), t0 + s * S16, 0.09 if s % 2 else 0.07, pan=-0.45, rev=0.25)

mix = m.mixdown(hp_hz=85, presence_db=5.0, fade_out=1.7)
out = sys.argv[1] if len(sys.argv) > 1 else 'option-4.mp3'
print(out, 'LUFS %.1f  TP %.1f' % master(mix, out))
