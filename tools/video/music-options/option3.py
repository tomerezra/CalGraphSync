"""Option 3 - energetic corporate / stomp, 122 BPM.
C - Am - F - G on a driving 8th-note piano, foot stomps and hand claps, building bar by bar:
piano + one stomp -> stomps on 1 & 3 -> claps on 2 & 4 + shaker -> four-on-the-floor stomp/kick,
doubled claps, tambourine and a piano melody -> a short snare build -> a final hit.
"""
import sys

from common import *

BPM = 122
B = 60 / BPM
BAR = 4 * B
LAST = 9            # the final hit's bar
LEN = LAST * BAR + 2.3

m = Mixer(LEN)
chords = [  # right-hand voicing, left-hand root
    (['E4', 'G4', 'C5'], 'C3'),
    (['E4', 'A4', 'C5'], 'A2'),
    (['F4', 'A4', 'C5'], 'F2'),
    (['D4', 'G4', 'B4'], 'G2'),
]
melody = [  # 8ths, bars 4-7 (an octave-doubled top line)
    ['G5', None, 'E5', 'G5', None, 'C6', None, 'G5'],
    ['A5', None, 'E5', 'A5', None, 'C6', 'B5', 'A5'],
    ['A5', None, 'F5', 'A5', None, 'C6', None, 'A5'],
    ['B5', None, 'G5', 'D6', None, 'B5', 'A5', 'G5'],
]

for b in range(LAST + 1):
    t0 = b * BAR
    rh, lh = chords[b % 4]
    if b == LAST:
        for name in ['C3', 'C4'] + ['E4', 'G4', 'C5', 'E5']:
            m.add(piano(hz(name), 2.6, 0.95), t0, 0.16, pan=-0.1, rev=0.45)
        m.add(stomp(1.0), t0, 0.5, rev=0.4)
        m.add(kick(0.9), t0, 0.28)
        m.add(clap(), t0, 0.4, rev=0.5)
        m.add(tambourine(), t0, 0.12, pan=0.5, rev=0.4)
        continue
    full = b >= 4
    # piano: left hand on 1 and the 'and' of 2, right hand driving 8ths with accents
    for beat in (0, 1.5, 2, 3.5) if full else (0, 2):
        m.add(piano(hz(lh), 0.9, 0.8), t0 + beat * B, 0.1, pan=-0.15, rev=0.25)
        if full:
            m.add(piano(hz(lh) * 2, 0.9, 0.6), t0 + beat * B, 0.08, pan=-0.15, rev=0.25)
    for k in range(8):
        vel = 0.95 if k in (0, 3, 6) else 0.55  # a 3-3-2 accent makes the 8ths push forward
        if b < 2:
            vel *= 0.85
        for name in rh:
            m.add(piano(hz(name), 0.5, vel), t0 + k * B / 2, 0.075 * vel, pan=0.15, rev=0.25)
    # stomps
    stomps = [0] if b == 0 else ([0, 2] if b < 4 else [0, 1, 2, 3])
    for beat in stomps:
        m.add(stomp(1.0 if beat in (0, 2) else 0.85), t0 + beat * B, 0.34, pan=0.0, rev=0.3)
        if full:
            m.add(kick(0.7), t0 + beat * B, 0.18, rev=0.02)
    # claps
    if b >= 2:
        for beat in (1, 3):
            m.add(clap(), t0 + beat * B, 0.52, pan=0.1, rev=0.35)
            if full:
                m.add(clap(0.7), t0 + beat * B + 0.011, 0.25, pan=-0.35, rev=0.4, humanize=0.002)
                m.add(clap(0.6), t0 + beat * B + 0.02, 0.2, pan=0.45, rev=0.4, humanize=0.002)
    if 2 <= b < 4:
        for k in range(8):
            m.add(shaker(1.0 if k % 2 else 0.6), t0 + k * B / 2, 0.08, pan=0.45, rev=0.1)
    if full:
        for k in range(16):
            m.add(tambourine(1.0 if k % 4 == 2 else (0.7 if k % 2 == 0 else 0.4)), t0 + k * B / 4, 0.07, pan=0.5, rev=0.12)
        for k, name in enumerate(melody[(b - 4) % 4]):
            if name:
                m.add(piano(hz(name), 0.8, 0.85), t0 + k * B / 2, 0.11, pan=0.2, rev=0.35)
                m.add(piano(hz(name) / 2, 0.8, 0.7), t0 + k * B / 2, 0.06, pan=0.2, rev=0.35)
    if b == LAST - 1:  # the build: a snare roll over the last beat
        roll(t0 + 3 * B, B, m, n=4, start_vel=0.4, end_vel=1.0)
    if b == 3:
        roll(t0 + 3.5 * B, B, m, n=2, start_vel=0.4, end_vel=0.7)

mix = m.mixdown(hp_hz=95, shelf_db=-5.0, presence_db=6.0, fade_out=1.6)
out = sys.argv[1] if len(sys.argv) > 1 else 'option-3.mp3'
print(out, 'LUFS %.1f  TP %.1f' % master(mix, out))
