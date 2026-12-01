"""Scene "גרף תעסוקה" (1.7): turns the recording (build/rec-occupancy/timeline.json) into a timed
spec for render.py: which recorded frame shows when, the camera, the cursor, clicks, captions.

    python3 compose/occupancy.py  ->  build/spec-occupancy.json

Pacing (user, after the previous sample: "טיפה יותר איטי, כדי שיהיה זמן גם להסתכל על המסך וגם
לראות מה כתוב"): every action is held about 1.5x a fast promo, each caption stays up long enough
to be read twice (about 2.3-2.6 s), and the camera settles before the next move starts.
"""
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REC = os.path.join(ROOT, 'build', 'rec-occupancy')
sys.path.insert(0, ROOT)

tl = json.load(open(os.path.join(REC, 'timeline.json')))
K = {k['id']: k for k in tl['keys']}


def rect(key, name):
    return K[key]['rects'][name]


def centre(r, dx=0.0, dy=0.0):
    return r['x'] + r['w'] / 2 + dx, r['y'] + r['h'] / 2 + dy


def union(*rs):
    x0 = min(r['x'] for r in rs); y0 = min(r['y'] for r in rs)
    x1 = max(r['x'] + r['w'] for r in rs); y1 = max(r['y'] + r['h'] for r in rs)
    return {'x': x0, 'y': y0, 'w': x1 - x0, 'h': y1 - y0}


SCREEN_K = 940 / 1280  # scene px per screen px at zoom 1


def fit(r, width=960, height=720, zmin=1.0, zmax=2.6):
    """The zoom that shows rect r about `width` x `height` output px."""
    z = min(width / (r['w'] * SCREEN_K), height / (r['h'] * SCREEN_K))
    return max(zmin, min(zmax, z))


spec = {'fps': 30, 'rec': 'build/rec-occupancy', 'view': tl['view'], 'frames': [], 'cam': [], 'cursor': [], 'clicks': [], 'captions': []}
F, CAM, CUR = spec['frames'], spec['cam'], spec['cursor']


def show(t, key=None, frame=None):
    F.append({'t': t, 'frame': K[key]['frame'] if key else frame})


def cam(t, z, fx, fy):
    CAM.append({'t': t, 'z': z, 'fx': fx, 'fy': fy})


def cur(t, x, y, lin=False):
    CUR.append({'t': t, 'x': x, 'y': y, 'lin': lin})


def cur_at(t, key):
    c = K[key]['cursor']; cur(t, c['x'], c['y'])


def caption(t0, t1, parts, step=None):
    spec['captions'].append({'t0': t0, 't1': t1, 'parts': parts, 'step': step})


# ---------- title card ----------
spec['title'] = {'t0': 0.0, 't1': 2.6, 'chip': 'חדש ב־1.7', 'title': 'גרף תעסוקה', 'sub': 'כל המרחבים, כל השנה – במבט אחד'}
spec['laptop_in'] = 2.25            # the laptop rises in from here (0.75 s)

view_w, view_h = tl['view']['width'], tl['view']['height']
whole = (view_w / 2, view_h / 2)

# ---------- 1. the switch "מופעים | תעסוקה" ----------
t = 2.25
show(t, 'events')
cam(t, 1.0, *whole)
cam(3.1, 1.0, *whole)
mode = rect('events', 'modeSeg')
toolbar = rect('events', 'toolbar')
zsw = 2.5
cam(4.0, zsw, *centre(mode, dx=-150))
cur(3.0, 700, 560)
cur_at(3.3, 'events')
cur(3.4, 760, 520)
cur_at(4.5, 'atSwitch')
spec['clicks'].append(4.75)
show(4.8, 'occupancy')
caption(3.0, 5.75, [('מתג חדש בגרף השנתי: ', 0), ('מופעים | תעסוקה', 1)], 1)

# ---------- 2. the occupancy graph ----------
rows = rect('occupancy', 'rows')
cam(5.2, zsw, *centre(mode, dx=-150))
cam(6.2, 1.32, *centre(rows, dy=-10))
caption(5.95, 8.6, [('שורה לכל ', 0), ('מרחב', 1), (' – כל מסגרת בצבע שלה', 0)], 2)

# ---------- 3. hover a stay ----------
bar, tip = rect('hover', 'bar'), rect('hover', 'tip')
cur(7.9, 760, 520)
cur_at(8.8, 'hover')
cam(8.0, 1.32, *centre(rows, dy=-10))
hz = union(bar, tip)
cam(8.9, 2.4, *centre(hz))
show(8.8, 'hover')
caption(8.8, 11.35, [('עכבר על שיבוץ – ', 0), ('תאריכים ומספר ימים', 1)], 3)

# ---------- 4. draft ב' ----------
plan = rect('atDraft', 'planSeg')
btn = rect('atDraft', 'btn')
cam(10.6, 2.4, *centre(hz))
cam(11.5, 2.2, *centre(btn, dx=40))
cur_at(10.5, 'hover')
cur_at(11.45, 'atDraft')
show(11.45, 'atDraft')
spec['clicks'].append(11.7)
show(11.75, 'draft')
src, tgt = rect('atBar', 'source'), rect('atBar', 'target')
drag_area = union(src, tgt, rect('draft', 'bar'))
cam(12.2, 2.2, *centre(btn, dx=40))
cam(13.1, 1.45, *centre(drag_area, dy=-40))
caption(11.55, 13.95, [('עוברים ל', 0), ('טיוטה', 1), (' – שם עושים שינויים', 0)], 4)

# ---------- 5. drag a stay to the gap ----------
cur(13.2, K['atDraft']['cursor']['x'], K['atDraft']['cursor']['y'])
cur_at(14.1, 'atBar')
show(14.1, 'atBar')
drag = K['dragged']['dragFrames']
dz = 2.1
dragc = centre(union(src, tgt), dy=-10)
cam(13.9, 1.45, *centre(drag_area, dy=-40))
cam(14.6, dz, K['atBar']['cursor']['x'] - 40, dragc[1] + 10)
t0, t1 = 14.4, 16.9
spec['press'] = [[t0, t1]]
for i, fi in enumerate(drag):
    tt = t0 + (t1 - t0) * (i + 1) / len(drag)
    show(tt, frame=fi)
    c = tl['frames'][fi]['cursor']
    cur(tt, c['x'], c['y'], lin=True)
    # the camera follows the dragged bar, a little behind it
    if i % 6 == 5:
        cam(tt + 0.25, dz, dragc[0] + (c['x'] - dragc[0]) * 0.85, dragc[1] + 10)
gx = tl['frames'][drag[-1]]['cursor']['x']
cam(17.1, dz, gx, dragc[1] + 10)
caption(14.15, 17.0, [('גוררים שיבוץ אל ', 0), ('החור', 1), (' בשורה אחרת', 0)], 5)

# ---------- 6. confirm ----------
bub = rect('confirm', 'bubble')
show(17.05, 'confirm')
cam(17.2, dz, gx, dragc[1] + 10)
cam(17.9, 2.1, *centre(bub, dy=30))
ok = K['atOk']['cursor']
cur(17.05, tl['frames'][drag[-1]]['cursor']['x'], tl['frames'][drag[-1]]['cursor']['y'])
cur(18.4, tl['frames'][drag[-1]]['cursor']['x'], tl['frames'][drag[-1]]['cursor']['y'])
cur(19.0, ok['x'], ok['y'])
spec['clicks'].append(19.25)
show(19.3, 'done')
caption(17.2, 20.55, [('אישור – והשיבוץ נכנס ', 0), ('בדיוק לרווח', 1)], 6)

# ---------- 7. done ----------
cam(19.5, 2.1, *centre(bub, dy=30))
cam(20.4, 1.5, *centre(union(src, tgt), dy=-30))
cur(19.6, ok['x'], ok['y'])
cur(20.4, ok['x'] + 80, ok['y'] + 200)
spec['outro'] = {'t0': 20.4, 't1': 21.6}
spec['end'] = 21.6

# The title card is 0.3 s shorter than first planned: everything after it moves up.
SHIFT, FROM = 0.3, 2.0
def sh(x):
    return x - SHIFT if x >= FROM else x
for lst in (F, CAM, CUR):
    for k in lst:
        k['t'] = sh(k['t'])
for c in spec['captions']:
    c['t0'], c['t1'] = sh(c['t0']), sh(c['t1'])
spec['clicks'] = [sh(c) for c in spec['clicks']]
spec['press'] = [[sh(a), sh(b)] for a, b in spec['press']]
spec['title']['t1'] -= SHIFT
spec['laptop_in'] -= SHIFT
spec['outro'] = {k: sh(v) for k, v in spec['outro'].items()}
spec['end'] = sh(spec['end'])

F.sort(key=lambda f: f['t'])
CAM.sort(key=lambda c: c['t'])
CUR.sort(key=lambda c: c['t'])
json.dump(spec, open(os.path.join(ROOT, 'build', 'spec-occupancy.json'), 'w'), ensure_ascii=False, indent=1)
print('spec length', spec['end'], 's')
