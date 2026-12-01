"""The FULL 1.7 video: turns build/rec-full/timeline.json into build/spec-full.json for
render/render_full.py. Same pacing as sample-1.7b (each caption ~2.4-2.6 s, camera settles before
the next move); every feature starts with its title card; times inside a feature are relative to
the moment its laptop rises (`lap`).

    python3 compose/full.py
"""
import json
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REC = os.path.join(ROOT, 'build', 'rec-full')
tl = json.load(open(os.path.join(REC, 'timeline.json')))
K = {k['id']: k for k in tl['keys']}
VW, VH = tl['view']['width'], tl['view']['height']
WHOLE = (VW / 2, VH / 2)
SCREEN_K = 940 / 1280

spec = {'fps': 30, 'rec': 'build/rec-full', 'view': tl['view'], 'frames': [], 'cam': [], 'cursor': [], 'clicks': [],
        'captions': [], 'press': [], 'titles': [], 'sections': []}
B = 0.0          # the current feature's lap
SEC = 0


def R(key, name):
    r = K[key]['rects'][name]
    assert r, f'{key}.{name} missing'
    return r


def centre(r, dx=0.0, dy=0.0):
    return r['x'] + r['w'] / 2 + dx, r['y'] + r['h'] / 2 + dy


def union(*rs):
    x0 = min(r['x'] for r in rs); y0 = min(r['y'] for r in rs)
    x1 = max(r['x'] + r['w'] for r in rs); y1 = max(r['y'] + r['h'] for r in rs)
    return {'x': x0, 'y': y0, 'w': x1 - x0, 'h': y1 - y0}


def fit(r, width=960, height=640, zmin=1.0, zmax=2.5):
    z = min(width / (r['w'] * SCREEN_K), height / (r['h'] * SCREEN_K))
    return max(zmin, min(zmax, z))


def show(t, key=None, frame=None):
    spec['frames'].append({'t': B + t, 'frame': K[key]['frame'] if key else frame})


def clamp(v, lo, hi, mid):
    return mid if lo > hi else max(lo, min(hi, v))


def cam(t, z, fx, fy):
    # Keep the screen filling the frame where the camera is zoomed in: no bezel or background at
    # the sides, and none above the header band (scene y 250) or above the caption (y 1400).
    k = z * SCREEN_K
    fx = clamp(fx, 540 / k, VW - 540 / k, VW / 2)
    fy = clamp(fy, 650 / k, VH - 500 / k, VH / 2)
    spec['cam'].append({'t': B + t, 'z': z, 'fx': fx, 'fy': fy})


def camr(t, r, **kw):
    cam(t, fit(r, **kw), *centre(r))


def cur(t, x, y, lin=False):
    spec['cursor'].append({'t': B + t, 'x': x, 'y': y, 'lin': lin})


def cur_at(t, key):
    c = K[key]['cursor']; cur(t, c['x'], c['y'])


def click(t):
    spec['clicks'].append(B + t)


step = 0


def caption(t0, t1, parts):
    global step
    step += 1
    spec['captions'].append({'t0': B + t0, 't1': B + t1, 'parts': parts, 'step': step, 'sec': SEC})


def drag(t0, t1, frames):
    spec['press'].append([B + t0, B + t1])
    for i, fi in enumerate(frames):
        tt = t0 + (t1 - t0) * (i + 1) / len(frames)
        show(tt, frame=fi)
        c = tl['frames'][fi]['cursor']
        cur(tt, c['x'], c['y'], lin=True)


T = 0.0  # the clock between features


def card(dur, chip, title, sub, short=None):
    global T
    spec['titles'].append({'t0': T, 't1': T + dur, 'chip': chip, 'title': title, 'sub': sub, 'short': short or title})
    T += dur
    return len(spec['titles']) - 1


def feature(chip, title, sub, length, body, short=None):
    """A title card (2.3 s; the laptop rises 0.35 s before it ends), then `length` s of screen."""
    global T, B, SEC, step
    t0 = T
    idx = card(2.3, chip, title, sub, short)
    B = t0 + 1.95
    SEC += 1
    step = 0
    body()
    end = B + length
    spec['sections'].append({'lap': B, 'end': end, 'title': idx})
    T = end - FADE_OVERLAP


FADE_OVERLAP = 0.4  # the next card starts as the screen fades out


# ---------- opening ----------
card(2.5, 'CalGraphSync', 'מה חדש\nבגרסה 1.7', 'גרף תעסוקה, טיוטות ושיבוצים בלוח')
spec['titles'][-1]['t1'] += 0.0


# ---------- 1. occupancy graph ----------
def s1():
    show(0, 's1.events')
    cam(0, 1.0, *WHOLE)
    cam(0.85, 1.0, *WHOLE)
    mode = R('s1.events', 'modeSeg')
    cam(1.75, 2.5, *centre(mode, dx=-150))
    cur(0.75, 700, 560)
    cur_at(1.05, 's1.events')
    cur(1.15, 760, 520)
    cur_at(2.25, 's1.atSwitch')
    click(2.5)
    show(2.55, 's1.occupancy')
    caption(0.75, 3.5, [('מתג חדש בגרף השנתי: ', 0), ('מופעים | תעסוקה', 1)])
    rows = R('s1.occupancy', 'rows')
    cam(2.95, 2.5, *centre(mode, dx=-150))
    cam(3.95, 1.32, *centre(rows, dy=-10))
    caption(3.7, 6.35, [('שורה לכל ', 0), ('מרחב', 1), (' – כל מסגרת בצבע שלה', 0)])
    bar, tip = R('s1.hover', 'bar'), R('s1.hover', 'tip')
    cur(5.65, 760, 520)
    cur_at(6.55, 's1.hover')
    cam(5.75, 1.32, *centre(rows, dy=-10))
    hz = union(bar, tip)
    cam(6.65, 2.4, *centre(hz))
    show(6.55, 's1.hover')
    caption(6.55, 9.1, [('עכבר על שיבוץ – ', 0), ('תאריכים ומספר ימים', 1)])


feature('חדש ב־1.7', 'גרף תעסוקה', 'כל המרחבים, כל השנה – במבט אחד', 9.4, s1)


# ---------- 2. approved plan and drafts ----------
def s2():
    show(0, 's2.approved')
    cur_at(0, 's2.approved')
    note, plan = R('s2.approved', 'note'), R('s2.approved', 'planSeg')
    top = union(note, plan)
    cam(0, 1.25, *centre(R('s2.approved', 'graph')))
    cam(0.9, 1.9, *centre(top, dx=60, dy=10))
    caption(0.7, 3.3, [('התוכנית המאושרת – ', 0), ('קריאה בלבד', 1)])
    cur_at(2.55, 's2.atMine')
    click(2.8)
    show(2.85, 's2.mine')
    bar, hint = R('s2.mine', 'bar'), R('s2.mine', 'hint')
    cam(3.0, 1.9, *centre(top, dx=60, dy=10))
    cam(3.9, 1.75, *centre(union(bar, R('s2.mine', 'planSeg')), dx=120, dy=10))
    caption(3.45, 6.05, [('שינויים עושים ב', 0), ('טיוטה', 1), (' של המסגרת שלך', 0)])
    cur_at(5.55, 's2.atC')
    click(5.85)
    show(5.9, 's2.draftC')
    ro = R('s2.draftC', 'ro')
    cam(5.2, 1.75, *centre(union(bar, R('s2.mine', 'planSeg')), dx=120, dy=10))
    cam(6.5, 2.1, *centre(union(ro, R('s2.draftC', 'planSeg')), dy=10))
    caption(6.2, 8.8, [('טיוטות של אחרים – ', 0), ('רק לצפייה', 1)])


feature('חדש ב־1.7', 'מאושרת וטיוטות', 'התוכנית המאושרת נעולה – משנים בטיוטה', 9.1, s2)


# ---------- 3. new stay with "+" ----------
def s3():
    show(0, 's3.start')
    cur(0, 640, 400)
    plus, row = R('s3.atPlus', 'plus'), R('s3.atPlus', 'row')
    cam(0, 1.3, *centre(R('s3.start', 'rows')))
    cam(1.0, 2.3, plus['x'] + 260, row['y'] - 40)
    caption(0.7, 3.2, [('+', 1), (' בסוף שורה או ברווח – ', 0), ('שיבוץ חדש', 1)])
    cur_at(1.6, 's3.atPlus')
    click(1.85)
    show(1.9, 's3.bubNew')
    bub = R('s3.bubNew', 'bubble')
    cam(2.2, 2.3, plus['x'] + 260, row['y'] - 40)
    cam(2.9, 2.4, *centre(bub, dy=20))
    caption(3.35, 5.8, [('בוחרים ', 0), ('מסגרת פנויה', 1)])
    cur_at(4.35, 's3.atUnit')
    click(4.6)
    show(4.65, 's3.bubLen')
    caption(5.95, 8.4, [('וכמה זמן: ', 0), ('7 שבועות', 1), (' או ', 0), ('4 חודשים', 1)])
    cur_at(6.9, 's3.atLen')
    click(7.15)
    show(7.2, 's3.bubSave')
    bub2 = R('s3.bubSave', 'bubble')
    cam(7.3, 2.4, *centre(bub, dy=20))
    cam(7.9, 2.4, *centre(bub2, dy=20))
    cur_at(8.3, 's3.atSave')
    click(8.55)
    show(8.6, 's3.saved')
    caption(8.55, 11.1, [('שמירה – ', 0), ('והשיבוץ בגרף', 1)])
    nb = R('s3.saved', 'bar')
    cam(8.9, 2.4, *centre(bub2, dy=20))
    cam(9.7, 1.9, nb['x'] + 330, nb['y'] - 60)
    cur(9.4, K['s3.atSave']['cursor']['x'], K['s3.atSave']['cursor']['y'])
    cur_at(10.3, 's3.away')
    show(10.3, 's3.away')


feature('חדש ב־1.7', 'שיבוץ חדש', 'לוחצים +, בוחרים מסגרת וכמה זמן', 11.4, s3)


# ---------- 4. drag in the draft ----------
def s4():
    show(0, 's3.away')
    cur_at(0, 's3.away')
    src, tgt = R('s4.atBar', 'source'), R('s4.atBar', 'target')
    area = union(src, tgt)
    dz = 2.1
    dragc = centre(area, dy=-10)
    cam(0, 1.45, *centre(area, dy=-40))
    cur_at(1.0, 's4.atBar')
    show(1.0, 's4.atBar')
    cam(0.6, 1.45, *centre(area, dy=-40))
    cam(1.3, dz, K['s4.atBar']['cursor']['x'] - 40, dragc[1] + 10)
    caption(0.6, 3.9, [('גוררים שיבוץ אל ', 0), ('החור', 1), (' בשורה אחרת', 0)])
    frames = K['s4.dragged']['dragFrames']
    drag(1.3, 3.8, frames)
    for i, fi in enumerate(frames):
        if i % 6 == 5:
            c = tl['frames'][fi]['cursor']
            cam(1.3 + 2.5 * (i + 1) / len(frames) + 0.25, dz, dragc[0] + (c['x'] - dragc[0]) * 0.85, dragc[1] + 10)
    last = tl['frames'][frames[-1]]['cursor']
    cam(4.0, dz, last['x'], dragc[1] + 10)
    bub = R('s4.confirm', 'bubble')
    show(3.95, 's4.confirm')
    cam(4.65, 2.1, *centre(bub, dy=30))
    cur(3.95, last['x'], last['y'])
    cur(5.0, last['x'], last['y'])
    cur_at(5.6, 's4.atOk')
    click(5.85)
    show(5.9, 's4.done')
    caption(4.1, 6.9, [('אישור – והשיבוץ נכנס ', 0), ('בדיוק לרווח', 1)])
    # past the end of the year
    north, negev = R('s4.atNew', 'north'), R('s4.atNew', 'row')
    pz = 1.55
    px, py = 470, (north['y'] + negev['y'] + negev['h']) / 2
    cam(6.1, 2.1, *centre(bub, dy=30))
    cam(7.0, pz, px, py)
    cur(6.1, K['s4.atOk']['cursor']['x'], K['s4.atOk']['cursor']['y'])
    cur_at(7.4, 's4.atNew')
    show(7.4, 's4.atNew')
    caption(7.15, 10.2, [('אין מקום עד סוף השנה? ', 0), ('השורה באדום', 4)])
    drag(7.75, 9.55, K['s4.past']['dragFrames'])
    show(9.6, 's4.past')
    show(10.25, 's4.cannot')
    cb = R('s4.cannot', 'bubble')
    cam(10.2, pz, px, py)
    cam(10.9, 2.2, *centre(cb, dy=40))
    caption(10.35, 12.9, [('אי אפשר', 4), (' – והשיבוץ חוזר למקומו', 0)])
    pl = tl['frames'][K['s4.past']['dragFrames'][-1]]['cursor']
    cur(10.25, pl['x'], pl['y'])
    cur(11.6, pl['x'], pl['y'])
    cur_at(12.2, 's4.atClose')
    click(12.45)
    show(12.5, 's4.closed')


feature('חדש ב־1.7', 'גרירה בטיוטה', 'מזיזים שיבוץ – והגרף בודק בשבילכם', 13.3, s4)


# ---------- 5. compare ----------
def s5():
    show(0, 's4.closed')
    cur_at(0, 's4.closed')
    btn = R('s5.atCmp', 'btn')
    cam(0, 1.3, *centre(R('s5.cmp', 'rows')))
    cam(0.9, 2.2, btn['x'] + 150, btn['y'] + 40)
    cur_at(1.6, 's5.atCmp')
    click(1.85)
    show(1.9, 's5.cmp')
    caption(0.7, 3.4, [('השוואה למאושרת', 1), (' – מה השתנה בטיוטה', 0)])
    cur(2.4, K['s5.atCmp']['cursor']['x'], K['s5.atCmp']['cursor']['y'])
    cur_at(3.2, 's5.cmp')
    cam(2.3, 2.2, btn['x'] + 150, btn['y'] + 40)
    rows = R('s5.cmp', 'rows')
    cam(3.1, 1.3, *centre(union(rows, R('s5.cmp', 'cmpBar'))))
    added, changed, deleted = R('s5.cmp', 'added'), R('s5.cmp', 'changed'), R('s5.cmp', 'deleted')
    caption(3.6, 6.0, [('שיבוץ חדש – ', 0), ('בירוק', 2)])
    cam(3.9, 1.3, *centre(union(rows, R('s5.cmp', 'cmpBar'))))
    cam(4.5, 2.4, *centre(added))
    caption(6.15, 8.55, [('שיבוץ ששונה – ', 0), ('בכתום', 3)])
    cam(6.2, 2.4, *centre(added))
    cam(6.9, 2.4, *centre(changed, dx=40))
    caption(8.7, 11.1, [('שיבוץ שנמחק – ', 0), ('מקווקו באדום', 4)])
    cam(8.75, 2.4, *centre(changed, dx=40))
    cam(9.45, 2.4, *centre(deleted, dx=60, dy=-20))


feature('חדש ב־1.7', 'השוואה למאושרת', 'רואים בדיוק מה השתנה בטיוטה', 11.4, s5)


# ---------- 6. stays in the monthly calendar ----------
def s6():
    show(0, 's5.cmp')
    cur_at(0, 's5.cmp')
    mb = R('s6.atMonth', 'btn')
    cam(0, 1.2, *WHOLE)
    cam(0.8, 2.2, mb['x'] - 150, mb['y'] + 60)
    cur_at(1.25, 's6.atMonth')
    click(1.5)
    show(1.55, 's6.month')
    caption(0.6, 3.2, [('השיבוצים המאושרים – גם ב', 0), ('לוח החודשי', 1)])
    cal = R('s6.month', 'cal')
    cam(1.9, 2.2, mb['x'] - 150, mb['y'] + 60)
    cam(2.7, 1.1, *centre(cal))
    evt, week = R('s6.month', 'evt'), R('s6.month', 'week')
    focus = union(evt, week)
    caption(3.35, 5.8, [('תחת הקטגוריה ', 0), ('"תעסוקה"', 1)])
    cam(3.5, 1.1, *centre(cal))
    cam(4.3, 1.7, *centre(focus, dx=60, dy=-120))
    cur(2.0, K['s6.atMonth']['cursor']['x'], K['s6.atMonth']['cursor']['y'])
    cur(4.6, 900, 500)
    cur_at(5.6, 's6.atEvt')
    show(5.6, 's6.atEvt')
    click(6.1)
    show(6.15, 's6.details')
    dlg = R('s6.details', 'dialog')
    cam(5.9, 1.7, *centre(focus, dx=60, dy=-120))
    cam(6.7, fit(dlg, width=980, height=800, zmax=2.2), *centre(dlg))
    caption(5.95, 8.4, [('לחיצה – ', 0), ('פרטי השיבוץ', 1)])
    cur_at(7.6, 's6.atOpen')
    click(7.85)
    show(7.9, 's6.opened')
    caption(8.55, 11.2, [('פתח בתעסוקה', 1), (' – ישר לשיבוץ בגרף', 0)])
    ob = R('s6.opened', 'bubble')
    bar = R('s6.opened', 'bar')
    cam(8.0, fit(dlg, width=980, height=800, zmax=2.2), *centre(dlg))
    cam(8.8, 1.8, *centre(union(ob, bar)))
    cur(8.4, K['s6.atOpen']['cursor']['x'], K['s6.atOpen']['cursor']['y'])
    cur_at(9.4, 's6.opened')


feature('חדש ב־1.7', 'שיבוצים בלוח', 'התוכנית המאושרת – גם בלוח החודשי', 11.5, s6)

# ---------- faster ----------
card(2.7, 'גם ב־1.7', 'מהיר יותר', 'טעינה ושמירה מהירות יותר, גרף חלק יותר')
spec['titles'][-1]['hold'] = True    # stays until the closing card covers it

# ---------- closing card ----------
spec['outro'] = {
    't0': T - 0.3,
    't1': T - 0.3 + 8.0,
    'notices': [
        ('⚠️', 'לפני תחילת העדכון תישלח הודעה בקבוצה. העדכון נמשך כ־10 דקות, ובזמן הזה לא להוסיף ולא לשנות מופעים.'),
        ('🔄', 'אחרי העדכון יש לרענן את הדף עם Ctrl+F5 כדי שהגרסה החדשה תיטען.'),
    ],
}
spec['titles'][-1]['t1'] = spec['outro']['t0'] + 0.6
spec['end'] = spec['outro']['t1']

for k in ('frames', 'cam', 'cursor'):
    spec[k].sort(key=lambda f: f['t'])
json.dump(spec, open(os.path.join(ROOT, 'build', 'spec-full.json'), 'w'), ensure_ascii=False, indent=1)
print('length %.2f s' % spec['end'])
for t in spec['titles']:
    print('%6.2f-%6.2f %s' % (t['t0'], t['t1'], t['title'].replace('\n', ' ')))
