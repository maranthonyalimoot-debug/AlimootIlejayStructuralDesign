"""Draws each roof: 3D view, frame elevation and purlin plan.   python draw.py"""
import os, math
import numpy as np, matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt
from generate import ROOFS, HERE, analyse
MAIN, WEB, BRACE, PUR = '#1f3a5f', '#6f8fb3', '#2a9d6f', '#c8641b'

for make in ROOFS:
    r = make(); analyse(r); m = r.m.values(); fig = plt.figure(figsize=(15, 10.5)); fig.suptitle(f'{r.name}   {r.title}', fontsize=15, x=.03, ha='left', weight='bold')
    def col(q): return PUR if q['kind'] == 'P' else BRACE if q['sec'].startswith('PIPE') else WEB if q['kind'] == 'W' else MAIN
    ax = fig.add_axes([-.02, .36, .6, .72], projection='3d'); ax.patch.set_alpha(0); ax.view_init(24, -58); P = np.array([p for q in m for p in (q['a'], q['b'])])
    for q in m: ax.plot(*zip(q['a'], q['b']), color=col(q), lw=.9 if q['kind'] in 'PW' else 1.8, clip_on=False)
    ax.set_box_aspect(np.ptp(P, 0) * [1, 1, 1.4], zoom=1.2); ax.set_axis_off(); lo = P.min(0)
    # frame elevation
    ax = fig.add_axes([.56, .56, .42, .34]); ax.set_aspect('equal'); ax.set_axis_off(); xs = sorted({round(p[0], 3) for p, _ in r.hold}); x0 = xs[1]
    for q in m:
        if abs(q['a'][0] - x0) < 1e-3 and abs(q['b'][0] - x0) < 1e-3: ax.plot([q['a'][1], q['b'][1]], [q['a'][2], q['b'][2]], color=col(q), lw=1.2 if q['kind'] == 'W' else 2.4)
    for l in r.lines:
        q = r.m[l['ids'][0]]; c = q['a'][1:] + l['n'][1:] * .18; ax.plot(*c, 's', color=PUR, ms=4)
    ys = sorted({round(p[1], 3) for p, _ in r.hold}); zb = r.hold[0][0][2]; b = zb - .9
    for p, d in r.hold:
        if abs(p[0] - x0) < 1e-3: ax.plot(p[1], p[2] - .12, '^' if d[1] else 'o', color='k', ms=8)
    for a, c in zip(ys, ys[1:]): ax.annotate('', (a, b), (c, b), arrowprops=dict(arrowstyle='<->', lw=.8)); ax.text((a + c) / 2, b + .08, f'{c - a:.2f} m', ha='center', va='bottom', fontsize=10)
    ax.set_ylim(b - .4, P[:, 2].max() + .8); ax.set_xlim(P[:, 1].min() - .5, P[:, 1].max() + .5)
    ax.set_title('Typical frame, purlins as squares', fontsize=11, loc='left')
    # plan
    ax = fig.add_axes([.04, .05, .62, .42]); ax.set_aspect('equal'); ax.set_axis_off()
    for q in m:
        if q['kind'] in ('TC', 'R', 'RB'): ax.plot([q['a'][0], q['b'][0]], [q['a'][1], q['b'][1]], color=MAIN, lw=2)
        if q['kind'] == 'P': ax.plot([q['a'][0] + .06, q['b'][0] - .06], [q['a'][1], q['b'][1]], color=PUR, lw=1.1)
    for l in r.lines:
        for p in l['pieces']:
            a = r.m[p['id']]['a']
            for x in p['rods']: ax.plot(a[0] + x, a[1], '.', color='#555', ms=3.5)
    y0, y1 = P[:, 1].min(), P[:, 1].max(); d = y0 - 1.2
    for a, c in zip(xs, xs[1:]): ax.annotate('', (a, d), (c, d), arrowprops=dict(arrowstyle='<->', lw=.8)); ax.text((a + c) / 2, d + .12, f'{c - a:g} m', ha='center', fontsize=10)
    ax.set_ylim(d - .3, y1 + .3); ax.set_xlim(P[:, 0].min() - .3, P[:, 0].max() + .3)
    ax.set_title('Purlin plan. Dots are sag rods.', fontsize=11, loc='left')
    sec = r.lines[0]['sec']; w = r.loads; step = r.S[1] - r.S[0]; mains = sorted({q['sec'] for q in m if q['kind'] != 'P'})
    t = [('Slope', f'{math.degrees(r.slope):.2f}°'), ('Purlin', sec), ('Purlin spacing on slope', f'{step:.2f} m'), ('Top purlin', f'{(10 if r.name == "ROOF-01" else 7.15) - r.S[-1]:.2f} m below the ridge'), ('Purlin spans', 'simple, 6 m' if r.name == 'ROOF-01' else 'two-span, 0.6 m overhangs'), ('Sag rod rows per span', str(r.rods)), ('Dead + ceiling', f"{w['DEAD']:.2f} + {w['COLL']:.2f} kPa"), ('Roof live', f"{w['LROOF']:.2f} kPa on plan"), ('Wind down / up', f"{w['WINDDN']:.2f} / {w['WINDUP']:.2f} kPa"), *(('Main steel' if not i else '', s) for i, s in enumerate(mains))]
    for i, (a, b_) in enumerate(t): fig.text(.7, .44 - i * .026, a, fontsize=11, color='#555'); fig.text(.985, .44 - i * .026, b_, fontsize=11, ha='right')
    fig.savefig(os.path.join(HERE, r.name + '.png'), dpi=130); plt.close(fig)
