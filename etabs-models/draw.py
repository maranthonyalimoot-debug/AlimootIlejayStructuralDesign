"""Draws a layout sheet (3D view and framing plans) for each .e2k file.

    pip install numpy matplotlib openseespy
    python3 draw.py          # writes <model>.png (all, or the names given)
"""
import glob, os, sys
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
from mpl_toolkits.mplot3d.art3d import Poly3DCollection
from check import read, HERE

INK, SLAB, COL, GIR, BM, WALL = '#1d2433', '#c9d3e0', '#33415c', '#1f5fa8', '#c0702a', '#b3261e'


def signature(m, st):
    return (frozenset((l, a['sec']) for (l, s), a in m['la'].items() if s == st), frozenset((f, m['al'][f, s]) for (f, s) in m['aa'] if s == st), frozenset((w, a['sec']) for (w, s), a in m['wa'].items() if s == st))


def box(ax, m, p, q, z0, z1, w):
    """Vertical or horizontal prism as shaded faces."""
    (x0, y0), (x1, y1) = p, q
    X0, X1 = min(x0, x1) - (w / 2 if x0 == x1 or p == q else 0), max(x0, x1) + (w / 2 if x0 == x1 or p == q else 0)
    Y0, Y1 = min(y0, y1) - (w / 2 if y0 == y1 or p == q else 0), max(y0, y1) + (w / 2 if y0 == y1 or p == q else 0)
    return [([(X0, Y0, z0), (X1, Y0, z0), (X1, Y0, z1), (X0, Y0, z1)], .82), ([(X1, Y0, z0), (X1, Y1, z0), (X1, Y1, z1), (X1, Y0, z1)], .66),
            ([(X0, Y0, z1), (X1, Y0, z1), (X1, Y1, z1), (X0, Y1, z1)], 1.0)]


def view3d(ax, m):
    from matplotlib.colors import to_rgb
    z, el, F, C = 0, {'BASE': 0}, [], []
    for n, h in m['st']: z += h; el[n] = z
    hs = dict(m['st'])
    def add(faces, c):
        for f, k in faces: F.append(f); C.append(tuple(v * k for v in to_rgb(c)))
    for (l, st), a in m['la'].items():
        if (l, st) in m['heads']: continue
        k, p, q = m['ln'][l]; _, b, h = m['fs'][a['sec']]
        if k == 'COLUMN': add(box(ax, m, m['pt'][p], m['pt'][p], el[st] - hs[st], el[st], b), '#8d99ae')
        else: add(box(ax, m, m['pt'][p], m['pt'][q], el[st] - h, el[st], b), '#7fa6d1' if a['sec'][0] == 'G' else '#dba676')
    for (w, st), a in m['wa'].items():
        p, q = m['ar'][w][:2]; add(box(ax, m, m['pt'][p], m['pt'][q], el[st] - hs[st], el[st], m['wt'][a['sec']][1]), '#d98a80')
    for (f, st), (pr, _) in m['aa'].items():
        P = [m['pt'][p] for p in m['ar'][f]]; F.append([(x, y, el[st] + .02) for x, y in P]); C.append(to_rgb('#e4e9f0'))
    ax.add_collection3d(Poly3DCollection(F, facecolors=C, edgecolors=(0, 0, 0, .18), linewidths=.15, clip_on=False))
    xs, ys = zip(*m['pt'].values())
    ax.set_xlim(min(xs), max(xs)); ax.set_ylim(min(ys), max(ys)); ax.set_zlim(0, z)
    ax.set_box_aspect((max(xs) - min(xs), max(ys) - min(ys), z), zoom=1.3 if (max(ys) - min(ys)) < .75 * (max(xs) - min(xs)) else 1.1) if not m['wa'] else ax.set_box_aspect((max(xs) - min(xs), max(ys) - min(ys), z), zoom=1.05 if z < 1.2 * (max(ys) - min(ys)) or max(xs) - min(xs) > 40 else .95); ax.view_init(24, -58); ax.set_axis_off()


def plan(ax, m, st, title):
    fs = 6.4
    for (f, s) in m['aa']:
        if s != st: continue
        P = [m['pt'][p] for p in m['ar'][f]]; x0, y0 = min(p[0] for p in P), min(p[1] for p in P)
        w, h = max(p[0] for p in P) - x0, max(p[1] for p in P) - y0
        ax.add_patch(Rectangle((x0, y0), w, h, fc='#eef2f7', ec='#b8c2d0', lw=.4))
        ax.text(x0 + w / 2, y0 + h / 2, f"{m['al'][f, s]}\n{m['aa'][f, s][0]}", ha='center', va='center', fontsize=3.4, color='#6a7485', rotation=90 if h > 1.3 * w else 0)
    for (l, s), a in m['la'].items():
        if s != st or (l, s) in m['heads']: continue
        k, p, q = m['ln'][l]; P, Q = m['pt'][p], m['pt'][q]; _, b, h = m['fs'][a['sec']]
        if k == 'COLUMN': ax.add_patch(Rectangle((P[0] - b / 2, P[1] - h / 2), b, h, fc=INK, ec=INK, zorder=5)); continue
        ax.plot([P[0], Q[0]], [P[1], Q[1]], color=GIR if a['sec'][0] == 'G' else BM, lw=1.3 if a['sec'][0] == 'G' else 1, zorder=3)
    done = {}
    for (w, s), a in m['wa'].items():
        if s != st: continue
        P, Q = (m['pt'][p] for p in m['ar'][w][:2]); t = m['wt'][a['sec']][1]
        ax.add_patch(Rectangle((min(P[0], Q[0]) - t / 2, min(P[1], Q[1]) - t / 2), abs(P[0] - Q[0]) + t, abs(P[1] - Q[1]) + t, fc=WALL, ec=WALL, zorder=6))
        done.setdefault(a['pier'], []).extend([P, Q])
    for p, e in done.items():
        x, y = sum(q[0] for q in e) / len(e), sum(q[1] for q in e) / len(e); v = e[0][0] == e[1][0]
        ax.text(x + .75 * v, y + .75 * (not v), p, ha='center', va='center', fontsize=5.2, color=WALL, weight='bold', zorder=7, bbox=dict(boxstyle='square,pad=.1', fc='w', ec='none'))
    xs, ys = zip(*(m['pt'][p] for (l, s) in m['la'] if s == st for p in m['ln'][l][1:]))
    gx, gy = m['gx'], m['gy']; lo, hi = min(min(ys), gy[0][1]), gy[-1][1]; g = max(hi - lo, 12) * .1
    for n, x in gx:
        ax.plot([x, x], [lo - g * .3, hi + g], color='#9aa3b2', lw=.4, ls=(0, (8, 3, 2, 3)), zorder=1)
        ax.text(x, hi + g * 1.35, n, ha='center', va='center', fontsize=fs, bbox=dict(boxstyle='circle,pad=.25', fc='w', ec=INK, lw=.6))
    for n, y in gy:
        ax.plot([gx[0][1] - g, gx[-1][1] + g * .3], [y, y], color='#9aa3b2', lw=.4, ls=(0, (8, 3, 2, 3)), zorder=1)
        ax.text(gx[0][1] - g * 1.35, y, n, ha='center', va='center', fontsize=fs, bbox=dict(boxstyle='circle,pad=.25', fc='w', ec=INK, lw=.6))
    for (_, a), (_, b) in zip(gx, gx[1:]): ax.text((a + b) / 2, hi + g * .75, f'{b - a:.2f}', ha='center', fontsize=5, color=INK)
    for (_, a), (_, b) in zip(gy, gy[1:]): ax.text(gx[0][1] - g * .6, (a + b) / 2, f'{b - a:.2f}', va='center', ha='center', rotation=90, fontsize=5, color=INK)
    used = {}
    for (l, s), a in m['la'].items():
        if s == st and (l, s) not in m['heads']: used.setdefault(m['ln'][l][0] == 'COLUMN' and 'Columns' or {'G': 'Girders', 'B': 'Beams'}[a['sec'][0]], set()).add(a['sec'].split('-')[1].lower().replace('x', ' x '))
    if done: used['Shear walls'] = {f"{m['wt'][a['sec']][1] * 1000:.0f} thick" for (w, s), a in m['wa'].items() if s == st}
    ax.set_title(title, fontsize=9, color=INK, loc='left', weight='bold', pad=2)
    y = lo - g * .75
    for i, (k, c) in enumerate((('Columns', INK), ('Girders', GIR), ('Beams', BM)) + ((('Shear walls', WALL),) if done else ())):
        ax.text(gx[0][1], y - i * g * .62, f'{k}: ' + ', '.join(sorted(used.get(k, []))), fontsize=5.6, color=c, va='top')
    ax.set_xlim(gx[0][1] - g * 2, gx[-1][1] + g); ax.set_ylim(lo - g * 2.9, hi + g * 2); ax.set_aspect('equal'); ax.axis('off')


def storeys(st):
    if len(st) < 8: return ', '.join(f'{n} {h:g} m' for n, h in st)
    g = []
    for n, h in st:
        if g and g[-1][2] == h: g[-1][1] = n
        else: g.append([n, n, h])
    return ', '.join(f'{a} {h:g} m' if a == b else f'{a} to {b} {h:g} m' for a, b, h in g)


def sheet(f):
    m = read(f); name = os.path.basename(f)[:-4]
    title = next(l.split('"')[1] for l in open(f) if l.startswith('  TITLE2'))
    groups = []
    for st, _ in m['st']:
        g = signature(m, st)
        if groups and groups[-1][0] == g: groups[-1][1].append(st)
        else: groups.append((g, [st]))
    rows = (len(groups) + 1) // 2
    ratio = (m['gy'][-1][1] - m['gy'][0][1]) / (m['gx'][-1][1])
    ph = max(3.2, 6.5 * ratio + 1.3)
    fig = plt.figure(figsize=(14, 6.2 + rows * ph)); H = fig.get_figheight()
    fig.text(.03, 1 - .35 / H, f'{name}  {title}', fontsize=17, weight='bold', color=INK, va='center')
    z = sum(h for _, h in m['st'])
    fig.text(.03, 1 - .68 / H, f"{'Reinforced concrete special moment frame with special shear walls (dual system)' if m['wa'] else 'Reinforced concrete moment frame, no shear walls'}.  {m['gx'][-1][1]:g} x {m['gy'][-1][1]:g} m on plan, {z:g} m high.  Storeys: " + storeys(m['st']), fontsize=9.5, color=INK, va='center')
    view3d(fig.add_axes([.03, rows * ph / H, .94, 5.4 / H], projection='3d'), m)
    for i, (_, sts) in enumerate(groups):
        r = i // 2
        ax = fig.add_axes([.02 + .49 * (i % 2), (rows - 1 - r) * ph / H + .01, .47, (ph - .1) / H])
        plan(ax, m, sts[0], (sts[0] if len(sts) == 1 else f'{sts[0]} to {sts[-1]}') + ' framing plan (m)')
    fig.savefig(os.path.join(HERE, name + '.png'), dpi=170, facecolor='w'); plt.close(fig)


if __name__ == '__main__':
    import multiprocessing
    with multiprocessing.Pool(4) as p: p.map(sheet, [os.path.join(HERE, n + '.e2k') for n in sys.argv[1:]] or sorted(glob.glob(os.path.join(HERE, '*.e2k'))))
