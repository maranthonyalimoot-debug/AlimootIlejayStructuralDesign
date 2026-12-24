"""Independent check of the .e2k files. Reads only the text files, rebuilds each
model in OpenSees and reports mass, periods, base shear, drift, torsion, P-delta
and preliminary member design (NSCP 2015 / ACI 318M-14).

    pip install numpy openseespy
    python3 check.py        # writes spectrum-scale.json and check-results.json

Preliminary: linear, centre-line, no P-delta amplification, no live load
reduction, no wind. ETABS results govern.
"""
import contextlib, glob, io, json, math, multiprocessing, os, re
from collections import defaultdict
import numpy as np
import openseespy.opensees as ops

HERE = os.path.dirname(os.path.abspath(__file__))
CASES = ['DL', 'SDL', 'LLR', 'LLNR', 'LROOF']
NS = 6   # load slices per beam piece


def read(path):
    m = dict(st=[], base=0, mat={}, fs={}, sl={}, pt={}, ln={}, ar={}, la={}, aa={}, fix=set(), ll=[], sets=defaultdict(dict), al={},
             combo=defaultdict(dict), design=set(), seis={}, spec=None, gx=[], gy=[], cover={}, wt={}, wa={}, heads=set())
    for raw in open(path):
        t = [a or b for a, b in re.findall(r'"([^"]*)"|(\S+)', raw)]
        if not t or t[0] == '$': continue
        k = lambda n: t[t.index(n) + 1] if n in t else None
        c = t[0]
        if c == 'STORY' and k('HEIGHT'): m['st'].append((t[1], float(k('HEIGHT'))))
        elif c == 'GRID': m['gx' if k('DIR') == 'X' else 'gy'].append((k('LABEL'), float(k('COORD'))))
        elif c == 'MATERIAL':
            d = m['mat'].setdefault(t[1], {})
            for q in ('WEIGHTPERVOLUME', 'E', 'FC', 'FY'):
                if k(q) and q in t: d[q] = float(k(q))
        elif c == 'FRAMESECTION': m['fs'][t[1]] = (k('MATERIAL'), float(k('B')), float(k('D')))
        elif c == 'SHELLPROP' and k('WALLTHICKNESS'): m['wt'][t[1]] = (k('MATERIAL'), float(k('WALLTHICKNESS')))
        elif c == 'SHELLPROP': m['sl'][t[1]] = (k('MATERIAL'), float(k('SLABTHICKNESS')))
        elif c == 'POINT': m['pt'][t[1]] = (float(t[2]), float(t[3]))
        elif c == 'LINE': m['ln'][t[1]] = (t[2], t[3], t[4])
        elif c == 'AREA': m['ar'][t[1]] = t[4:4 + int(t[3])]
        elif c == 'POINTASSIGN' and k('RESTRAINT'): m['fix'].add(t[1])
        elif c == 'LINEASSIGN':
            m['la'][t[1], t[2]] = dict(sec=k('SECTION'), J=float(k('PROPMODT') or 1), I2=float(k('PROPMODI22') or 1), I3=float(k('PROPMODI33') or 1))
        elif c == 'AREAASSIGN' and k('PIER'): m['wa'][t[1], t[2]] = dict(sec=k('SECTION'), pier=k('PIER'), f=float(k('PROPMODF22') or 1))
        elif c == 'GROUP' and 'IN WALLS' in t[1] and k('LINE'): m['heads'].add((t[3], t[4]))
        elif c == 'AREAASSIGN': m['aa'][t[1], t[2]] = (k('SECTION'), k('DIAPH'))
        elif c == 'LINELOAD': m['ll'].append((t[1], t[2], k('LC'), float(k('FVAL'))))
        elif c == 'SHELLUNIFORMLOADSET': m['sets'][t[1]][k('LOADPAT')] = float(k('VALUE'))
        elif c == 'AREALOAD': m['al'][t[1], t[2]] = t[5]
        elif c == 'SEISMIC' and 'Drift' not in t[1]: m['seis'][t[1]] = dict(dir=k('DIR'), CT=float(k('CT')), Z=float(k('Z')), I=float(k('I')), R=float(k('R')), top=k('TOPSTORY'))
        elif c == 'FUNCTION' and k('CA'): m['spec'] = (float(k('CA')), float(k('CV')))
        elif c == 'COMBO':
            if 'DESIGN' in t: m['design'].add(t[1])
            if k('LOADCASE'): m['combo'][t[1]][k('LOADCASE')] = float(k('SF'))
    m['st'].reverse()
    return m


class An:
    def __init__(s, m):
        s.m = m; s.wind = {}                                            # wind cases are added by forces.py
        s.z = {'BASE': 0.0}
        z = 0
        for n, h in m['st']: z += h; s.z[n] = z
        s.names = [n for n, _ in m['st']]
        s.h = dict(m['st'])
        s.build(); s.loads()

    def build(s):
        m = s.m
        s.node, s.piece, s.err = {}, defaultdict(list), []
        s.el = {}
        nid = lambda st, p: s.node.setdefault((st, p), len(s.node) + 1)
        used = defaultdict(set)
        for (l, st), a in m['la'].items():
            k, p, q = m['ln'][l]
            used[st] |= {p, q}
            if k == 'COLUMN': used[s.below(st)].add(p)
        # shear walls: shell mesh about 1.6 m wide and two rows a storey; mesh points on floor level join the floor beams
        s.shell, s.pier, extra, na = [], {}, {}, 0
        s.wallp = {p for (w, st) in m['wa'] for p in m['ar'][w]}
        for (w, st), a in m['wa'].items():
            p, q = m['ar'][w][:2]; P, Q = np.array(m['pt'][p]), np.array(m['pt'][q]); nx = max(2, round(np.linalg.norm(Q - P) / 1.6))
            row = [p] + [f'{w}~{i}' for i in range(1, nx)] + [q]
            for i in range(1, nx): m['pt'][row[i]] = tuple(P + (Q - P) * i / nx)
            used[st] |= set(row); used[s.below(st)] |= set(row)
            lo, hi = [nid(s.below(st), r) for r in row], [nid(st, r) for r in row]
            mid = [extra.setdefault((st, r), 50000 + len(extra)) for r in row]
            for x, y in ((lo, mid), (mid, hi)):
                for i in range(nx): na += 1; s.shell.append((60000 + na, x[i], x[i + 1], y[i + 1], y[i], a))
            if s.below(st) == 'BASE' and not {p, q} <= m['fix']: s.err.append(f'{w} {st} has no support')
            if s.below(st) != 'BASE' and (w, s.below(st)) not in m['wa']: s.err.append(f'{w} {st} is discontinuous')
            s.pier.setdefault((a['pier'], st), []).append((w, P, Q, [(60000 + na - 2 * nx + 1 + i, lo[i], lo[i + 1]) for i in range(nx)], lo, hi))
        s.extra = extra
        s.wallnames = s.wallp | {w for w, _ in m['wa']}
        s.beams = defaultdict(list)
        n = 0
        for (l, st), a in m['la'].items():
            k, p, q = m['ln'][l]
            if k == 'COLUMN':
                n += 1; s.el[n] = (l, st, nid(s.below(st), p), nid(st, p), a, 'C', 0, s.h[st]); s.piece[l, st].append(n)
                continue
            P, Q = np.array(m['pt'][p]), np.array(m['pt'][q]); L = np.linalg.norm(Q - P); u = (Q - P) / L
            on = sorted((float((np.array(m['pt'][r]) - P) @ u), r) for r in used[st]
                        if abs(u[0] * (m['pt'][r][1] - P[1]) - u[1] * (m['pt'][r][0] - P[0])) < 1e-6 and -1e-6 < (np.array(m['pt'][r]) - P) @ u < L + 1e-6)
            for (d0, r0), (d1, r1) in zip(on, on[1:]):
                n += 1; s.el[n] = (l, st, nid(st, r0), nid(st, r1), a, 'B', d0, d1 - d0); s.piece[l, st].append(n)
                s.beams[st].append((n, m['pt'][r0], m['pt'][r1]))
        s.xy = {v: m['pt'][k[1]] for k, v in s.node.items()}
        # every column must land on a support or on the column below
        for (l, st) in m['la']:
            if m['ln'][l][0] == 'COLUMN':
                b = s.below(st)
                if b == 'BASE' and m['ln'][l][1] not in m['fix']: s.err.append(f'{l} {st} has no support')
                if b != 'BASE' and (l, b) not in m['la']: s.err.append(f'{l} {st} is discontinuous')
        # floating points: connect every joint to a column through beams
        adj = defaultdict(set)
        for e in s.el.values(): adj[e[2]].add(e[3]); adj[e[3]].add(e[2])
        for e in s.shell:
            for x in e[1:5]: adj[x] |= set(e[1:5])
        seen = {v for (st, p), v in s.node.items() if st == 'BASE'}; stack = list(seen)
        while stack:
            for x in adj[stack.pop()] - seen: seen.add(x); stack.append(x)
        if len(seen) != len(s.node) + len(s.extra): s.err.append(f'{len(s.node) + len(s.extra) - len(seen)} joints not connected to the base')

    def below(s, st):
        i = s.names.index(st)
        return s.names[i - 1] if i else 'BASE'

    def loads(s):
        m = s.m
        s.q = defaultdict(lambda: defaultdict(lambda: np.zeros(NS)))   # case, element -> kN/m on each slice
        s.applied = defaultdict(float)
        s.diaph = {}
        for n, (l, st, i, j, a, k, d, L) in s.el.items():
            mat, b, h = m['fs'][a['sec']]
            w = m['mat'][mat]['WEIGHTPERVOLUME'] * b * h
            s.q['DL'][n] += w; s.applied['DL'] += w * L
        for l, st, lc, v in m['ll']:
            for n in s.piece[l, st]: s.q[lc][n] += v; s.applied[lc] += v * s.el[n][7]
        s.pl = defaultdict(float)                                       # wall weight on floor joints
        for (pr, st), panels in s.pier.items():
            for w, P, Q, _, lo, hi in panels:
                mat, t = m['wt'][m['wa'][w, st]['sec']]; W = m['mat'][mat]['WEIGHTPERVOLUME'] * t * np.linalg.norm(Q - P) * s.h[st]
                s.applied['DL'] += W; k = len(lo) - 1
                for r in (lo, hi):
                    for i, n in enumerate(r): s.pl[n] += W / 2 / k * (.5 if i in (0, k) else 1)
        for (f, st), (pr, dn) in m['aa'].items():
            P = [m['pt'][p] for p in m['ar'][f]]
            x0, x1 = min(p[0] for p in P), max(p[0] for p in P); y0, y1 = min(p[1] for p in P), max(p[1] for p in P)
            A = (x1 - x0) * (y1 - y0); r = min(x1 - x0, y1 - y0) / 2
            mat, t = m['sl'][pr]
            w = {'DL': m['mat'][mat]['WEIGHTPERVOLUME'] * t}
            for c, v in m['sets'][m['al'][f, st]].items(): w[c] = w.get(c, 0) + v
            for c, v in w.items(): s.applied[c] += v * A
            got = 0
            for ax, c0, lo, hi in ((0, y0, x0, x1), (0, y1, x0, x1), (1, x0, y0, y1), (1, x1, y0, y1)):
                for n, p, q in s.beams[st]:
                    if abs(p[1 - ax] - c0) > 1e-6 or abs(q[1 - ax] - c0) > 1e-6: continue
                    a, b = p[ax], q[ax]
                    if b <= lo + 1e-6 or a >= hi - 1e-6: continue
                    for i in range(NS):
                        # exact 45-degree tributary width averaged over the slice
                        xs = a + (b - a) * (i + (np.arange(20) + .5) / 20) / NS
                        wd = np.where((xs > lo) & (xs < hi), np.minimum(r, np.minimum(xs - lo, hi - xs)), 0).mean()
                        for c, v in w.items(): s.q[c][n][i] += v * wd
                        got += wd * (b - a) / NS
            if abs(got / A - 1) > .02: s.err.append(f'{f} {st}: beams under the edges carry {got / A:.0%} of the slab')
            s.diaph.setdefault((st, dn), []).append((x0, y0, x1, y1))
        # one diaphragm per joint: nearest slab panel
        s.master = {}
        s.dn = {}
        for (st, p), n in s.node.items():
            if st == 'BASE': continue
            x, y = m['pt'][p]
            best = min((max(a - x, x - c, 0) + max(b - y, y - d, 0), dn) for (t, dn), R in s.diaph.items() if t == st for a, b, c, d in R)
            s.dn[n] = (st, best[1])
        # seismic mass: dead + superimposed dead, columns split half up and half down
        nm = defaultdict(float)
        for c in ('DL', 'SDL'):
            for n, q in s.q[c].items():
                e = s.el[n]; W = q.mean() * e[7]
                f = ((np.arange(NS) + .5) / NS * q).sum() / max(q.sum(), 1e-9)
                nm[e[2]] += W * (1 - f); nm[e[3]] += W * f
        for n, w in s.pl.items(): nm[n] += w
        s.W, s.cm, s.jm = defaultdict(float), {}, {}
        for n, d in s.dn.items(): s.W[d] += nm[n]
        for d in s.W:
            ns = [n for n in s.dn if s.dn[n] == d]
            c = sum(nm[n] * np.array(s.xy[n]) for n in ns) / s.W[d]
            s.cm[d] = c; s.jm[d] = sum(nm[n] * ((np.array(s.xy[n]) - c) ** 2).sum() for n in ns) / 9.81

    def model(s, walls=True):
        m = s.m
        ops.wipe(); ops.model('basic', '-ndm', 3, '-ndf', 6)
        for (st, p), n in s.node.items():
            ops.node(n, *m['pt'][p], s.z[st])
            if st == 'BASE': ops.fix(n, *[1] * 6)
            elif not walls and p.split('~')[0] in s.wallnames: ops.fix(n, 0, 0, 1, 0, 0, 0)   # frame-only model: walls act as props
        if walls:
            for (st, r), n in s.extra.items(): ops.node(n, *m['pt'][r], s.z[st] - s.h[st] / 2)
            tags = {}
            for n, a_, b_, c_, d_, w in s.shell:
                if w['sec'] not in tags:                                # membrane E x modifier, shear G not reduced
                    k = tags[w['sec']] = len(tags) + 1; mat, t = m['wt'][w['sec']]; E = m['mat'][mat]['E']; G = E / 2.4; f = w['f']
                    ops.nDMaterial('ElasticOrthotropic', 2 * k, E * f, E * f, E * f, .2 * f, .2 * f, .2 * f, G, G, G); ops.nDMaterial('PlateFiber', 2 * k + 1, 2 * k)
                    ops.section('LayeredShell', k, 4, *[2 * k + 1, t / 4] * 4)
                ops.element('ShellDKGQ', n, a_, b_, c_, d_, tags[w['sec']])
        s.mn = {}
        for i, d in enumerate(s.W):
            k = 100000 + i; s.mn[d] = k
            ops.node(k, *s.cm[d], s.z[d[0]]); ops.fix(k, 0, 0, 1, 1, 1, 0)
            M = s.W[d] / 9.81; ops.mass(k, M, M, 0, 0, 0, s.jm[d])
            ops.rigidDiaphragm(3, k, *[n for n in s.dn if s.dn[n] == d])
        ops.geomTransf('Linear', 1, 1, 0, 0); ops.geomTransf('Linear', 2, 0, 0, 1)
        for n, (l, st, i, j, a, k, d, L) in s.el.items():
            mat, b, h = m['fs'][a['sec']]; E = m['mat'][mat]['E']; G = E / 2.4
            lo, hi = min(b, h), max(b, h)
            J = hi * lo ** 3 * (1 / 3 - .21 * lo / hi * (1 - lo ** 4 / 12 / hi ** 4))
            if k == 'C':   # vecxz = +X: local y = Y, local z = -X... square columns, so either way
                ops.element('elasticBeamColumn', n, i, j, b * h, E, G, J * a['J'], a['I2'] * h * b ** 3 / 12, a['I3'] * b * h ** 3 / 12, 1)
            else:          # vecxz = +Z: bending under gravity uses Iy
                ops.element('elasticBeamColumn', n, i, j, b * h, E, G, J * a['J'], a['I3'] * b * h ** 3 / 12, a['I2'] * h * b ** 3 / 12, 2)

    def flex(s):
        """All floor modes from the flexibility of the rigid diaphragms (mass sits only on them)."""
        ks = [(k, j) for k in s.mn.values() for j in (0, 1, 5)]
        ms = np.sqrt([x for d in s.mn for x in (s.W[d] / 9.81, s.W[d] / 9.81, s.jm[d])]); Fl = []
        for i, (k, j) in enumerate(ks):
            ops.wipeAnalysis(); ops.reset(); ops.timeSeries('Linear', i + 1); ops.pattern('Plain', i + 1, i + 1); ops.load(k, *[1e3 * (q == j) for q in range(6)])
            ops.constraints('Transformation'); ops.numberer('RCM'); ops.system('UmfPack'); ops.algorithm('Linear'); ops.integrator('LoadControl', 1); ops.analysis('Static')
            assert ops.analyze(1) == 0
            Fl.append([ops.nodeDisp(a, b + 1) / 1e3 for a, b in ks]); ops.remove('loadPattern', i + 1); ops.remove('timeSeries', i + 1); ops.setTime(0)
        Fl = np.array(Fl); assert abs(Fl - Fl.T).max() < 1e-6 * abs(Fl).max()
        w, v = np.linalg.eigh(Fl * np.outer(ms, ms)); w, v = w[::-1][:24], v[:, ::-1][:, :24]     # 24 modes, as in the .e2k file
        return 1 / w, v / ms[:, None]

    def solve(s):
        s.model()
        nm = 3 * len(s.W)
        ops.constraints('Transformation'); ops.numberer('RCM'); ops.system('UmfPack')
        if s.shell: lam, vec = s.flex()
        else:
            lam = ops.eigen('-fullGenLapack', nm) if nm <= 21 else ops.eigen(min(nm - 1, 24)); vec = None
        s.T = [2 * math.pi / math.sqrt(x) for x in lam]
        Mt = sum(s.W.values()) / 9.81
        s.modes = []
        for i in range(len(lam)):
            g = [0, 0, 0]; M = 0
            for r, (d, k) in enumerate(s.mn.items()):
                v = [ops.nodeEigenvector(k, i + 1, c) for c in (1, 2, 6)] if vec is None else vec[3 * r:3 * r + 3, i]; ma = s.W[d] / 9.81
                g[0] += ma * v[0]; g[1] += ma * v[1]; g[2] += s.jm[d] * v[2]
                M += ma * (v[0] ** 2 + v[1] ** 2) + s.jm[d] * v[2] ** 2
            s.modes.append((g[0] ** 2 / M / Mt, g[1] ** 2 / M / Mt, g[2] ** 2 / M / sum(s.jm.values())))
        s.seismic()
        s.F, s.D, s.R, s.P, s.PF, s.RN = {}, {}, {}, {}, {}, {}
        s.run(CASES + list(s.eq) + list(s.wind))
        if s.shell:                                                     # dual system: frame alone under 25% of the base shear
            s.model(False); s.run(list(s.eq), .25)

    def run(s, cases, k25=0):
        for i, c in enumerate(cases):
            ops.wipeAnalysis(); ops.reset(); ops.timeSeries('Linear', i + 1); ops.pattern('Plain', i + 1, i + 1)
            if c in s.eq or c in s.wind:
                for d, (fx, fy, mz) in (s.eq.get(c) or s.wind[c]).items(): ops.load(s.mn[d], *[v * (k25 or 1) for v in (fx, fy, 0, 0, 0, mz)])
            else:
                if c == 'DL':
                    for n, w in s.pl.items(): ops.load(n, 0, 0, -w, 0, 0, 0)
                for n, q in s.q[c].items():
                    e = s.el[n]
                    if e[5] == 'C': ops.eleLoad('-ele', n, '-type', '-beamUniform', 0, 0, -q[0]); continue
                    for r in range(NS):
                        if q[r]: ops.eleLoad('-ele', n, '-type', '-beamPoint', 0, -q[r] * e[7] / NS, (r + .5) / NS)
            ops.constraints('Transformation'); ops.numberer('RCM'); ops.system('UmfPack'); ops.test('NormUnbalance', 1e-3, 2)
            ops.algorithm('Linear'); ops.integrator('LoadControl', 1); ops.analysis('Static')
            assert ops.analyze(1) == 0
            if not k25:
                s.P[c] = {}
                for key, panels in s.pier.items():                      # P (compression +), V and M in the plane of the wall at the storey foot
                    ends = [x for w in panels for x in (w[1], w[2])]; u = panels[0][2] - panels[0][1]; u = u / np.linalg.norm(u)
                    o = (min(e @ u for e in ends) + max(e @ u for e in ends)) / 2; T = np.zeros(3)
                    for w in panels:
                        for e, a, b in w[3]:
                            f = ops.eleForce(e)
                            for j, n in enumerate((a, b)):
                                r = f[6 * j:6 * j + 6]; T += (r[2], r[0] * u[0] + r[1] * u[1], r[2] * (np.array(s.xy[n]) @ u - o) + r[3] * u[1] - r[4] * u[0])
                    s.P[c][key] = T
                    s.PF[c, key] = s.section(c, key, panels, u)
            s.F['25' * bool(k25) + c] = {n: np.array(ops.eleResponse(n, 'localForce')) for n in s.el}
            if not k25: s.D[c] = {n: np.array(ops.nodeDisp(n)) for n in s.node.values()}
            ops.reactions()
            if not k25:
                s.RN[c] = {p: np.array(ops.nodeReaction(n)) for (st, p), n in s.node.items() if st == 'BASE'}; s.R[c] = sum(s.RN[c].values())
            ops.remove('loadPattern', i + 1); ops.remove('timeSeries', i + 1); ops.setTime(0)

    def section(s, c, key, panels, u):
        """Pier forces (bottom, top) as ETABS reports them: P, V2, V3, T, M2, M3; axis 2 along the wall, tension positive."""
        ends = [x for w in panels for x in (w[1], w[2])]; o = u * (min(e @ u for e in ends) + max(e @ u for e in ends)) / 2 + ends[0] - u * (ends[0] @ u)
        a2, a3 = np.array([*u, 0]), np.array([-u[1], u[0], 0]); out = []
        for top in (0, 1):
            F, M = np.zeros(3), np.zeros(3)
            for w in panels:
                nx = len(w[3])
                for i, (e, _, _) in enumerate(w[3]):
                    f = np.array(ops.eleForce(e + nx * top))
                    for j, n in ((3, w[5][i]), (2, w[5][i + 1])) if top else ((0, w[4][i]), (1, w[4][i + 1])):
                        r = f[6 * j:6 * j + 6] * (1 if top else -1); F += r[:3]; M += r[3:] + np.cross([*(np.array(s.xy[n]) - o), 0], r[:3])
            if c == 'DL':                                               # weight is lumped at the floors: put it back along the storey
                for w in panels:
                    mat, t = s.m['wt'][s.m['wa'][w[0], key[1]]['sec']]; F[2] += (1 if top else -1) * s.m['mat'][mat]['WEIGHTPERVOLUME'] * t * np.linalg.norm(w[2] - w[1]) * s.h[key[1]] / 2
            out.append([F[2], F @ a2, F @ a3, M[2], -M @ a2, M @ a3])
        return np.array(out)

    def seismic(s):
        e = next(iter(s.m['seis'].values())); Ca, Cv = s.m['spec']
        H = s.z[e['top']]; s.W0 = sum(s.W.values()); s.Ta = e['CT'] * (H / .3048) ** .75
        s.V, s.Tuse, s.eq, s.dynV = {}, {}, {}, {}
        for ax, dr in enumerate('XY'):
            Tm = s.T[max(range(len(s.T)), key=lambda i: s.modes[i][ax])]
            T = min(Tm, 1.3 * s.Ta)
            C = min(Cv * e['I'] / e['R'] / T, 2.5 * Ca * e['I'] / e['R'])
            C = max(C, .11 * Ca * e['I'], .8 * e['Z'] * 1.0 * e['I'] / e['R'])
            V = C * s.W0; s.V[dr] = V; s.Tuse[dr] = (Tm, T)
            Ft = 0 if T <= .7 else min(.07 * T * V, .25 * V)
            sw = sum(w * s.z[d[0]] for d, w in s.W.items())
            topw = sum(w for d, w in s.W.items() if d[0] == e['top'])
            for i, sg in ((1, 0), (2, 1), (3, -1)):
                c = {}
                for d, w in s.W.items():
                    f = (V - Ft) * w * s.z[d[0]] / sw + (Ft * w / topw if d[0] == e['top'] else 0)
                    R = s.diaph[d]; lo, hi = (min(r[1 - ax] for r in R), max(r[3 - ax] for r in R))
                    mz = sg * .05 * (hi - lo) * f
                    c[d] = (f, 0, mz) if ax == 0 else (0, f, mz)
                s.eq[f'EQ{dr}{i}'] = c
            # spectrum base shear, CQC
            def Sa(T): Ts = Cv / 2.5 / Ca; return Ca * (1 + 1.5 * T / (.2 * Ts)) if T < .2 * Ts else 2.5 * Ca if T < Ts else Cv / T
            v = [q[ax] * s.W0 * Sa(t) * e['I'] / e['R'] for q, t in zip(s.modes, s.T)]
            z = .05; tot = 0
            for vi, ti in zip(v, s.T):
                for vj, tj in zip(v, s.T):
                    r = min(ti, tj) / max(ti, tj)
                    tot += vi * vj * 8 * z * z * (1 + r) * r ** 1.5 / ((1 - r * r) ** 2 + 4 * z * z * r * (1 + r) ** 2)
            s.dynV[dr] = math.sqrt(tot)

    # ---- results ----
    def drift(s):
        out = []; R = next(iter(s.m['seis'].values()))['R']
        for ax, dr in enumerate('XY'):
            for k, st in enumerate(s.names):
                for dn in {d[1] for d in s.W if d[0] == st}:
                    ds = {}
                    for c in (f'EQ{dr}{i}' for i in (1, 2, 3)):
                        v = [abs(s.D[c][n][ax] - s.D[c][s.node[s.below(st), p]][ax]) for (t, p), n in s.node.items()
                             if t == st and s.dn[n][1] == dn and any(s.m['ln'][l] == ('COLUMN', p, p) for l, q in s.m['la'] if q == st)]
                        ds[c] = (max(v), 2 * max(v) / (max(v) + min(v)))
                    d = max(x[0] for x in ds.values())
                    V = sum(f[ax] for q, f in s.eq[f'EQ{dr}1'].items() if s.names.index(q[0]) >= k)
                    P = sum(w for q, w in s.W.items() if s.names.index(q[0]) >= k) + sum(s.applied[c] for c in ('LLR', 'LLNR')) * (len(s.names) - k) / len(s.names)
                    e = next(iter(s.m['seis'].values())); T = s.Tuse[dr][0]      # drift force: uncapped period, zone 4 minimum kept
                    kd = max(min(s.m['spec'][1] / T, 2.5 * s.m['spec'][0]) * e['I'] / R, .8 * e['Z'] * e['I'] / R) * s.W0 / s.V[dr]
                    out.append(dict(dir=dr, story=st, d=dn, k=V / ds[f'EQ{dr}1'][0], drift=.7 * R * kd * d / s.h[st], tors=max(x[1] for x in ds.values()), theta=P * ds[f'EQ{dr}1'][0] / V / s.h[st], ds=ds[f'EQ{dr}1'][0] / s.h[st]))
        return out

    def comb(s, G, name): return sum(f * G[c] for c, f in s.m['combo'][name].items())


def beam_as(M, b, d, fc, fy):
    R = abs(M) / .9 / (b * d * d * .85 * fc)
    return .85 * fc * b * d * (1 - math.sqrt(1 - 2 * R)) / fy if R < .5 else 9e9


def pm(b, fc, fy, rho, n=5):
    """phi-reduced and nominal P-M points, square tied column, n bars a face."""
    c0 = .0625; k = 4 * (n - 1); ab = rho * b * b / k
    ys = [c0 + (b - 2 * c0) * i / (n - 1) for i in range(n)]; cnt = [n] + [2] * (n - 2) + [n]
    b1 = min(.85, max(.65, .85 - .05 * (fc / 1000 - 28) / 7)); ast = rho * b * b
    P0 = .85 * fc * (b * b - ast) + fy * ast
    out = [(-.9 * fy * ast, 0, -fy * ast, 0)]
    for c in np.concatenate([np.linspace(.03, 1, 60) * b, np.linspace(1.05, 3, 20) * b]):
        a = min(b1 * c, b); P = .85 * fc * a * b; M = P * (b / 2 - a / 2); et = 0
        for y, m in zip(ys, cnt):
            e = .003 * (c - y) / c; f = max(-fy, min(fy, 2e8 * e)) - (.85 * fc if y < a else 0)
            P += f * ab * m; M += f * ab * m * (b / 2 - y); et = -e
        ph = min(.9, max(.65, .65 + .25 * (et - fy / 2e8) / (.005 - fy / 2e8)))
        out.append((min(ph * P, .65 * .8 * P0), ph * M, P, M))
    out.append((.65 * .8 * P0, 0, P0, 0))
    return np.array(out)


def design(a):
    m = a.m; fy = next(v['FY'] for v in m['mat'].values() if 'FY' in v)
    cb = [c for c in m['design'] if all(x in a.F for x in m['combo'][c])]
    ncomb = len(cb)
    if a.shell:
        for c in list(cb):
            if any(x.startswith('EQ') for x in m['combo'][c]): m['combo'][c + '~25'] = {('25' if x.startswith('EQ') else '') + x: f for x, f in m['combo'][c].items()}; cb.append(c + '~25')
    res = dict(beams={}, cols={}, joints={}, scwb={}, combos=ncomb)
    beam_mn, crow = {}, defaultdict(list)
    G = {c: np.array([a.F[c][n] for n in a.el]) for c in a.F}; idx = {n: i for i, n in enumerate(a.el)}
    CB = {c: sum(f * G[x] for x, f in m['combo'][c].items()) for c in cb}
    supp = {(st, p) for (l, st) in m['la'] if m['ln'][l][0] == 'COLUMN' for p in [m['ln'][l][1]]}
    csec = {(m['ln'][l][1], st): m['fs'][v['sec']] for (l, st), v in m['la'].items() if m['ln'][l][0] == 'COLUMN'}
    for (l, st), ps in a.piece.items():
        e0 = a.el[ps[0]]
        if e0[5] == 'C' or (l, st) in m['heads']: continue
        mat, b, h = m['fs'][e0[4]['sec']]; fc = m['mat'][mat]['FC']; d = h - .065
        kind, p, q = m['ln'][l]; L = sum(a.el[n][7] for n in ps)
        half = lambda r: csec[r, st][1] / 2 if (r, st) in csec else 0
        fa, fb = half(p), half(q)
        sup = {'neg0': 0, 'pos0': 0, 'neg1': 0, 'pos1': 0, 'pos': 0, 'neg': 0}; Vm = 0
        for c in cb:
            F = CB[c]
            for n in ps:
                f = F[idx[n]]; _, _, _, _, _, _, x0, Lp = a.el[n]
                qq = sum(k * a.q[x][n] for x, k in m['combo'][c].items() if x in a.q and n in a.q[x])
                for r in range(13):
                    x = Lp * r / 12; X = x0 + x
                    if X < fa - 1e-6 or X > L - fb + 1e-6: continue
                    V, M = f[2], f[4] + f[2] * x                       # local z up, sagging positive with sign below
                    if not np.isscalar(qq):
                        for i in range(NS):
                            s0 = (i + .5) * Lp / NS
                            if s0 < x: V -= qq[i] * Lp / NS; M -= qq[i] * Lp / NS * (x - s0)
                    z = '0' if X < L * .3 else '1' if X > L * .7 else ''
                    if M < 0: sup['neg' + z] = max(sup['neg' + z], -M)
                    else: sup['pos' + z] = max(sup['pos' + z], M)
                    Vm = max(Vm, abs(V))
        amin = max(1.4e3, .25 * math.sqrt(fc / 1000) * 1000) / fy * b * d
        A = {k: max(amin, beam_as(v, b, d, fc, fy)) for k, v in sup.items()}
        smf = all((r, st) in csec or r in a.wallp for r in (p, q)) and e0[4]['sec'][0] == 'G'
        if smf:
            for z in '01': A['pos' + z] = max(A['pos' + z], A['neg' + z] / 2)
        mn = lambda As, f=1: f * fy * As * (d - f * fy * As / 1.7 / fc / b)
        beam_mn[l, st] = {(p, '-'): mn(A['neg0']), (p, '+'): mn(A['pos0']), (q, '-'): mn(A['neg1']), (q, '+'): mn(A['pos1'])}
        ln = L - fa - fb; wg = 0
        for x, k in (('DL', 1.42), ('SDL', 1.42), ('LLR', .5), ('LLNR', 1)):
            wg += k * sum(a.q[x][n].sum() * a.el[n][7] / NS for n in ps if n in a.q[x])
        Ve = Vm
        if smf: Ve = max(max(mn(A['neg0'], 1.25) + mn(A['pos1'], 1.25), mn(A['pos0'], 1.25) + mn(A['neg1'], 1.25)) / ln + wg / 2, Vm)
        vmax = .75 * (.66 * math.sqrt(fc / 1000) * 1000 * b * d)          # steel only when Vc = 0
        res['beams'][l, st] = dict(sec=e0[4]['sec'], rho=max(A.values()) / b / d, shear=Ve / vmax, smf=smf, lnd=ln / d)
        for r, As0, As1 in ((p, A['neg0'], A['pos0']), (q, A['neg1'], A['pos1'])):
            if (r, st) in csec:
                P, Q = np.array(m['pt'][p]), np.array(m['pt'][q]); ax = 0 if abs(P[0] - Q[0]) > abs(P[1] - Q[1]) else 1
                crow[r, st, ax].append((l, As0, As1))
    curves = {}
    rhos = [.01, .0125, .015, .0175, .02, .025, .03, .035, .04, .05, .06]
    crho = {}
    for (l, st), ps in a.piece.items():
        e = a.el[ps[0]]
        if e[5] != 'C': continue
        mat, b, h = m['fs'][e[4]['sec']]; fc = m['mat'][mat]['FC']; Ag = b * h
        P, MX, MY = [], [], []
        for c in cb:
            f = CB[c][idx[ps[0]]]
            for o, sg in ((0, 1), (6, -1)):
                # moments at the beam face, so remove shear x half the beam depth at the top
                P.append(sg * f[o]); red = .25 if o else 0
                MX.append(abs(f[o + 4]) - red * abs(f[2])); MY.append(abs(f[o + 5]) - red * abs(f[1]))
        P, MX, MY = map(np.array, (P, MX, MY)); emin = .015 + .03 * h
        MX = np.maximum(MX, 0); MY = np.maximum(MY, 0)
        big = MX >= MY; MX = np.where(big, np.maximum(MX, P * emin), MX); MY = np.where(~big, np.maximum(MY, P * emin), MY)
        # storey-shear needed by strong column/weak beam handled below
        need = 9
        for r in rhos:
            k = (round(b, 3), fc, r)
            if k not in curves: curves[k] = pm(b, fc, fy, r)
            T = curves[k]; Mo = np.interp(P, T[:, 0], T[:, 1])
            if P.max() < T[-1, 0] and (((MX / np.maximum(Mo, 1e-6)) ** 1.4 + (MY / np.maximum(Mo, 1e-6)) ** 1.4) <= 1).all(): need = r; break
        crho[l, st] = need
        res['cols'][l, st] = dict(sec=e[4]['sec'], rho=need, ax=P.max() / Ag / fc, P=P)
    # strong column / weak beam: extra column steel where 6/5 is not met; joints
    lines = {m['ln'][l][1]: l for l in m['ln'] if m['ln'][l][0] == 'COLUMN'}
    for (p, st, ax), bl in crow.items():
        if st == a.names[-1] or (lines[p], a.names[a.names.index(st) + 1]) not in m['la']: continue
        up = a.names[a.names.index(st) + 1]
        SB = 0
        for sgn in (0, 1):
            t = 0
            for l, _, _ in bl:
                right = m['ln'][l][1] == p
                t += beam_mn[l, st][p, '-' if right == bool(sgn) else '+']
            SB = max(SB, t)
        r = crho[lines[p], st]
        for r in [x for x in rhos if x >= max(crho[lines[p], st], crho[lines[p], up])] or [9]:
            if r == 9: break
            MC = 0
            for s2 in (st, up):
                _, b, h = csec[p, s2]; fc = m['mat'][csec[p, s2][0]]['FC']; k = (round(b, 3), fc, r)
                if k not in curves: curves[k] = pm(b, fc, fy, r)
                T = curves[k]; PP = res['cols'][lines[p], s2]['P']
                MC += min(np.interp(x, T[:, 2], T[:, 3]) for x in (max(PP.min(), 0), min(PP.max(), T[-2, 2])))
            if MC >= 1.2 * SB: break
        else: r = 9
        res['scwb'][p, st, ax] = r
        for s2 in (st, up): res['cols'][lines[p], s2]['rho_scwb'] = max(res['cols'][lines[p], s2].get('rho_scwb', 0), r)
        _, b, h = csec[p, st]; fc = m['mat'][csec[p, st][0]]['FC']
        Vj = 0
        for sgn in (0, 1):
            As = sum(n if (m['ln'][l][1] == p) == bool(sgn) else q for l, n, q in bl)
            Vj = max(Vj, 1.25 * fy * As - SB / a.h[up])
        faces = len(crow.get((p, st, 0), [])) + len(crow.get((p, st, 1), []))
        g = 1.7 if faces == 4 else 1.2 if faces == 3 or len(bl) == 2 else 1.0
        res['joints'][p, st, ax] = Vj / (.85 * g * math.sqrt(fc / 1000) * 1000 * b * h)
    return res


def wall_design(a):
    """Each pier as a rectangle with uniform vertical bars (ACI 318M-14 Ch. 18), forces at the foot of each storey."""
    m = a.m; fy = next(v['FY'] for v in m['mat'].values() if 'FY' in v); out = {}; hw = a.z[a.names[-1]]
    cb = [c for c in m['design'] if all(x in a.P for x in m['combo'][c])]
    du = .7 * next(iter(m['seis'].values()))['R'] * max(max(abs(a.D[f'EQ{d}{i}'][n][ax]) for (st, p), n in a.node.items() if st == a.names[-1]) for ax, d in enumerate('XY') for i in (2, 3)) / hw
    for (p, st), panels in a.pier.items():
        mat, t = m['wt'][m['wa'][panels[0][0], st]['sec']]; fc = m['mat'][mat]['FC']; L = sum(np.linalg.norm(w[2] - w[1]) for w in panels); A = L * t
        F = np.array([sum(f * a.P[x][p, st] for x, f in m['combo'][c].items()) for c in cb]); Pu, Vu, Mu = F[:, 0], abs(F[:, 1]).max(), abs(F[:, 2])
        rfc = math.sqrt(fc / 1000) * 1000; b1 = min(.85, max(.65, .85 - .05 * (fc / 1000 - 28) / 7)); y = (np.arange(40) + .5) / 40 * L
        need = 9
        for r in (.0025, .005, .0075, .01, .0125, .015, .02, .025, .03):
            P0 = .85 * fc * A * (1 - r) + fy * r * A; pts = [(-.9 * fy * r * A, 0, -fy * r * A)]
            for c in np.concatenate([np.linspace(.02, 1, 50), np.linspace(1.1, 3, 12)]) * L:
                q = min(b1 * c, L); e = .003 * (c - y) / c; s = np.clip(2e8 * e, -fy, fy) - .85 * fc * (y < q)
                P = .85 * fc * q * t + s.sum() * r * A / 40; M = .85 * fc * q * t * (L - q) / 2 + (s * (L / 2 - y)).sum() * r * A / 40
                ph = min(.9, max(.65, .65 + .25 * (-e[-1] - fy / 2e8) / (.005 - fy / 2e8))); pts.append((min(ph * P, .52 * P0), ph * M, P))
            T = np.array(pts)
            if Pu.max() < T[:, 0].max() and Pu.min() > T[0, 0] and (Mu <= np.interp(Pu, T[:, 0], T[:, 1])).all():
                need = r; cmax = np.interp(Pu.max(), T[1:, 2], np.concatenate([np.linspace(.02, 1, 50), np.linspace(1.1, 3, 12)]) * L); break
        out[p, st] = dict(L=L, t=t, shear=Vu / (.6 * .66 * rfc * A), rho_h=max(.0025, (Vu / .6 / A - .17 * rfc) / fy), rho_v=need, ax=Pu.max() / A / fc, tens=min(0, Pu.min()) / A,
                          be=need < 9 and cmax > L / (600 * 1.5 * max(du, .005)), V={x: a.P[x][p, st][1] for x in a.eq})
    # share of storey shear in walls, and redundancy factor (UBC 97 1630.1.1, dual system) in the lower two thirds
    red = {}
    for ax, d in enumerate('XY'):
        dirp = [k for k, v in a.pier.items() if abs((v[0][2] - v[0][1])[ax]) > 1e-6]
        r = sh = 0
        for k, st in enumerate(a.names):
            V = sum(f[ax] for q, f in a.eq[f'EQ{d}1'].items() if a.names.index(q[0]) >= k)
            here = [q for q in dirp if q[1] == st]
            if k == 0: sh = abs(sum(out[q]['V'][f'EQ{d}1'] for q in here)) / V
            if a.z[a.below(st)] < hw * 2 / 3: r = max(r, max(abs(out[q]['V'][f'EQ{d}{i}']) / V * min(1, 3.05 / out[q]['L']) for q in here for i in (1, 2, 3)))
        base = sum((x[2] - x[0]) * (x[3] - x[1]) for q, R in a.diaph.items() if q[0] == a.names[0] for x in R)
        red[d] = (sh, .8 * (2 - 6.1 / (r * math.sqrt(base))))
    return out, red


def one(f):
    """Checks one file; returns (name, printed text, scale, results)."""
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        name, sc, r = run(f)
    return name, buf.getvalue(), sc, r


def run(f):
        name = os.path.basename(f)[:-4]
        a = An(read(f)); a.solve(); dr = a.drift(); D = design(a)
        eqerr = max(abs(a.R[c][2] / a.applied[c] - 1) for c in CASES if a.applied[c])
        bs = max(abs(abs(a.R[f'EQ{d}1'][i]) / a.V[d] - 1) for i, d in enumerate('XY'))
        area = sum((x[2] - x[0]) * (x[3] - x[1]) for R in a.diaph.values() for x in R)
        print(f'\n=== {name}  floor area {area:.0f} m2, seismic weight {a.W0:.0f} kN ({a.W0 / area:.1f} kPa)')
        print('  model errors:', a.err or 'none', f'| equilibrium error: gravity {eqerr:.2%}, base shear {bs:.2%}')
        print('  T:', ' '.join(f'{t:.2f}' for t in a.T[:4]), '| Ta %.2f' % a.Ta, '| mass in modes X %.0f%% Y %.0f%%' % tuple(100 * sum(q[i] for q in a.modes) for i in (0, 1)))
        for d in 'XY': print(f'  V{d} = {a.V[d]:.0f} kN ({a.V[d] / a.W0:.3f} W), T {a.Tuse[d][0]:.2f} used {a.Tuse[d][1]:.2f}, spectrum {a.dynV[d]:.0f} kN')
        w = max(dr, key=lambda r: r['drift']); lim = .025 if max(t for t, _ in a.Tuse.values()) < .7 else .02
        print(f"  drift max {w['drift']:.4f} ({w['dir']} {w['story']} {w['d']}), limit {lim}; torsion ratio max {max(r['tors'] for r in dr):.2f}; theta max {max(r['theta'] for r in dr):.3f}")
        for dd in 'XY':
            for dn in sorted({r['d'] for r in dr}):
                K = [r['k'] for r in dr if r['dir'] == dd and r['d'] == dn]
                if len(K) > 1: print(f'    storey stiffness / storey above {dd} {dn}: ' + ' '.join(f'{x / y:.2f}' for x, y in zip(K, K[1:])))
        for sc in sorted({b['sec'] for b in D['beams'].values()}):
            B = [b for b in D['beams'].values() if b['sec'] == sc]; ms = [b['lnd'] for b in B if b['smf']]
            print(f"  {sc:12s} n={len(B):3d} rho max {max(b['rho'] for b in B):.4f}  shear {max(b['shear'] for b in B):.2f}" + (f'  ln/d min {min(ms):.1f}' if ms else ''))
        for sc in sorted({c['sec'] for c in D['cols'].values()}):
            C = [c for c in D['cols'].values() if c['sec'] == sc]
            print(f"  {sc:12s} n={len(C):3d} rho PMM max {max(c['rho'] for c in C)}  with SCWB {max(c.get('rho_scwb', 0) for c in C)}  Pu/Agfc {max(c['ax'] for c in C):.2f}")
        print(f"  joint shear ratio max {max(D['joints'].values()):.2f}, {D['combos']} combinations checked")
        extra = {}
        if a.shell:
            W, red = wall_design(a)
            for t in sorted({w['t'] for w in W.values()}):
                Q = {k: w for k, w in W.items() if w['t'] == t}; mx = lambda q: max(w[q] for w in Q.values())
                print(f"  wall {t * 1000:.0f} n={len(Q)} shear/limit {mx('shear'):.2f}  rho_h {mx('rho_h'):.4f}  rho_v {mx('rho_v')}  Pu/Agfc {mx('ax'):.2f}  tension {min(w['tens'] for w in Q.values()):.0f} kPa  boundary elements in {sum(w['be'] for w in Q.values())}")
            print('  by pier, first storey: ' + '; '.join(f"{p} L{w['L']:g} v{w['shear']:.2f} rv{w['rho_v']}" for (p, st), w in W.items() if st == a.names[0]))
            print('  wall share of base shear ' + ', '.join(f'{d} {s:.0%}, redundancy {r:.2f}' for d, (s, r) in red.items()))
            extra = dict(wall_shear=round(max(w['shear'] for w in W.values()), 2), wall_rho_v=max(w['rho_v'] for w in W.values()), wall_rho_h=round(max(w['rho_h'] for w in W.values()), 4),
                         wall_share={d: round(v[0], 2) for d, v in red.items()}, redundancy={d: round(max(1, v[1]), 2) for d, v in red.items()}, boundary=sorted({f'{p} {st}' for (p, st), w in W.items() if w['be']}))
        sc = {f'SPEC{d}': round(max(1, a.V[d] / a.dynV[d]), 3) for d in 'XY'}
        return name, sc, dict(area=round(area), W=round(a.W0), T=[round(t, 3) for t in a.T[:3]], V={d: round(a.V[d]) for d in 'XY'}, drift=round(w['drift'], 4), drift_limit=lim,
                              gravity={c: round(a.applied[c]) for c in CASES}, tors=round(max(r['tors'] for r in dr), 2),
                              beam_rho=round(max(b['rho'] for b in D['beams'].values()), 4), col_rho=max(max(c['rho'], c.get('rho_scwb', 0)) for c in D['cols'].values()),
                              joint=round(max(D['joints'].values()), 2), errors=a.err, **extra)


def main():
    files = sorted(glob.glob(os.path.join(HERE, '*.e2k')), key=os.path.getsize, reverse=True)
    with multiprocessing.Pool(min(4, len(files))) as pool: got = pool.map(one, files, 1)
    for g in got: print(g[1], end='')
    json.dump({g[0]: g[2] for g in got}, open(os.path.join(HERE, 'spectrum-scale.json'), 'w'), indent=1)
    json.dump({g[0]: g[3] for g in got}, open(os.path.join(HERE, 'check-results.json'), 'w'), indent=1)


if __name__ == '__main__': main()
