"""Steel roof models for purlin design tests. Writes SAP2000 .s2k files, forces and hand-check tables.

    python generate.py

Units: kN, m. The ridge runs along X. Each roof is a list of physical members (one real
piece of steel each) that is divided into frames where the pieces meet: TC1 -> TC1.1, TC1.2 ...
"""
import csv, json, math, os
import numpy as np

HERE = os.path.dirname(os.path.abspath(__file__))
E, NU, GAMMA, TOL = 2.0e8, 0.3, 76.9729, 0.002
mm = lambda *v: [x / 1000 for x in v]

# ---------------------------------------------------------------- sections
def I_(d, b, tw, tf): d, b, tw, tf = mm(d, b, tw, tf); return dict(shape='I/Wide Flange', t3=d, t2=b, tf=tf, tw=tw, mat='A36')
def A2(l, t, gap=10): l, t, g = mm(l, t, gap); return dict(shape='Double Angle', t3=l, t2=2 * l + g, tf=t, tw=t, dis=g, mat='A36')
def BOX(d, b, t): d, b, t = mm(d, b, t); return dict(shape='Box/Tube', t3=d, t2=b, tf=t, tw=t, mat='A36')
def PIPE(d, t): d, t = mm(d, t); return dict(shape='Pipe', t3=d, tw=t, mat='A36')
def LC(d, b, c, t): d, b, c, t = mm(d, b, c, t); return dict(shape='Cold Formed C', t3=d, t2=b, tw=t, lip=c, rad=2 * t, mat='CFS')

SECTIONS = {
    '2L100x100x12': A2(100, 12), '2L50x50x5': A2(50, 5), 'PIPE60.3x3.9': PIPE(60.3, 3.9), 'PIPE76.3x4': PIPE(76.3, 4),
    'H250x125x6x9': I_(250, 125, 6, 9), 'H200x100x5.5x8': I_(200, 100, 5.5, 8), 'BOX150x150x6': BOX(150, 150, 6),
    'LC200x75x20x2.5': LC(200, 75, 20, 2.5), 'LC150x65x20x2': LC(150, 65, 20, 2.0),
}

def rects(s):
    """Rectangles (area, y, z, h along 2, b along 3) that make up an open section."""
    d, b, tf, tw = s['t3'], s['t2'], s.get('tf', 0), s['tw']
    if s['shape'] == 'I/Wide Flange':
        return [(b * tf, (d - tf) / 2, 0, tf, b), (b * tf, -(d - tf) / 2, 0, tf, b), ((d - 2 * tf) * tw, 0, 0, d - 2 * tf, tw)]
    g = s['dis']; leg = (b - g) / 2; out = []
    for sg in (1, -1):
        out += [(leg * tf, d - tf / 2, sg * (g + leg) / 2, tf, leg), ((d - tf) * tw, (d - tf) / 2, sg * (g + tw) / 2, d - tf, tw)]
    return out

def lipped(s, n=16):
    """Midline strips (length, y, z, dy, dz) of a lipped channel with round bends."""
    d, b, c, t, r = s['t3'], s['t2'], s['lip'], s['tw'], s['rad']; R = r + t / 2; o = r + t
    H, B = d / 2 - t / 2, b / 2 - t / 2
    seg = [((-H + c - t / 2, B), (-H + R, B)), ((-H, B - R), (-H, -B + R)), ((-H + R, -B), (H - R, -B)), ((H, -B + R), (H, B - R)), ((H - R, B), (H - c + t / 2, B))]
    for cy, cz, a0 in ((-H + R, B - R, 180), (-H + R, -B + R, 180), (H - R, -B + R, 0), (H - R, B - R, 0)):
        sg = 1 if cz > 0 else -1
        a = [math.radians(a0 + (90 * k / n) * (-sg if a0 == 180 else sg)) for k in range(n + 1)]
        p = [(cy + R * math.cos(x), cz + R * math.sin(x)) for x in a]
        seg += list(zip(p, p[1:]))
    return [(math.dist(p, q), (p[0] + q[0]) / 2, (p[1] + q[1]) / 2, q[0] - p[0], q[1] - p[1]) for p, q in seg]

def props(s):
    """A, I33 (strong), I22 (weak), J, S33 and S22 to the extreme fibre."""
    d, b, t = s['t3'], s['t2'] if 't2' in s else s['t3'], s['tw']; k = s['shape']
    if k == 'Pipe':
        A = math.pi * (d - t) * t; I = math.pi * (d ** 4 - (d - 2 * t) ** 4) / 64; return dict(A=A, I33=I, I22=I, J=2 * I, S33=2 * I / d, S22=2 * I / d)
    if k == 'Box/Tube':
        i, j = d - 2 * t, b - 2 * t; I3, I2 = (b * d ** 3 - j * i ** 3) / 12, (d * b ** 3 - i * j ** 3) / 12
        return dict(A=b * d - i * j, I33=I3, I22=I2, J=2 * t * ((d - t) * (b - t)) ** 2 / (d + b - 2 * t), S33=2 * I3 / d, S22=2 * I2 / b)
    if k == 'Cold Formed C':
        q = lipped(s); L = sum(x[0] for x in q); zc = sum(x[0] * x[2] for x in q) / L
        I3 = t * sum(l * (y * y + dy * dy / 12) for l, y, z, dy, dz in q); I2 = t * sum(l * ((z - zc) ** 2 + dz * dz / 12) for l, y, z, dy, dz in q)
        return dict(A=L * t, I33=I3, I22=I2, J=L * t ** 3 / 3, S33=2 * I3 / d, S22=I2 / (b / 2 + abs(zc)))
    q = rects(s); A = sum(x[0] for x in q); yc = sum(x[0] * x[1] for x in q) / A
    I3 = sum(a * (y - yc) ** 2 + w * h ** 3 / 12 for a, y, z, h, w in q); I2 = sum(a * z * z + h * w ** 3 / 12 for a, y, z, h, w in q)
    J = sum(max(h, w) * min(h, w) ** 3 / 3 for a, y, z, h, w in q); c = max(d - yc, yc) if k == 'Double Angle' else d / 2
    return dict(A=A, I33=I3, I22=I2, J=J, S33=I3 / c, S22=2 * I2 / b)

PROPS = {k: props(s) for k, s in SECTIONS.items()}

# ---------------------------------------------------------------- physical members
V = lambda *a: np.array(a, float)
unit = lambda v: v / np.linalg.norm(v)
KINDS = {'TC': 1, 'R': 1}          # these carry purlins

def axes(a, b, ang=0.0):
    """SAP2000 local axes 1, 2, 3 of a straight frame."""
    e1 = unit(b - a)
    e2 = V(1, 0, 0) if math.hypot(e1[0], e1[1]) < 1e-3 else unit(V(-e1[0] * e1[2], -e1[1] * e1[2], 1 - e1[2] ** 2))
    e3 = np.cross(e1, e2); t = math.radians(ang); r2 = e2 * math.cos(t) + e3 * math.sin(t)
    return np.array([e1, r2, np.cross(e1, r2)])

class Roof:
    def __init__(s, name, title, **k): s.name, s.title, s.m, s.n, s.hold = name, title, {}, {}, []; s.__dict__.update(k)
    def add(s, kind, sec, a, b, pin=(0, 0), ang=0.0):
        s.n[kind] = s.n.get(kind, 0) + 1; i = f'{kind}{s.n[kind]}'
        s.m[i] = dict(id=i, kind=kind, sec=sec, a=V(*a), b=V(*b), pin=pin, ang=ang); return i
    def purlin(s, a, b, n, sec, pin=(1, 1)):
        a, b = V(*a), V(*b); ax = axes(a, b); return s.add('P', sec, a, b, pin, math.degrees(math.atan2(n @ ax[2], n @ ax[1])))

def meet(p, q, tol=TOL):
    """Fractions along p and q where they touch, or None."""
    u, v, w = p['b'] - p['a'], q['b'] - q['a'], p['a'] - q['a']; uu, vv, uv = u @ u, v @ v, u @ v; D = uu * vv - uv * uv
    if D < 1e-9 * uu * vv:
        for x, s in ((p['a'], 0.), (p['b'], 1.)):
            for y, t in ((q['a'], 0.), (q['b'], 1.)):
                if np.linalg.norm(x - y) < tol: return s, t
        return None
    s, t = (uv * (v @ w) - vv * (u @ w)) / D, (uu * (v @ w) - uv * (u @ w)) / D; es, et = tol / math.sqrt(uu), tol / math.sqrt(vv)
    if not (-es <= s <= 1 + es and -et <= t <= 1 + et): return None
    snap = lambda x, e: 0. if x < e else 1. if x > 1 - e else x
    s, t = snap(s, es), snap(t, et)
    return (s, t) if np.linalg.norm(p['a'] + u * s - q['a'] - v * t) <= tol else None

def frames(r, with_purlins):
    """Joints and frames: members divided where another member ends on them, or a purlin bears."""
    use = [q for q in r.m.values() if with_purlins or q['kind'] != 'P']; cut = {q['id']: [0., 1.] for q in use}
    for i, p in enumerate(use):
        for q in use[i + 1:]:
            x = meet(p, q)
            if not x: continue
            bears = (p['kind'] == 'P' and q['kind'] in KINDS) or (q['kind'] == 'P' and p['kind'] in KINDS)
            if bears or ((x[0] in (0, 1) or x[1] in (0, 1)) and 'P' not in (p['kind'], q['kind'])): cut[p['id']].append(x[0]); cut[q['id']].append(x[1])
    J, F, ix = [], [], {}
    def joint(p):
        for d in np.ndindex(3, 3, 3):
            k = tuple(int(math.floor(v / .05)) + e - 1 for v, e in zip(p, d))
            for j in ix.get(k, []):
                if np.linalg.norm(J[j] - p) < 2.5 * TOL: return j
        J.append(np.round(p, 5)); ix.setdefault(tuple(int(math.floor(v / .05)) for v in p), []).append(len(J) - 1); return len(J) - 1
    for q in use:
        L = np.linalg.norm(q['b'] - q['a']); ts = []
        for t in sorted(cut[q['id']]):
            if not ts or (t - ts[-1]) * L > 2.5 * TOL: ts.append(t)
        ts[-1] = 1.; js = [joint(q['a'] + (q['b'] - q['a']) * t) for t in ts]; n = len(ts) - 1
        for k in range(n):
            F.append(dict(id=q['id'] if n == 1 else f"{q['id']}.{k + 1}", m=q['id'], t0=ts[k], t1=ts[k + 1], i=js[k], j=js[k + 1], sec=q['sec'], ang=q['ang'], pi=q['pin'][0] if k == 0 else 0, pj=q['pin'][1] if k == n - 1 else 0))
    sup = {}
    for p, dof in r.hold: sup[joint(V(*p))] = dof
    return J, F, sup

# ---------------------------------------------------------------- 3D frame solver (stiffness method)
class Solve:
    def __init__(s, J, F, sup):
        s.J, s.F, s.sup = J, F, sup; n = 6 * len(J); s.K = np.zeros((n, n)); s.el = []
        for f in F:
            a, b = J[f['i']], J[f['j']]; L = np.linalg.norm(b - a); p = PROPS[f['sec']]; T = np.kron(np.eye(4), axes(a, b, f['ang'])); G = E / 2 / (1 + NU)
            k = np.zeros((12, 12))
            def put(i, j, v): k[i, j] += v; k[j, i] += v if i != j else 0
            for d, c in ((0, E * p['A'] / L), (3, G * p['J'] / L)): put(d, d, c); put(d + 6, d + 6, c); put(d, d + 6, -c)
            for v, t, EI, g in ((1, 5, E * p['I33'], 1), (2, 4, E * p['I22'], -1)):
                c = EI / L ** 3; put(v, v, 12 * c); put(v + 6, v + 6, 12 * c); put(v, v + 6, -12 * c)
                for x in (t, t + 6): put(v, x, g * 6 * L * c); put(v + 6, x, -g * 6 * L * c)
                put(t, t, 4 * L * L * c); put(t + 6, t + 6, 4 * L * L * c); put(t, t + 6, 2 * L * L * c)
            rel = [d for d, on in ((4, f['pi']), (5, f['pi']), (10, f['pj']), (11, f['pj'])) if on]; ix = [6 * f['i'] + d for d in range(6)] + [6 * f['j'] + d for d in range(6)]
            C = np.eye(12)
            if rel:
                keep = [d for d in range(12) if d not in rel]; X = np.linalg.solve(k[np.ix_(rel, rel)], k[np.ix_(rel, keep)])
                kc = np.zeros((12, 12)); kc[np.ix_(keep, keep)] = k[np.ix_(keep, keep)] - k[np.ix_(keep, rel)] @ X
                C = np.zeros((12, 12)); C[keep, keep] = 1; C[np.ix_(keep, rel)] = -X.T      # fixed-end forces after release
                k = kc
            s.K[np.ix_(ix, ix)] += T.T @ k @ T; s.el.append((k, T, C, ix, L))
        s.fix = sorted(6 * j + d for j, dof in sup.items() for d in range(6) if dof[d]); s.free = np.setdiff1d(np.arange(n), s.fix); s.inv = np.linalg.inv(s.K[np.ix_(s.free, s.free)])
    def run(s, line, point, joint):
        """line: frame -> global w (kN/m, full length); point: frame -> [(x, global F)]; joint: j -> F."""
        P = np.zeros(len(s.K)); fe = []
        for f, (k, T, C, ix, L) in zip(s.F, s.el):
            R = T[:3, :3]; q = R @ line.get(f['id'], V(0, 0, 0)); g = np.zeros(12)       # loads on the member, as fixed-end reactions
            g[[0, 6]] -= q[0] * L / 2; g[[1, 7]] -= q[1] * L / 2; g[[2, 8]] -= q[2] * L / 2
            g[5] -= q[1] * L * L / 12; g[11] += q[1] * L * L / 12; g[4] += q[2] * L * L / 12; g[10] -= q[2] * L * L / 12
            pts = [(x, R @ F) for x, F in point.get(f['id'], [])]
            for x, p in pts:
                a, b = x, L - x; g[0] -= p[0] * b / L; g[6] -= p[0] * a / L
                for v, t, sg in ((1, 5, 1), (2, 4, -1)):
                    g[v] -= p[v] * b * b * (3 * a + b) / L ** 3; g[v + 6] -= p[v] * a * a * (a + 3 * b) / L ** 3; g[t] -= sg * p[v] * a * b * b / L ** 2; g[t + 6] += sg * p[v] * a * a * b / L ** 2
            g = C @ g; fe.append((g, q, pts)); P[ix] -= T.T @ g
        for j, F in joint.items(): P[6 * j:6 * j + 3] += F
        u = np.zeros(len(s.K)); u[s.free] = s.inv @ P[s.free]; r = s.K @ u - P; out = {}
        for f, (k, T, C, ix, L), (g, q, pts) in zip(s.F, s.el, fe):
            e = k @ T @ u[ix] + g; xs = sorted({0., L / 2, L} | {x for x, _ in pts if 1e-6 < x < L - 1e-6}); rows = []
            for x in xs:
                on = [(x - a, p) for a, p in pts if a < x - 1e-9]; S = [e[d] + q[d] * x + sum(p[d] for _, p in on) for d in range(3)]
                M3 = -e[5] + e[1] * x + q[1] * x * x / 2 + sum(p[1] * h for h, p in on); M2 = e[4] + e[2] * x + q[2] * x * x / 2 + sum(p[2] * h for h, p in on)
                rows.append((x, -S[0], -S[1], -S[2], -e[3], M2, M3))
            out[f['id']] = np.array(rows)
        return dict(u=u.reshape(-1, 6), R={j: r[6 * j:6 * j + 6] * np.array(s.sup[j]) for j in s.sup}, f=out, applied=P)

# ---------------------------------------------------------------- purlins, by continuous-beam statics
def beam(L, sup, w, rods=(), pts=()):
    """Beam under uniform w and point loads (x, P) on `sup`: reactions, stations, M (+ sagging), V, and deflection x EI."""
    hold = sorted([*sup, *rods]); xs = sorted({0., L, *hold, *(x for x, _ in pts)}); xs = [x for i, x in enumerate(xs) if not i or x - xs[i - 1] > 1e-6]; n = 2 * len(xs); K = np.zeros((n, n)); P = np.zeros(n)
    for i, (a, b) in enumerate(zip(xs, xs[1:])):
        h = b - a; K[2 * i:2 * i + 4, 2 * i:2 * i + 4] += np.array([[12, 6 * h, -12, 6 * h], [6 * h, 4 * h * h, -6 * h, 2 * h * h], [-12, -6 * h, 12, -6 * h], [6 * h, 2 * h * h, -6 * h, 4 * h * h]]) / h ** 3
        P[2 * i:2 * i + 4] += w * np.array([-h / 2, -h * h / 12, -h / 2, h * h / 12])
    for x, p in pts: P[2 * min(range(len(xs)), key=lambda i: abs(xs[i] - x))] -= p
    ix = [2 * min(range(len(xs)), key=lambda i: abs(xs[i] - s)) for s in hold]; free = [d for d in range(n) if d not in ix]; u = np.zeros(n); u[free] = np.linalg.solve(K[np.ix_(free, free)], P[free]); R = (K @ u - P)[ix]
    X = np.unique(np.concatenate([np.linspace(0, L, 2001), hold, [x for x, _ in pts]])); M = -w * X * X / 2; Vr = -w * X; Vl = -w * X
    for r, s in [*zip(R, hold), *((-p, x) for x, p in pts)]: M += r * np.clip(X - s, 0, None); Vr += r * (X >= s - 1e-9); Vl += r * (X > s + 1e-9)
    y = np.zeros(len(X))
    for i, (a, b) in enumerate(zip(xs, xs[1:])):       # shape functions plus the fixed-fixed load shape
        k = (X >= a) & (X <= b); h = b - a; z = (X[k] - a) / h; v = u[2 * i:2 * i + 4]
        y[k] = v[0] * (1 - 3 * z ** 2 + 2 * z ** 3) + v[1] * h * (z - 2 * z ** 2 + z ** 3) + v[2] * (3 * z ** 2 - 2 * z ** 3) + v[3] * h * (z ** 3 - z ** 2) - w * h ** 4 * z ** 2 * (1 - z) ** 2 / 24
    return dict(R=dict(zip(hold, R)), X=X, M=M, V=max(abs(Vr[:-1]).max(), abs(Vl[1:]).max()), y=y)

PAT = ['DEAD', 'COLL', 'LROOF', 'WINDDN', 'WINDUP']
TYPE = dict(DEAD='Dead', COLL='Super Dead', LROOF='Roof Live', WINDDN='Wind', WINDUP='Wind')
COMBOS = {
    'LRFD1': dict(DEAD=1.4, COLL=1.4), 'LRFD2': dict(DEAD=1.2, COLL=1.2, LROOF=1.6, WINDDN=.5), 'LRFD3': dict(DEAD=1.2, COLL=1.2, LROOF=.5, WINDDN=1.),
    'LRFD4-UPLIFT': dict(DEAD=.9, WINDUP=1.), 'SERVICE-DL': dict(DEAD=1., COLL=1., LROOF=1.),
}

def analyse(r):
    """Loads and statics of each purlin line. Gives reactions on the main members, by pattern."""
    c, sn = math.cos(r.slope), math.sin(r.slope); r.lines = []; r.react = []       # react: (member, distance, pattern, F)
    for ln in r.purlin_lines:
        q = [r.m[i] for i in ln['ids']]; w = ln['width']; self_w = PROPS[q[0]['sec']]['A'] * GAMMA; up = ln['up']; n = np.cross(V(1, 0, 0), up); n = n if n[2] > 0 else -n
        load = dict(DEAD=(V(0, 0, -1), r.loads['DEAD'] * w + self_w), COLL=(V(0, 0, -1), r.loads['COLL'] * w), LROOF=(V(0, 0, -1), r.loads['LROOF'] * w * c), WINDDN=(-n, r.loads['WINDDN'] * w), WINDUP=(n, r.loads['WINDUP'] * w))
        pieces = []
        for p in q:
            L = np.linalg.norm(p['b'] - p['a']); at = sorted((meet(p, m)[0] * L, m['id'], meet(p, m)[1] * np.linalg.norm(m['b'] - m['a'])) for m in r.m.values() if m['kind'] in KINDS and meet(p, m)); sup = [a[0] for a in at]; one = beam(L, sup, 1.)
            rods = [a + (b - a) * k / (r.rods + 1) for a, b in zip(sup, sup[1:]) for k in range(1, r.rods + 1)]
            pieces.append(dict(id=p['id'], L=L, sup=sup, rods=rods, one=one, side=beam(L, sup, 1., rods)))
            for x, m, t in at:
                for pt, (d, v) in load.items(): r.react.append((m, t, pt, d * v * one['R'][x]))
        r.lines.append(dict(ln, load=load, n=n, pieces=pieces, sec=q[0]['sec'], self=self_w))

def purlin_rows(r):
    """Governing numbers per purlin piece and load, all from w x (unit-load result)."""
    out = []; acc = {}
    for ln in sorted(r.lines, key=lambda l: (l['slope'], l['s'])):          # eave to ridge, so rod pull adds up
        P = PROPS[ln['sec']]
        for name, f in {**{p: {p: 1.} for p in PAT}, **COMBOS}.items():
            tot = sum((k * ln['load'][p][1] * ln['load'][p][0] for p, k in f.items()), V(0, 0, 0)); wn, ws = -tot @ ln['n'], -tot @ ln['up']
            for p in ln['pieces']:
                key = lambda x: (ln['slope'], name, round(ln['x0'][p['id']] + x, 3)); Ms = abs(p['side']['M'] * ws).max(); T = {}
                for x in p['rods']: T[x] = acc[key(x)] = acc.get(key(x), 0) + p['side']['R'][x] * ws
                # At the ridge the rod bends into a level tie, which pushes the top purlin square to the roof.
                push = max(T.values(), default=0) * abs(ln['up'][2]) / math.hypot(*ln['up'][:2]) if ln['s'] == r.S[-1] else 0.
                sup = p['sup']; B = beam(p['L'], sup, wn, pts=[(x, t * abs(ln['up'][2]) / math.hypot(*ln['up'][:2])) for x, t in T.items()] if push else []); X, y, M = B['X'], B['y'], B['M']
                ratio = min((b - a) * E * P['I33'] / max(abs(y[(X >= a) & (X <= b)]).max(), 1e-12) for a, b in zip(sup, sup[1:]))
                out.append({'purlin': p['id'], 'slope': ln['slope'], 'distance_up_slope_m': round(ln['s'], 3), 'section': ln['sec'], 'spans_m': ' + '.join(f'{b - a:g}' for a, b in zip(sup, sup[1:])), 'overhang_m': round(float(max(sup[0], p['L'] - sup[-1])), 3), 'width_m': float(ln['width']), 'load': name,
                    'w_normal_kN_m': wn, 'w_downslope_kN_m': ws, 'rod_push_kN': push, 'Mpos_kNm': max(M.max(), 0.), 'Mneg_kNm': min(M.min(), 0.), 'Mside_kNm': Ms, 'V_kN': B['V'], 'Rmax_kN': max(B['R'].values(), key=abs), 'span_over_deflection': ratio, 'rod_pull_kN': max(T.values(), default=0.), 'gross_stress_MPa': (abs(M).max() / P['S33'] + Ms / P['S22']) / 1000})
    return out

# ---------------------------------------------------------------- SAP2000 text file
def num(v): return f'{0 if abs(v) < 1e-10 else v:.9g}'
def word(v): v = num(v) if isinstance(v, (int, float, np.floating)) and not isinstance(v, bool) else str(v); return v if all(c.isalnum() or c in '_.-' for c in v) else f'"{v}"'
DOF = ['U1', 'U2', 'U3', 'R1', 'R2', 'R3']; yes = lambda b: 'Yes' if b else 'No'

def s2k(path, r, J, F, sup, loads, results=None):
    out = [f'File {os.path.basename(path)} - {r.title}', ' ']
    def table(name, rows):
        rows = list(rows)
        if rows: out.append(f'TABLE:  "{name}"'); out.extend('   ' + '   '.join(f'{k}={word(v)}' for k, v in q.items() if v is not None) for q in rows); out.append(' ')
    secs = list(dict.fromkeys(f['sec'] for f in F)); mats = [k for k in ('A36', 'CFS') if any(SECTIONS[s]['mat'] == k for s in secs)]
    table('PROGRAM CONTROL', [dict(ProgramName='SAP2000', Version='22.0.0', CurrUnits='KN, m, C')])
    table('ACTIVE DEGREES OF FREEDOM', [dict(UX='Yes', UY='Yes', UZ='Yes', RX='Yes', RY='Yes', RZ='Yes')])
    table('COORDINATE SYSTEMS', [dict(Name='GLOBAL', Type='Cartesian', X=0, Y=0, Z=0, AboutZ=0, AboutY=0, AboutX=0)])
    table('MATERIAL PROPERTIES 01 - GENERAL', (dict(Material=k, Type={'A36': 'Steel', 'CFS': 'ColdFormed'}[k], SymType='Isotropic', TempDepend='No') for k in mats))
    table('MATERIAL PROPERTIES 02 - BASIC MECHANICAL PROPERTIES', (dict(Material=k, UnitWeight=GAMMA, UnitMass=GAMMA / 9.80665, E1=E, G12=E / 2 / (1 + NU), U12=NU, A1=1.17e-5) for k in mats))
    if 'A36' in mats: table('MATERIAL PROPERTIES 03A - STEEL DATA', [dict(Material='A36', Fy=248000, Fu=400000, EffFy=372000, EffFu=440000)])
    if 'CFS' in mats: table('MATERIAL PROPERTIES 03D - COLD FORMED DATA', [dict(Material='CFS', Fy=248000, Fu=400000)])
    def sec(k):
        s = SECTIONS[k]; i = s['shape'] == 'I/Wide Flange'
        return dict(SectionName=k, Material=s['mat'], Shape=s['shape'], t3=s['t3'], t2=s.get('t2'), tf=s.get('tf'), tw=s['tw'], t2b=s['t2'] if i else None, tfb=s['tf'] if i else None, dis=s.get('dis'), Radius=s.get('rad'), LipDepth=s.get('lip'))
    table('FRAME SECTION PROPERTIES 01 - GENERAL', map(sec, secs))
    table('LOAD PATTERN DEFINITIONS', (dict(LoadPat=p, DesignType=TYPE[p], SelfWtMult=int(p == 'DEAD')) for p in PAT))
    table('LOAD CASE DEFINITIONS', (dict(Case=p, Type='LinStatic', InitialCond='Zero') for p in PAT))
    table('CASE - STATIC 1 - LOAD ASSIGNMENTS', (dict(Case=p, LoadType='Load pattern', LoadName=p, LoadSF=1) for p in PAT))
    table('COMBINATION DEFINITIONS', (dict(ComboName=c, ComboType=None if i else 'Linear Add', AutoDesign=None if i else 'No', CaseType='Linear Static', CaseName=p, ScaleFactor=k) for c, f in COMBOS.items() for i, (p, k) in enumerate(f.items())))
    table('JOINT COORDINATES', (dict(Joint=i + 1, CoordSys='GLOBAL', CoordType='Cartesian', XorR=p[0], Y=p[1], Z=p[2], SpecialJt='No') for i, p in enumerate(J)))
    table('CONNECTIVITY - FRAME', (dict(Frame=f['id'], JointI=f['i'] + 1, JointJ=f['j'] + 1, IsCurved='No') for f in F))
    table('JOINT RESTRAINT ASSIGNMENTS', ({'Joint': j + 1, **{d: yes(x) for d, x in zip(DOF, v)}} for j, v in sorted(sup.items())))
    table('FRAME SECTION ASSIGNMENTS', (dict(Frame=f['id'], AutoSelect='N.A.', AnalSect=f['sec'], MatProp='Default') for f in F))
    table('FRAME LOCAL AXES ASSIGNMENTS 1 - TYPICAL', (dict(Frame=f['id'], Angle=f['ang'], AdvanceAxes='No') for f in F if abs(f['ang']) > 1e-6))
    table('FRAME RELEASE ASSIGNMENTS 1 - GENERAL', (dict(Frame=f['id'], PI='No', V2I='No', V3I='No', TI='No', M2I=yes(f['pi']), M3I=yes(f['pi']), PJ='No', V2J='No', V3J='No', TJ='No', M2J=yes(f['pj']), M3J=yes(f['pj']), PartialFix='No') for f in F if f['pi'] or f['pj']))
    line, point, joint = loads
    table('JOINT LOADS - FORCE', (dict(Joint=j + 1, LoadPat=p, CoordSys='GLOBAL', F1=v[0], F2=v[1], F3=v[2], M1=0, M2=0, M3=0) for p in PAT for j, v in sorted(joint[p].items())))
    parts = lambda v: [('Gravity', -v[2])] if abs(v[0]) + abs(v[1]) < 1e-9 else [(d, x) for d, x in zip('XYZ', v) if abs(x) > 1e-9]
    size = {f['id']: np.linalg.norm(J[f['j']] - J[f['i']]) for f in F}
    table('FRAME LOADS - POINT', (dict(Frame=f, LoadPat=p, CoordSys='GLOBAL', Type='Force', Dir=d, DistType='RelDist', RelDist=x / size[f], Force=v) for p in PAT for f, q in point[p].items() for x, F_ in q for d, v in parts(F_)))
    table('FRAME LOADS - DISTRIBUTED', (dict(Frame=f, LoadPat=p, CoordSys='GLOBAL', Type='Force', Dir=d, DistType='RelDist', RelDistA=0, RelDistB=1, FOverLA=v, FOverLB=v) for p in PAT for f, w in line[p].items() for d, v in parts(w)))
    if results:
        kind = lambda c: 'LinStatic' if c in PAT else 'Combination'
        table('JOINT DISPLACEMENTS', ({'Joint': i + 1, 'OutputCase': c, 'CaseType': kind(c), **{d: round(x, 8) for d, x in zip(DOF, v)}} for i in range(len(J)) for c, q in results.items() for v in [q['u'][i]]))
        table('JOINT REACTIONS', ({'Joint': j + 1, 'OutputCase': c, 'CaseType': kind(c), **{d: round(x, 5) for d, x in zip(['F1', 'F2', 'F3', 'M1', 'M2', 'M3'], q['R'][j])}} for j in sorted(sup) for c, q in results.items()))
        table('ELEMENT FORCES - FRAMES', (dict(Frame=f['id'], Station=round(v[0], 5), OutputCase=c, CaseType=kind(c), **{k: round(x, 5) for k, x in zip(['P', 'V2', 'V3', 'T', 'M2', 'M3'], v[1:])}) for f in F for c, q in results.items() for v in q['f'][f['id']]))
    out.append('END TABLE DATA')
    with open(path, 'w', newline='') as fh: fh.write('\r\n'.join(out) + '\r\n')

def applied(r, J, F, with_purlins):
    """Loads for the file: purlin reactions on the main members, or line loads on the purlins."""
    line, point, joint = ({p: {} for p in PAT} for _ in range(3)); of = {}
    for f in F: of.setdefault(f['m'], []).append(f)
    if with_purlins:
        for ln in r.lines:
            for p, (d, w) in ln['load'].items():
                w = w - (ln['self'] if p == 'DEAD' else 0)           # SAP2000 adds the purlin weight
                for i in ln['ids']:
                    for f in of[i]: line[p][f['id']] = d * w
        return line, point, joint
    for m, t, p, v in r.react:
        L = np.linalg.norm(r.m[m]['b'] - r.m[m]['a']); f = next(f for f in of[m] if t <= f['t1'] * L + 1e-6); x = t - f['t0'] * L; h = (f['t1'] - f['t0']) * L
        if x < 1e-4 or x > h - 1e-4: j = f['i'] if x < 1e-4 else f['j']; joint[p][j] = joint[p].get(j, V(0, 0, 0)) + v
        else:
            q = point[p].setdefault(f['id'], [])
            for k, (a, u) in enumerate(q):
                if abs(a - x) < 1e-5: q[k] = (a, u + v); break
            else: q.append((x, v))
    return line, point, joint

def solve(J, F, sup, loads):
    S = Solve(J, F, sup); line, point, joint = loads; res = {}
    for p in PAT:
        w = dict(line[p])
        if p == 'DEAD':
            for f in F: w[f['id']] = w.get(f['id'], V(0, 0, 0)) + V(0, 0, -PROPS[f['sec']]['A'] * GAMMA)
        res[p] = S.run(w, point[p], joint[p])
    for c, k in COMBOS.items():
        f = {i: np.column_stack([v[:, 0], sum(res[p]['f'][i][:, 1:] * x for p, x in k.items())]) for i, v in res['DEAD']['f'].items()}
        res[c] = dict(u=sum(res[p]['u'] * x for p, x in k.items()), R={j: sum(res[p]['R'][j] * x for p, x in k.items()) for j in sup}, f=f)
    return res, S

# ---------------------------------------------------------------- the two roofs
def roof01():
    """Truss roof, 19.2 x 30 m. Slope 7-24-25, so 1.000 m along the slope is 0.960 across and 0.280 up."""
    r = Roof('ROOF-01', 'Truss roof 19.2 x 30 m, simple-span purlins', slope=math.atan2(7, 24), rods=2, loads=dict(DEAD=.10, COLL=.10, LROOF=1.0, WINDDN=.78, WINDUP=1.59))
    W, n, bays, z0 = 19.2, 10, [6.] * 5, 6.0; X = [sum(bays[:i]) for i in range(len(bays) + 1)]; h = W / 2; pt = lambda x, side, s: (x, .96 * s if side == 0 else W - .96 * s, z0 + .28 * s)
    tc = []
    for x in X:
        tc.append([r.add('TC', '2L100x100x12', pt(x, k, 0), pt(x, k, n)) for k in (0, 1)]); r.add('BC', '2L100x100x12', (x, 0, z0), (x, W, z0))
        for k in (0, 1):
            low = lambda i: (x, pt(x, k, i)[1], z0)
            for i in range(1, n + 1):
                if i < n or k == 0: r.add('W', '2L50x50x5', low(i), pt(x, k, i), (1, 1))
                if i < n: r.add('W', '2L50x50x5', pt(x, k, i), low(i + 1), (1, 1))
        r.hold += [((x, 0, z0), (1, 1, 1, 0, 0, 0)), ((x, W, z0), (1, 0, 1, 0, 0, 0))]
    r.add('RB', 'PIPE76.3x4', (0, h, z0 + 2.8), (30, h, z0 + 2.8)); lines = [0, 3, 6, 10, 14, 17, 20]
    for a, b in zip(X, X[1:]):                                       # bottom chord struts
        for i in lines[1:-1]: r.add('W', 'PIPE60.3x3.9', (a, .96 * i, z0), (b, .96 * i, z0), (1, 1))
    for a, b in ((X[0], X[1]), (X[-2], X[-1])):                      # X bracing in the end bays: under the ridge, and level with the bottom chords
        r.add('W', 'PIPE60.3x3.9', (a, h, z0), (b, h, z0 + 2.8), (1, 1)); r.add('W', 'PIPE60.3x3.9', (b, h, z0), (a, h, z0 + 2.8), (1, 1))
        for i, j in zip(lines, lines[1:]): r.add('W', 'PIPE60.3x3.9', (a, .96 * i, z0), (b, .96 * j, z0), (1, 1)); r.add('W', 'PIPE60.3x3.9', (b, .96 * i, z0), (a, .96 * j, z0), (1, 1))
    r.S = [*range(n), 9.8]; lay(r, pt, r.S, 10., 'LC200x75x20x2.5', list(zip(X, X[1:]))); return r

def roof02():
    """Rafter roof on steel pedestals, 12 x 19.5 m, unequal bays. Slope 5-12-13: 0.65 m along is 0.60 across and 0.25 up."""
    r = Roof('ROOF-02', 'Rafter roof on pedestals 12 x 19.5 m, continuous purlins', slope=math.atan2(5, 12), rods=1, loads=dict(DEAD=.10, COLL=.10, LROOF=.75, WINDDN=.78, WINDUP=1.59))
    X, Lr, o = [0, 4.5, 10.5, 16.5, 19.5], 7.15, .6; zt = .5; pt = lambda x, side, s: (x, -o + s * 12 / 13 if side == 0 else 12 + o - s * 12 / 13, zt - .25 + s * 5 / 13)
    for x in X:
        for k in (0, 1): r.add('R', 'H250x125x6x9', pt(x, k, 0), pt(x, k, Lr), (0, 1))
        for y, z in ((0, zt), (6, zt + 2.5), (12, zt)): r.add('PD', 'BOX150x150x6', (x, y, 0), (x, y, z), (0, int(y != 6))); r.hold.append(((x, y, 0), (1,) * 6))
    r.add('RB', 'H200x100x5.5x8', (0, 6, zt + 2.5), (19.5, 6, zt + 2.5))
    r.S = [.65 * i for i in range(11)] + [7.0]; lay(r, pt, r.S, Lr, 'LC150x65x20x2', [(-.6, 10.5), (10.5, 20.1)]); return r

def lay(r, pt, S, top, sec, pieces):
    r.purlin_lines = []; r.end = max(p[0][0] for p in r.hold)
    for k in (0, 1):
        up = unit(V(*pt(0, k, 1)) - V(*pt(0, k, 0))); n = np.cross(V(1, 0, 0), up); n = n if n[2] > 0 else -n
        for i, s in enumerate(S):
            ids = [r.purlin(pt(a, k, s), pt(b, k, s), n, sec, pin=(int(a >= 0), int(b <= r.end))) for a, b in pieces]      # a free overhang end has no pin
            lo = (s - S[i - 1]) / 2 if i else s; hi = (S[i + 1] - s) / 2 if i + 1 < len(S) else top - s
            r.purlin_lines.append(dict(ids=ids, slope='front' if k == 0 else 'back', s=s, width=lo + hi, up=up, x0={i: p[0] for i, p in zip(ids, pieces)}))

ROOFS = [roof01, roof02]

def build(make):
    r = make(); analyse(r); out = {}
    for key, wp in (('main', False), ('purlins', True)):
        J, F, sup = frames(r, wp); L = applied(r, J, F, wp); res, S = solve(J, F, sup, L); out[key] = dict(J=J, F=F, sup=sup, loads=L, res=res, S=S)
    return r, out

def write_csv(path, rows):
    with open(path, 'w', newline='') as fh:
        w = csv.DictWriter(fh, rows[0].keys()); w.writeheader()
        for q in rows: w.writerow({k: (f'{v:.4g}' if isinstance(v, float) else v) for k, v in q.items()})

if __name__ == '__main__':
    for make in ROOFS:
        r, o = build(make); a, b = o['main'], o['purlins']; p = lambda s: os.path.join(HERE, r.name + s)
        s2k(p('.s2k'), r, a['J'], a['F'], a['sup'], a['loads'])
        s2k(p('-forces.s2k'), r, a['J'], a['F'], a['sup'], a['loads'], a['res'])
        s2k(p('-with-purlins.s2k'), r, b['J'], b['F'], b['sup'], b['loads'])
        write_csv(p('-purlin-check.csv'), purlin_rows(r))
        print(r.name, len(a['J']), 'joints', len(a['F']), 'frames;', 'with purlins', len(b['F']))
