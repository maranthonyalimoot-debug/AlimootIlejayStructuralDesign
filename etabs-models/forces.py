"""Writes calculated member forces for every .e2k file, in the layout of the ETABS "Database Tables to Text" export.

    pip install numpy openseespy
    python3 forces.py [NAME ...]      # writes forces/NAME/*.e2k

These numbers come from OpenSees (see check.py), NOT from ETABS. Linear and centre-line, without P-delta,
live load reduction or the response-spectrum combinations. Use them to try software, not for construction.
"""
import glob, math, multiprocessing, os, re, sys
import numpy as np
from check import An, HERE, NS, read, CASES

HEAD = ('TABLE:  "PROGRAM CONTROL"\n   ProgramName="OpenSees sample, not ETABS"   Version=1   CurrUnits="kN, m, C"   ConcFrmCode="ACI 318-14"   ShrWallCode="ACI 318-14"\n \n')
SVC = {'DL': 'LinStatic', 'SDL': 'LinStatic', 'LLR': 'LinStatic', 'LLNR': 'LinStatic', 'LROOF': 'LinStatic'}


def wind(a, kph=240):
    """ASCE 7-10 directional procedure on each diaphragm, exposure B, G 0.85, Kd 0.85, the four load cases of Fig. 27.4-8."""
    V = kph / 3.6
    q = lambda z: .613e-3 * 2.01 * (max(z, 4.57) / 365.76) ** (2 / 7) * .85 * V * V
    full = {}
    H = {dn: max(a.z[st] for st, d in a.W if d == dn) for _, dn in a.W}
    for ax in (0, 1):
        for (st, dn), R in a.diaph.items():
            lo, hi = np.array([[min(r[i] for r in R), max(r[i + 2] for r in R)] for i in (0, 1)]).T
            B, L = (hi - lo)[1 - ax], (hi - lo)[ax]; r = L / B
            cl = np.interp(r, [1, 2, 4], [.5, .3, .2])
            i = a.names.index(st); up = a.names[i + 1] if i + 1 < len(a.names) else None
            z = a.z[st]; z1 = z - a.h[st] / 2; z2 = z + a.h[up] / 2 if up and ((up, dn) in a.diaph) else z
            F = .85 * (.8 * q(z) + cl * q(H[dn])) * B * (z2 - z1)
            c = (lo + hi) / 2 - a.cm[st, dn]
            full[ax, st, dn] = F, (-F * c[1] if ax == 0 else F * c[0]), F * B * .15
    names = {c for v in a.m['combo'].values() for c in v if re.fullmatch(r'W[XY]\d\d', c)}
    for n in sorted(names):
        ax = 'XY'.index(n[1]); case, k = n[2], n[3]; sg = {'0': 0, '1': 1, '2': -1}[k]; d = {}
        for st, dn in a.W:
            f, m, e = full[ax, st, dn]; g, mg, eg = full[1 - ax, st, dn]; s = 1 if ax == 0 else -1     # cases 3 and 4 act on both axes
            fk = {'1': 1, '2': .75, '3': .75, '4': .563}[case]; both = case in '34'
            v = [0, 0, fk * (m + sg * e)]; v[ax] = fk * f
            if both: v[1 - ax] = s * fk * g; v[2] += fk * (s * mg + sg * eg)
            d[st, dn] = tuple(v)
        a.wind[n] = d


def write(path, tables):
    with open(path, 'w', newline='') as f:
        f.write(HEAD.replace('\n', '\r\n'))
        for t, rows in tables:
            f.write(f'TABLE:  "{t}"\r\n'); f.writelines(r + '\r\n' for r in rows); f.write(' \r\n')
        f.write('END TABLE DATA\r\n')


num = lambda v: '0' if abs(v) < 5e-4 else f'{v:.3f}'.rstrip('0').rstrip('.')
six = lambda v: '   '.join(f'{k}={num(x)}' for k, x in zip(('P', 'V2', 'V3', 'T', 'M2', 'M3'), v))


def one(path):
    name = os.path.basename(path)[:-4]; m = read(path); a = An(m); wind(a); a.solve()
    assert not a.err, a.err
    csec = {(m['ln'][l][1], st): m['fs'][v['sec']] for (l, st), v in m['la'].items() if m['ln'][l][0] == 'COLUMN'}
    cs = CASES + list(a.eq) + list(a.wind); ci = {c: i for i, c in enumerate(cs)}
    vec = lambda c: np.array([m['combo'][c].get(x, 0) for x in cs])
    ok = [c for c in m['combo'] if all(x in ci for x in m['combo'][c])]
    des = [c for c in ok if c in m['design']]; svc = [c for c in ok if c.startswith('SVC')]
    mem = {}                                                                # (label, storey) -> stations, forces[case, station, 6]
    depth = {}
    for (l, st), v in m['la'].items():
        if m['ln'][l][0] == 'BEAM':
            for p in m['ln'][l][1:]: depth[p, st] = max(depth.get((p, st), 0), m['fs'][v['sec']][2])
    gap = 0
    for (l, st), ps in a.piece.items():
        e = a.el[ps[0]]; F = {n: np.array([a.F[c][n] for c in cs]) for n in ps}
        if e[5] == 'C':
            f = F[ps[0]]; L = e[7]; xs = [0, 0, L - depth.get((m['ln'][l][1], st), 0)]; xs[1] = xs[2] / 2
            w = np.array([a.q[c][ps[0]][0] if ps[0] in a.q[c] else 0 for c in cs]); out = []
            for x in xs: out.append([-f[:, 0] + w * x, -f[:, 2], f[:, 1], -f[:, 3], f[:, 4] + f[:, 2] * x, f[:, 5] - f[:, 1] * x])
            gap = max(gap, abs(f[:, 4] + f[:, 2] * L + f[:, 10]).max(), abs(f[:, 5] - f[:, 1] * L + f[:, 11]).max(), abs(-f[:, 0] + w * L - f[:, 6]).max())
        else:
            if (l, st) in m['heads']: continue                              # cast in a shear wall
            _, p, q = m['ln'][l]; L = sum(a.el[n][7] for n in ps); h = lambda r: csec[r, st][1] / 2 if (r, st) in csec else 0
            fa, fb = h(p), L - h(q); xs, out = [], []
            for n in ps:
                x0, Lp = a.el[n][6:]; f = F[n]; Q = np.array([a.q[c][n] if n in a.q[c] else np.zeros(NS) for c in cs])
                lo, hi = max(x0, fa), min(x0 + Lp, fb)
                for X in np.linspace(lo, hi, 9 if len(ps) == 1 else 4 if len(a.piece) > 700 else 5):
                    x = X - x0; s0 = np.arange(NS) * Lp / NS; ln = np.clip(x - s0, 0, Lp / NS)
                    W = (Q * ln).sum(1); Mw = (Q * ln * (x - s0 - ln / 2)).sum(1)
                    xs.append(X); out.append([-f[:, 0], W - f[:, 2], f[:, 1], -f[:, 3], f[:, 5] - f[:, 1] * x, f[:, 4] + f[:, 2] * x - Mw])
                gap = max(gap, abs(f[:, 4] + f[:, 2] * Lp - (Q * (Lp - (np.arange(NS) + .5) * Lp / NS)).sum(1) * Lp / NS + f[:, 10]).max())
        mem[l, st] = np.array(xs), np.array(out).transpose(2, 0, 1)         # case, station, component
    if gap > .01: raise SystemExit(f'{name}: member end forces do not close by {gap:.3f}')
    # wind combinations that never pass the other combinations by 5% in any member are left out, to keep the files small
    C = np.array([vec(c) for c in des]); keep = np.array([not c.startswith('W') for c in des])
    for _, G in list(mem.values()) + [(0, np.array([a.PF[c, k] for c in cs])) for k in a.pier]:
        E = np.einsum('kc,csf->ksf', C, G)[:, :, [0, 1, 2, 5, 4]]; s, w = E[keep0(des)], E[~keep0(des)]
        t = .05 * np.maximum(abs(E).max((0, 1)), 40)
        keep[~keep0(des)] |= ((w > s.max(0) + t) | (w < s.min(0) - t)).any((1, 2))
    use = [c for c, k in zip(des, keep) if k]; C = np.array([vec(c) for c in use])
    uid = {k: i + 1 for i, k in enumerate(m['la'])}; bf, cf, ef, eo, ip = [], [], [], [], []
    order = sorted(mem, key=lambda k: (-a.names.index(k[1]), k[0][0], int(k[0][1:])))
    for l, st in order:
        xs, G = mem[l, st]; E = np.einsum('kc,csf->ksf', C, G); col = m['ln'][l][0] == 'COLUMN'
        pre = f'   Story={st}   {"Column" if col else "Beam"}={l}   UniqueName={uid[l, st]}   '
        for c, Y in zip(use, E): (cf if col else bf).extend(f'{pre}Combo={c}   Station={num(x)}   {six(y)}' for x, y in zip(xs, Y))
        if col: oi, oj = 0, depth.get((m['ln'][l][1], st), 0)
        else:
            for c in SVC: ef.extend(f'{pre}"Output Case"={c}   "Case Type"={SVC[c]}   Station={num(x)}   {six(y)}' for x, y in zip(xs, G[ci[c]]))
            oi, oj = (csec[r, st][1] / 2 if (r, st) in csec else 0 for r in m['ln'][l][1:])
        lab = f'   Story={st}   Label={l}   UniqueName={uid[l, st]}   '
        eo.append(f'{lab}"Offset Option"=Auto   "Offset I"={num(oi)}   "Offset J"={num(oj)}   "Rigid Factor"=0   "Self Weight Option"=Auto')
        ip.append(f'{lab}"Cardinal Point"="{"5 (Middle Center)" if col else "8 (Top Center)"}"   Mirror2=No   Mirror3=No   "No Transform Stiffness"=Yes')
    pf = []
    for p, st in sorted(a.pier, key=lambda k: (-a.names.index(k[1]), int(k[0][1:]))):
        E = np.einsum('kc,csf->ksf', C, np.array([a.PF[c, (p, st)] for c in cs]))
        for c, Y in zip(use, E): pf += [f'   Story={st}   Pier={p}   Combo={c}   Location={w}   {six(Y[i])}' for w, i in (('Top', 1), ('Bottom', 0))]
    out = os.path.join(HERE, 'forces', name); os.makedirs(out, exist_ok=True)
    tabs = [('DESIGN FORCES - BEAMS', bf), ('ELEMENT FORCES - BEAMS', ef), ('DESIGN FORCES - COLUMNS', cf)] + ([('DESIGN FORCES - PIERS', pf)] if pf else [])
    write(os.path.join(out, f'{name}-2-forces.e2k'), tabs + [('SHELL UNIFORM LOAD SETS', [f'   Name="{n}"   "Load Pattern"={c}   "Load Value"={num(v)}' for n, d in m['sets'].items() for c, v in d.items()]),
          ('AREA LOAD ASSIGNMENTS - UNIFORM LOAD SETS', [f'   Story={st}   Label={n}   UniqueName={i}   "Load Set"="{u}"' for i, ((n, st), u) in enumerate(m['al'].items(), len(m['la']) + 1)]),
          ('FRAME ASSIGNMENTS - INSERTION POINT', ip), ('FRAME ASSIGNMENTS - END LENGTH OFFSETS', eo)])
    pid = {p: p if '~' not in p else f'~{i}' for i, p in enumerate(a.RN['DL'], 1)}
    for tag, cc in (('3-reactions-service', svc), ('4-reactions-ultimate', use)):
        R = []
        for p in a.RN['DL']:
            r = np.array([a.RN[c][p] for c in cs])
            for c in cc:
                v = vec(c) @ r; R.append(f'   Story=Base   Label={pid[p]}   "Unique Name"={pid[p]}   "Output Case"={c}   "Case Type"=Combination   ' + '   '.join(f'{k}={num(x)}' for k, x in zip(('FX', 'FY', 'FZ', 'MX', 'MY', 'MZ'), v)))
        write(os.path.join(out, f'{name}-{tag}.e2k'), [('JOINT DESIGN REACTIONS', R)])
    with open(path, "rb") as g, open(os.path.join(out, f'{name}-1-model.e2k'), 'wb') as h: h.write(g.read())
    # statics on the written section forces: base columns + piers against applied load and base shear
    b = a.names[0]; chk = 0
    for c in cs:
        T = np.zeros(3); base = [k for k in a.pier if k[1] == b]
        for k in mem:
            if k[1] == b and m['ln'][k[0]][0] == 'COLUMN': T += mem[k][1][ci[c]][0][[1, 2, 0]]
        for k in base:
            v = a.PF[c, k][0]; w = a.pier[k][0]; u = (w[2] - w[1]) / np.linalg.norm(w[2] - w[1]); T += [v[1] * u[0] - v[2] * u[1], v[1] * u[1] + v[2] * u[0], v[0]]
        A = np.array([0, 0, -a.applied[c]]) if c in CASES else np.array([*np.sum([x[:2] for x in {**a.eq, **a.wind}[c].values()], 0), 0])
        if abs(A).max() > 0: chk = max(chk, abs(T - A).max() / abs(A).max())
    wv = {d: sum(x['XY'.index(d)] for x in a.wind[f'W{d}10'].values()) for d in 'XY'}
    B = [np.einsum('kc,csf->ksf', C, G) for (l, _), (x, G) in mem.items() if m['ln'][l][0] == 'BEAM']; K = [np.einsum('kc,csf->ksf', C, G) for (l, _), (x, G) in mem.items() if m['ln'][l][0] == 'COLUMN']
    size = os.path.getsize(os.path.join(out, f'{name}-2-forces.e2k')) / 1e6
    return (f'{name:9s} {len(use)} combos ({sum(c[0] == "W" for c in use)} wind), {len(bf)} beam rows, {size:.0f} MB | base statics error {chk:.2%} | EQ {a.V["X"]:.0f}/{a.V["Y"]:.0f} wind {wv["X"]:.0f}/{wv["Y"]:.0f} kN | '
            f'beam M {min(b[..., 5].min() for b in B):.0f}/{max(b[..., 5].max() for b in B):.0f} V {max(abs(b[..., 1]).max() for b in B):.0f} | column P {min(k[..., 0].min() for k in K):.0f}/{max(k[..., 0].max() for k in K):.0f} M {max(abs(k[..., 4:]).max() for k in K):.0f}')


def keep0(des): return np.array([not c.startswith('W') for c in des])


if __name__ == '__main__':
    files = [os.path.join(HERE, n + '.e2k') for n in sys.argv[1:]] or sorted(glob.glob(os.path.join(HERE, '*.e2k')), key=os.path.getsize, reverse=True)
    with multiprocessing.Pool(min(4, len(files))) as pool:
        for r in pool.imap_unordered(one, files): print(r, flush=True)
