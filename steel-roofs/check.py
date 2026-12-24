"""Checks the steel roof files with OpenSees: python check.py ROOF-01 (needs openseespy).

The model is read back from the .s2k text itself, so this also checks what was written.
"""
import re, sys, math
import numpy as np, openseespy.opensees as ops
from generate import HERE, PROPS, PAT, axes, E, NU, GAMMA

def tables(path):
    t, cur = {}, None
    for l in open(path):
        h = re.match(r'TABLE:\s+"(.+)"', l)
        if h: cur = t.setdefault(h[1], []); continue
        if cur is not None and '=' in l: cur.append({k: v.strip('"') for k, v in re.findall(r'(\S+?)=("[^"]*"|\S+)', l)})
    return t

def run(t, pat):
    J = {int(q['Joint']): np.array([float(q[k]) for k in ('XorR', 'Y', 'Z')]) for q in t['JOINT COORDINATES']}
    sec = {q['Frame']: q['AnalSect'] for q in t['FRAME SECTION ASSIGNMENTS']}; ang = {q['Frame']: float(q['Angle']) for q in t.get('FRAME LOCAL AXES ASSIGNMENTS 1 - TYPICAL', [])}
    rel = {q['Frame']: (q['M3I'] == 'Yes') + 2 * (q['M3J'] == 'Yes') for q in t.get('FRAME RELEASE ASSIGNMENTS 1 - GENERAL', [])}
    ops.wipe(); ops.model('basic', '-ndm', 3, '-ndf', 6)
    for j, p in J.items(): ops.node(j, *map(float, p))
    hold = {int(q['Joint']): [int(q[d] == 'Yes') for d in ('U1', 'U2', 'U3', 'R1', 'R2', 'R3')] for q in t['JOINT RESTRAINT ASSIGNMENTS']}
    for j, d in hold.items(): ops.fix(j, *d)
    F = {}; n = 0; at = {}; extra = {}
    # OpenSees ignores an end release when it works out a point load inside the frame,
    # so frames are divided at those loads and the loads go on the new joints.
    for q in t.get('FRAME LOADS - POINT', []): at.setdefault(q['Frame'], set()).add(round(float(q['RelDist']), 9))
    for q in t['CONNECTIVITY - FRAME']:
        i, j = int(q['JointI']), int(q['JointJ']); f = q['Frame']; ax = axes(J[i], J[j], ang.get(f, 0)); p = PROPS[sec[f]]
        cut = sorted(at.get(f, ())); js = [i]; ns = []; r = rel.get(f, 0)
        for x in cut: extra[f, x] = k = 100000 + len(extra); ops.node(k, *map(float, J[i] + (J[j] - J[i]) * x)); js.append(k)
        js.append(j)
        for k, (a, b) in enumerate(zip(js, js[1:])):
            n += 1; ns.append(n); ops.geomTransf('Linear', n, *map(float, ax[2])); e = (r & 1 if k == 0 else 0) + (r & 2 if k == len(js) - 2 else 0)      # local x, y, z = SAP2000 1, 2, 3
            ops.element('elasticBeamColumn', n, a, b, p['A'], E, E / 2 / (1 + NU), p['J'], p['I22'], p['I33'], n, *(('-releasez', e, '-releasey', e) if e else ()))
        F[f] = (ns, ax, np.linalg.norm(J[j] - J[i]), i, j)
    ops.timeSeries('Linear', 1); ops.pattern('Plain', 1, 1); G = lambda d, v: dict(Gravity=(0, 0, -v), X=(v, 0, 0), Y=(0, v, 0), Z=(0, 0, v))[d]; total = np.zeros(3)
    w = {f: np.zeros(3) for f in F}
    if pat == 'DEAD':
        for f in F: w[f] += (0, 0, -PROPS[sec[f]]['A'] * GAMMA)
    for q in t.get('FRAME LOADS - DISTRIBUTED', []):
        if q['LoadPat'] == pat: w[q['Frame']] += G(q['Dir'], float(q['FOverLA']))
    for f, (n, ax, L, i, j) in F.items():
        if np.any(w[f]): v = ax @ w[f]; ops.eleLoad('-ele', *n, '-type', '-beamUniform', float(v[1]), float(v[2]), float(v[0])); total += w[f] * L
    for q in t.get('FRAME LOADS - POINT', []):
        if q['LoadPat'] == pat: g = np.array(G(q['Dir'], float(q['Force']))); ops.load(extra[q['Frame'], round(float(q['RelDist']), 9)], *map(float, g), 0., 0., 0.); total += g
    for q in t.get('JOINT LOADS - FORCE', []):
        if q['LoadPat'] == pat: v = [float(q[k]) for k in ('F1', 'F2', 'F3')]; ops.load(int(q['Joint']), *v, 0., 0., 0.); total += v
    ops.system('UmfPack'); ops.numberer('RCM'); ops.constraints('Plain'); ops.integrator('LoadControl', 1.); ops.algorithm('Linear'); ops.analysis('Static')
    assert ops.analyze(1) == 0; ops.reactions()
    U = {j: np.array(ops.nodeDisp(j)) for j in J}; Rn = {j: np.array(ops.nodeReaction(j)) for j in hold}; end = {}
    for f, (n, *_) in F.items(): a, b = (np.array(ops.eleResponse(k, 'localForce')) for k in (n[0], n[-1])); end[f] = ((-a[0], -a[1], -a[2], -a[3], a[4], -a[5]), (b[6], b[7], b[8], b[9], -b[10], b[11]))
    return total, U, Rn, end

if __name__ == '__main__':
    name = sys.argv[1]; t = tables(f'{HERE}/{name}.s2k'); t2 = tables(f'{HERE}/{name}-with-purlins.s2k'); g = tables(f'{HERE}/{name}-forces.s2k'); worst = 0
    disp = {(int(q['Joint']), q['OutputCase']): [float(q[k]) for k in ('U1', 'U2', 'U3', 'R1', 'R2', 'R3')] for q in g['JOINT DISPLACEMENTS']}
    rows = {}
    for q in g['ELEMENT FORCES - FRAMES']: rows.setdefault((q['Frame'], q['OutputCase']), []).append([float(q[k]) for k in ('Station', 'P', 'V2', 'V3', 'T', 'M2', 'M3')])
    assert all(g[k] == t[k] for k in t), 'the forces file must hold the same model'
    for p in PAT:
        tot, U, Rn, end = run(t, p); tot2, _, R2, _ = run(t2, p); react = sum(v[:3] for v in Rn.values())
        du = max(abs(U[j] - disp[j, p]).max() for j in U) / max(abs(v[:3]).max() for v in U.values()); top = max(abs(np.array(e)).max() for v in end.values() for e in v)
        df = max(abs(np.array(e) - rows[f, p][k][1:]).max() for f, v in end.items() for k, e in zip((0, -1), v)) / top
        print(f'{name} {p:7s} load {np.round(tot, 2)} balance {abs(tot + react).max():.1e} kN; with purlins, load differs {abs(tot2 - tot).max():.1e} kN; forces differ {df:.1e}, movements {du:.1e} of the largest')
        worst = max(worst, df, du, abs(tot + react).max() / abs(tot).max(), abs(tot2 - tot).max() / abs(tot).max(), abs(tot2 + sum(v[:3] for v in R2.values())).max() / abs(tot).max())
    print(name, 'OK' if worst < 1e-3 else 'CHECK', f'largest difference {worst:.1e}'); sys.exit(int(worst >= 1e-3))
