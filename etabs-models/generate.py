"""Writes the sample ETABS text models (.e2k). Units kN, m, C.

    python3 generate.py            # writes *.e2k beside this file

Change grids, sizes, loads or site data in the model functions at the bottom.
RES-01 to MIX-02 are special moment frames. RES-04, RES-05, COM-04 and MIX-03 are
dual systems: special shear walls with special moment frames.
"""
import json, os, math

HERE = os.path.dirname(os.path.abspath(__file__))
try:  # spectrum scale factors written by check.py
    SCALE = json.load(open(os.path.join(HERE, 'spectrum-scale.json')))
except FileNotFoundError:
    SCALE = {}

# ---- site and code assumptions (NSCP 2015) ----
SITE = dict(Z=0.4, SOIL='SD', SOURCE='A', DIST=15, CA=0.44, CV=0.64, I=1, R=8.5, CT=0.03)
WIND_KPH, EXPOSURE = 240, 'B'
CHB = 3.0            # 150 mm CHB, plastered both faces, kPa of wall
STAIR = (6.5, 4.8)   # kPa on plan: dead, live

#            SDL  live  pattern
USES = {
    'RESIDENTIAL':  (2.8, 1.9, 'LLR'),
    'HOUSE FLOOR':  (1.6, 1.9, 'LLR'),     # partitions are modelled as line loads
    'METAL ROOF':   (0.46, 1.0, 'LROOF'),  # plus 0.24 from the 10 mm load panel = 0.70 dead
    'HALLWAY':      (1.6, 4.8, 'LLNR'),
    'BALCONY':      (1.6, 2.9, 'LLR'),
    'OFFICE':       (2.6, 2.4, 'LLR'),
    'RETAIL':       (2.6, 4.8, 'LLNR'),
    'AMENITY DECK': (3.0, 4.8, 'LLNR'),
    'ROOF DECK':    (2.0, 1.9, 'LROOF'),
    'CANOPY':       (0.6, 1.0, 'LROOF'),
    'MECH DECK':    (2.0, 4.8, 'LLNR'),
}
CONC = {3: ('3000Psi', 20680), 4: ('4000Psi', 27580), 5: ('5000Psi', 34470)}
BARS = [(10, 78.54), (12, 113.1), (16, 201.1), (20, 314.2), (25, 490.9), (28, 615.8), (32, 804.2)]


class Model:
    def __init__(s, name, title, gx, gy, stories):
        s.name, s.title, s.gx, s.gy = name, title, gx, gy
        s.stories = stories                 # bottom to top: (name, height)
        s.pts, s.lines, s.areas = {}, {}, {}
        s.la, s.aa, s.ll = [], [], {}
        s.sections, s.slabs, s.diaphs = {}, {}, []
        s.walls, s.wsec, s.piers, s.heads = [], {}, [], set()     # shear walls; heads = beams cast inside a wall
        s.CT = SITE['CT']
        s.grade = 60                                        # rebar grade

    def H(s, st):                           # storey height above a floor, 0 at roof
        names = [n for n, _ in s.stories]
        i = names.index(st)
        return s.stories[i + 1][1] if i + 1 < len(names) else 0

    def pt(s, x, y):
        return s.pts.setdefault((round(x, 4), round(y, 4)), str(len(s.pts) + 1))

    def sec(s, kind, b, h, fc):
        n = f'{kind}{fc}-{b}X{h}'
        s.sections[n] = (kind, b / 1000, h / 1000, fc)
        return n

    def col(s, x, y, st, size, fc=4):
        p = s.pt(x, y)
        n = s.lines.setdefault(('C', p, p), f'C{sum(k[0] == "C" for k in s.lines) + 1}')
        s.la.append((n, st, s.sec('C', *size, fc)))

    def beam(s, x0, y0, x1, y1, st, size, kind='G', fc=4):
        a, b = sorted([(x0, y0), (x1, y1)])
        k = ('B', s.pt(*a), s.pt(*b))
        n = s.lines.setdefault(k, f'B{sum(q[0] == "B" for q in s.lines) + 1}')
        if not any(l[0] == n and l[1] == st for l in s.la):
            s.la.append((n, st, s.sec(kind, *size, fc)))
        return n

    def wall(s, n, st, w, lc='SDL'):        # line load, kN/m; loads on one beam add up
        s.ll[n, st, lc] = s.ll.get((n, st, lc), 0) + w

    def slab(s, x0, y0, x1, y1, st, t, use, diaph='D1', fc=4):
        c = tuple(s.pt(*p) for p in [(x0, y0), (x1, y0), (x1, y1), (x0, y1)])
        n = s.areas.setdefault(c, f'F{len(s.areas) + 1}')
        prop = f'{t}S{fc}'
        s.slabs[prop] = (t / 1000, fc)
        if diaph not in s.diaphs:
            s.diaphs.append(diaph)
        s.aa.append((n, st, prop, diaph, use))

    def shear(s, pts, st, t, pier, fc=5):   # shear wall through pts (one panel between each pair), storey ending at st
        prop = f'{t}W{fc}'
        s.wsec[prop] = (t / 1000, fc)
        if pier not in s.piers: s.piers.append(pier)
        for a, b in zip(pts, pts[1:]):
            c = ('W', s.pt(*a), s.pt(*b))
            n = s.areas.setdefault(c, f'W{sum(k[0] == "W" for k in s.areas) + 1}')
            s.walls.append((n, st, prop, pier))

    # ---- text output ----
    def write(s):
        o = []
        w = o.append
        sec = lambda t: w(f'\n$ {t}')
        S = SITE
        top = s.stories[-1][0]
        w(f'$ File {s.name}.e2k')
        sec('PROGRAM INFORMATION'); w('  PROGRAM  "ETABS"  VERSION "22.0.0"  ')
        sec('CONTROLS')
        w('  UNITS  "KN"  "M"  "C"  ')
        w(f'  TITLE1  "{s.name}"  '); w(f'  TITLE2  "{s.title}"  ')
        w('  PREFERENCE  MERGETOL 0.001'); w('  RLLF  METHOD "UBC97"  USEDEFAULTMIN "YES"  ')
        sec('STORIES - IN SEQUENCE FROM TOP')
        for n, h in reversed(s.stories): w(f'  STORY "{n}"  HEIGHT {h:g} ')
        w('  STORY "BASE"  ELEV 0 ')
        sec('GRIDS'); w('  GRIDSYSTEM "G1"  TYPE "CARTESIAN"  BUBBLESIZE 1.25 ')
        for i, x in enumerate(s.gx): w(f'  GRID "G1"  LABEL "{chr(65 + i)}"  DIR "X"  COORD {x:g} VISIBLE "Yes"  BUBBLELOC "End"  ')
        for i, y in enumerate(s.gy): w(f'  GRID "G1"  LABEL "{i + 1}"  DIR "Y"  COORD {y:g} VISIBLE "Yes"  BUBBLELOC "Start"  ')
        sec('DIAPHRAGM NAMES')
        for d in s.diaphs: w(f'  DIAPHRAGM "{d}"    TYPE RIGID')
        sec('MATERIAL PROPERTIES')
        for fc in sorted({v[3] for v in s.sections.values()} | {v[1] for v in s.slabs.values()} | {v[1] for v in s.wsec.values()}):
            n, k = CONC[fc]
            w(f'  MATERIAL  "{n}"    TYPE "Concrete"    WEIGHTPERVOLUME 24')
            w(f'  MATERIAL  "{n}"    SYMTYPE "Isotropic"  E {4700 * math.sqrt(k / 1000) * 1000:.0f}  U 0.2  A 9.9E-06')
            w(f'  MATERIAL  "{n}"    FC {k}')
        g, (fy, fu, fye, fue) = f'RebarGr{s.grade}', {60: (413680, 620520, 455048, 682572), 40: (275790, 367328, 322670, 430119)}[s.grade]
        w(f'  MATERIAL  "{g}"    TYPE "Rebar"    GRADE "Grade {s.grade}"    WEIGHTPERVOLUME 76.97286')
        w(f'  MATERIAL  "{g}"    SYMTYPE "Uniaxial"  E 199948000  A 1.17E-05')
        w(f'  MATERIAL  "{g}"  FY {fy}  FU {fu} FYE {fye}  FUE {fue}')
        sec('REBAR DEFINITIONS')
        for d, a in BARS: w(f'  REBARDEFINITION  "{d}d"  AREA  {a * 1e-6:.7g} DIA  {d / 1000:g} ')
        sec('FRAME SECTIONS')
        for n, (k, b, h, fc) in sorted(s.sections.items()):
            w(f'  FRAMESECTION  "{n}"  MATERIAL "{CONC[fc][0]}"  SHAPE "Concrete Rectangular"  D {h:g} B {b:g} NOTIONALUSERVALUE 0.1 ')
        sec('CONCRETE SECTIONS')
        for n, (k, b, h, fc) in sorted(s.sections.items()):
            head = f'  CONCRETESECTION  "{n}"  LONGBARMATERIAL "RebarGr{s.grade}"  CONFINEBARMATERIAL "RebarGr{s.grade}"  '
            if k == 'C':
                nb = max(3, round((h - 0.1) / 0.15) + 1); ab = 0.0004909 if h > .35 else 0.0002011
                w(head + f'TYPE "Column"  PATTERN "R-{nb}-{nb}"  TRANSREINF "TIES"  DESIGNCHECK "DESIGN"  COVER 0.04 '
                  f'LONGBARAREA {ab} CONFINEBARAREA 0.0001131 CONFINEBARSPACING 0.1 NUMCONFINEBARS3 {nb} NUMCONFINEBARS2 {nb} ')
            else:
                w(head + 'TYPE "Beam"  COVERTOP 0.065 COVERBOTTOM 0.065 ATI 0 ABI 0 ATJ 0 ABJ 0 ')
        sec('SLAB PROPERTIES')
        for n, (t, fc) in sorted(s.slabs.items()):
            w(f'  SHELLPROP  "{n}"  PROPTYPE  "Slab"  MATERIAL "{CONC[fc][0]}"  MODELINGTYPE "{'ShellThin' if t > .05 else 'Membrane'}"  SLABTYPE "Slab"  SLABTHICKNESS {t:g} NOTIONALUSERVALUE 0.1 ')
        if s.walls:
            sec('WALL PROPERTIES')
            for n, (t, fc) in sorted(s.wsec.items()):
                w(f'  SHELLPROP  "{n}"  PROPTYPE  "Wall"  MATERIAL "{CONC[fc][0]}"  MODELINGTYPE "ShellThin"  WALLTHICKNESS {t:g} NOTIONALUSERVALUE 0.1 ')
            sec('PIER/SPANDREL NAMES ')
            for p in s.piers: w(f'  PIERNAME  "{p}"  ')
        sec('POINT COORDINATES')
        for (x, y), n in s.pts.items(): w(f'  POINT "{n}"  {x:g} {y:g} ')
        sec('LINE CONNECTIVITIES')
        for (k, a, b), n in s.lines.items():
            w(f'  LINE  "{n}"  {"COLUMN" if k == "C" else "BEAM"}  "{a}"  "{b}"  {int(k == "C")}')
        sec('AREA CONNECTIVITIES')
        for c, n in s.areas.items():
            if c[0] == 'W':
                w(f'  AREA "{n}"  PANEL  4  "{c[1]}"  "{c[2]}"  "{c[2]}"  "{c[1]}"  1  1  0  0  '); continue
            w(f'  AREA "{n}"  FLOOR  4  ' + '  '.join(f'"{p}"' for p in c) + '  0  0  0  0  ')
        sec('GROUPS')
        kinds = {'C': '01 COLUMNS', 'G': '02 GIRDERS', 'B': '03 BEAMS'}
        for k, g in kinds.items():
            m = [l for l in s.la if l[2][0] == k and l[:2] not in s.heads]
            if m:
                w(f'  GROUP "{g}"  ')
                for n, st, _ in m: w(f'  GROUP "{g}"  LINE "{n}"  "{st}"  ')
        if s.walls:
            w('  GROUP "04 SHEAR WALLS"  ')
            for n, st, *_ in s.walls: w(f'  GROUP "04 SHEAR WALLS"  AREA "{n}"  "{st}"  ')
            w('  GROUP "05 BEAMS IN WALLS"  ')
            for n, st, _ in s.la:
                if (n, st) in s.heads: w(f'  GROUP "05 BEAMS IN WALLS"  LINE "{n}"  "{st}"  ')
        sec('POINT ASSIGNS')
        first = s.stories[0][0]
        for (k, a, _), n in s.lines.items():
            if k == 'C' and any(l[0] == n and l[1] == first for l in s.la):
                w(f'  POINTASSIGN  "{a}"  "BASE"  RESTRAINT "UX UY UZ RX RY RZ"  ')
        for p in sorted({p for c, n in s.areas.items() if c[0] == 'W' and any(q[0] == n and q[1] == first for q in s.walls) for p in c[1:]}, key=int):
            w(f'  POINTASSIGN  "{p}"  "BASE"  RESTRAINT "UX UY UZ RX RY RZ"  ')
        sec('LINE ASSIGNS')
        for n, st, sc in s.la:
            if sc[0] == 'C':
                w(f'  LINEASSIGN  "{n}"  "{st}"  SECTION "{sc}"  PROPMODI22 0.7 PROPMODI33 0.7 CARDINALPT 5  MINNUMSTA 3 AUTOMESH "YES"  MESHATINTERSECTIONS "YES"  ')
            else:
                w(f'  LINEASSIGN  "{n}"  "{st}"  SECTION "{sc}"  PROPMODT 0.1 PROPMODI22 0.35 PROPMODI33 0.35 CARDINALPT 8  MAXSTASPC 0.5 AUTOMESH "YES"  MESHATINTERSECTIONS "YES"  ')
        sec('AREA ASSIGNS')
        for n, st, p, d, _ in s.aa:
            w(f'  AREAASSIGN  "{n}"  "{st}"  SECTION "{p}"  PROPMODM11 0.1 PROPMODM22 0.1 PROPMODM12 0.1 DIAPH  "{d}"  OBJMESHTYPE "DEFAULT"  ADDRESTRAINT "No"  CARDINALPOINT "TOP"  TRANSFORMSTIFFNESSFOROFFSETS "No"  ')
        for n, st, p, pier in s.walls:
            w(f'  AREAASSIGN  "{n}"  "{st}"  SECTION "{p}"  PROPMODF11 0.35 PROPMODF22 0.35 PROPMODM11 0.25 PROPMODM22 0.25 PROPMODM12 0.25 PIER  "{pier}"  OBJMESHTYPE "DEFAULT"  ADDRESTRAINT "Yes"  CARDINALPOINT "MIDDLE"  TRANSFORMSTIFFNESSFOROFFSETS "No"  ')

        winds = [(f'W{d}{c}', c[0], a, e1, e2) for d, a in (('X', 0), ('Y', 90))
                 for c, e1, e2 in (('10', 0, 0), ('21', .15, 0), ('22', -.15, 0), ('30', 0, 0), ('41', .15, .15), ('42', -.15, -.15))]
        eqs = [(f'EQ{d}{i}', d + e) for d in 'XY' for i, e in ((1, ''), (2, '+ECC'), (3, '-ECC'))]
        drift = [(f'E{d}{e[0]}e_Drift', d + e) for d in 'XY' for e in ('+ECC', '-ECC')]   # uncapped period, NSCP drift force
        sec('LOAD PATTERNS')
        grav = [('DL', 'Dead', 1), ('SDL', 'Super Dead', 0), ('LLR', 'Reducible Live', 0), ('LLNR', 'Live', 0), ('LROOF', 'Live', 0)]
        for n, t, sw in grav + [(e[0], 'Seismic', 0) for e in eqs] + [(e[0], 'Seismic (Drift)', 0) for e in drift] + [(q[0], 'Wind', 0) for q in winds]:
            w(f'  LOADPATTERN "{n}"  TYPE  "{t}"  SELFWEIGHT  {sw}')
        for n, d in eqs + drift:
            w(f'  SEISMIC "{n}"  "UBC 97"    DIR "{d}"  {"ECC 0.05  " if "ECC" in d else "  "}TOPSTORY "{top}"    BOTTOMSTORY "BASE"   PERIODTYPE "PROGCALC"   '
              f'CT {s.CT:g}  SOIL "{S["SOIL"]}"  Z {S["Z"]:g}  SOURCETYPE "{S["SOURCE"]}"    SOURCEDIST {S["DIST"]:g}  I {S["I"]:g}  R {S["R"]:g}')
        for n, c, a, e1, e2 in winds:
            w(f'  WIND "{n}"  "ASCE 7-10"  EXPOSUREFROM "DIAPHRAGMS"    USERCP "No"  TOPSTORY "{top}"  BOTTOMSTORY "BASE"  SPEED {WIND_KPH / 1.609344:.2f}  '
              f'EXPOSURE "{EXPOSURE}"    KZT 1  GUSTFACTOR 0.85  KD 0.85  CASE {c}  E1 {e1:g}  E2 {e2:g}')
            w(f'  WINDEXPOSURE "{n}"  "SET"  "1"  ANGLE {a} ')
        sec('FRAME OBJECT LOADS')
        for (n, st, lc), q in s.ll.items():
            if q: w(f'  LINELOAD  "{n}"  "{st}"  TYPE "UNIFF"  DIR "GRAV"  LC "{lc}"  FVAL {q:.4g}')
        sec('SHELL UNIFORM LOAD SETS')
        for u in USES:
            if any(a[4] == u for a in s.aa):
                sd, l, lp = USES[u]
                w(f'  SHELLUNIFORMLOADSET "{u}"  LOADPAT "SDL"  VALUE {sd}'); w(f'  SHELLUNIFORMLOADSET "{u}"  LOADPAT "{lp}"  VALUE {l}')
        sec('SHELL OBJECT LOADS')
        for n, st, _, _, u in s.aa: w(f'  AREALOAD  "{n}"  "{st}"  TYPE "UNIFLOADSET"  "{u}"  ')
        sec('ANALYSIS OPTIONS')
        w('  ACTIVEDOF "UX UY UZ RX RY RZ"  ')
        w('  PDELTA  METHOD "ITERATIVE"  TOL 0.001')
        for n, f in (('DL', 1.2), ('SDL', 1.2), ('LLR', .5), ('LLNR', 1)): w(f'  PDELTA  LOAD "{n}"  FACTOR {f}')
        w('  AUTOMESHOPTIONS  MESHTYPE  "GENERAL"  FLOORMESHMAXSIZE  1.25 WALLMESHMAXSIZE  1.25 ')
        sec('MASS SOURCE')
        w('  MASSSOURCE  "MsSrc1"    INCLUDEELEMENTS "Yes"    INCLUDEADDEDMASS "No"    INCLUDELOADS "Yes"    INCLUDEMOVE "No"    INCLUDELATERALMASS "Yes"    INCLUDEVERTICALMASS "No"    LUMPATSTORIES "Yes"    ISDEFAULT "Yes"  ')
        w('  MASSSOURCELOAD  "MsSrc1"  "SDL"  1 ')
        sec('FUNCTIONS')
        w(f'  FUNCTION "NSCP"  FUNCTYPE "SPECTRUM"  DAMPRATIO 0.05  SPECTYPE "UBC97"  CA {S["CA"]}  CV {S["CV"]}')
        sec('LOAD CASES')
        w('  LOADCASE "Modal"  TYPE  "Modal - Eigen"  INITCOND  "PRESET"  ')
        for u in ('UX', 'UY', 'RZ'): w(f'  LOADCASE "Modal"  ACCEL  "{u}"  ')
        w('  LOADCASE "Modal"  MAXMODES  24 MINMODES  1 EIGENSHIFTFREQ  0 EIGENCUTOFF  0 EIGENTOL  1E-09 '.replace('24', str(min(24, s.nmodes()))))
        for n in [g[0] for g in grav] + [e[0] for e in eqs + drift] + [q[0] for q in winds]:
            w(f'  LOADCASE "{n}"  TYPE  "Linear Static"  INITCOND  "PRESET"  '); w(f'  LOADCASE "{n}"  LOADPAT  "{n}"  SF  1 ')
        for n, u in (('SPECX', 'U1'), ('SPECY', 'U2')):
            sf = 9.81 * S['I'] / S['R'] * SCALE.get(s.name, {}).get(n, 1)
            w(f'  LOADCASE "{n}"  TYPE  "Response Spectrum"  MODALCASE  "Modal"  ')
            w(f'  LOADCASE "{n}"  ACCEL  "{u}"  FUNC  "NSCP"  SF  {sf:.4f} ')
            w(f'  LOADCASE "{n}"  MODALDAMPTYPE  "Constant"  CONSTDAMP  0.05 '); w(f'  LOADCASE "{n}"  ECCENRATIOTYPICAL  0.05 ')
        sec('LOAD COMBINATIONS')
        for n, t, design in combos([q[0] for q in winds]):
            w(f'  COMBO "{n}"  TYPE "Linear Add"  ')
            if design: w(f'  COMBO "{n}"  DESIGN "Concrete"  COMBOTYPE "Strength"  ')
            if design and s.walls: w(f'  COMBO "{n}"  DESIGN "Wall"  COMBOTYPE "Strength"  ')
            for c, f in t.items(): w(f'  COMBO "{n}"  LOADCASE "{c}"  SF {f:g} ')
        sec('CONCRETE DESIGN PREFERENCES')
        w('  CONCRETEPREFERENCE  CODE "ACI 318-14" THDESIGN "EVERYSTEP-ALL"    CONSIDERMINECCENTRICITY "YES"    DESIGNFORBCCR "YES"  ')
        w('  CONCRETEPREFERENCE  IGNOREBENEFICIALPUINBEAMDESIGN "YES"  ')
        w('  CONCRETEPREFERENCE  NUMINTERCURVES 24  NUMINTERPOINTS 11  PATTERNLLF 0.75  UFLIMIT 1')
        w('  CONCRETEPREFERENCE  SDC "D"    OMEGA0 2  RHO 1  SDS 0.5  CONSIDERICC_ESR2017 "NO"  ')
        w('  CONCRETEPREFERENCE  PHITENSIONCTRL 0.9  PHICOMPRESSIONCTRLTIED 0.65  PHICOMPRESSIONCTRLSPIRAL 0.75')
        w('  CONCRETEPREFERENCE  PHISHEARTORSION 0.75  PHISHEARSEISMIC 0.6  PHISHEARJOINT 0.85')
        if s.walls:
            sec('WALL DESIGN PREFERENCES')
            for t in ('CODE "ACI 318-14"  THDESIGN "EVERYSTEP-ALL"  ', 'REBARMATERIAL "RebarGr60"  REBARSHEARMATERIAL "RebarGr60"',
                      'RHO 1  SDS 0.5  SDC "D"    OMEGA0 2.5  I 1  R 7  CD 5.5  DUCTILITY "SPECIALSTRUCTURAL"  ', 'IGNOREBENEFICIALPUINSPANDRELDESIGN "NO"  ',
                      'PHI-TCTRL 0.9  PHI-CCTRL 0.65  PHI-SHEAR 0.75  PHI-SHEARSEIS 0.6  PMAXFACTOR 0.8', 'NUMCURVES 24  NUMPOINTS 11',
                      'PTMAX 0.06  PCMAX 0.04  IPMAX 0.04  IPMIN 0.0025', 'UFLIMIT 0.95'): w('  WALLPREFERENCE  ' + t)
        sec('DIMENSION LINES'); w('  DIMLINE DEFAULTSYSTEM G1')
        w('\n  END'); w('$ END OF MODEL FILE')
        with open(os.path.join(HERE, s.name + '.e2k'), 'w', newline='') as f:
            f.write('\r\n'.join(o) + '\r\n')
        print(f'{s.name}: {len(s.stories)} storeys, {sum(l[2][0] == "C" for l in s.la)} columns, {sum(l[2][0] != "C" for l in s.la)} beams, {len(s.aa)} slabs' + (f', {len(s.piers)} wall piers' if s.walls else ''))

    def nmodes(s):
        return 3 * len({(a[1], a[3]) for a in s.aa})


def combos(winds):
    """NSCP 2015 203.3 strength, 203.4 service, and drift. Ev = 0.5 Ca I D = 0.22 D, rho = 1."""
    ev = 0.5 * SITE['CA'] * SITE['I']
    D = lambda f: {'DL': round(f, 3), 'SDL': round(f, 3)}
    f1 = {'LLR': .5, 'LLNR': 1}
    out = [('U1', D(1.4), 1), ('U2', {**D(1.2), 'LLR': 1.6, 'LLNR': 1.6, 'LROOF': .5}, 1), ('U3', {**D(1.2), **f1, 'LROOF': 1.6}, 1)]
    sg = lambda v: 'P' if v > 0 else 'N'
    i = 0
    for tag, base in (('A', {**D(1.2 + ev), **f1}), ('B', D(.9 - ev))):
        i = 0
        for main, orth in (('X', 'Y'), ('Y', 'X')):
            for e in (2, 3):
                for a in (1, -1):
                    for b in (.3, -.3):
                        i += 1
                        out.append((f'EQ{tag}{i:02d}', {**base, f'EQ{main}{e}': a, f'EQ{orth}1': b}, 1))
        for m, t in (('X', 'Y'), ('Y', 'X')): out.append((f'EQS{tag}-{m}', {**base, f'SPEC{m}': 1, f'SPEC{t}': .3}, 1))
    for q in winds:
        for a in (1, -1):
            out.append((f'WA-{q}{sg(a)}', {**D(1.2), **f1, 'LROOF': .5, q: a}, 1)); out.append((f'WB-{q}{sg(a)}', {**D(.9), q: a}, 1))
    out += [('SVC-D', D(1), 0), ('SVC-DL', {**D(1), 'LLR': 1, 'LLNR': 1}, 0)]
    for d in 'XY':
        for a in (1, -1):
            out.append((f'SVC-DE{d}{sg(a)}', {**D(1), f'EQ{d}1': round(a / 1.4, 4)}, 0))
            out.append((f'SVC-DLE{d}{sg(a)}', {**D(1), 'LLR': .75, 'LLNR': .75, 'LROOF': .75, f'EQ{d}1': round(.75 * a / 1.4, 4)}, 0))
            out.append((f'SVC-UP{d}{sg(a)}', {**D(.6), f'EQ{d}1': round(a / 1.4, 4)}, 0))
        for e in '+-': out.append((f'DRIFT-{d}{e}', {f'E{d}{e}e_Drift': round(.7 * SITE['R'], 3)}, 0))   # inelastic drift 0.7 R ds
    return out


def cum(*spans):
    r = [0]
    for v in spans: r.append(round(r[-1] + v, 4))
    return r


def frame(m, st, gx, gy, girder, col, fc=4, skip=()):
    """Columns on every grid point and girders on every grid line."""
    for x in gx:
        for y in gy: m.col(x, y, st, col(x, y) if callable(col) else col, fc)
    gs = {}
    for y in gy:
        for a, b in zip(gx, gx[1:]): gs['X', a, y] = m.beam(a, y, b, y, st, girder)
    for x in gx:
        for a, b in zip(gy, gy[1:]):
            if ('Y', x, a) not in skip: gs['Y', x, a] = m.beam(x, a, x, b, st, girder)
    return gs


def stair(m, st, beams, span):
    for b in beams:
        m.wall(b, st, STAIR[0] * span / 2); m.wall(b, st, STAIR[1] * span / 2, 'LLNR')


# ---------------------------------------------------------------- models
def res01():
    gx, gy = cum(*[5] * 6), cum(4.5, 2.8, 4.2)
    m = Model('RES-01', 'Three-storey townhouse row, six units', gx, gy, [('2F', 3.2), ('3F', 3.0), ('ROOF', 3.0)])
    for st, _ in m.stories:
        roof, H = st == 'ROOF', m.H(st)
        g = frame(m, st, gx, gy, (250, 500), (400, 400))
        wl = CHB * (H - .5) if H else CHB * 1.0
        use = 'ROOF DECK' if roof else 'RESIDENTIAL'
        for (d, a, b), n in g.items():
            if d == 'Y' and (H or a in (gx[0], gx[-1])): m.wall(n, st, wl)      # party and end walls
            if d == 'X' and b in (gy[0], gy[-1]): m.wall(n, st, wl)
        for x in gx[:-1]:
            for y0, y1 in ((gy[0], gy[1]), (gy[2], gy[3])): m.slab(x, y0, x + 5, y1, st, 125, use)
            if roof:
                m.slab(x, gy[1], x + 5, gy[2], st, 125, use)
            else:                                                               # stair at the left of each unit
                b = m.beam(x + 2.4, gy[1], x + 2.4, gy[2], st, (200, 350), 'B')
                m.slab(x + 2.4, gy[1], x + 5, gy[2], st, 125, use)
                stair(m, st, [g['Y', x, gy[1]], b], 2.4)
        for x in gx: m.beam(x, -1.2, x, 0, st, (250, 400))                      # balcony / eave
        for x in gx[:-1]:
            e = m.beam(x, -1.2, x + 5, -1.2, st, (200, 400), 'B')
            m.wall(e, st, 1.0)
            m.slab(x, -1.2, x + 5, 0, st, 125, 'CANOPY' if roof else 'BALCONY')
    return m


def res02():
    gx, gy = cum(*[6] * 7), cum(6, 3, 6)
    m = Model('RES-02', 'Six-storey apartment building, double-loaded corridor', gx, gy,
              [('2F', 3.5), ('3F', 3.0), ('4F', 3.0), ('5F', 3.0), ('6F', 3.0), ('ROOF', 3.0)])
    for k, (st, _) in enumerate(m.stories):
        roof, H = st == 'ROOF', m.H(st)
        g = frame(m, st, gx, gy, G2 if k < 4 else (300, 550), C2a if k < 3 else C2b)
        wl = CHB * (H - .6) if H else CHB
        use = 'ROOF DECK' if roof else 'RESIDENTIAL'
        for (d, a, b), n in g.items():
            if not H:
                if b in (gy[0], gy[-1]) and d == 'X' or d == 'Y' and a in (gx[0], gx[-1]): m.wall(n, st, wl)
            elif d == 'X' or b != gy[1] or a in (gx[0], gx[-1]): m.wall(n, st, wl)   # demising, corridor, exterior
        for i, x in enumerate(gx[:-1]):
            m.slab(x, gy[1], x + 6, gy[2], st, 125, 'ROOF DECK' if roof else 'HALLWAY')
            for y0, y1, back in ((gy[0], gy[1], 0), (gy[2], gy[3], 1)):
                b = m.beam(x + 3, y0, x + 3, y1, st, (250, 450), 'B')
                core = back and i in (0, 3, 6)                                  # stairs at both ends, lift at the middle
                if core and not roof:
                    if i == 3:
                        m.wall(b, st, wl)
                    else:
                        stair(m, st, [g['Y', x, y0], b], 3)
                    m.slab(x + 3, y0, x + 6, y1, st, 125, use)
                else:
                    u = 'MECH DECK' if roof and core else use
                    m.slab(x, y0, x + 3, y1, st, 125, u); m.slab(x + 3, y0, x + 6, y1, st, 125, u)
        if not roof:
            for x in gx: m.beam(x, -1.2, x, 0, st, (300, 450))
            for x in gx[:-1]:
                m.wall(m.beam(x, -1.2, x + 6, -1.2, st, (200, 450), 'B'), st, 1.0)
                m.slab(x, -1.2, x + 6, 0, st, 125, 'BALCONY')
    return m


def com01():
    gx, gy = cum(*[8] * 6), cum(*[8] * 4)
    m = Model('COM-01', 'Three-storey retail building with central atrium', gx, gy, [('2F', 4.5), ('3F', 4.2), ('ROOF', 4.2)])
    for st, _ in m.stories:
        roof, H = st == 'ROOF', m.H(st)
        g = frame(m, st, gx, gy, G3, C3, skip=() if roof else {('Y', gx[3], gy[1])})
        for (d, a, b), n in g.items():                                          # storefront 1.5 kPa, CHB at the back
            if d == 'X' and b == gy[-1] or d == 'Y' and a in (gx[0], gx[-1]): m.wall(n, st, CHB * (H - .75) if H else CHB * 1.2)
            if d == 'X' and b == gy[0]: m.wall(n, st, 1.5 * (H - .75) if H else CHB * 1.2)
        for i, x in enumerate(gx[:-1]):
            for j, y in enumerate(gy[:-1]):
                if not roof and i in (2, 3) and j == 1:                         # atrium 16 x 8 m, roofed over
                    continue
                b = m.beam(x + 4, y, x + 4, y + 8, st, (300, 600), 'B')
                use = 'ROOF DECK' if roof else 'RETAIL'
                if not roof and j == 3 and i in (0, 5):                         # exit stairs
                    if i == 0:
                        stair(m, st, [g['Y', x, y], b], 4); m.slab(x + 4, y, x + 8, y + 8, st, 150, use)
                    else:
                        stair(m, st, [g['Y', x + 8, y], b], 4); m.slab(x, y, x + 4, y + 8, st, 150, use)
                    continue
                if roof and i in (0, 5) and j == 3: use = 'MECH DECK'
                m.slab(x, y, x + 4, y + 8, st, 150, use); m.slab(x + 4, y, x + 8, y + 8, st, 150, use)
        if st == '2F':                                                          # front canopy
            for x in gx: m.beam(x, -2, x, 0, st, (300, 500))
            for x in gx[:-1]:
                m.beam(x, -2, x + 8, -2, st, (250, 500), 'B'); m.slab(x, -2, x + 8, 0, st, 125, 'CANOPY')
    return m


def mix01():
    gx, gy = cum(*[8] * 8), cum(*[8] * 4)
    m = Model('MIX-01', 'Mixed-use complex: two-storey retail podium with two residential towers', gx, gy,
              [('2F', 4.5), ('3F', 4.2)] + [(f'{n}F', 3.2) for n in range(4, 8)] + [("ROOF", 3.2)])
    towers = {'TA': gx[0:4], 'TB': gx[5:9]}
    ty = gy[1:4]
    under = lambda x, y: y in ty and any(x in t for t in towers.values())
    for k, (st, _) in enumerate(m.stories):
        roof, H = st == 'ROOF', m.H(st)
        if k < 2:                                                               # podium
            g = frame(m, st, gx, gy, G4P, lambda x, y: C4a if under(x, y) else C4p, 5)
            for (d, a, b), n in g.items():
                edge = d == 'X' and b in (gy[0], gy[-1]) or d == 'Y' and a in (gx[0], gx[-1])
                if edge: m.wall(n, st, (1.5 if b == gy[0] and d == 'X' else CHB) * (H - .75) if k == 0 else CHB * 1.2)
                if k == 1:                                                      # tower exterior walls start on the podium deck
                    for t in towers.values():
                        if d == 'X' and b in (ty[0], ty[-1]) and t[0] <= a < t[-1] or d == 'Y' and a in (t[0], t[-1]) and ty[0] <= b < ty[-1]:
                            m.wall(n, st, CHB * (H - .75) - (CHB * 1.2 if edge else 0))
            for i, x in enumerate(gx[:-1]):
                for j, y in enumerate(gy[:-1]):
                    b = m.beam(x + 4, y, x + 4, y + 8, st, (300, 600), 'B')
                    intower = j in (1, 2) and i not in (3, 4)
                    use = 'RETAIL' if k == 0 else 'RESIDENTIAL' if intower else 'AMENITY DECK'
                    if j == 2 and i in (1, 6):                                  # stair and lift core of each tower
                        stair(m, st, [g['Y', x, y], b], 4)
                    else:
                        m.slab(x, y, x + 4, y + 8, st, 150, use)
                    m.slab(x + 4, y, x + 8, y + 8, st, 150, use)
            continue
        for dn, tx in towers.items():
            g = frame(m, st, tx, ty, G4T, C4a if k < 4 else C4b, 5)
            for (d, a, b), n in g.items():
                if d == 'X' and b in (ty[0], ty[-1]) or d == 'Y' and a in (tx[0], tx[-1]): m.wall(n, st, CHB * (H - .75) if H else CHB)
                elif H and d == 'X': m.wall(n, st, CHB * (H - .75))              # corridor wall on the centre line
            for i, x in enumerate(tx[:-1]):
                for j, y in enumerate(ty[:-1]):
                    b = m.beam(x + 4, y, x + 4, y + 8, st, (300, 550), 'B')
                    core = i == 1 and j == 1
                    use = 'ROOF DECK' if roof else 'RESIDENTIAL'
                    if core and not roof:
                        stair(m, st, [g['Y', x, y], b], 4)
                    else:
                        m.slab(x, y, x + 4, y + 8, st, 150, 'MECH DECK' if core else use, dn)
                    m.slab(x + 4, y, x + 8, y + 8, st, 150, 'MECH DECK' if core and roof else use, dn)
    return m


def cells_model(name, title, gx, gy, stories, cells, use, size, cores=(), ext=lambda k: CHB, fc=4, slab=125, walls=(), tw=None):
    """Any plan made of grid cells. cells(k) gives the cells (i, j) of floor k; they may only shrink going up.
    size(k) gives (girder, beam, column). cores are cells whose left half is a stair opening.
    walls are grid edges (direction, i, j) with a full-height shear wall, tw(k) mm thick, in place of the end columns."""
    ends = {q for d, i, j in walls for q in ((i, j), (i + (d == 'X'), j + (d == 'Y')))}
    m = Model(name, title, gx, gy, stories)
    n = len(stories)

    def edges(c):                               # girder position -> number of cells beside it
        e = {}
        for i, j in c:
            for q in (('X', i, j), ('X', i, j + 1), ('Y', i, j), ('Y', i + 1, j)): e[q] = e.get(q, 0) + 1
        return e
    for k, (st, _) in enumerate(stories):
        here, above, H = set(cells(k)), set(cells(k + 1)) if k + 1 < n else set(), m.H(st)
        G, B, C = size(k)
        for i, j in sorted({(i + a, j + b) for i, j in here for a in (0, 1) for b in (0, 1)} - ends): m.col(gx[i], gy[j], st, C(i, j) if callable(C) else C, fc)
        E, up, g = edges(here), edges(above), {}
        for q, (d, i, j) in enumerate(walls, 1):                                # split where the floor beam lands
            a, b = (gx[i], gy[j]), (gx[i + (d == 'X')], gy[j + (d == 'Y')])
            m.shear([a, ((a[0] + b[0]) / 2, a[1]), b] if d == 'X' else [a, b], st, tw(k), f'P{q}')
        for d, i, j in sorted(E):
            if (d, i, j) in walls:                                              # floor beam cast in the wall, so slabs and girders tie in
                g[d, i, j] = m.beam(gx[i], gy[j], gx[i + (d == 'X')], gy[j + (d == 'Y')], st, B, 'B')
                m.heads.add((g[d, i, j], st))
                if E[d, i, j] == 1 and (d, i, j) not in up: m.wall(g[d, i, j], st, CHB * 1.0)
                continue
            g[d, i, j] = m.beam(gx[i], gy[j], gx[i + (d == 'X')], gy[j + (d == 'Y')], st, G, fc=fc)
            if up.get((d, i, j)) == 1: m.wall(g[d, i, j], st, ext(k + 1) * (H - G[1] / 1000))
            elif E[d, i, j] == 1: m.wall(g[d, i, j], st, CHB * 1.0)                 # parapet
        for i, j in sorted(here):
            x0, x1, y0, y1 = gx[i], gx[i + 1], gy[j], gy[j + 1]
            xm = (x0 + x1) / 2
            b = m.beam(xm, y0, xm, y1, st, B, 'B')
            u = use(k, (i, j) in above)
            if (i, j) in cores and (i, j) in above:
                stair(m, st, [g['Y', i, j], b], xm - x0)
            else:
                m.slab(x0, y0, xm, y1, st, slab, 'MECH DECK' if (i, j) in cores else u)
            m.slab(xm, y0, x1, y1, st, slab, u)
    return m


def grid(nx, ny): return {(i, j) for i in range(nx) for j in range(ny)}


def res03():
    return cells_model('RES-03', 'Five-storey L-shaped condominium', cum(*[6] * 7), cum(*[6] * 5), [('2F', 3.5)] + [(f'{n}F', 3.0) for n in (3, 4, 5)] + [('ROOF', 3.0)],
                       lambda k: {(i, j) for i, j in grid(7, 5) if i < 2 or j < 2}, lambda k, up: 'RESIDENTIAL' if up else 'ROOF DECK',
                       lambda k: ((400, 600), (250, 450), (600, 600) if k < 3 else (550, 550)), cores={(6, 1), (2, 1), (1, 4)})


def com02():
    return cells_model('COM-02', 'Six-storey office building with setback at the fifth floor', cum(*[7.5] * 6), cum(*[8] * 3), [('2F', 4.5)] + [(f'{n}F', 3.8) for n in (3, 4, 5, 6)] + [('ROOF', 3.8)],
                       lambda k: grid(6, 3) if k < 4 else {c for c in grid(6, 3) if 0 < c[0] < 5}, lambda k, up: 'OFFICE' if up else 'ROOF DECK' if k == 5 else 'AMENITY DECK',
                       lambda k: ((450, 750), (300, 600), (800, 800) if k < 3 else (700, 700)), cores={(1, 2), (4, 0)}, ext=lambda k: 1.5, fc=5, slab=150)


def com03():
    return cells_model('COM-03', 'Two-storey U-shaped shopping strip', cum(*[7] * 8), cum(*[7.5] * 4), [('2F', 4.5), ('ROOF', 4.2)],
                       lambda k: {(i, j) for i, j in grid(8, 4) if j == 3 or i < 2 or i > 5}, lambda k, up: 'RETAIL' if up else 'ROOF DECK',
                       lambda k: ((350, 650), (250, 550), (550, 550)), cores={(0, 0), (7, 0), (4, 3)}, ext=lambda k: 2.0, slab=150)


def mix02():
    ring = grid(6, 5) - {(i, j) for i in (2, 3) for j in (1, 2, 3)}
    return cells_model('MIX-02', 'Mixed-use courtyard block: retail below, apartments around a deck', cum(7, 6, 7, 7, 6, 7), cum(7, 6, 7, 6, 7),
                       [('2F', 4.5), ('3F', 4.2), ('4F', 3.2), ('5F', 3.2), ('6F', 3.2), ('ROOF', 3.2)],
                       lambda k: grid(6, 5) if k < 2 else ring, lambda k, up: 'RETAIL' if k == 0 else ('RESIDENTIAL' if up else 'AMENITY DECK' if k == 1 else 'ROOF DECK'),
                       lambda k: ((450, 700), (300, 550), (850, 850) if k < 2 else (650, 650)), cores={(0, 0), (5, 4), (1, 2)}, fc=5, slab=150)


# ---- with shear walls: dual system, R = 8.5, Ct = 0.0488 (0.02 in ETABS) ----
def dual(m):
    m.CT = 0.02
    return m


def res04():
    return dual(cells_model('RES-04', 'Ten-storey condominium with shear walls, central corridor', cum(*[6] * 7), cum(7, 3, 7), [('2F', 3.8)] + [(f'{n}F', 3.1) for n in range(3, 11)] + [('ROOF', 3.1)],
                            lambda k: grid(7, 3), lambda k, up: 'RESIDENTIAL' if up else 'ROOF DECK', lambda k: ((350, 600), (250, 500), (650, 650) if k < 5 else (550, 550)),
                            cores={(0, 2), (3, 2), (6, 2)}, fc=5, slab=125, tw=lambda k: 350 if k < 5 else 300,
                            walls=[('Y', 1, 0), ('Y', 6, 0), ('Y', 1, 2), ('Y', 6, 2), ('X', 2, 1), ('X', 4, 1), ('X', 2, 2), ('X', 4, 2)]))


def res05():
    return dual(cells_model('RES-05', 'Fourteen-storey point tower with central core and perimeter shear walls', cum(6, 6, 7, 6, 6), cum(6, 6, 7, 6, 6), [('2F', 4.2)] + [(f'{n}F', 3.1) for n in range(3, 15)] + [('ROOF', 3.1)],
                            lambda k: grid(5, 5), lambda k, up: 'RESIDENTIAL' if up else 'ROOF DECK', lambda k: ((400, 600), (250, 500), (850, 850) if k < 5 else (700, 700) if k < 10 else (600, 600)),
                            cores={(2, 2)}, fc=5, slab=125, tw=lambda k: 400 if k < 5 else 300,
                            walls=[('X', 2, 3), ('Y', 2, 2), ('Y', 3, 2), ('X', 2, 0), ('X', 2, 5), ('Y', 0, 2), ('Y', 5, 2)]))


def com04():
    return dual(cells_model('COM-04', 'Eight-storey office building with two C-shaped cores', cum(*[8] * 6), cum(*[8] * 3), [('2F', 4.5)] + [(f'{n}F', 3.8) for n in range(3, 9)] + [('ROOF', 3.8)],
                            lambda k: grid(6, 3), lambda k, up: ('RETAIL' if k == 0 else 'OFFICE') if up else 'ROOF DECK', lambda k: ((450, 700), (300, 600), (800, 800) if k < 4 else (650, 650)),
                            cores={(1, 1), (4, 1)}, ext=lambda k: 1.5, fc=5, slab=150, tw=lambda k: 350 if k < 4 else 300,
                            walls=[('X', 1, 1), ('X', 1, 2), ('Y', 1, 1), ('X', 4, 1), ('X', 4, 2), ('Y', 5, 1), ('Y', 0, 1), ('Y', 6, 1)]))


def mix03():
    tower = {(i, j) for i in (2, 3, 4, 5) for j in (1, 2, 3)}
    col = lambda k: lambda i, j: (650, 650) if not (2 <= i <= 6 and 1 <= j <= 4) else (1100, 1100) if k < 5 else (900, 900) if k < 9 else (700, 700)
    return dual(cells_model('MIX-03', 'Mixed-use complex: three-storey retail podium with a ten-storey residential tower', cum(*[8] * 8), cum(*[8] * 5),
                            [('2F', 4.5), ('3F', 4.2), ('4F', 4.2)] + [(f'{n}F', 3.2) for n in range(5, 14)] + [('ROOF', 3.2)],
                            lambda k: grid(8, 5) if k < 3 else tower, lambda k, up: 'RETAIL' if k < 2 else ('RESIDENTIAL' if up else 'AMENITY DECK' if k == 2 else 'ROOF DECK'),
                            lambda k: ((450, 700), (300, 600), col(k)), cores={(3, 2), (4, 2)}, fc=5, slab=150, tw=lambda k: 400 if k < 7 else 300,
                            walls=[('Y', 2, 2), ('Y', 4, 2), ('Y', 6, 2), ('X', 2, 1), ('X', 5, 1), ('X', 2, 4), ('X', 5, 4)]))


def house03():
    """Two-storey detached house: narrow front with the right bay stepped forward, concrete porch canopy, metal roof with 1 m eaves."""
    m = Model('HOUSE-03', 'Two-storey detached house with porch canopy and metal roof', [-2.4, 0, 3, 6.6], [-1.5, 0, 0.9, 4.2, 8], [('2F', 3.0), ('ROOF', 2.8)])
    m.grade = 40
    B, Bs, C, eave = (250, 400), (200, 350), (300, 300), 1.0
    cols = [(0, .9), (0, 4.2), (0, 8), (3, 0), (3, 4.2), (3, 8), (6.6, 0), (6.6, 4.2), (6.6, 8)]
    for st, _ in m.stories:
        g = {}
        for x, y in cols + ([(-2.4, -1.5), (-2.4, .9), (3, -1.5)] if st == '2F' else []): m.col(x, y, st, C, 3)
        for a in ((0, .9, 0, 4.2), (0, 4.2, 0, 8), (3, 0, 3, 4.2), (3, 4.2, 3, 8), (6.6, 0, 6.6, 4.2), (6.6, 4.2, 6.6, 8),
                  (0, .9, 3, .9), (3, 0, 6.6, 0), (0, 4.2, 3, 4.2), (3, 4.2, 6.6, 4.2), (0, 8, 3, 8), (3, 8, 6.6, 8)): g[a] = m.beam(*a, st, B, fc=3)
        if st == '2F':
            for a in ((-2.4, -1.5, 3, -1.5), (-2.4, -1.5, -2.4, .9), (-2.4, .9, 0, .9), (3, -1.5, 3, 0)): m.beam(*a, st, (250, 350), fc=3)   # porch
            m.beam(0, -1.5, 0, .9, st, Bs, 'B', 3)
            for x0, x1 in ((-2.4, 0), (0, 3)): m.slab(x0, -1.5, x1, .9, st, 100, 'CANOPY', fc=3)
            b = m.beam(0, 6.3, 3, 6.3, st, Bs, 'B', 3)                          # stair 3.0 x 2.1 m behind the left bay
            m.slab(0, .9, 3, 4.2, st, 125, 'HOUSE FLOOR', fc=3); m.slab(0, 6.3, 3, 8, st, 125, 'HOUSE FLOOR', fc=3)
            m.slab(3, 0, 6.6, 4.2, st, 125, 'HOUSE FLOOR', fc=3); m.slab(3, 4.2, 6.6, 8, st, 125, 'HOUSE FLOOR', fc=3)
            stair(m, st, [b, g[0, 4.2, 3, 4.2]], 2.1)
            for a, n in g.items():                                              # 150 mm CHB outside, 100 mm CHB inside
                inside = a[0] == a[2] == 3 or a[1] == a[3] == 4.2
                m.wall(n, st, (2.5 if inside else CHB) * (2.8 - .4))
        else:                                                                   # thin membrane panels carry the roof load and the diaphragm
            for x0, y0, x1, y1 in ((0, .9, 3, 4.2), (3, 0, 6.6, 4.2), (0, 4.2, 3, 8), (3, 4.2, 6.6, 8)): m.slab(x0, y0, x1, y1, st, 10, 'METAL ROOF', fc=3)
            for a, n in g.items():                                              # 1 m eaves: 0.7 dead, 1.0 live, kPa on plan
                if not (a[0] == a[2] == 3 or a[1] == a[3] == 4.2): m.wall(n, st, .7 * eave * 1.1); m.wall(n, st, 1.0 * eave * 1.1, 'LROOF')
    return m


# ---- member sizes, mm (width, depth) ----
G2, C2a, C2b = (350, 600), (600, 600), (550, 550)
G3, C3 = (400, 750), (650, 650)
G4P, G4T, C4a, C4b, C4p = (500, 750), (500, 750), (850, 850), (750, 750), (650, 650)

if __name__ == '__main__':
    for f in (res01, res02, com01, mix01, res03, com02, com03, mix02, res04, res05, com04, mix03, house03): f().write()
