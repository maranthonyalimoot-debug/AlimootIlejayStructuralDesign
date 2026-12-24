"""Architectural drawings of HOUSE-03 on the same grid as etabs-models/HOUSE-03.e2k.

    pip install ezdxf shapely matplotlib
    python3 draw_plans.py        # writes HOUSE-03-Architectural.dxf (mm, full size) and .pdf (A3)

Coordinates below are in metres: x to the right, y to the rear, front of the house at the bottom.
"""
import math, os
import ezdxf
from ezdxf.enums import TextEntityAlignment as TA
from shapely.geometry import box, Polygon, LineString, MultiLineString
from shapely.ops import unary_union

HERE = os.path.dirname(os.path.abspath(__file__))
GX, GY = [('A', -2.4), ('B', 0), ('C', 3), ('D', 6.6)], [('1', -1.5), ('2', 0), ('3', .9), ('4', 4.2), ('5', 8)]
COLS = [(0, .9), (0, 4.2), (0, 8), (3, 0), (3, 4.2), (3, 8), (6.6, 0), (6.6, 4.2), (6.6, 8)]
POSTS = [(-2.4, -1.5), (-2.4, .9), (3, -1.5)]
Z2, ZR, GRADE, HEAD = 3.0, 5.8, -.15, 2.3
EAVE, SLOPE = 5.75, math.tan(math.radians(15))
WIN = {'W1': (1.5, 1.4, 'Sliding, 2 panels'), 'W2': (1.2, 1.4, 'Sliding, 2 panels'), 'W3': (1.8, 1.4, 'Sliding, 2 panels'), 'W4': (1.2, 1.1, 'Sliding, over counter'), 'W5': (.6, .6, 'Awning, toilet and bath')}
DOOR = {'D1': (.9, 2.1, 'Main door, solid wood panel'), 'D2': (.8, 2.1, 'Bedroom, flush'), 'D3': (.7, 2.1, 'Toilet and bath, PVC'), 'D4': (.8, 2.1, 'Service door, steel')}
# mark, wall (F front left, R front right, E right side, L left side, N rear), centre along the wall
OPEN = {1: [('W1', 'F', 1.3), ('W2', 'R', 4.7), ('W2', 'E', 2.1), ('W4', 'E', 6.3), ('W2', 'N', 4.4), ('W5', 'N', 1.2), ('D4', 'N', 2.4), ('D1', 'L', 1.65)],
        2: [('W1', 'F', 1.3), ('W3', 'R', 4.9), ('W2', 'E', 1.7), ('W2', 'E', 6.1), ('W2', 'N', 5.4), ('W5', 'N', 1.4), ('W2', 'L', 2.5), ('W2', 'L', 5.25)]}
INNER = {1: [(0, 6.25, 3, 6.35), (1.8, 6.35, 1.9, 8)],
         2: [(2.95, .9, 3.05, 4.2), (0, 4.15, 3, 4.25), (4.05, 4.15, 6.6, 4.25), (4.05, 3, 4.15, 8), (3.05, 3, 4.15, 3.1), (0, 6.25, 3, 6.35), (2.95, 6.25, 3.05, 8), (3.05, 7.3, 4.15, 7.4)]}
# inside doors: mark, opening rectangle, hinge point, direction of the closed leaf, direction of the open leaf
IDOOR = {1: [('D3', (1.8, 6.6, 1.9, 7.3), (1.9, 7.3), (0, -1), (1, 0))],
         2: [('D2', (2.95, 3.2, 3.05, 4.0), (2.95, 3.2), (0, 1), (-1, 0)), ('D2', (3.15, 3, 3.95, 3.1), (3.95, 3), (-1, 0), (0, -1)),
             ('D2', (4.05, 4.5, 4.15, 5.3), (4.15, 4.5), (0, 1), (1, 0)), ('D3', (2.95, 6.5, 3.05, 7.2), (2.95, 6.5), (0, 1), (-1, 0))]}

doc = ezdxf.new('R2010', setup=True); doc.units = ezdxf.units.MM
doc.header['$INSUNITS'] = 4
msp = doc.modelspace()
doc.styles.add('ARCH', font='DejaVuSans.ttf'); doc.styles.add('ARCHB', font='DejaVuSans-Bold.ttf')
for n, c, lw in (('A-WALL', 7, 50), ('A-WALL-FILL', 253, 0), ('A-COLUMN', 250, 50), ('A-OPENING', 7, 25), ('A-STAIR', 7, 18), ('A-FIXTURE', 8, 13), ('A-THIN', 9, 9), ('A-LINE', 7, 25), ('A-CUT', 7, 60),
                 ('A-GRID', 8, 9), ('A-DIM', 7, 13), ('A-TEXT', 7, 18), ('A-HIDDEN', 8, 18), ('A-SHEET', 7, 50)):
    doc.layers.add(n, color=c, lineweight=lw)
doc.layers.get('A-GRID').dxf.linetype = 'CENTER'; doc.layers.get('A-HIDDEN').dxf.linetype = 'DASHED'


class Sheet:
    """Drawings are full size. The A3 frame around them is enlarged by the sheet scale."""
    def __init__(s, i, no, title, scale):
        s.k, s.X, s.Y = scale, i * 40000, 0
        s.ox = s.oy = 0
        w, h = 420 * scale, 297 * scale; s.size = (w, h)
        s.o = (s.X, s.Y); P = lambda x, y: (s.X + x * scale, s.Y + y * scale)
        A = dict(layer='A-SHEET')
        for a in ((8, 8, 412, 289),): msp.add_lwpolyline([P(a[0], a[1]), P(a[2], a[1]), P(a[2], a[3]), P(a[0], a[3])], close=True, dxfattribs=A)
        msp.add_line(P(8, 24), P(412, 24), A)
        for x in (150, 290, 340, 378): msp.add_line(P(x, 8), P(x, 24), A)
        s.paper(12, 17.5, 'HOUSE-03  TWO-STOREY DETACHED HOUSE', 3.4, bold=1); s.paper(12, 11.5, 'Concept drawings. All dimensions assumed; verify on site.', 2.3)
        s.paper(154, 17.5, title.upper(), 3.4, bold=1); s.paper(154, 11.5, 'Grid and storey heights match HOUSE-03.e2k', 2.3)
        s.paper(294, 17.5, 'SCALE (A3)', 2.1); s.paper(294, 11.5, f'1 : {scale}', 3)
        s.paper(344, 17.5, 'UNITS', 2.1); s.paper(344, 11.5, 'mm, levels in m', 2.3)
        s.paper(382, 17.5, 'SHEET', 2.1); s.paper(382, 11.0, no, 4.2, bold=1)

    def at(s, x, y): s.ox, s.oy = s.X + x * s.k, s.Y + y * s.k; return s      # model origin at paper x, y (mm)
    def p(s, x, y): return s.ox + x * 1000, s.oy + y * 1000
    def paper(s, x, y, t, h=2.3, al=TA.LEFT, bold=0):
        msp.add_text(t, height=h * s.k, dxfattribs=dict(layer='A-TEXT', style='ARCHB' if bold else 'ARCH')).set_placement((s.X + x * s.k, s.Y + y * s.k), align=al)
    def text(s, x, y, t, h=2.2, al=TA.MIDDLE_CENTER, bold=0, rot=0, layer='A-TEXT'):
        msp.add_text(t, height=h * s.k, rotation=rot, dxfattribs=dict(layer=layer, style='ARCHB' if bold else 'ARCH')).set_placement(s.p(x, y), align=al)
    def line(s, *pts, layer='A-LINE'): msp.add_lwpolyline([s.p(*q) for q in pts], dxfattribs=dict(layer=layer, ltscale=s.k * .5))
    def rect(s, x0, y0, x1, y1, layer='A-LINE'): msp.add_lwpolyline([s.p(x0, y0), s.p(x1, y0), s.p(x1, y1), s.p(x0, y1)], close=True, dxfattribs=dict(layer=layer, ltscale=s.k * .5))
    def circ(s, x, y, r, layer='A-FIXTURE'): msp.add_circle(s.p(x, y), r * 1000, dxfattribs=dict(layer=layer))
    def ell(s, x, y, a, b, layer='A-FIXTURE'): msp.add_ellipse(s.p(x, y), (a * 1000, 0) if a >= b else (0, b * 1000), min(a, b) / max(a, b), dxfattribs=dict(layer=layer))
    def shape(s, g, layer='A-WALL', fill=None):
        for q in getattr(g, 'geoms', [g]):
            if q.is_empty: continue
            if q.geom_type == 'Polygon':
                rings = [q.exterior, *q.interiors]
                if fill:
                    h = msp.add_hatch(color=ezdxf.const.BYLAYER, dxfattribs=dict(layer=fill))
                    for i, r in enumerate(rings): h.paths.add_polyline_path([s.p(*c) for c in r.coords], is_closed=True, flags=1 if i == 0 else 16)
                for r in rings: msp.add_lwpolyline([s.p(*c) for c in r.coords], close=True, dxfattribs=dict(layer=layer))
            elif q.geom_type in ('LineString', 'LinearRing'): s.line(*q.coords, layer=layer)
    def dim(s, a, b, off, vert=False, txt='<>'):
        """Dimension between a and b with the dimension line at coordinate off."""
        k = s.k; ov = dict(dimtxt=2.0 * k, dimasz=1.2 * k, dimexe=.8 * k, dimexo=1.5 * k, dimgap=.6 * k, dimdec=0, dimtad=1, dimblk='OBLIQUE', dimtih=0, dimtoh=0, dimclrt=7, dimlfac=1, dimtxsty='ARCH', dimtix=1)
        d = msp.add_linear_dim(base=s.p(off, 0) if vert else s.p(0, off), p1=s.p(*a), p2=s.p(*b), angle=90 if vert else 0, text=txt, dimstyle='EZDXF', override=ov, dxfattribs=dict(layer='A-DIM')); d.render()
    def title(s, x, y, t, sub=''):
        """x, y on paper (mm)."""
        s.paper(x, y, t, 3.6, bold=1)
        if sub: s.paper(x, y - 5, sub, 2.2)


def side(w, c, W):
    """Opening rectangle in plan for an opening of width W centred at c in wall w."""
    a, b = c - W / 2, c + W / 2
    return {'F': (a, .75, b, .9), 'R': (a, -.15, b, 0), 'E': (6.6, a, 6.75, b), 'L': (-.15, a, 0, b), 'N': (a, 8, b, 8.15)}[w]


FOOT = unary_union([box(-.15, .75, 6.75, 8.15), box(2.85, -.15, 6.75, .75)])
INSIDE = unary_union([box(0, .9, 6.6, 8), box(3, 0, 6.6, .9)])
STAIR = dict(x0=0, land=1.0, y=(4.325, 5.225, 5.3, 6.2), t=.25)


def grids(s, posts=True, lo=-3.05, bot=-2.75):
    for n, x in GX:
        s.line((x, bot), (x, 9.0), layer='A-GRID'); s.circ(x, 9.0 + .004 * s.k, .004 * s.k, 'A-DIM'); s.text(x, 9.0 + .004 * s.k, n, 2.6, bold=1)
    for n, y in GY:
        s.line((lo - .1, y), (7.4, y), layer='A-GRID'); s.circ(lo - .1 - .004 * s.k, y, .004 * s.k, 'A-DIM'); s.text(lo - .1 - .004 * s.k, y, n, 2.6, bold=1)


def tag(s, x, y, t): s.ell(x, y, .0052 * s.k, .0032 * s.k, 'A-DIM'); s.text(x, y, t, 1.9)


def stairs(s, fl):
    a0, a1, b0, b1 = STAIR['y']; L = STAIR['land']; t = STAIR['t']; K = 'A-STAIR'
    if fl == 1:
        cut = L + 3.4 * t
        for i in range(9):
            x = L + (8 - i) * t
            if x > cut: s.line((x, a0), (x, a1), layer=K)
        s.line((cut - .15, a0), (cut + .02, 4.72), (cut - .1, 4.80), (cut + .15, a1), layer=K)
        s.line((cut, a1), (3, a1), layer=K)
        for i in range(8): s.line((L + i * t, b0), (L + i * t, b1), layer='A-HIDDEN')
        s.line((L, a0), (L, b1), layer='A-HIDDEN'); s.line((L, b0), (2.75, b0), layer='A-HIDDEN')
        s.line((3.0, 4.775), (2.1, 4.775), layer=K); s.line((2.22, 4.83), (2.1, 4.775), (2.22, 4.72), layer=K); s.text(3.32, 4.775, 'UP 17R', 1.9)
        s.text(1.75, 5.75, 'STORAGE UNDER', 1.7)
    else:
        for i in range(9): s.line((L + i * t, a0), (L + i * t, a1), layer=K)
        for i in range(8): s.line((L + i * t, b0), (L + i * t, b1), layer=K)
        s.rect(L, a1, 3.0, b0, K); s.line((3.0, 4.35), (3.0, b0), layer='A-OPENING'); s.line((3.05, 4.35), (3.05, b0), layer='A-OPENING')
        s.line((3.0, 5.75), (.5, 5.75), (.5, 4.775), (2.9, 4.775), layer=K); s.line((2.78, 4.83), (2.9, 4.775), (2.78, 4.72), layer=K); s.text(3.33, 5.75, 'DN 17R', 1.9)


def bed(s, x, y, w, l, up=True):
    K = 'A-FIXTURE'; s.rect(x, y, x + w, y + l, K); e = y + l if up else y; d = -1 if up else 1
    n = 2 if w > 1.2 else 1
    for i in range(n): c = x + w * (i + .5) / n; s.rect(c - .27, min(e + d * .08, e + d * .42), c + .27, max(e + d * .08, e + d * .42), K)
    s.line((x, e + d * .55), (x + w, e + d * .55), layer=K)


def wc(s, x, y): s.rect(x - .2, y - .18, x + .2, y, 'A-FIXTURE'); s.ell(x, y - .4, .18, .24)
def room(s, x, y, n, a='', lv=''):
    s.text(x, y, n, 2.5, bold=1)
    if a: s.text(x, y - .17, a, 1.9)
    if lv: s.text(x, y - .32, lv, 1.8)


def plan(s, fl):
    w = [FOOT.difference(INSIDE)] + [box(*q) for q in INNER[fl]]
    op = [box(*side(b, c, (WIN | DOOR)[m][0])) for m, b, c in OPEN[fl]] + [box(*q[1]) for q in IDOOR[fl]]
    if fl == 2: op.append(box(4.05, 7.45, 4.15, 7.95))                         # closet opening of bedroom 3
    ho = [unary_union(op).buffer(.001, join_style=2)]
    cs = unary_union([box(x - .15, y - .15, x + .15, y + .15) for x, y in COLS])
    s.shape(unary_union(w).intersection(FOOT).difference(ho[0]).difference(cs), 'A-WALL', 'A-WALL-FILL')
    for x, y in COLS + (POSTS if fl == 1 else []): s.shape(box(x - .15, y - .15, x + .15, y + .15), 'A-COLUMN', 'A-COLUMN')
    for m, b, c in OPEN[fl]:
        x0, y0, x1, y1 = side(b, c, (WIN | DOOR)[m][0]); v = b in 'EL'
        if m[0] == 'W':
            s.rect(x0, y0, x1, y1, 'A-OPENING'); xm, ym = (x0 + x1) / 2, (y0 + y1) / 2
            if v: s.line((xm - .02, y0), (xm - .02, ym + .03), layer='A-OPENING'); s.line((xm + .02, ym - .03), (xm + .02, y1), layer='A-OPENING')
            else: s.line((x0, ym - .02), (xm + .03, ym - .02), layer='A-OPENING'); s.line((xm - .03, ym + .02), (x1, ym + .02), layer='A-OPENING')
        d = .24
        tx, ty = {'F': (c - .45 * (fl == 1), .75 - d), 'R': (c, -.15 - d), 'E': (6.75 + d + .06, c), 'L': (-.15 - d - .06, c + .3 * (m == 'D1')), 'N': (c, 8.15 + d)}[b]
        tag(s, tx, ty, m)
    leaf = [(m, h, a, b) for m, _, h, a, b in IDOOR[fl]] + ([('D1', (0, 1.2), (0, 1), (1, 0)), ('D4', (2.0, 8.0), (1, 0), (0, -1))] if fl == 1 else [])
    for m, h, a, b in leaf:
        W = DOOR[m][0]; s.line(h, (h[0] + b[0] * W, h[1] + b[1] * W), layer='A-OPENING')
        t = [math.degrees(math.atan2(v[1], v[0])) for v in (a, b)]
        if (t[1] - t[0]) % 360 > 180: t.reverse()
        msp.add_arc(s.p(*h), W * 1000, t[0], t[1], dxfattribs=dict(layer='A-STAIR'))
        if m == 'D3' and fl == 1: tag(s, 1.53, 6.95, m)
        elif m not in ('D1', 'D4'): tag(s, h[0] + a[0] * W * .5 + b[0] * W * .5, h[1] + a[1] * W * .5 + b[1] * W * .5, m)
    stairs(s, fl); K = 'A-FIXTURE'
    if fl == 1:
        s.shape(Polygon([(-2.7, -1.8), (3.3, -1.8), (3.3, -.15), (2.85, -.15), (2.85, .75), (-.15, .75), (-.15, 2.4), (-2.7, 2.4)]).exterior, 'A-LINE')
        s.shape(LineString([(-.15, 1.025), (-2.525, 1.025), (-2.525, -1.625), (3.125, -1.625), (3.125, -.15)]), 'A-HIDDEN')
        s.line((-.15, .95), (-.75, .95), (-.75, 2.35), (-.15, 2.35), layer='A-HIDDEN')
        room(s, -1.35, -.35, 'PORCH', 'canopy over', 'FL -0.05'); room(s, 4.75, 3.1, 'LIVING ROOM', '15.1 sq m', 'FL ±0.00'); room(s, 1.55, 3.55, 'FOYER / FAMILY', '9.9 sq m')
        room(s, 4.75, 7.02, 'KITCHEN / DINING', '13.7 sq m'); s.text(.95, 6.98, 'T & B', 2.2, bold=1); s.text(2.45, 6.48, 'LAUNDRY', 1.9, bold=1)
        s.rect(5.7, .45, 6.5, 2.55 - .3, K); s.line((6.3, .45), (6.3, 2.25), layer=K); s.line((5.7, 1.35), (6.3, 1.35), layer=K)          # sofa
        s.rect(4.55, 1.05, 5.25, 1.45, K); s.rect(3.15, .75, 3.5, 2.15, K); s.text(3.33, 1.45, 'TV', 1.6, rot=90)
        s.rect(1.2, 1.0, 2.8, 1.7, K); s.line((1.2, 1.17), (2.8, 1.17), layer=K); s.line((2.0, 1.17), (2.0, 1.7), layer=K)
        s.rect(6.0, 4.45, 6.6, 7.4, K); s.rect(4.95 + .1, 7.4, 6.6, 8.0, K)                                                               # counters
        s.rect(6.1, 5.95, 6.5, 6.65, K); s.circ(6.3, 6.3, .02); [s.circ(5.55 + a, 7.7 + b, .09) for a in (0, .3) for b in (-.13, .13)]
        s.rect(6.02, 4.45, 6.58, 5.05, K); s.text(6.3, 4.75, 'REF', 1.7)
        s.rect(3.95, 5.0, 4.75, 6.2, K)
        for y in (5.3, 5.9): s.rect(3.5, y - .2, 3.9, y + .2, K); s.rect(4.8, y - .2, 5.2, y + .2, K)
        s.line((.85, 6.35), (.85, 8), layer=K); s.circ(.42, 7.6, .06); wc(s, 1.35, 7.98); s.rect(1.0, 6.37, 1.5, 6.77, K); s.ell(1.25, 6.57, .17, .12)
    else:
        s.shape(box(-2.525, -1.625, 3.125, 1.025).difference(FOOT), 'A-LINE'); s.text(-1.0, -.45, 'CANOPY BELOW', 2.0)
        s.text(-1.0, -.65, 'slope to drain', 1.7)
        s.rect(-.75, .95 + .1, -.15, 2.35, 'A-HIDDEN')
        room(s, 4.75, 2.62, 'BEDROOM 1', '13.5 sq m', 'FL +3.00'); room(s, 1.45, 3.72, 'BEDROOM 2', '9.6 sq m'); room(s, 5.55, 5.1, 'BEDROOM 3', '9.2 sq m'); s.text(1.55, 7.02, 'T & B', 2.2, bold=1); s.text(3.56, 6.75, 'HALL', 2.2, bold=1)
        bed(s, 3.15 + .55, .15, 1.5, 1.95, up=False); s.rect(3.2, .2, 3.6, .6, K); s.rect(5.3, .15, 5.7, .55, K); s.rect(4.15, 3.6, 6.6, 4.15, K); s.line((4.15, 3.87), (6.6, 3.87), layer=K); s.text(6.0, 3.74, 'CLOSET', 1.6)
        bed(s, .15, 1.1, 1.2, 1.95, up=False); s.rect(1.45, 1.0, 2.75, 1.5, K); s.text(2.1, 1.25, 'DESK', 1.6)
        bed(s, 5.45, 5.95, 1.05, 1.95); s.rect(5.0, 7.55, 5.4, 7.95, K); s.rect(3.05, 7.4, 4.05, 8, K); s.line((3.15, 7.7), (4.05, 7.7), layer=K); s.text(3.6, 7.55, 'CLOSET', 1.6)
        s.line((.9, 6.35), (.9, 8), layer=K); s.circ(.45, 7.6, .06); wc(s, 1.45, 7.98); s.rect(1.95, 7.55, 2.7, 8.0, K); s.ell(2.3, 7.78, .2, .14)
    grids(s)
    # dimensions
    X = [x for _, x in GX]; Y = [y for _, y in GY]
    for a, b in zip(X, X[1:]): s.dim((a, 8.3), (b, 8.3), 8.62)
    for a, b in zip(Y, Y[1:]): s.dim((-2.7, a), (-2.7, b), -3.0, True)
    c = [-2.4, .55, 2.05, 3.0, 4.1 if fl == 1 else 4.0, 5.3 if fl == 1 else 5.8, 6.6]
    for a, b in zip(c, c[1:]): s.dim((a, -1.9), (b, -1.9), -2.15)
    s.dim((-.15, -1.9), (6.75, -1.9), -2.55)
    e = [0] + [v for q in sorted((c - WIN[m][0] / 2, c + WIN[m][0] / 2) for m, b, c in OPEN[fl] if b == 'E') for v in q] + [8]
    for a, b in zip(e, e[1:]): s.dim((7.55, a), (7.55, b), 7.95, True)
    s.dim((7.55, -.15), (7.55, 8.15), 8.35, True)
    y = 4.8                                                                   # section mark
    for x, d in ((-.85, 1), (7.15, 1)): s.line((x - .15, y), (x + .15, y), layer='A-CUT'); s.line((x, y), (x, y + .25), (x - .06, y + .17), layer='A-OPENING'); s.line((x, y + .25), (x + .06, y + .17), layer='A-OPENING'); s.text(x, y - .17, 'A', 2.6, bold=1)


# ---- roof: hips at 15 degrees, level eaves all round. Each face: plan outline and height above the eave ----
XL, XM, XR, YF, YS, YB = -1.15, 1.85, 7.75, -1.15, -.25, 9.15
h2, h1 = (XR - XM) / 2, (XR - XL) / 2
r2, r1 = XM + h2, XL + h1
ROOF = {'front2': ([(XM, YF), (XR, YF), (r2, YF + h2)], lambda x, y: y - YF, (0, -1)), 'left2': ([(XM, YF), (r2, YF + h2), (r2, YS + h2), (XM, YS)], lambda x, y: x - XM, (-1, 0)),
        'front1': ([(XL, YS), (XM, YS), (r2, YS + h2), (r1, YS + h1)], lambda x, y: y - YS, (0, -1)),
        'right': ([(XR, YF), (XR, YB), (r1, YB - h1), (r1, YS + h1), (r2, YS + h2), (r2, YF + h2)], lambda x, y: XR - x, (1, 0)),
        'back': ([(XL, YB), (r1, YB - h1), (XR, YB)], lambda x, y: YB - y, (0, 1)), 'left1': ([(XL, YS), (r1, YS + h1), (r1, YB - h1), (XL, YB)], lambda x, y: x - XL, (-1, 0))}
EAVES = unary_union([box(XL, YS, XR, YB), box(XM, YF, XR, YB)])


def roof(s):
    s.shape(EAVES.exterior, 'A-WALL'); s.shape(EAVES.buffer(-.12, join_style=2).exterior, 'A-THIN')
    s.shape(FOOT.exterior, 'A-HIDDEN'); s.shape(box(-2.525, -1.625, 3.125, 1.025).difference(EAVES), 'A-LINE')
    for P, _, n in ROOF.values(): s.shape(Polygon(P).exterior, 'A-LINE')
    for x, y, n in ((4.8, -.1, (0, -1)), (1.0, 1.15, (0, -1)), (6.6, 4.4, (1, 0)), (3.3, 7.6, (0, 1)), (.2, 4.4, (-1, 0))):
        e = (x + n[0] * .7, y + n[1] * .7); s.line((x, y), e, layer='A-OPENING'); u = (-n[1], n[0])
        s.line((e[0] - n[0] * .14 + u[0] * .07, e[1] - n[1] * .14 + u[1] * .07), e, (e[0] - n[0] * .14 - u[0] * .07, e[1] - n[1] * .14 - u[1] * .07), layer='A-OPENING')
        s.text(x - n[0] * (.32 if n[0] else 0), y - n[1] * .17, '15°', 2.0)
    s.text(2.55, 4.62, 'RIDGE', 1.8); s.text(2.35, .85, 'VALLEY', 1.8, rot=45); s.text(5.3, 6.95, 'HIP', 1.8, rot=45); s.text(-1.0 - .75, -.7, 'CANOPY', 2.0, bold=1)
    for x, y in ((XL + .06, YB - .06), (XR - .06, YB - .06), (XR - .06, YF + .06), (XL + .06, YS + .06)): s.circ(x, y, .05, 'A-OPENING')
    s.text(XR - .3, YB + .2, 'DS', 1.9); s.text(XL + .3, YB + .2, 'DS', 1.9); s.text(XR - .3, YF - .2, 'DS', 1.9); s.text(XL - .22, YS + .2, 'DS', 1.9)
    s.dim((XL, 9.3), (-.15, 9.3), 9.75); s.dim((-.15, 9.3), (6.75, 9.3), 9.75); s.dim((6.75, 9.3), (XR, 9.3), 9.75); s.dim((XL, 9.3), (XR, 9.3), 10.15)
    s.dim((7.9, YF), (7.9, -.15), 8.2, True); s.dim((7.9, -.15), (7.9, 8.15), 8.2, True); s.dim((7.9, 8.15), (7.9, YB), 8.2, True); s.dim((7.9, YF), (7.9, YB), 8.6, True)


class View:
    """Elevation by painter's algorithm: nearest parts first, lines behind them are clipped away."""
    def __init__(v, s, d):
        v.s, v.d, v.items = s, d, []
        v.u = {'F': lambda x, y: x, 'N': lambda x, y: -x, 'L': lambda x, y: -y, 'E': lambda x, y: y}[d]
        v.depth = {'F': lambda x, y: y, 'N': lambda x, y: -y, 'L': lambda x, y: x, 'E': lambda x, y: -x}[d]
    def box(v, x0, y0, x1, y1, z0, z1, extra=(), layer='A-LINE'):
        a, b = sorted((v.u(x0, y0), v.u(x1, y1))); v.items.append((min(v.depth(x0, y0), v.depth(x1, y1)), box(a, z0, b, z1), list(extra), layer))
    def draw(v):
        mask = Polygon()
        for d, g, extra, layer in sorted(v.items, key=lambda q: q[0]):
            for e, l in [(LineString(g.exterior.coords), layer)] + extra:
                r = e.difference(mask); r = r if l != 'A-THIN' else r.intersection(g); v.s.shape(r, l)
            mask = mask.union(g.buffer(1e-4))


def elevation(s, d):
    v = View(s, d); u = v.u
    if d == 'N': v.box(-.15, .75, 6.75, 8.15, GRADE, EAVE - .2)
    else: v.box(-.15, .75, 2.85, 8.15, GRADE, EAVE - .2); v.box(2.85, -.15, 6.75, 8.15, GRADE, EAVE - .2)
    v.box(-2.525, -1.625, 3.125, 1.025, 2.65, 3.0)
    for x, y in POSTS: v.box(x - .15, y - .15, x + .15, y + .15, GRADE, 2.65)
    v.box(-.75, .95, -.15, 2.35, 2.32, 2.42)
    if d != 'E': v.box(XL, YS, XR, YB, EAVE - .2, EAVE)
    if d != 'N': v.box(XM, YF, XR, YB, EAVE - .2, EAVE)
    if d in 'FL':                                                             # timber battens under the canopy edge
        n = 14 if d == 'F' else 6; a, b = (-2.4, 2.8) if d == 'F' else (-1.4, .9)
        for i in range(n + 1):
            c = a + (b - a) * i / n; v.box(*((c - .03, -1.72, c + .03, -1.66) if d == 'F' else (-2.62, c - .03, -2.56, c + .03)), 2.4, 2.72)
        v.box(*((a - .1, -1.70, b + .05, -1.68) if d == 'F' else (-2.60, a - .1, -2.58, b + .05)), 2.48, 2.54)
    for P, f, n in ROOF.values():
        if v.depth(*n) >= 0: continue
        g = Polygon([(u(x, y), EAVE + SLOPE * f(x, y)) for x, y in P]); a, _, b, t = g.bounds
        ribs = [(LineString([(a + .35 * i, 0), (a + .35 * i, 9)]).intersection(g), 'A-THIN') for i in range(1, int((b - a) / .35) + 1)]
        v.items.append((min(v.depth(x, y) for x, y in P) + 1e-3, g, ribs, 'A-LINE'))
    for fl, z in ((1, 0), (2, Z2)):
        for m, w, c in OPEN[fl]:
            if w != d and not (d == 'F' and w == 'R'): continue
            W, H = (WIN | DOOR)[m][:2]; x0, y0, x1, y1 = side(w, c, W); a, b = sorted((u(x0, y0), u(x1, y1))); top = z + (HEAD if m[0] == 'W' else 2.1); bot = top - H
            face = min(v.depth(x0, y0), v.depth(x1, y1)) - .01; R = lambda e: LineString(box(a + e, bot + (e if m[0] == 'W' else 0), b - e, top - e).exterior.coords)
            ex = [(R(.06), 'A-THIN')]
            if m in ('W1', 'W2', 'W3', 'W4'): ex.append((LineString([((a + b) / 2, bot), ((a + b) / 2, top)]), 'A-OPENING'))
            if m == 'D1': ex += [(LineString(box(a + .18, bot + p, b - .18, bot + q).exterior.coords), 'A-THIN') for p, q in ((.2, .9), (1.05, 1.85))]
            v.items.append((face, box(a, bot, b, top), ex, 'A-OPENING'))
            if m in ('W1', 'W2', 'W3'): v.items.append((face - .02, box(a - .08, bot - .42, b + .08, bot - .02), [(LineString(box(a + .02, bot - .34, b - .02, bot - .1).exterior.coords), 'A-THIN')], 'A-OPENING'))
            if w == 'R':                                                      # horizontal bar grille, as in the photo
                for i in range(7): zz = bot - .02 + (H + .1) * i / 6; v.items.append((face - .1 - i * 1e-4, box(a - .1, zz, b + .1, zz + .035), [], 'A-OPENING'))
                for xx in (a - .1, b + .065): v.items.append((face - .12, box(xx, bot - .02, xx + .035, top + .1), [], 'A-OPENING'))
            if w == 'F' and fl == 2: v.items.append((face - .5, box(a - .3, top + .06, b + .3, top + .18), [], 'A-OPENING'))
    v.draw()
    us = [u(x, y) for x, y in ((-2.55, -1.65), (7.75, 9.15), (XL, YF))]; lo, hi = min(us) - .5, max(us) + .5
    s.line((lo - .3, GRADE), (hi + .3, GRADE), layer='A-CUT')
    top = EAVE + SLOPE * h1
    for z, n in ((0, 'GROUND FL'), (Z2, 'SECOND FL'), (ZR, 'ROOF BEAM'), (top, 'RIDGE')): level(s, hi + .25, z, n)
    # grid bubbles
    G = GX if d in 'FN' else GY
    for n, c in G:
        q = u(c, 0) if d in 'FN' else u(0, c)
        s.line((q, GRADE - .15), (q, GRADE - .5), layer='A-GRID'); s.circ(q, GRADE - .5 - .003 * s.k, .003 * s.k, 'A-DIM'); s.text(q, GRADE - .5 - .003 * s.k, n, 2.1, bold=1)


def level(s, x, z, n):
    k = .001 * s.k; s.line((x, z), (x + 20 * k, z), layer='A-DIM'); s.line((x + 1 * k, z), (x + 2.2 * k, z + 1.8 * k), (x - .2 * k, z + 1.8 * k), (x + 1 * k, z), layer='A-DIM')
    s.text(x + 3.2 * k, z + 1.5 * k, f'{n}', 1.6, TA.MIDDLE_LEFT); s.text(x + 3.2 * k, z - 1.6 * k, f'{z:+.2f}' if z else '±0.00', 1.8, TA.MIDDLE_LEFT)


def section(s):
    y = 4.8; r = Z2 / 17; t, L = STAIR['t'], STAIR['land']; C = 'A-WALL'; F = 'A-WALL-FILL'
    cut = [box(-.15, GRADE - .35, 0, Z2 + .9), box(-.15, Z2 + HEAD, 0, EAVE - .02), box(6.6, GRADE - .35, 6.75, EAVE - .02)]
    s.shape(unary_union(cut), C, F)
    s.rect(-.15, Z2 + .9, 0, Z2 + HEAD, 'A-OPENING'); s.line((-.075, Z2 + .9), (-.075, Z2 + HEAD), layer='A-OPENING')    # stair window
    s.shape(box(0, -.1, 6.6, 0), C, F)
    beams = [box(x - .125, z - .4, x + .125, z) for x in (0, 3, 6.6) for z in (Z2, ZR)]
    conc = unary_union(beams + [box(3, Z2 - .125, 6.6, Z2)]); s.shape(conc, 'A-CUT', F)
    s.shape(box(4.05, Z2, 4.15, 5.4), C, F)
    # flight 1 (cut) from x = 3.0 up to the landing
    st = [(3.0, 0)]
    for i in range(9): st += [(3.0 - i * t, (i + 1) * r)] + ([(3.0 - (i + 1) * t, (i + 1) * r)] if i < 8 else [])
    zl = 9 * r; sl = r / t; v = .12 * math.hypot(1, sl)                         # 120 mm waist, measured vertically
    st += [(0, zl), (0, zl - .12), (3.0 - (zl - .12 + v) / sl, zl - .12), (3.0 - v / sl, 0)]
    s.shape(Polygon(st).buffer(0), 'A-CUT', F)
    up = [(L, zl)]
    for i in range(8): up += [(L + i * t, zl + (i + 1) * r)] + ([(L + (i + 1) * t, zl + (i + 1) * r)] if i < 7 else [])
    s.line(*up, layer='A-STAIR'); s.line((L, zl - v), (2.75, zl + 1.75 * sl - v), layer='A-STAIR')
    s.line((L + .05, zl + .9 + r), (2.75, Z2 + .9), layer='A-STAIR'); s.line((2.75, Z2 + .9), (3.0, Z2 + .9), layer='A-STAIR'); s.line((3, Z2), (3, Z2 + .95), layer='A-OPENING')
    s.line((2.95, .9), (L, .9 + zl - r), layer='A-STAIR'); s.line((2.95, 0), (2.95, .9), layer='A-STAIR')
    # beyond: rear windows and doors
    for x, W, H, z, m in ((4.4, 1.2, 1.4, 0, 'W2'), (5.4, 1.2, 1.4, Z2, 'W2')):
        q = box(x - W / 2, z + HEAD - H, x + W / 2, z + HEAD); s.shape(q, 'A-OPENING'); s.line((x, z + HEAD - H), (x, z + HEAD), layer='A-OPENING')
    s.rect(6.0, 0, 6.6, .85, 'A-STAIR'); s.line((5.05, .85), (6.0, .85), layer='A-STAIR'); s.line((5.05, 0), (5.05, .85), layer='A-STAIR')
    s.line((3.05, Z2), (3.05, 5.4), layer='A-THIN')
    for x0, x1 in ((.125, 2.875), (3.125, 6.475)): s.line((x0, 5.6), (x1, 5.6), layer='A-OPENING')
    # roof at y = 4.8
    top = YB - y; pr = [(XL, EAVE), (XL + top, EAVE + SLOPE * top), (XR - top, EAVE + SLOPE * top), (XR, EAVE)]
    s.line(*pr, layer='A-WALL'); s.line(*[(x, z - .1) for x, z in pr], layer='A-STAIR')
    for a, b in ((XL, -.15), (6.75, XR)): s.line((a, EAVE - .2), (b, EAVE - .2), layer='A-OPENING')
    for a in (XL, XR): s.line((a, EAVE), (a, EAVE - .2), layer='A-WALL')
    s.line((-.9 - .6, GRADE), (-.15, GRADE), layer='A-CUT'); s.line((6.75, GRADE), (8.1, GRADE), layer='A-CUT')
    s.text(1.5, 4.5, 'STAIR', 2.4, bold=1); s.text(3.55, 4.5, 'HALL', 2.4, bold=1); s.text(5.4, 3.45, 'BEDROOM 3', 2.4, bold=1)
    s.text(4.05, .45, 'KITCHEN / DINING', 2.4, bold=1); s.text(3.3, 6.25, 'Metal roofing on braced steel framing, by structural design', 1.9)
    s.text(3.3, -.5, 'Footings and tie beams by structural design', 1.9)
    for z, n in ((0, 'GROUND FL'), (Z2, 'SECOND FL'), (ZR, 'ROOF BEAM'), (EAVE + SLOPE * h1, 'RIDGE (beyond)')): level(s, 8.3, z, n)
    s.dim((-1.3, 0), (-1.3, Z2), -1.7, True); s.dim((-1.3, Z2), (-1.3, ZR), -1.7, True); s.dim((3.3, Z2 + .0), (3.3, 5.6), 6.2, True)
    s.dim((6.0, 0), (6.0, Z2 - .125), 5.6, True)
    for n, x in GX[1:]: s.line((x, -.6), (x, -1.0), layer='A-GRID'); s.circ(x, -1.0 - .2, .2, 'A-DIM'); s.text(x, -1.2, n, 2.6, bold=1)
    for a, b in ((0, 3), (3, 6.6)): s.dim((a, -.6), (b, -.6), -.8)


def table(s, x, y, head, rows, w, title):
    s.paper(x, y + 3, title, 2.8, bold=1); H = 5.2
    for i, r in enumerate([head] + rows):
        q = x
        for c, a in zip(r, w): s.paper(q + 1.2, y - H * (i + 1) + 1.6, c, 2.0, bold=i == 0); q += a
    n = len(rows) + 1; P = lambda a, b: (s.X + a * s.k, s.Y + b * s.k)
    for i in range(n + 1): msp.add_line(P(x, y - H * i), P(x + sum(w), y - H * i), dict(layer='A-DIM'))
    q = x
    for a in [0] + w: q += a; msp.add_line(P(q, y), P(q, y - H * n), dict(layer='A-DIM'))
    return y - H * n


def notes(s, x, y, t, lines):
    s.paper(x, y, t, 2.8, bold=1)
    for i, l in enumerate(lines): s.paper(x, y - 5.2 - i * 4.4, l, 2.0)


S = []
def new(no, title, scale): q = Sheet(len(S), no, title, scale); S.append(q); return q


A, Bf = FOOT.area, box(-2.525, -1.625, 3.125, 1.025).difference(FOOT).area
q = new('A-1', 'Ground floor plan', 50); plan(q.at(88, 88), 1)
notes(q, 268, 272, 'NOTES', ['1. Dimensions are to grid lines and to wall openings.', '2. Outside walls: 150 mm CHB, flush with the outer', '    column face. Inside walls: 100 mm.', '3. Columns 300 x 300 mm (black).', '4. Dashed lines: canopy or stair flight above.',
      '5. Kitchen, laundry and T & B floors drop 20 mm.', '6. Room areas are inside the walls, without closets.', '7. The front follows the photos. The rear, the sides and', '    the room layout are proposals.'])
table(q, 268, 212, ('AREA', 'SQ M'), [('Ground floor, to outside of walls', f'{A:.1f}'), ('Second floor, with stair opening', f'{A:.1f}'), ('Total floor area', f'{2 * A:.1f}'), ('Porch under canopy', f'{Bf:.1f}')], [70, 22], 'FLOOR AREAS')
q = new('A-2', 'Second floor plan', 50); plan(q.at(88, 88), 2)
notes(q, 268, 272, 'NOTES', ['1. Walls on grid C and grid 4: 100 mm CHB, as loaded', '    in the structural model.', '2. Other inside walls (hall, bedroom 3, closets): light', '    partitions such as fibre cement on metal studs.', '    They stand on the slab, away from beams.',
      '3. Stair: 17 risers at 176 mm, treads 250 mm,', '    flights 900 mm wide. Guard rail 900 mm high.', '4. Window sills 900 mm above the floor, unless noted', '    in the schedule. Add grilles where required.'])
q = new('A-3', 'Roof plan and schedules', 75); roof(q.at(75, 90)); q.title(60, 42, 'ROOF PLAN', 'DS = downspout. Dashed line = wall below.')
cnt = lambda m: str(sum(o[0] == m for f in OPEN.values() for o in f) + sum(o[0] == m for f in IDOOR.values() for o in f))
y = table(q, 225, 268, ('MARK', 'W x H (mm)', 'SILL', 'QTY', 'TYPE'), [(m, f'{w * 1000:.0f} x {h * 1000:.0f}', f'{(HEAD - h) * 1000:.0f}', cnt(m), t) for m, (w, h, t) in WIN.items()], [18, 32, 18, 14, 62], 'WINDOWS (aluminium frame, 6 mm glass)')
y = table(q, 225, y - 14, ('MARK', 'W x H (mm)', 'QTY', 'TYPE'), [(m, f'{w * 1000:.0f} x {h * 1000:.0f}', cnt(m), t) for m, (w, h, t) in DOOR.items()], [18, 32, 14, 80], 'DOORS')
y = table(q, 225, y - 14, ('PART', 'FINISH'), [('Roof', 'Pre-painted rib-type metal, reddish brown, 15° pitch'), ('Eaves', '1 m overhang, dark brown vented soffit, metal gutter'), ('Walls, left bay', 'Plastered CHB, painted cream'), ('Walls, right bay', 'Plastered CHB, painted light brown'), ('Trellis and grilles', 'Painted reddish brown'), ('Floors', 'Ceramic tile; non-slip in T & B, laundry and porch')], [44, 100], 'FINISHES (from the photos, or proposed)')
q = new('A-4', 'Elevations', 75)
for d, x, y, n in (('F', 72, 178, 'FRONT ELEVATION'), ('L', 335, 178, 'LEFT SIDE ELEVATION'), ('N', 142, 56, 'REAR ELEVATION'), ('E', 246, 56, 'RIGHT SIDE ELEVATION')):
    elevation(q.at(x, y), d); q.paper(x + {'F': 34, 'L': -52, 'N': -36, 'E': 52}[d], y - 20, n, 3.2, TA.CENTER, 1)
q = new('A-5', 'Section A-A', 50); section(q.at(120, 105)); q.title(155, 44, 'SECTION A-A', 'Through the stair, looking to the rear')

doc.saveas(os.path.join(HERE, 'HOUSE-03-Architectural.dxf'))

if __name__ == '__main__':
    import matplotlib; matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_pdf import PdfPages
    from ezdxf.addons.drawing import RenderContext, Frontend
    from ezdxf.addons.drawing.config import Configuration, ColorPolicy, BackgroundPolicy, LineweightPolicy
    from ezdxf.addons.drawing.matplotlib import MatplotlibBackend
    err = doc.audit(); print('DXF errors:', len(err.errors))
    with PdfPages(os.path.join(HERE, 'HOUSE-03-Architectural.pdf')) as pdf:
        for i, q in enumerate(S):
            fig = plt.figure(figsize=(420 / 25.4, 297 / 25.4)); ax = fig.add_axes([0, 0, 1, 1])
            keep = lambda e, q=q: q.X - 100 <= (e.dxf.insert.x if e.dxftype() == 'TEXT' else e.dxf.center.x if e.dxf.hasattr('center') else e.dxf.start.x if e.dxftype() == 'LINE' else e[0][0] if e.dxftype() == 'LWPOLYLINE' else e.dxf.defpoint.x if e.dxftype() == 'DIMENSION' else e.paths.paths[0].vertices[0][0]) < q.X + 39000
            cfg = Configuration(background_policy=BackgroundPolicy.WHITE, color_policy=ColorPolicy.COLOR, lineweight_policy=LineweightPolicy.ABSOLUTE)
            Frontend(RenderContext(doc), MatplotlibBackend(ax, adjust_figure=False), config=cfg).draw_layout(msp, finalize=True, filter_func=keep)
            ax.set_xlim(q.X, q.X + q.size[0]); ax.set_ylim(q.Y, q.Y + q.size[1]); ax.set_aspect('equal'); ax.axis('off')
            pdf.savefig(fig); plt.close(fig)
