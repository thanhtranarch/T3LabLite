# -*- coding: utf-8 -*-
"""Claude 3D Builds design (Partdown text) -> FamiGen family JSON with native forms.

A 3D Builds artifact keeps its model as text (``main.asm`` / ``*.part``). Reading
that text gives exact sizes, params, materials and part placement, so a family
gets Extrusions, Revolutions, Sweeps, Cylinders, Tubes and voids instead of an imported
mesh. Only a subset of Partdown is understood; every line that is not converted is
reported (never guessed) so the AI client can add it with famigen_patch_family.

Conventions (plane axes, face axes, joints) were checked against the 3D Builds
kernel: lite_guard/test_famigen_3d_build.py holds its figures and measured points. Pure Python, no Revit;
the MCP server (IronPython 2.7) imports this. Doc: docs/famigen-3d-builds.md.
"""
from __future__ import division, unicode_literals

import math
import re

TOL = 1e-6
AXES = {'x': (1.0, 0.0, 0.0), 'y': (0.0, 1.0, 0.0), 'z': (0.0, 0.0, 1.0)}
MAX_FILES = 60
MAX_TEXT = 400000
DEFAULT_MIN_FEATURE = 5.0
MAX_ASM_DEPTH = 8
MAX_HELIX_PIECES = 240
MAX_COPIES = 200                # per pattern, as family_schema.MAX_REPEAT

# What to model instead, per Partdown feature this module leaves out.
ADVICE = {
    'fillet': ('Converted on extrudes and revolves (corners, end rims, all edges). Here: leave '
               'it out (BIM detail), or round the outline with Arc3P segments.'),
    'chamfer': ('Converted on extrudes and revolves (corners, end rims, all edges). Here: leave '
                'it out, or use a Blend for a visible chamfer.'),
    'thread': 'Thread: left out and listed in simplified; a plain Cylinder is right for a family.',
    'shell': 'Hollow it with a void form (is_solid false) inset by the wall thickness.',
    'loft': 'Use a Blend (two outlines) or a SweptBlend.',
    'sweep': ('Converted along a flat path of lines with bend:, a flat spline, or a helix '
              '(rectangle or circle). Here: use a Sweep with profile_local true, or a '
              'SweptBlend where the section changes.'),
    'sculpt': 'Organic mesh: simplify to Revolution / Blend / Tube forms of the same size.',
    'skin': 'Free-form surface: approximate with Blend or Sweep forms.',
    'sew': 'Free-form solid: approximate with Blend or Sweep forms.',
    'import': 'Imported STEP/STL solid: rebuild its envelope with native forms.',
    'rib': 'Add a thin Extrusion drawn in elevation (sketch_plane_x / sketch_plane_y).',
    'flange': 'Add an Extrusion for the bent wall.',
    'draft': 'Taper: use a Blend between the two outlines.',
    'text': 'Lettering: leave out of the family.',
    'gear': 'Gear teeth: use a plain Cylinder at the pitch diameter.',
    'tilted': ('Not parallel to X, Y or Z after placement: use a Cylinder (round) or a Sweep '
               'with profile_local true along the part axis.'),
}
_DEFAULT_ADVICE = 'Model it with the nearest FamiGen form, or leave it out if it is small.'

# Shading colour when a part states a material but no color.
MATERIAL_COLORS = (
    ('stainless', '#A9AEB3'), ('steel', '#8D9299'), ('6061', '#B8BCC2'), ('7075', '#B0B4BA'),
    ('alumin', '#B8BCC2'), ('brass', '#C9A44C'), ('copper', '#B87333'), ('oak', '#B08050'),
    ('walnut', '#6B4A32'), ('pine', '#D9B77E'), ('plywood', '#CDAA7D'), ('mdf', '#B89B72'),
    ('glass', '#BFD9E0'), ('acrylic', '#D8E6EA'), ('pla', '#D9D4C8'), ('petg', '#D5DADA'),
    ('abs', '#CFCFCF'), ('pa12', '#C9C9C4'), ('rubber', '#3A3A3A'), ('concrete', '#A8A8A0'),
)

# Tap drill (mm) for hole(thread: "M..") at the coarse pitch.
TAP_DRILL = {'M2': 1.6, 'M2.5': 2.05, 'M3': 2.5, 'M4': 3.3, 'M5': 4.2, 'M6': 5.0, 'M8': 6.8,
             'M10': 8.5, 'M12': 10.2, 'M16': 14.0, 'M20': 17.5}


class Unsupported(Exception):
    """A Partdown construct this module does not convert (kind = the ADVICE key)."""

    def __init__(self, kind, why=None):
        Exception.__init__(self, why or kind)
        self.kind = kind
        self.why = why or 'not converted'


# ── vectors and frames ───────────────────────────────────────────────────────

def _add(a, b):
    return (a[0] + b[0], a[1] + b[1], a[2] + b[2])


def _sub(a, b):
    return (a[0] - b[0], a[1] - b[1], a[2] - b[2])


def _mul(a, s):
    return (a[0] * s, a[1] * s, a[2] * s)


def _dot(a, b):
    return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]


def _cross(a, b):
    return (a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2], a[0] * b[1] - a[1] * b[0])


def _norm(a):
    return math.sqrt(_dot(a, a))


def _unit(a):
    n = _norm(a)
    if n < TOL:
        raise Unsupported('frame', 'zero-length direction')
    return _mul(a, 1.0 / n)


class Frame(object):
    """A point with three directions; also used as a rigid (or mirrored) transform."""

    def __init__(self, o=(0.0, 0.0, 0.0), x=AXES['x'], y=AXES['y'], z=AXES['z']):
        self.o, self.x, self.y, self.z = tuple(o), tuple(x), tuple(y), tuple(z)

    def pt(self, p):
        return _add(self.o, self.vec(p))

    def vec(self, v):
        return _add(_add(_mul(self.x, v[0]), _mul(self.y, v[1])), _mul(self.z, v[2]))

    def then(self, inner):
        """This transform applied after `inner`: self * inner."""
        return Frame(self.pt(inner.o), self.vec(inner.x), self.vec(inner.y), self.vec(inner.z))

    def inverse(self):
        x = (self.x[0], self.y[0], self.z[0])
        y = (self.x[1], self.y[1], self.z[1])
        z = (self.x[2], self.y[2], self.z[2])
        d = (-_dot(self.x, self.o), -_dot(self.y, self.o), -_dot(self.z, self.o))
        return Frame(d, x, y, z)


def _frame_from(origin, z, x=None):
    """Right-handed frame from z and an optional x hint."""
    z = _unit(z)
    if x is None:
        x = AXES['x'] if abs(z[0]) < 0.9 else AXES['y']
    x = _sub(x, _mul(z, _dot(x, z)))
    x = _unit(x)
    return Frame(origin, x, _cross(z, x), z)


def _rot_about(axis, angle):
    """Rotation about a unit axis through the origin, as a Frame."""
    c, s = math.cos(angle), math.sin(angle)

    def turn(v):
        return _add(_add(_mul(v, c), _mul(_cross(axis, v), s)),
                    _mul(axis, _dot(axis, v) * (1.0 - c)))
    return Frame((0.0, 0.0, 0.0), turn(AXES['x']), turn(AXES['y']), turn(AXES['z']))


_FLIP = Frame((0.0, 0.0, 0.0), (1.0, 0.0, 0.0), (0.0, -1.0, 0.0), (0.0, 0.0, -1.0))

# Flat faces by direction word: (outward normal, sketch x, sketch y).
FACE_AXES = {
    'top': ((0, 0, 1), (1, 0, 0), (0, 1, 0)),
    'bottom': ((0, 0, -1), (1, 0, 0), (0, -1, 0)),
    'front': ((0, -1, 0), (1, 0, 0), (0, 0, 1)),
    'back': ((0, 1, 0), (-1, 0, 0), (0, 0, 1)),
    'right': ((1, 0, 0), (0, 1, 0), (0, 0, 1)),
    'left': ((-1, 0, 0), (0, -1, 0), (0, 0, 1)),
}


def _plane_frame(name, offset):
    """Sketch frame of xy / xz / yz moved `offset` the way an extrude from it goes."""
    if name == 'xy':
        return Frame((0.0, 0.0, offset), AXES['x'], AXES['y'], AXES['z'])
    if name == 'xz':
        return Frame((0.0, -offset, 0.0), AXES['x'], AXES['z'], (0.0, -1.0, 0.0))
    return Frame((offset, 0.0, 0.0), AXES['y'], AXES['z'], AXES['x'])


# ── numbers with units ───────────────────────────────────────────────────────

LENGTH_UNITS = {'mm': 1.0, 'cm': 10.0, 'm': 1000.0, 'um': 0.001, 'inch': 25.4, 'in': 25.4,
                'ft': 304.8}
ANGLE_UNITS = {'deg': math.pi / 180.0, 'rad': 1.0, 'rev': 2.0 * math.pi}
OTHER_UNITS = ('g', 'kg', 'lb', 'N', 'kgf', 'lbf', 'Nm', 'W', 'V', 'A', 'mAh', 'K', 's', 'mL',
               'L', 'Pa', 'MPa', 'GPa', 'degC', 'degF', 'oz')


class Q(object):
    """A number in mm^L * rad^A (other units count as plain numbers)."""

    def __init__(self, v, L=0, A=0):
        self.v, self.L, self.A = float(v), L, A

    def __repr__(self):
        return 'Q({}, {}, {})'.format(self.v, self.L, self.A)


def _q(value):
    if isinstance(value, Q):
        return value
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise Unsupported('value', 'a number was expected')
    return Q(value)


def _num(value):
    return _q(value).v


def _same(a, b):
    if a.L == b.L and a.A == b.A:
        return a.L, a.A
    if a.v == 0:
        return b.L, b.A
    if b.v == 0:
        return a.L, a.A
    return a.L, a.A                      # mixed units: keep the left one (kernel rejects these)


class Sym(object):
    """A bare word such as xy, top, cw, both."""

    def __init__(self, name):
        self.name = name


# ── 2D outlines ──────────────────────────────────────────────────────────────

def _arc_center(p, m, q):
    ax, ay, bx, by, cx, cy = p[0], p[1], m[0], m[1], q[0], q[1]
    d = 2.0 * (ax * (by - cy) + bx * (cy - ay) + cx * (ay - by))
    if abs(d) < 1e-9:
        return None
    ux = ((ax * ax + ay * ay) * (by - cy) + (bx * bx + by * by) * (cy - ay)
          + (cx * cx + cy * cy) * (ay - by)) / d
    uy = ((ax * ax + ay * ay) * (cx - bx) + (bx * bx + by * by) * (ax - cx)
          + (cx * cx + cy * cy) * (bx - ax)) / d
    return (ux, uy)


def _arc_samples(p, m, q, count=8):
    c = _arc_center(p, m, q)
    if c is None:
        return [p, m, q]
    r = math.hypot(p[0] - c[0], p[1] - c[1])
    a0 = math.atan2(p[1] - c[1], p[0] - c[0])
    am = math.atan2(m[1] - c[1], m[0] - c[0])
    a1 = math.atan2(q[1] - c[1], q[0] - c[0])
    two = 2.0 * math.pi
    ccw = (am - a0) % two <= (a1 - a0) % two
    span = (a1 - a0) % two if ccw else -((a0 - a1) % two)
    return [(c[0] + r * math.cos(a0 + span * i / count), c[1] + r * math.sin(a0 + span * i / count))
            for i in range(count + 1)]


class Loop(object):
    """One closed outline: circle, ellipse, or lines and three-point arcs."""

    def __init__(self, kind, **data):
        self.kind = kind
        self.c = data.get('c')
        self.r = data.get('r')
        self.rx, self.ry, self.ang = data.get('rx'), data.get('ry'), data.get('ang', 0.0)
        self.segs = data.get('segs') or []
        self.rect = data.get('rect')         # (w, h, cx, cy, corner): axis-aligned, for inset

    def map(self, fn, angle=0.0, mirrored=False):
        """Copy under a rigid 2D map `fn` that turns by `angle` (after an optional mirror)."""
        if self.kind == 'circle':
            return Loop('circle', c=fn(self.c), r=self.r)
        if self.kind == 'ellipse':
            ang = (-self.ang if mirrored else self.ang) + angle
            return Loop('ellipse', c=fn(self.c), rx=self.rx, ry=self.ry, ang=ang)
        segs = [tuple([s[0]] + [fn(p) for p in s[1:]]) for s in self.segs]
        rect = None
        if self.rect and abs(math.sin(angle)) < 1e-9 and not mirrored:
            w, h, cx, cy, corner = self.rect
            nc = fn((cx, cy))
            rect = (w, h, nc[0], nc[1], corner)
        return Loop('poly', segs=segs, rect=rect)

    def points(self):
        if self.kind == 'circle':
            c, r = self.c, self.r
            return [(c[0] + r * math.cos(k * math.pi / 8), c[1] + r * math.sin(k * math.pi / 8))
                    for k in range(16)]
        if self.kind == 'ellipse':
            ca, sa = math.cos(self.ang), math.sin(self.ang)
            out = []
            for k in range(16):
                x, y = self.rx * math.cos(k * math.pi / 8), self.ry * math.sin(k * math.pi / 8)
                out.append((self.c[0] + x * ca - y * sa, self.c[1] + x * sa + y * ca))
            return out
        out = []
        for s in self.segs:
            out.extend([s[1], s[2]] if s[0] == 'L' else _arc_samples(s[1], s[2], s[3]))
        return out

    def bbox(self):
        pts = self.points()
        return (min(p[0] for p in pts), min(p[1] for p in pts),
                max(p[0] for p in pts), max(p[1] for p in pts))

    def inset(self, t):
        """The outline moved inward by t, or None when this module cannot do it exactly."""
        if self.kind == 'circle':
            return Loop('circle', c=self.c, r=self.r - t) if self.r - t > TOL else None
        if self.rect:
            w, h, cx, cy, corner = self.rect
            if w - 2 * t <= TOL or h - 2 * t <= TOL:
                return None
            return _rect_loop(w - 2 * t, h - 2 * t, cx, cy, max(0.0, corner - t), 0.0)
        return None

    def size(self):
        b = self.bbox()
        return max(b[2] - b[0], b[3] - b[1])


def _poly_loop(points, radii=None):
    """Closed polygon through `points`; radii[i] rounds corner i where it fits."""
    n = len(points)
    if n < 3:
        raise Unsupported('polygon', 'a polygon needs three points')
    cuts = []
    for i in range(n):
        p = points[i]
        r = radii[i] if radii else 0.0
        a, b = points[i - 1], points[(i + 1) % n]
        d1 = (p[0] - a[0], p[1] - a[1])
        d2 = (b[0] - p[0], b[1] - p[1])
        l1, l2 = math.hypot(*d1), math.hypot(*d2)
        if r <= TOL or l1 < TOL or l2 < TOL:
            cuts.append((p, None, p))
            continue
        d1 = (d1[0] / l1, d1[1] / l1)
        d2 = (d2[0] / l2, d2[1] / l2)
        cosv = max(-1.0, min(1.0, -(d1[0] * d2[0] + d1[1] * d2[1])))
        inner = math.acos(cosv)
        if inner < 1e-3 or abs(inner - math.pi) < 1e-3:
            cuts.append((p, None, p))
            continue
        t = r / math.tan(inner / 2.0)
        if t > l1 / 2.0 + 1e-9 or t > l2 / 2.0 + 1e-9:
            cuts.append((p, None, p))            # does not fit: corner stays sharp
            continue
        s = (p[0] - d1[0] * t, p[1] - d1[1] * t)
        e = (p[0] + d2[0] * t, p[1] + d2[1] * t)
        bis = (d2[0] - d1[0], d2[1] - d1[1])
        bl = math.hypot(*bis)
        k = r / math.sin(inner / 2.0)
        c = (p[0] + bis[0] / bl * k, p[1] + bis[1] / bl * k)
        m = (c[0] - bis[0] / bl * r, c[1] - bis[1] / bl * r)
        cuts.append((s, m, e))
    segs = []
    for i in range(n):
        s, m, e = cuts[i]
        if m is not None:
            segs.append(('A', s, m, e))
        nxt = cuts[(i + 1) % n][0]
        if math.hypot(nxt[0] - e[0], nxt[1] - e[1]) > 1e-9:
            segs.append(('L', e, nxt))
    return Loop('poly', segs=segs)


def _signed_area(points):
    return sum(points[i - 1][0] * p[1] - p[0] * points[i - 1][1] for i, p in enumerate(points)) / 2.0


def _corner_loop(loop, size, bevel, pick=None):
    """The outline with every sharp corner between two lines rounded (or bevelled) by
    `size` - what a fillet or chamfer of an extrude's side edges (or of a revolve's
    rims) does to its outline. `pick(point)` chooses the corners; default all."""
    if loop.kind != 'poly':
        raise Unsupported('fillet', 'this outline has no corners')
    if pick is None and loop.rect and not bevel and loop.rect[4] <= TOL:
        w, h, cx, cy, _c = loop.rect
        if size > min(w, h) / 2.0 + 1e-9:
            raise Unsupported('fillet', 'the radius is larger than the outline allows')
        return _rect_loop(w, h, cx, cy, size, 0.0)
    segs = loop.segs
    n = len(segs)
    trims = []                              # per junction i (segs[i-1] -> segs[i]): (t, piece)
    for i in range(n):
        a, b = segs[i - 1], segs[i]
        if a[0] != 'L' or b[0] != 'L' or (pick is not None and not pick(b[1])):
            trims.append(None)
            continue
        p = b[1]
        d1 = (p[0] - a[1][0], p[1] - a[1][1])
        d2 = (b[2][0] - p[0], b[2][1] - p[1])
        l1, l2 = math.hypot(*d1), math.hypot(*d2)
        d1 = (d1[0] / l1, d1[1] / l1)
        d2 = (d2[0] / l2, d2[1] / l2)
        inner = math.acos(max(-1.0, min(1.0, -(d1[0] * d2[0] + d1[1] * d2[1]))))
        if inner < 1e-3 or abs(inner - math.pi) < 1e-3:
            trims.append(None)
            continue
        t = size if bevel else size / math.tan(inner / 2.0)
        s = (p[0] - d1[0] * t, p[1] - d1[1] * t)
        e = (p[0] + d2[0] * t, p[1] + d2[1] * t)
        if bevel:
            trims.append((t, ('L', s, e)))
            continue
        bis = (d2[0] - d1[0], d2[1] - d1[1])
        bl = math.hypot(*bis)
        k = size / math.sin(inner / 2.0)
        c = (p[0] + bis[0] / bl * k, p[1] + bis[1] / bl * k)
        trims.append((t, ('A', s, (c[0] - bis[0] / bl * size, c[1] - bis[1] / bl * size), e)))
    if not any(trims):
        raise Unsupported('fillet', 'this outline has no sharp corner between two lines')
    out = []
    for i in range(n):
        if trims[i]:
            out.append(trims[i][1])
        seg = segs[i]
        if seg[0] != 'L':
            out.append(seg)
            continue
        start = trims[i][1][-1] if trims[i] else seg[1]
        nxt = trims[(i + 1) % n]
        end = nxt[1][1] if nxt else seg[2]
        used = (trims[i][0] if trims[i] else 0.0) + (nxt[0] if nxt else 0.0)
        length = math.hypot(seg[2][0] - seg[1][0], seg[2][1] - seg[1][1])
        if used > length + 1e-6:
            raise Unsupported('fillet', 'the size is larger than an edge beside it allows')
        if length - used > 1e-6:
            out.append(('L', start, end))
    return Loop('poly', segs=out)


def _loop_segs(loop):
    """A circle or poly outline as line / arc pieces, counter-clockwise for a circle."""
    if loop.kind == 'circle':
        c, r = loop.c, loop.r
        return [('A', (c[0] + r, c[1]), (c[0], c[1] + r), (c[0] - r, c[1])),
                ('A', (c[0] - r, c[1]), (c[0], c[1] - r), (c[0] + r, c[1]))]
    if loop.kind == 'poly':
        return list(loop.segs)
    raise Unsupported('fillet', 'the rim of an ellipse is not converted')


def _rect_loop(w, h, cx, cy, corner, turn):
    pts = [(-w / 2, -h / 2), (w / 2, -h / 2), (w / 2, h / 2), (-w / 2, h / 2)]
    radii = corner if isinstance(corner, list) else [corner] * 4
    radii = [min(r, w / 2, h / 2) for r in radii]
    loop = _poly_loop(pts, radii)
    ca, sa = math.cos(turn), math.sin(turn)
    out = loop.map(lambda p: (cx + p[0] * ca - p[1] * sa, cy + p[0] * sa + p[1] * ca), turn)
    if abs(turn) < 1e-9 and not isinstance(corner, list):
        out.rect = (w, h, cx, cy, radii[0])
    return out


class Region(object):
    def __init__(self, outer, holes=None):
        self.outer = outer
        self.holes = list(holes or [])

    def map(self, fn, angle=0.0, mirrored=False):
        return Region(self.outer.map(fn, angle, mirrored),
                      [h.map(fn, angle, mirrored) for h in self.holes])


class Shape(object):
    """A flat area: regions (outline + holes). `notes` say what was simplified."""

    def __init__(self, regions):
        self.regions = list(regions)

    def map(self, fn, angle=0.0, mirrored=False):
        return Shape([r.map(fn, angle, mirrored) for r in self.regions])


def _inside(inner, outer):
    a, b = inner.bbox(), outer.bbox()
    return a[0] >= b[0] - 1e-6 and a[1] >= b[1] - 1e-6 and a[2] <= b[2] + 1e-6 and a[3] <= b[3] + 1e-6


# ── lexer and parser ─────────────────────────────────────────────────────────

_TOKEN = re.compile(
    r'\s*(?:(?P<frac>\d+\s*/\s*\d+)(?=\s*(?:inch|in|ft)\b)'
    r'|(?P<num>\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)'
    r'|(?P<name>[A-Za-z_][A-Za-z_0-9]*)'
    r'|(?P<str>"[^"]*")'
    r'|(?P<op>\.\.|[-+*/&()\[\]{},:.=~<>]))')


def _tokens(text):
    out, pos, text = [], 0, text.rstrip()
    while pos < len(text):
        m = _TOKEN.match(text, pos)
        if not m:
            raise Unsupported('syntax', 'cannot read {!r}'.format(text[pos:pos + 20]))
        pos = m.end()
        if m.group('frac'):
            a, b = m.group('frac').split('/')
            out.append(('num', float(a) / float(b)))
        elif m.group('num'):
            out.append(('num', float(m.group('num'))))
        elif m.group('name'):
            out.append(('name', m.group('name')))
        elif m.group('str'):
            out.append(('str', m.group('str')[1:-1]))
        else:
            out.append(('op', m.group('op')))
    return out


class _Parser(object):
    def __init__(self, text):
        self.t = _tokens(text)
        self.i = 0

    def peek(self, k=0):
        return self.t[self.i + k] if self.i + k < len(self.t) else (None, None)

    def take(self):
        tok = self.peek()
        self.i += 1
        return tok

    def op(self, value):
        if self.peek() == ('op', value):
            self.i += 1
            return True
        return False

    def need(self, value):
        if not self.op(value):
            raise Unsupported('syntax', 'expected {!r}'.format(value))

    def done(self):
        return self.i >= len(self.t)

    def item(self):
        """One list element or argument: (name or None, node)."""
        if self.peek()[0] == 'name' and self.peek(1) == ('op', ':'):
            name = self.take()[1]
            self.take()
            return name, self.ranged()
        return None, self.ranged()

    def ranged(self):
        node = self.expr()
        if self.op('..'):
            return ('range', node, self.expr())
        return node

    def items(self, close):
        pos, named = [], []
        while not self.op(close):
            name, node = self.item()
            if name is None:
                pos.append(node)
            else:
                named.append((name, node))
            if not self.op(','):
                self.need(close)
                break
        return pos, named

    def expr(self):
        node = self.term()
        while self.peek() in (('op', '+'), ('op', '-'), ('op', '&')):
            node = ('bin', self.take()[1], node, self.term())
        return node

    def term(self):
        node = self.unary()
        while self.peek() in (('op', '*'), ('op', '/')):
            node = ('bin', self.take()[1], node, self.unary())
        return node

    def unary(self):
        if self.op('-'):
            return ('neg', self.unary())
        if self.op('~'):
            return ('guess', self.unary())
        return self.postfix()

    def postfix(self):
        node = self.primary()
        while True:
            if self.peek() == ('op', '.') and self.peek(1)[0] == 'name':
                self.take()
                node = ('attr', node, self.take()[1])
            elif self.op('['):
                index = self.expr()
                self.need(']')
                node = ('index', node, index)
            elif self.op('('):
                pos, named = self.items(')')
                node = ('call', node, pos, named)
            else:
                return node

    def primary(self):
        kind, value = self.take()
        if kind == 'num':
            nxt = self.peek()
            if nxt[0] == 'name' and (nxt[1] in LENGTH_UNITS or nxt[1] in ANGLE_UNITS
                                     or nxt[1] in OTHER_UNITS):
                self.take()
                return ('num', value, nxt[1])
            return ('num', value, None)
        if kind == 'str':
            return ('str', value)
        if kind == 'name':
            return ('name', value)
        if (kind, value) == ('op', '('):
            node = self.ranged()
            self.need(')')
            return node
        if (kind, value) == ('op', '['):
            pos, named = self.items(']')
            return ('list', pos, named)
        raise Unsupported('syntax', 'unexpected {!r}'.format(value))


def _strip_comments(text):
    out = []
    for line in text.replace('\r\n', '\n').replace('\r', '\n').split('\n'):
        quoted, cut = False, len(line)
        for k, ch in enumerate(line):
            if ch == '"':
                quoted = not quoted
            elif ch == '/' and not quoted and line[k:k + 2] == '//':
                cut = k
                break
        out.append(line[:cut])
    return '\n'.join(out)


def _statements(body):
    """Statements of a block: one a line, continued inside any bracket."""
    out, depth, start, quoted = [], 0, 0, False
    for k, ch in enumerate(body):
        if ch == '"':
            quoted = not quoted
        elif quoted:
            continue
        elif ch in '([{':
            depth += 1
        elif ch in ')]}':
            depth -= 1
        elif ch == '\n' and depth <= 0:
            if body[start:k].strip():
                out.append(body[start:k].strip())
            start, depth = k + 1, 0
    if body[start:].strip():
        out.append(body[start:].strip())
    return out


_HEAD = re.compile(r'^\s*partdown\s+(\d+)\s*(part|assembly)\s+"([^"]*)"\s*\{', re.S)


def _split_file(text):
    """(format, 'part'|'assembly', title, statements)."""
    text = _strip_comments(text)
    m = _HEAD.match(text)
    if not m:
        raise Unsupported('syntax', 'not a Partdown part or assembly file')
    end = text.rfind('}')
    if end < m.end():
        raise Unsupported('syntax', 'the block is not closed')
    return int(m.group(1)), m.group(2), m.group(3), _statements(text[m.end():end])


# ── evaluator ────────────────────────────────────────────────────────────────

class Env(object):
    def __init__(self, parent=None):
        self.names = {}
        self.parent = parent
        self.used = set()

    def get(self, name):
        env = self
        while env is not None:
            if name in env.names:
                env.used.add(name)
                return env.names[name]
            env = env.parent
        return None

    def has(self, name):
        env = self
        while env is not None:
            if name in env.names:
                return True
            env = env.parent
        return False


class Missing(object):
    """A name whose line was not converted."""

    def __init__(self, name, kind):
        self.name, self.kind = name, kind


def _p2(value):
    if not isinstance(value, list) or len(value) != 2:
        raise Unsupported('value', 'a point [x, y] was expected')
    return (_num(value[0]), _num(value[1]))


def _p3(value):
    if not isinstance(value, list) or len(value) != 3:
        raise Unsupported('value', 'a point [x, y, z] was expected')
    return (_num(value[0]), _num(value[1]), _num(value[2]))


def _sym(value, default=None):
    if isinstance(value, Sym):
        return value.name
    if value is None:
        return default
    if isinstance(value, bool):
        return 'true' if value else 'false'
    raise Unsupported('value', 'a keyword was expected')


def _flag(value):
    return value is True or (isinstance(value, Sym) and value.name == 'true')


class Evaluator(object):
    """Evaluates expressions of one file; `host` supplies features, faces and frames."""

    def __init__(self, env, host):
        self.env = env
        self.host = host

    def ev(self, node):
        kind = node[0]
        if kind == 'num':
            unit = node[2]
            if unit in LENGTH_UNITS:
                return Q(node[1] * LENGTH_UNITS[unit], 1, 0)
            if unit in ANGLE_UNITS:
                return Q(node[1] * ANGLE_UNITS[unit], 0, 1)
            return Q(node[1])
        if kind == 'str':
            return node[1]
        if kind == 'name':
            return self.name(node[1])
        if kind == 'list':
            if node[2]:
                raise Unsupported('value', 'a list with named entries')
            return [self.ev(n) for n in node[1]]
        if kind == 'neg':
            v = self.ev(node[1])
            if isinstance(v, list):
                return [Q(-_q(a).v, _q(a).L, _q(a).A) for a in v]
            v = _q(v)
            return Q(-v.v, v.L, v.A)
        if kind == 'guess':
            self.host.note('keep', 'a guessed point (~) was used as written; keep lines are not solved')
            return self.ev(node[1])
        if kind == 'range':
            return ('range', self.ev(node[1]), self.ev(node[2]))
        if kind == 'bin':
            return self.binary(node[1], self.ev(node[2]), self.ev(node[3]))
        if kind == 'index':
            base, index = self.ev(node[1]), int(round(_num(self.ev(node[2]))))
            if isinstance(base, list):
                return base[index]
            return self.host.index(base, index)
        if kind == 'attr':
            return self.host.attr(self.ev(node[1]), node[2])
        if kind == 'call':
            return self.call(node)
        raise Unsupported('syntax', 'cannot evaluate {}'.format(kind))

    def name(self, name):
        if self.env.has(name):
            value = self.env.get(name)
            if isinstance(value, Missing):
                raise Unsupported(value.kind, 'needs {}, which was not converted'.format(value.name))
            return value
        if name == 'pi':
            return Q(math.pi)
        if name in ('true', 'false'):
            return name == 'true'
        if name in LENGTH_UNITS:
            return Q(LENGTH_UNITS[name], 1, 0)
        if name in ANGLE_UNITS:
            return Q(ANGLE_UNITS[name], 0, 1)
        return Sym(name)

    def binary(self, op, a, b):
        if isinstance(a, Shape) or isinstance(b, Shape):
            return _combine(op, a, b, self.host)
        if op in ('+', '&') and (isinstance(a, (list, tuple)) or not isinstance(a, Q)) \
                and not isinstance(a, (int, float)):
            return self.host.join(a, b)
        a, b = _q(a), _q(b)
        if op == '+':
            L, A = _same(a, b)
            return Q(a.v + b.v, L, A)
        if op == '-':
            L, A = _same(a, b)
            return Q(a.v - b.v, L, A)
        if op == '*':
            return Q(a.v * b.v, a.L + b.L, a.A + b.A)
        if op == '/':
            if b.v == 0:
                raise Unsupported('value', 'division by zero')
            return Q(a.v / b.v, a.L - b.L, a.A - b.A)
        raise Unsupported('syntax', 'operator {}'.format(op))

    def args(self, node):
        pos = [self.ev(n) for n in node[2]]
        named = dict((k, self.ev(n)) for k, n in node[3])
        return pos, named

    def call(self, node):
        target = node[1]
        if target[0] == 'attr':
            base = self.ev(target[1])
            pos, named = self.args(node)
            return self.host.method(base, target[2], pos, named)
        if target[0] != 'name':
            raise Unsupported('syntax', 'call of a value')
        fn = target[1]
        if fn in ('formula', 'plot', 'spread'):
            raise Unsupported(fn, '{}(...) is not evaluated'.format(fn))
        if self.env.has(fn) and not isinstance(self.env.get(fn), Missing):
            raise Unsupported('formula', '{}(...) is a formula'.format(fn))
        pos, named = self.args(node)
        if fn in _MATH:
            return _MATH[fn](pos)
        if fn in _SHAPES:
            return _SHAPES[fn](pos, named, self.host)
        return self.host.function(fn, pos, named)


def _trig(fn):
    return lambda a: Q(fn(_num(a[0])))


def _inv_trig(fn):
    return lambda a: Q(fn(_num(a[0])), 0, 1)


def _round(args):
    return Q(round(_num(args[0])))


def _minmax(fn):
    def run(args):
        best = _q(args[0])
        for a in args[1:]:
            a = _q(a)
            if fn(a.v, best.v) == a.v:
                best = a
        return Q(best.v, best.L, best.A)
    return run


_MATH = {
    'sin': _trig(math.sin), 'cos': _trig(math.cos), 'tan': _trig(math.tan),
    'asin': _inv_trig(math.asin), 'acos': _inv_trig(math.acos), 'atan': _inv_trig(math.atan),
    'atan2': lambda a: Q(math.atan2(_num(a[0]), _num(a[1])), 0, 1),
    'sqrt': lambda a: Q(math.sqrt(_num(a[0])), _q(a[0]).L // 2, 0),
    'abs': lambda a: Q(abs(_num(a[0])), _q(a[0]).L, _q(a[0]).A),
    'floor': lambda a: Q(math.floor(_num(a[0]))), 'ceil': lambda a: Q(math.ceil(_num(a[0]))),
    'min': _minmax(min), 'max': _minmax(max),
}


def _combine(op, a, b, host):
    if not isinstance(a, Shape) or not isinstance(b, Shape):
        raise Unsupported('shape', 'a shape was expected on both sides of ' + op)
    if op == '+':
        return Shape(a.regions + b.regions)
    if op == '-':
        regions = [Region(r.outer, r.holes) for r in a.regions]
        for cut in b.regions:
            home = [r for r in regions if _inside(cut.outer, r.outer)]
            if not home:
                host.note('shape', 'a shape cut from an outline it is not inside was left out')
                continue
            home[0].holes.append(cut.outer)
        return Shape(regions)
    raise Unsupported('shape', 'shape overlap (&) is not converted')


def _shape_rect(pos, named, host):
    w, h = _num(pos[0]), _num(pos[1])
    cx, cy = _p2(named['center']) if 'center' in named else (0.0, 0.0)
    corner = named.get('corner', Q(0))
    corner = [_num(c) for c in corner] if isinstance(corner, list) else _num(corner)
    return Shape([Region(_rect_loop(w, h, cx, cy, corner, _num(named.get('turn', Q(0)))))])


def _shape_circle(pos, named, host):
    r = _num(named['r']) if 'r' in named else _num(named['d']) / 2.0
    c = _p2(named['center']) if 'center' in named else (0.0, 0.0)
    return Shape([Region(Loop('circle', c=c, r=r))])


def _shape_slot(pos, named, host):
    a, b, w = _p2(named['from']), _p2(named['to']), _num(named['width'])
    if 'end_width' in named and abs(_num(named['end_width']) - w) > TOL:
        raise Unsupported('slot', 'a tapered slot (end_width) is not converted')
    d = (b[0] - a[0], b[1] - a[1])
    n = math.hypot(*d)
    if n < TOL:
        return Shape([Region(Loop('circle', c=a, r=w / 2.0))])
    d = (d[0] / n, d[1] / n)
    s = (-d[1] * w / 2.0, d[0] * w / 2.0)                # to the left of travel
    p1, p2 = (a[0] - s[0], a[1] - s[1]), (b[0] - s[0], b[1] - s[1])
    p3, p4 = (b[0] + s[0], b[1] + s[1]), (a[0] + s[0], a[1] + s[1])
    m1 = (b[0] + d[0] * w / 2.0, b[1] + d[1] * w / 2.0)
    m2 = (a[0] - d[0] * w / 2.0, a[1] - d[1] * w / 2.0)
    return Shape([Region(Loop('poly', segs=[('L', p1, p2), ('A', p2, m1, p3), ('L', p3, p4),
                                            ('A', p4, m2, p1)]))])


def _shape_polygon(pos, named, host):
    pts = [_p2(p) for p in pos[0]]
    corner = named.get('corner')
    radii = None
    if isinstance(corner, list):
        radii = [_num(c) for c in corner]
    elif corner is not None:
        radii = [_num(corner)] * len(pts)
    return Shape([Region(_poly_loop(pts, radii))])


def _shape_ngon(pos, named, host):
    n = int(round(_num(pos[0])))
    if 'across' in named:
        r = _num(named['across']) / 2.0 / math.cos(math.pi / n)
    else:
        r = _num(named['d']) / 2.0 if 'd' in named else _num(named['r'])
    turn = _num(named.get('turn', Q(0)))
    c = _p2(named['center']) if 'center' in named else (0.0, 0.0)
    pts = [(c[0] + r * math.cos(turn + 2 * math.pi * k / n),
            c[1] + r * math.sin(turn + 2 * math.pi * k / n)) for k in range(n)]
    return Shape([Region(_poly_loop(pts))])


def _shape_ellipse(pos, named, host):
    c = _p2(named['center']) if 'center' in named else (0.0, 0.0)
    return Shape([Region(Loop('ellipse', c=c, rx=_num(pos[0]) / 2.0, ry=_num(pos[1]) / 2.0,
                              ang=_num(named.get('turn', Q(0)))))])


def _seg_line(pos, named, host):
    return ('seg', 'L', _p2(pos[0]), None)


def _seg_arc(pos, named, host):
    return ('seg', 'A', _p2(pos[0]), named)


def _shape_path(pos, named, host):
    here = _p2(pos[0])
    first, segs = here, []
    for item in pos[1:]:
        if not (isinstance(item, tuple) and item and item[0] == 'seg'):
            raise Unsupported('path', 'a path piece other than line or arc')
        end = item[2]
        if item[1] == 'L':
            segs.append(('L', here, end))
        else:
            segs.append(('A', here, _arc_mid(here, end, item[3]), end))
        here = end
    if math.hypot(here[0] - first[0], here[1] - first[1]) > 1e-9:
        segs.append(('L', here, first))
    return Shape([Region(Loop('poly', segs=segs))])


def _arc_mid(a, b, named):
    if 'through' in named:
        return _p2(named['through'])
    ccw = _sym(named.get('way'), 'ccw') == 'ccw'
    if 'center' in named:
        c = _p2(named['center'])
    elif 'radius' in named:
        r = _num(named['radius'])
        mx, my = (a[0] + b[0]) / 2.0, (a[1] + b[1]) / 2.0
        half = math.hypot(b[0] - a[0], b[1] - a[1]) / 2.0
        if half > r + 1e-9 or half < TOL:
            raise Unsupported('path', 'arc radius is smaller than half its chord')
        k = math.sqrt(max(0.0, r * r - half * half))
        nx, ny = -(b[1] - a[1]) / (2 * half), (b[0] - a[0]) / (2 * half)    # left of a->b
        c = (mx + nx * k, my + ny * k) if ccw else (mx - nx * k, my - ny * k)   # the shorter arc
    else:
        raise Unsupported('path', 'arc needs through, center or radius')
    r = math.hypot(a[0] - c[0], a[1] - c[1])
    a0 = math.atan2(a[1] - c[1], a[0] - c[0])
    a1 = math.atan2(b[1] - c[1], b[0] - c[0])
    two = 2.0 * math.pi
    span = (a1 - a0) % two if ccw else -((a0 - a1) % two)
    return (c[0] + r * math.cos(a0 + span / 2.0), c[1] + r * math.sin(a0 + span / 2.0))


def _need_shape(value):
    if not isinstance(value, Shape):
        raise Unsupported('shape', 'a shape was expected')
    return value


def _shape_move(pos, named, host):
    if not isinstance(pos[0], Shape):
        return host.function('move', pos, named)
    d = _p2(named['by'])
    return pos[0].map(lambda p: (p[0] + d[0], p[1] + d[1]))


def _turned(shape, ang):
    ca, sa = math.cos(ang), math.sin(ang)
    return shape.map(lambda p: (p[0] * ca - p[1] * sa, p[0] * sa + p[1] * ca), ang)


def _shape_turn(pos, named, host):
    return _turned(_need_shape(pos[0]), _num(pos[1]))


def _shape_mirror(pos, named, host):
    if not isinstance(pos[0], Shape):
        return host.function('mirror', pos, named)
    across, at = _sym(named.get('across'), 'y'), _num(named.get('at', Q(0)))
    if across == 'y':
        return pos[0].map(lambda p: (2 * at - p[0], p[1]), math.pi, True)
    if across == 'x':
        return pos[0].map(lambda p: (p[0], 2 * at - p[1]), 0.0, True)
    raise Unsupported('shape', 'mirror across ' + across)


def _count(value):
    """A whole number of copies; an AI-written count must not freeze Revit."""
    n = int(round(_num(value)))
    if n > MAX_COPIES:
        raise Unsupported('repeat', 'more than {} copies in one pattern'.format(MAX_COPIES))
    return n


def _shape_repeat(pos, named, host):
    if not isinstance(pos[0], Shape):
        return host.function('repeat', pos, named)
    out = []
    for d in [_p2(p) for p in named['at']]:
        out.extend(pos[0].map(lambda p, d=d: (p[0] + d[0], p[1] + d[1])).regions)
    return Shape(out)


def _shape_spin(pos, named, host):
    if not isinstance(pos[0], Shape):
        return host.function('spin', pos, named)
    count = _count(named['count'])
    step = _num(named['step']) if 'step' in named else 2 * math.pi / count
    out = []
    for k in range(count):
        out.extend(_turned(pos[0], step * k).regions)
    return Shape(out)


def _shape_offset(pos, named, host):
    if not isinstance(pos[0], Shape):
        return host.function('offset', pos, named)
    d, out = _num(pos[1]), []
    for region in pos[0].regions:
        loop = region.outer.inset(-d)
        if loop is None or region.holes:
            raise Unsupported('offset', 'offset of this outline is not converted')
        out.append(Region(loop))
    return Shape(out)


def _shape_round(pos, named, host):
    if not isinstance(pos[0], Shape):
        return _round(pos)
    host.note('round', 'round(...) of an outline was left sharp')
    return pos[0]


def _pts_row(pos, named, host):
    a, b, n = _p2(named['from']), _p2(named['to']), _count(named['count'])
    if n < 2:
        return [[Q(a[0], 1), Q(a[1], 1)]]
    return [[Q(a[0] + (b[0] - a[0]) * k / (n - 1), 1), Q(a[1] + (b[1] - a[1]) * k / (n - 1), 1)]
            for k in range(n)]


def _pts_grid(pos, named, host):
    c = _p2(named['center']) if 'center' in named else (0.0, 0.0)
    nx, ny = [_count(v) for v in named['count']]
    _count(Q(nx * ny))
    sx, sy = [_num(v) for v in named['step']]
    return [[Q(c[0] + (i - (nx - 1) / 2.0) * sx, 1), Q(c[1] + (j - (ny - 1) / 2.0) * sy, 1)]
            for j in range(ny) for i in range(nx)]


def _pts_ring(pos, named, host):
    c = _p2(named['center']) if 'center' in named else (0.0, 0.0)
    r = _num(named['d']) / 2.0 if 'd' in named else _num(named['r'])
    n, start = _count(named['count']), _num(named.get('start', Q(0)))
    step = _num(named['step']) if 'step' in named else 2 * math.pi / n
    return [[Q(c[0] + r * math.cos(start + step * k), 1), Q(c[1] + r * math.sin(start + step * k), 1)]
            for k in range(n)]


def _pts_mirrored(pos, named, host):
    across = _sym(named.get('across'), 'y')
    pts = [_p2(p) for p in pos[0]]
    out = list(pts)
    if across in ('y', 'both'):
        out += [(-p[0], p[1]) for p in pts]
    if across in ('x', 'both'):
        out += [(p[0], -p[1]) for p in pts]
    if across == 'both':
        out += [(-p[0], -p[1]) for p in pts]
    seen, uniq = set(), []
    for p in out:
        key = (round(p[0], 6), round(p[1], 6))
        if key not in seen:
            seen.add(key)
            uniq.append([Q(p[0], 1), Q(p[1], 1)])
    return uniq


def _no(kind):
    def run(pos, named, host):
        raise Unsupported(kind, '{}(...) is not converted'.format(kind))
    return run


_SHAPES = {
    'rect': _shape_rect, 'circle': _shape_circle, 'slot': _shape_slot, 'polygon': _shape_polygon,
    'ngon': _shape_ngon, 'ellipse': _shape_ellipse, 'path': _shape_path, 'line': _seg_line,
    'arc': _seg_arc, 'move': _shape_move, 'turn': _shape_turn, 'mirror': _shape_mirror,
    'repeat': _shape_repeat, 'spin': _shape_spin, 'offset': _shape_offset, 'round': _shape_round,
    'row': _pts_row, 'grid': _pts_grid, 'ring': _pts_ring, 'mirrored': _pts_mirrored,
    'gear': _no('gear'), 'text': _no('text'), 'stroke': _no('stroke'), 'outline': _no('outline'),
}


# ── solids of a part ─────────────────────────────────────────────────────────

class Form(object):
    """One solid or void in part coordinates.

    prism: frame + region + w0..w1 along frame.z   rev: frame + region + axis ('x'|'y') + at
    cyl: p0, p1, r, wall                            tube: points, r, bend, wall, smooth
    blend: frame + loop at w0 + top loop at w1
    sweep: path [('L', p, q) | ('A', p, mid, q) | ('S', [points])] in one plane (normal n) +
           region drawn at the path start in directions pa, pb (both square to the path)
    """

    def __init__(self, kind, solid=True, **data):
        self.kind, self.solid = kind, solid
        self.frame = data.get('frame')
        self.region = data.get('region')
        self.w0, self.w1 = data.get('w0', 0.0), data.get('w1', 0.0)
        self.axis, self.at = data.get('axis'), data.get('at', 0.0)
        self.ang = data.get('ang')          # a part revolve: its turn, radians
        self.p0, self.p1 = data.get('p0'), data.get('p1')
        self.r, self.wall = data.get('r'), data.get('wall')
        self.points, self.bend = data.get('points'), data.get('bend')
        self.smooth = data.get('smooth', False)
        self.top = data.get('top')
        self.feat = data.get('feat', '')
        self.path, self.n = data.get('path'), data.get('n')
        self.pa, self.pb = data.get('pa'), data.get('pb')

    def moved(self, t):
        f = Form(self.kind, self.solid, region=self.region, w0=self.w0, w1=self.w1,
                 axis=self.axis, at=self.at, r=self.r, wall=self.wall, bend=self.bend,
                 smooth=self.smooth, top=self.top, feat=self.feat, ang=self.ang)
        if self.path is not None:
            f.path = [('S', [t.pt(q) for q in g[1]]) if g[0] == 'S'
                      else tuple([g[0]] + [t.pt(q) for q in g[1:]]) for g in self.path]
            f.n, f.pa, f.pb = t.vec(self.n), t.vec(self.pa), t.vec(self.pb)
        if self.frame is not None:
            f.frame = t.then(self.frame)
        if self.p0 is not None:
            f.p0, f.p1 = t.pt(self.p0), t.pt(self.p1)
        if self.points is not None:
            f.points = [t.pt(p) for p in self.points]
        return f

    def corners(self):
        """Points whose box bounds the form (exact for prisms and cylinders along an axis)."""
        if self.kind in ('prism', 'blend'):
            pts = list(self.region.outer.points())
            if self.top is not None:
                pts += self.top.points()
            return [self.frame.pt((p[0], p[1], w)) for p in pts for w in (self.w0, self.w1)]
        if self.kind == 'rev':
            out = []
            for p in self.region.outer.points():
                r = abs((p[0] if self.axis == 'y' else p[1]) - self.at)
                a = p[1] if self.axis == 'y' else p[0]
                for k in range(16):
                    ang = k * math.pi / 8
                    if self.axis == 'y':
                        out.append(self.frame.pt((self.at + r * math.cos(ang), a, r * math.sin(ang))))
                    else:
                        out.append(self.frame.pt((a, self.at + r * math.cos(ang), r * math.sin(ang))))
            return out
        if self.kind == 'cyl':
            return _disc_points(self.p0, self.p1, self.r)
        if self.kind == 'sweep':
            return _sweep_points(self)
        out = []
        for a, b in zip(self.points[:-1], self.points[1:]):
            out.extend(_disc_points(a, b, self.r))
        return out


# ── paths (3D, in one plane) ─────────────────────────────────────────────────

def _arc3_center(p, m, q):
    """Centre of the circle through three 3D points."""
    a, b = _sub(q, p), _sub(m, p)
    n = _cross(a, b)
    nn = _dot(n, n)
    if nn < 1e-12:
        raise Unsupported('path', 'an arc through three points on one line')
    term = _add(_mul(_cross(n, a), _dot(b, b)), _mul(_cross(b, n), _dot(a, a)))
    return _add(p, _mul(term, 0.5 / nn))


def _seg_ends(seg):
    """((start, tangent), (end, tangent)) of a path piece."""
    if seg[0] == 'L':
        t = _unit(_sub(seg[2], seg[1]))
        return (seg[1], t), (seg[2], t)
    if seg[0] == 'S':
        pts = seg[1]
        return (pts[0], _unit(_sub(pts[1], pts[0]))), (pts[-1], _unit(_sub(pts[-1], pts[-2])))
    p, m, q = seg[1], seg[2], seg[3]
    c = _arc3_center(p, m, q)
    n = _unit(_cross(_sub(m, p), _sub(q, m)))
    return (p, _unit(_cross(n, _sub(p, c)))), (q, _unit(_cross(n, _sub(q, c))))


def _seg_samples(seg, count=12):
    """[(point, tangent)] along a path piece, ends included."""
    if seg[0] == 'L':
        (a, t), (b, _t) = _seg_ends(seg)
        return [(a, t), (b, t)]
    if seg[0] == 'S':
        pts = seg[1]
        return [(q, _unit(_sub(pts[min(i + 1, len(pts) - 1)], pts[max(i - 1, 0)])))
                for i, q in enumerate(pts)]
    p, m, q = seg[1], seg[2], seg[3]
    c = _arc3_center(p, m, q)
    n = _unit(_cross(_sub(m, p), _sub(q, m)))
    u = _sub(p, c)
    v = _cross(n, u)
    w = _sub(q, c)
    total = math.atan2(_dot(w, v), _dot(w, u)) % (2 * math.pi)
    out = []
    for k in range(count + 1):
        a = total * k / count
        r = _add(_mul(u, math.cos(a)), _mul(v, math.sin(a)))
        out.append((_add(c, r), _unit(_cross(n, r))))
    return out


def _split_seg(seg):
    """A line or arc cut at its middle: (first half, second half)."""
    if seg[0] == 'L':
        mid = _mul(_add(seg[1], seg[2]), 0.5)
        return ('L', seg[1], mid), ('L', mid, seg[2])
    pts = [q for q, _t in _seg_samples(seg, 4)]
    return ('A', pts[0], pts[1], pts[2]), ('A', pts[2], pts[3], pts[4])


def _carried(v, n, t_from, t_to):
    """A direction square to the path, carried from one tangent to another in the path's
    plane (normal n) - how a sweep keeps its section."""
    s0, s1 = _cross(n, t_from), _cross(n, t_to)
    return _add(_mul(s1, _dot(v, s0)), _mul(n, _dot(v, n)))


def _sweep_points(form, pieces=False):
    """Points whose box bounds a sweep (mitred corners included); with `pieces`, one
    list per path piece."""
    n = _unit(form.n)
    (_p0, t0), _end = _seg_ends(form.path[0])
    s0 = _cross(n, t0)
    offs = []
    for q in form.region.outer.points():
        off = _add(_mul(form.pa, q[0]), _mul(form.pb, q[1]))
        offs.append((_dot(off, s0), _dot(off, n)))
    groups, last_t = [], None
    for seg in form.path:
        samples = _seg_samples(seg)
        out = []
        if last_t is not None and _norm(_sub(samples[0][1], last_t)) > 1e-6:
            s1, s2 = _cross(n, last_t), _cross(n, samples[0][1])
            k = 1.0 + _dot(s1, s2)
            if k > 1e-6:
                mitre = _mul(_add(s1, s2), 1.0 / k)
                out.extend(_add(samples[0][0], _add(_mul(mitre, a), _mul(n, b))) for a, b in offs)
                groups[-1].extend(out)
        for point, t in samples:
            side = _cross(n, t)
            out.extend(_add(point, _add(_mul(side, a), _mul(n, b))) for a, b in offs)
        last_t = samples[-1][1]
        groups.append(out)
    return groups if pieces else [q for g in groups for q in g]


def _pair_safe(base, top, drop):
    """Both Blend loops, started at a vertex the builder pairs correctly. The builder
    (and the preview) pair the top vertex whose direction from its centroid is nearest to
    the base's first; in a twisted Blend a neighbour can be nearer, so start at the vertex
    where the right one wins by the widest margin."""
    n = len(base)
    if n != len(top) or n < 3:
        return base, top
    keep = [k for k in range(3) if k != drop]

    def angles(segs):
        pts = [(seg['start'][keep[0]], seg['start'][keep[1]]) for seg in segs]
        cu, cv = sum(q[0] for q in pts) / n, sum(q[1] for q in pts) / n
        return [math.atan2(q[1] - cv, q[0] - cu) for q in pts]

    def gap(x, y):
        return abs(math.atan2(math.sin(x - y), math.cos(x - y)))
    ab, at = angles(base), angles(top)
    margin = [min(gap(at[j], ab[i]) for j in range(n) if j != i) - gap(at[i], ab[i])
              for i in range(n)]
    if margin[0] > math.radians(5.0):
        return base, top
    i = max(range(n), key=lambda k: margin[k])
    return base[i:] + base[:i], top[i:] + top[:i]


def _form_boxes(form):
    """Boxes that cover a form: one per path piece for a sweep (a rim's own box is the
    whole plate), else one."""
    if form.kind == 'sweep':
        return [_box(g) for g in _sweep_points(form, True)]
    return [_box(form.corners())]


def _halves(segs):
    """A closed path of lines and arcs as two open paths (a sweep's path must be open):
    two pieces are cut at their middle, so the ends meet square, never at a corner."""
    k = len(segs) // 2
    a0, a1 = _split_seg(segs[0])
    if len(segs) == 1:
        b0, b1 = _split_seg(a1)
        return [a0, b0], [b1]                # one arc cannot close; kept for safety
    b0, b1 = _split_seg(segs[k])
    return [a1] + list(segs[1:k]) + [b0], [b1] + list(segs[k + 1:]) + [a0]


def _bent_path(pts, bend):
    """Lines through `pts` with an arc of radius `bend` at each corner (0 = mitred)."""
    if bend <= TOL:
        return [('L', a, b) for a, b in zip(pts[:-1], pts[1:])]
    out, start = [], pts[0]
    for i in range(1, len(pts) - 1):
        p = pts[i]
        d1, d2 = _unit(_sub(p, pts[i - 1])), _unit(_sub(pts[i + 1], p))
        turn = math.acos(max(-1.0, min(1.0, _dot(d1, d2))))
        if turn < 1e-6:
            continue
        t = bend * math.tan(turn / 2.0)
        s, e = _sub(p, _mul(d1, t)), _add(p, _mul(d2, t))
        if _dot(_sub(s, start), d1) < -1e-6 or t > _norm(_sub(pts[i + 1], p)) + 1e-6:
            raise Unsupported('sweep', 'bend: is larger than the path allows')
        bis = _unit(_sub(d2, d1))
        c = _add(p, _mul(bis, bend / math.cos(turn / 2.0)))
        if _norm(_sub(s, start)) > 1e-6:
            out.append(('L', start, s))
        out.append(('A', s, _sub(c, _mul(bis, bend)), e))
        start = e
    if _norm(_sub(pts[-1], start)) > 1e-6:
        out.append(('L', start, pts[-1]))
    return out


def _disc_points(p0, p1, r):
    d = _unit(_sub(p1, p0))
    u = _unit(_cross(d, AXES['x'] if abs(d[0]) < 0.9 else AXES['y']))
    v = _cross(d, u)
    out = []
    for k in range(16):
        off = _add(_mul(u, r * math.cos(k * math.pi / 8)), _mul(v, r * math.sin(k * math.pi / 8)))
        out.extend([_add(p0, off), _add(p1, off)])
    return out


def _box(points):
    return (tuple(min(p[i] for p in points) for i in range(3)),
            tuple(max(p[i] for p in points) for i in range(3)))


def _boxes_meet(a, b):
    return all(a[0][i] < b[1][i] - 1e-6 and b[0][i] < a[1][i] - 1e-6 for i in range(3))


class Feat(object):
    """A named feature: the forms it made and what a later line may ask of it."""

    def __init__(self, name, kind, bodies=None):
        self.name, self.kind = name, kind
        self.bodies = list(bodies or [])
        self.loops = []                 # (prism form, Loop) holes cut as inner loops
        self.dir = None                 # extrusion direction (part coords) for start / end
        self.ends = None                # (start point, end point) on the extrusion axis
        self.centers = []               # hole centres on their face (part coords)
        self.changed = False            # it reshaped earlier forms and added none


class SideSet(object):
    """NAME.sides: the side faces of a feature."""

    def __init__(self, feat):
        self.feat = feat


class EdgeSet(object):
    """edges(...): the feature and which of its edges - 'all', 'vertical' or a rim Face."""

    def __init__(self, feat, which, face=None):
        self.feat, self.which, self.face = feat, which, face


class Face(object):
    def __init__(self, origin, n, u, v, feat=None):
        self.origin, self.n, self.u, self.v, self.feat = origin, n, u, v, feat

    def frame(self):
        return Frame(self.origin, self.u, self.v, self.n)


class Sketch(object):
    def __init__(self, frame, shape, face=None):
        self.frame, self.shape, self.face = frame, shape, face


class Plane(object):
    def __init__(self, name, offset=0.0):
        self.name, self.offset = name, offset


def _placed(host, named):
    """place(origin:, z:, x:?). Without x the kernel's choice is only known (checked)
    for z along a world axis; elsewhere it is assumed and noted."""
    z = _p3(named['z'])
    if 'x' not in named and _axis_of(_unit(z)) is None:
        host.note('frame', 'a tilted frame without x: its turn about z is assumed')
    return _frame_from(_p3(named['origin']), z, _p3(named['x']) if 'x' in named else None)


class PartHost(object):
    """Runs one .part file: params, sketches, features, frames."""

    def __init__(self, job, file_name, overrides=None):
        self.job = job
        self.file = file_name
        self.title = file_name
        self.material, self.color = None, None
        self.process, self.bought, self.designation = None, False, None
        self.params = []
        self.bodies = []
        self.frames = {}
        self.feats = {}
        self.env = Env()
        self.overrides = overrides or {}
        self.line = ''
        self.total = self.converted = 0

    # reporting
    def note(self, kind, text):
        self.job.add_note(self.file, text)

    def skip(self, name, kind, why):
        self.job.unconverted.append({'part': self.file, 'feature': name, 'kind': kind, 'why': why,
                                     'advice': ADVICE.get(kind, _DEFAULT_ADVICE)})

    # run
    def run(self, title, statements):
        self.title = title or self.file
        ev = Evaluator(self.env, self)
        for text in statements:
            self.line = text
            word = re.match(r'[A-Za-z_]+', text)
            word = word.group(0) if word else ''
            try:
                if word == 'material':
                    m = re.match(r'material\s+"([^"]*)"', text)
                    self.material = m.group(1) if m else None
                elif word == 'color':
                    m = re.match(r'color\s+"(#[0-9A-Fa-f]{6})"', text)
                    if m:
                        self.color = m.group(1).upper()
                elif word == 'made' and not self.process:
                    m = re.match(r'made\s+by\s+(.*)$', text, re.S)
                    if m:
                        self.process = ' '.join(m.group(1).replace('"', '').split())[:120]
                elif word == 'bought' and not re.match(r'bought\s*=', text):
                    self.bought = True
                elif word == 'designation':
                    m = re.match(r'designation\s+"([^"]*)"', text)
                    self.designation = m.group(1)[:120] if m else None
                elif word == 'param':
                    self.param(ev, text)
                elif word == 'let':
                    m = re.match(r'let\s+(\w+)\s*=\s*(.*)$', text, re.S)
                    try:
                        self.env.names[m.group(1)] = ev.ev(_Parser(m.group(2)).ranged())
                    except Unsupported as ex:
                        self.env.names[m.group(1)] = Missing(m.group(1), ex.kind)
                elif word == 'sketch':
                    self.sketch(text)
                elif word == 'frame':
                    m = re.match(r'frame\s+(\w+)\s*=\s*(.*)$', text, re.S)
                    try:
                        self.frames[m.group(1)] = self.frame_value(ev.ev(_Parser(m.group(2)).ranged()))
                    except Unsupported as ex:
                        self.job.add_note(self.file, 'frame {}: {}'.format(m.group(1), ex.why))
                elif word == 'use':
                    self.use(ev, text)
                else:
                    # 'NAME = ...' first: a feature may be called arm, fit, mass ...
                    m = re.match(r'(\w+)\s*=(?!=)\s*(.*)$', text, re.S)
                    if m:
                        self.feature(ev, m.group(1), m.group(2))
            except Unsupported as ex:
                self.job.add_note(self.file, '{}: {}'.format(text.split('\n')[0][:60], ex.why))
        return self

    def param(self, ev, text):
        m = re.match(r'param\s+(\w+)\s*(?::\s*(\w+))?\s*=\s*(.*)$', text, re.S)
        name, kind, rest = m.group(1), m.group(2), m.group(3)
        label = re.search(r'"([^"]*)"\s*$', rest)
        if label:
            rest = rest[:label.start()]
        parts = re.split(r'\s+in\s+', rest.strip(), 1)
        value = _q(ev.ev(_Parser(parts[0]).ranged()))
        limits = None
        if len(parts) > 1:
            try:
                rng = ev.ev(_Parser(parts[1]).ranged())
                lo, hi = _q(rng[1]), _q(rng[2])
                # '20..80 mm' carries its unit on the upper bound only.
                unit = re.search(r'([A-Za-z]+)\s*$', parts[1])
                k = (LENGTH_UNITS.get(unit.group(1)) or ANGLE_UNITS.get(unit.group(1))) if unit else None
                limits = (lo.v * (k if (lo.L, lo.A) == (0, 0) and k else 1.0), hi.v)
            except (Unsupported, TypeError, IndexError, AttributeError, ZeroDivisionError):
                limits = None
        if name in self.overrides:
            value = Q(self.overrides[name], value.L, value.A)
        self.env.names[name] = value
        self.params.append({'name': name, 'label': label.group(1) if label else name,
                            'value': value, 'kind': kind, 'range': limits})

    def use(self, ev, text):
        m = re.match(r'use\s+(\w+)\s*=\s*(.*)$', text, re.S)
        node = _Parser(m.group(2)).ranged()
        if node[0] != 'call' or node[1] != ('name', 'part'):
            raise Unsupported('import', 'only use NAME = part("file.part") is read here')
        pos, named = ev.args(node)
        other = self.job.part(pos[0], dict((k, _num(v)) for k, v in named.items()
                                           if isinstance(v, Q)))
        self.env.names[m.group(1)] = other

    def sketch(self, text):
        m = re.match(r'sketch\s+(\w+)\s+on\s+(.*?)\s*\{(.*)\}\s*$', text, re.S)
        if not m:
            raise Unsupported('syntax', 'cannot read this sketch')
        name, where, body = m.group(1), m.group(2), m.group(3)
        try:
            at = None
            split = re.match(r'(.*?)\s+at\s+(\[.*\])\s*$', where, re.S)
            ev = Evaluator(self.env, self)
            if split:
                where, at = split.group(1), ev.ev(_Parser(split.group(2)).ranged())
            target = ev.ev(_Parser(where).ranged())
            face = None
            if isinstance(target, Sym) and target.name in ('xy', 'xz', 'yz'):
                frame = _plane_frame(target.name, 0.0)
            elif isinstance(target, Plane):
                frame = _plane_frame(target.name, target.offset)
            elif isinstance(target, Face):
                face, frame = target, target.frame()
            else:
                raise Unsupported('sketch', 'a sketch on this kind of face or frame')
            if at is not None:
                if face is None:
                    raise Unsupported('sketch', 'at [...] on a plane')
                frame = Frame(self.face_point(face, at), frame.x, frame.y, frame.z)
            inner = Env(self.env)
            sub = Evaluator(inner, self)
            order = []
            for line in _statements(body):
                if line.startswith('keep'):
                    self.note('keep', 'keep constraints are not solved')
                    continue
                sm = re.match(r'(\w+)\s*=\s*(.*)$', line, re.S)
                if not sm:
                    continue
                inner.used.discard(sm.group(1))
                inner.names[sm.group(1)] = sub.ev(_Parser(sm.group(2)).ranged())
                order.append(sm.group(1))
            regions = []
            for key in order:
                value = inner.names[key]
                if isinstance(value, Shape) and key not in inner.used:
                    regions.extend(value.regions)
            if not regions:
                raise Unsupported('sketch', 'no outline was read')
            self.env.names[name] = Sketch(frame, Shape(regions), face)
        except Unsupported as ex:
            self.env.names[name] = Missing(name, ex.kind)
            self.job.add_note(self.file, 'sketch {}: {}'.format(name, ex.why))

    def feature(self, ev, name, text):
        self.total += 1
        word = re.match(r'\s*([A-Za-z_]\w*)\s*\(', text)
        kind = word.group(1) if word else 'value'
        try:
            before = len(self.job.simplified)
            node = _Parser(text).ranged()
            if kind in _NEVER:
                raise Unsupported(kind, '{}(...) is not converted'.format(kind))
            value = ev.ev(node)
            if not isinstance(value, Feat):
                raise Unsupported(kind, '{}(...) is not converted'.format(kind))
            value.name = name
            for form in value.bodies:
                form.feat = name
            self.feats[name] = value
            self.env.names[name] = value
            if value.bodies or value.loops or value.changed \
                    or len(self.job.simplified) > before:
                self.converted += 1
        except Unsupported as ex:
            self.env.names[name] = Missing(name, ex.kind)
            self.skip(name, ex.kind if ex.kind in ADVICE else kind, ex.why)
        except (KeyError, IndexError, TypeError, ValueError, ZeroDivisionError, AttributeError) as ex:
            self.env.names[name] = Missing(name, kind)
            self.skip(name, kind, 'could not be read ({})'.format(ex.__class__.__name__))

    # values the evaluator asks for
    def index(self, base, index):
        raise Unsupported('value', 'an indexed feature or face')

    def join(self, a, b):
        la = a if isinstance(a, list) else [a]
        lb = b if isinstance(b, list) else [b]
        return la + lb

    def attr(self, base, name):
        if isinstance(base, PartHost):
            value = base.env.names.get(name)
            if isinstance(value, Q):
                return value
            raise Unsupported('value', '{} of a used part'.format(name))
        if isinstance(base, Feat):
            return self.face(base, name)
        raise Unsupported('value', '.{} of this value'.format(name))

    def method(self, base, name, pos, named):
        raise Unsupported('value', '.{}(...) picks a face this module does not track'.format(name))

    def face(self, feat, word):
        if word == 'sides':
            return SideSet(feat)
        solids = [f for f in feat.bodies if f.solid] or feat.bodies
        if word in ('start', 'end'):
            if feat.ends is None:
                raise Unsupported('face', '.{} of a {}'.format(word, feat.kind))
            n = feat.dir if word == 'end' else _mul(feat.dir, -1.0)
            point = feat.ends[1] if word == 'end' else feat.ends[0]
            for key, (fn, fu, fv) in FACE_AXES.items():
                if _norm(_sub(n, fn)) < 1e-6:
                    return Face(_mul(n, _dot(point, n)), tuple(float(c) for c in fn),
                                tuple(float(c) for c in fu), tuple(float(c) for c in fv), feat)
            raise Unsupported('face', '.{} is not square to X, Y or Z'.format(word))
        if word not in FACE_AXES:
            raise Unsupported('face', 'face .{} is not tracked'.format(word))
        if not solids:
            raise Unsupported('face', '{} has no solid to take .{} from'.format(feat.name, word))
        fn, fu, fv = [tuple(float(c) for c in a) for a in FACE_AXES[word]]
        box = _box([p for f in solids for p in f.corners()])
        coord = max(_dot(c, fn) for c in box)
        return Face(_mul(fn, coord), fn, fu, fv, feat)

    def face_point(self, face, value):
        """A hole / sketch point on a face: two numbers in its axes, three = a part point."""
        if isinstance(value, list) and len(value) == 3:
            p = _p3(value)
            return _sub(p, _mul(face.n, _dot(_sub(p, face.origin), face.n)))
        p = _p2(value)
        return _add(face.origin, _add(_mul(face.u, p[0]), _mul(face.v, p[1])))

    def frame_value(self, value):
        if isinstance(value, Frame):
            return value
        if isinstance(value, list) and value and all(isinstance(v, Frame) for v in value):
            return value
        raise Unsupported('frame', 'this frame is not tracked')

    def extent(self, n):
        """(low, high) of the part's solids along direction n."""
        pts = [p for f in self.bodies if f.solid for p in f.corners()]
        if not pts:
            raise Unsupported('cut', 'nothing to cut yet')
        vals = [_dot(p, n) for p in pts]
        return min(vals), max(vals)

    # functions
    def function(self, fn, pos, named):
        if fn in ('xy', 'xz', 'yz'):
            return Plane(fn, _num(pos[0]) if pos else 0.0)
        handler = getattr(self, 'f_' + fn, None)
        if handler is None:
            raise Unsupported(fn, '{}(...) is not converted'.format(fn))
        return handler(pos, named)

    def f_place(self, pos, named):
        if pos and isinstance(pos[0], Face):
            face = pos[0]
            origin = self.face_point(face, named['at']) if 'at' in named else face.origin
            return Frame(origin, face.u, face.v, face.n)
        if 'origin' not in named or 'z' not in named:
            raise Unsupported('frame', 'place(...) needs origin and z, or a flat face')
        return _placed(self, named)

    def f_axis(self, pos, named):
        feat = pos[0]
        feats = feat if isinstance(feat, list) else [feat]
        face = named.get('at')
        if not isinstance(face, Face) or not all(isinstance(f, Feat) and f.centers for f in feats):
            raise Unsupported('frame', 'axis(...) of this feature')
        out = []
        for f in feats:
            for c in f.centers:
                p = _sub(c, _mul(face.n, _dot(_sub(c, face.origin), face.n)))
                out.append(Frame(p, face.u, face.v, face.n))
        return out[0] if len(out) == 1 else out

    def add(self, feat):
        self.bodies.extend(feat.bodies)
        return feat

    def f_extrude(self, pos, named):
        sk = pos[0]
        if not isinstance(sk, Sketch):
            raise Unsupported('extrude', 'extrude of something that is not a sketch')
        if 'wrap' in named:
            raise Unsupported('extrude', 'extrude with wrap: is not converted')
        if 'draft' in named:
            self.note('draft', 'draft on an extrude was left out (sides are upright)')
        if 'to' in named:
            face = named['to']
            if not isinstance(face, Face) or abs(abs(_dot(face.n, sk.frame.z)) - 1.0) > 1e-6:
                raise Unsupported('extrude', 'to: needs one flat face square to the extrude')
            h = _dot(_sub(face.origin, sk.frame.o), sk.frame.z)
            if abs(h) <= TOL:
                raise Unsupported('extrude', 'to: a face on the sketch plane')
            feat = Feat('', 'extrude', [Form('prism', True, frame=sk.frame, region=r, w0=0.0, w1=h)
                                        for r in sk.shape.regions])
            feat.dir = sk.frame.z if h >= 0 else _mul(sk.frame.z, -1.0)
            feat.ends = (sk.frame.pt((0, 0, 0.0)), sk.frame.pt((0, 0, h)))
            return self.add(feat)
        h = _num(pos[1])
        start = _num(named.get('from', Q(0)))
        if _flag(named.get('both')):
            w0, w1 = -h / 2.0, h / 2.0
        else:
            sign = -1.0 if _flag(named.get('down')) else 1.0
            w0, w1 = sign * start, sign * (start + h)
        feat = Feat('', 'extrude', [Form('prism', True, frame=sk.frame, region=r, w0=w0, w1=w1)
                                    for r in sk.shape.regions])
        d = sk.frame.z if w1 >= w0 else _mul(sk.frame.z, -1.0)
        feat.dir = d
        feat.ends = (sk.frame.pt((0, 0, w0)), sk.frame.pt((0, 0, w1)))
        return self.add(feat)

    def f_revolve(self, pos, named, solid=True):
        sk = pos[0]
        if not isinstance(sk, Sketch):
            raise Unsupported('revolve', 'revolve of something that is not a sketch')
        ang = None
        if 'angle' in named and abs(_num(named['angle']) - 2 * math.pi) > 1e-6:
            ang = _num(named['angle'])
            if not 1e-3 < ang < 2 * math.pi:
                raise Unsupported('revolve', 'angle: must be between 0 and 360 degrees')
        axis = _sym(named.get('axis'), 'y')
        if axis not in ('x', 'y'):
            raise Unsupported('revolve', 'axis must be x or y')
        at = _num(named.get('at', Q(0)))
        return self.add(Feat('', 'revolve', [
            Form('rev', solid, frame=sk.frame, region=r, axis=axis, at=at, ang=ang)
            for r in sk.shape.regions]))

    def f_tube(self, pos, named, solid=True):
        along = named.get('along')
        smooth = False
        if isinstance(along, tuple) and along and along[0] == 'helix':
            raise Unsupported('tube', 'a tube along a helix needs d:, its diameter')
        if isinstance(along, tuple) and along and along[0] == 'spline':
            along, smooth = along[1], True
        pts = [_p3(p) for p in along]
        r = _num(named['d']) / 2.0
        bend = _num(named['bend']) if 'bend' in named else None
        if bend is not None and bend < r:
            bend = None
        wall = _num(named['wall']) if 'wall' in named else None
        feat = Feat('', 'tube', [Form('tube', solid, points=pts, r=r, bend=bend, wall=wall,
                                      smooth=smooth)])
        return self.add(feat)

    def f_sweep(self, pos, named):
        sk = pos[0] if pos else None
        if not isinstance(sk, Sketch):
            raise Unsupported('sweep', 'sweep of something that is not a sketch')
        for key in ('to', 'guide', 'wall', 'open'):
            if key in named:
                raise Unsupported('sweep', 'sweep({}: ...) is not converted'.format(key))
        along = named.get('along')
        if isinstance(along, tuple) and along and along[0] == 'helix':
            if 'bend' in named:
                raise Unsupported('sweep', 'a helix takes no bend:')
            return self.add(self.screw(sk, along[1]))
        spline = isinstance(along, tuple) and along and along[0] == 'spline'
        pts = [_p3(q) for q in (along[1] if spline else along)]
        pts = [q for i, q in enumerate(pts) if i == 0 or _norm(_sub(q, pts[i - 1])) > TOL]
        if len(pts) < 2:
            raise Unsupported('sweep', 'the path needs two points')
        p0, t0 = pts[0], _unit(_sub(pts[1], pts[0]))
        if abs(abs(_dot(sk.frame.z, t0)) - 1.0) > 1e-6 \
                or abs(_dot(_sub(p0, sk.frame.o), sk.frame.z)) > 1e-4:
            raise Unsupported('sweep', 'the sketch is not at the start of the path and square to it')
        normal = None
        for q in pts[2:]:
            c = _cross(t0, _sub(q, p0))
            if _norm(c) > 1e-6:
                normal = _unit(c)
                break
        if normal is None:                  # straight: the same solid as an extrude
            if spline or len(pts) > 2:
                pts = [pts[0], pts[-1]]
            w1 = _dot(_sub(pts[1], p0), sk.frame.z)
            return self.add(Feat('', 'sweep', [
                Form('prism', True, frame=sk.frame, region=r, w0=min(0.0, w1), w1=max(0.0, w1))
                for r in sk.shape.regions]))
        if any(abs(_dot(_sub(q, p0), normal)) > 1e-4 for q in pts):
            raise Unsupported('sweep', 'a path that does not lie in one plane')
        closed = _norm(_sub(pts[0], pts[-1])) < 1e-6
        bend = _num(named['bend']) if 'bend' in named else None
        if spline:
            if closed:
                raise Unsupported('sweep', 'a closed spline path')
            self.note('sweep', 'a spline path: Revit draws its own curve through the same points')
            paths = [[('S', pts)]]
        elif bend is None:
            raise Unsupported('sweep', 'a path with corners needs bend:')
        elif closed:
            if bend > TOL or len(pts) < 4:
                raise Unsupported('sweep', 'a closed path is converted with bend: 0 only')
            paths = list(_halves([('L', a, b) for a, b in zip(pts[:-1], pts[1:])]))
        else:
            paths = [_bent_path(pts, bend)]
        local = sk.frame.inverse().pt(p0)

        def shift(q):
            return (q[0] - local[0], q[1] - local[1])
        feat = Feat('', 'sweep')
        for region in sk.shape.regions:
            for loop, solid in [(region.outer, True)] + [(h, False) for h in region.holes]:
                for path in paths:
                    (_q, t), _e = _seg_ends(path[0])
                    feat.bodies.append(Form(
                        'sweep', solid, path=path, n=normal, region=Region(loop.map(shift)),
                        pa=_carried(sk.frame.x, normal, t0, t), pb=_carried(sk.frame.y, normal, t0, t)))
        return self.add(feat)

    # fillets and chamfers (extrudes only)
    def f_edges(self, pos, named):
        if named:
            raise Unsupported('fillet', 'edges({}: ...) is not converted'.format(sorted(named)[0]))
        flags = [a.name for a in pos if isinstance(a, Sym)]
        rest = [a for a in pos if not isinstance(a, Sym)]
        faces = [a for a in rest if isinstance(a, Face)]
        sides = [a for a in rest if isinstance(a, SideSet)]
        feats = [a for a in rest if isinstance(a, Feat)]
        if len(faces) + len(sides) + len(feats) != len(rest):
            raise Unsupported('fillet', 'edges of a list of faces are not converted')
        if len(feats) == 1 and len(rest) == 1 and flags in ([], ['vertical']):
            return EdgeSet(feats[0], 'vertical' if flags else 'all')
        if flags:
            raise Unsupported('fillet', 'edges(..., {}) is not converted'.format(flags[0]))
        if len(faces) == 1 and len(sides) <= 1 and not feats:
            if sides and sides[0].feat is not faces[0].feat:
                raise Unsupported('fillet', 'edges between two features are not converted')
            if not sides and any(f.region.holes for f in faces[0].feat.bodies
                                 if f.kind == 'prism' and f.solid):
                raise Unsupported('fillet', 'all edges of a face with holes in it')
            return EdgeSet(faces[0].feat, 'rim', faces[0])
        raise Unsupported('fillet', 'this choice of edges is not converted')

    def f_thread(self, pos, named):
        """A cut thread is left out (a family shows the plain rod or hole) and listed."""
        if not pos or not isinstance(pos[0], (SideSet, Face, Feat)):
            raise Unsupported('thread', 'thread of something that is not a face')
        pitch = _num(named['pitch']) if 'pitch' in named else 0.0
        self.job.simplified.append({'part': self.file, 'size_mm': round(0.61 * pitch, 2),
                                    'feature': self.line.split('=')[0].strip(),
                                    'thread_pitch_mm': round(pitch, 3)})
        return self.add(Feat('', 'thread'))

    def f_fillet(self, pos, named):
        return self.edge_break(pos, named, False)

    def f_chamfer(self, pos, named):
        return self.edge_break(pos, named, True)

    def edge_break(self, pos, named, bevel):
        word = 'chamfer' if bevel else 'fillet'
        along = named.pop('along', None) if bevel else None
        if named:
            raise Unsupported(word, '{}({}: ...) is not converted'.format(word, sorted(named)[0]))
        if len(pos) != 2 or not isinstance(pos[0], EdgeSet):
            raise Unsupported(word, 'only {}(edges(...), size) is converted'.format(word))
        edges = pos[0]
        uneven = None
        if isinstance(pos[1], list):
            # chamfer(edges(a.top, a.sides), [on the along: faces, on the others], along: a.top)
            if not (bevel and len(pos[1]) == 2 and edges.which == 'rim'
                    and isinstance(along, (Face, SideSet))
                    and all(f.kind == 'prism' for f in edges.feat.bodies if f.solid)):
                raise Unsupported(word, 'a size that changes along the edge is not converted'
                                  if not bevel else 'this uneven chamfer is not converted')
            first, second = _num(pos[1][0]), _num(pos[1][1])
            uneven = (first, second) if isinstance(along, Face) else (second, first)
            size = max(uneven)
        else:
            if along is not None:
                raise Unsupported(word, 'along: needs two sizes')
            size = _num(pos[1])
        turned = [f for f in edges.feat.bodies if f.kind == 'rev' and f.solid]
        if size > TOL and turned and len(turned) == len([f for f in edges.feat.bodies if f.solid]):
            return self.add(self.turned_break(edges, turned, size, bevel, word))
        prisms = [f for f in edges.feat.bodies if f.kind == 'prism' and f.solid]
        if size <= TOL or not prisms or len(prisms) != len([f for f in edges.feat.bodies if f.solid]):
            raise Unsupported(word, 'a {} of a {} is not converted (extrudes and revolves only)'
                              .format(word, edges.feat.kind or 'feature'))
        feat = Feat('', word)
        # Cut-outs drawn in the feature's own sketch are its edges; a later cut's are not.
        later = set(id(loop) for other in self.feats.values() for _f, loop in other.loops)
        if edges.which in ('vertical', 'all'):
            if edges.which == 'vertical' and any(_axis_of(f.frame.z) != ('z', 1.0) and
                                                 _axis_of(f.frame.z) != ('z', -1.0) for f in prisms):
                raise Unsupported(word, 'vertical edges of an extrude that does not run along Z')
            for f in prisms:
                try:
                    f.region = Region(_corner_loop(f.region.outer, size, bevel), f.region.holes)
                    feat.changed = True
                except Unsupported:
                    if edges.which == 'vertical':
                        raise
                holes = []
                for h in f.region.holes:
                    try:
                        if id(h) in later:
                            raise Unsupported(word, 'a later cut')
                        holes.append(_corner_loop(h, size, bevel))
                        feat.changed = True
                    except Unsupported:
                        holes.append(h)             # round, or no room: left as drawn
                f.region = Region(f.region.outer, holes)
        if edges.which in ('rim', 'all'):
            if self.job.min_feature and size < self.job.min_feature:
                self.job.simplified.append({'part': self.file, 'size_mm': round(size, 2),
                                            'feature': self.line.split('=')[0].strip()})
                return feat
            for f in prisms:
                ends = [f.w0, f.w1]
                if edges.which == 'rim':
                    n = edges.face.n
                    if abs(abs(_dot(f.frame.z, n)) - 1.0) > 1e-6:
                        continue
                    level = _dot(edges.face.origin, n)
                    ends = [w for w in ends if abs(_dot(f.frame.pt((0, 0, w)), n) - level) < 1e-6]
                deep = uneven[1] if uneven else size
                if abs(f.w1 - f.w0) < deep * len(ends) - 1e-6:
                    raise Unsupported(word, 'the size is larger than the extrude is long')
                for w in ends:
                    other = f.w0 if w == f.w1 else f.w1
                    for k, loop in enumerate([f.region.outer] + [h for h in f.region.holes
                                                                 if id(h) not in later]):
                        feat.bodies.extend(self.rim_cut(f, loop, k > 0, w, 1.0 if other > w else -1.0,
                                                        uneven or (size, size), bevel))
            if not feat.bodies:
                raise Unsupported(word, 'this face is not an end of the extrude')
        return self.add(feat)

    def turned_break(self, edges, bodies, size, bevel, word):
        """Fillet / chamfer of a revolve: its edges are the corners of the half section,
        so the section itself is rounded (exact, no extra form)."""
        if edges.which == 'vertical':
            raise Unsupported(word, 'a revolve has no vertical edges')
        feat = Feat('', word)
        for f in bodies:
            radial = (lambda q: q[0]) if f.axis == 'y' else (lambda q: q[1])
            along = (lambda q: q[1]) if f.axis == 'y' else (lambda q: q[0])
            axis = f.frame.y if f.axis == 'y' else f.frame.x
            if edges.which == 'rim':
                n = edges.face.n
                if abs(abs(_dot(axis, n)) - 1.0) > 1e-6:
                    raise Unsupported(word, 'this face is not a flat end of the revolve')
                level = _dot(edges.face.origin, n)
                base = _dot(f.frame.o, n)
                sign = _dot(axis, n)
                flat = set()
                for g in f.region.outer.segs:       # the end face: section lines at that level
                    if g[0] == 'L' and all(abs(base + sign * along(q) - level) < 1e-6 for q in g[1:]):
                        flat.update((round(q[0], 6), round(q[1], 6)) for q in g[1:])
                if not flat:
                    raise Unsupported(word, 'this face is not a flat end of the revolve')

                def pick(q, flat=flat, radial=radial, at=f.at):
                    return (round(q[0], 6), round(q[1], 6)) in flat and abs(radial(q) - at) > 1e-6
            else:
                def pick(q, radial=radial, at=f.at):
                    return abs(radial(q) - at) > 1e-6          # a point on the axis is no edge
            f.region = Region(_corner_loop(f.region.outer, size, bevel, pick), f.region.holes)
        feat.changed = True
        return feat

    def screw(self, sk, spec):
        """sweep(sketch, along: helix(...)): the sketch, drawn on a plane through the axis,
        turned and lifted. Revit has no helical form, so a rectangular section becomes
        short twisted Blends between flat ring sectors, and a round one a Tube."""
        axis, origin, pitch, turns, left = spec
        if abs(_dot(sk.frame.z, axis)) > 1e-6 or abs(_dot(_sub(sk.frame.o, origin), sk.frame.z)) > 1e-4:
            raise Unsupported('sweep', 'the sketch is not on a plane through the helix axis')
        side = _unit(_cross(sk.frame.z, axis))          # in the sketch plane, square to the axis
        rise, total = pitch * turns, 2 * math.pi * turns
        feat = Feat('', 'sweep')

        def polar(q):
            v = _sub(sk.frame.pt((q[0], q[1], 0.0)), origin)
            return _dot(v, side), _dot(v, axis)
        for region in sk.shape.regions:
            loop = region.outer
            if region.holes:
                raise Unsupported('sweep', 'a hollow section along a helix')
            if loop.kind == 'circle':
                rho, a = polar(loop.c)
                if abs(rho) <= loop.r:
                    raise Unsupported('sweep', 'a section that crosses the helix axis')
                start = _mul(side, 1.0 if rho > 0 else -1.0)
                frame = Frame(origin, start, _cross(axis, start), axis)
                steps = max(8, int(math.ceil(turns * 12)))
                pts = []
                for k in range(steps + 1):
                    ang = total * k / steps * (-1.0 if left else 1.0)
                    pts.append(frame.pt((abs(rho) * math.cos(ang), abs(rho) * math.sin(ang),
                                         a + rise * k / steps)))
                feat.bodies.append(Form('tube', True, points=pts, r=loop.r, smooth=True))
                continue
            pts = [polar(q) for q in loop.points()] if loop.kind == 'poly' else []
            rs, zs = sorted(set(round(q[0], 6) for q in pts)), sorted(set(round(q[1], 6) for q in pts))
            if len(rs) != 2 or len(zs) != 2 or len(loop.segs) != 4 or rs[0] * rs[1] < 0:
                raise Unsupported('sweep', 'along a helix only a rectangle square to the axis, '
                                           'or a circle, is converted')
            r_in, r_out = sorted(abs(r) for r in rs)
            a0, a1 = zs
            width = 2 * math.pi * (a1 - a0) / pitch         # angle the section covers at one height
            if width >= 2 * math.pi - 1e-6:
                raise Unsupported('sweep', 'a section taller than the pitch')
            step = min(math.radians(22.5), width / 2.0)
            if total / step > MAX_HELIX_PIECES:
                raise Unsupported('sweep', 'this helix needs more than {} pieces'
                                  .format(MAX_HELIX_PIECES))
            start = _mul(side, 1.0 if rs[1] > 0 else -1.0)
            frame = Frame(origin, start, _cross(axis, start), axis)
            dz = pitch * step / (2 * math.pi)
            levels = [a0 + dz * k for k in range(int(math.ceil((a1 + rise - a0) / dz)) + 1)]
            levels = sorted(set(round(min(v, a1 + rise), 6) for v in levels + [a1, a0 + rise]))
            levels = [v for i, v in enumerate(levels) if i == 0 or v - levels[i - 1] > 1e-3]
            sliver = math.radians(1.0)

            def sector(z):
                lo = max(0.0, 2 * math.pi * (z - a1) / pitch)
                hi = min(total, 2 * math.pi * (z - a0) / pitch)
                if hi - lo < sliver:                # the pointed ends: a 1 degree sliver
                    lo, hi = (lo, lo + sliver) if lo < total / 2 else (hi - sliver, hi)
                k = -1.0 if left else 1.0

                def at(r, ang):
                    return (r * math.cos(k * ang), r * math.sin(k * ang))
                mid = (lo + hi) / 2.0
                segs = [('A', at(r_out, lo), at(r_out, mid), at(r_out, hi))]
                if r_in > TOL:
                    segs += [('L', at(r_out, hi), at(r_in, hi)),
                             ('A', at(r_in, hi), at(r_in, mid), at(r_in, lo)),
                             ('L', at(r_in, lo), at(r_out, lo))]
                else:
                    segs += [('L', at(r_out, hi), (0.0, 0.0)), ('L', (0.0, 0.0), at(r_out, lo))]
                return Loop('poly', segs=segs)
            for z0, z1 in zip(levels[:-1], levels[1:]):
                feat.bodies.append(Form('blend', True, frame=frame, region=Region(sector(z0)),
                                        w0=z0, w1=z1, top=sector(z1)))
            self.note('sweep', 'a helix is built as {} short twisted Blends (Revit has no '
                               'helical form)'.format(len(levels) - 1))
        return feat

    def rim_cut(self, body, loop, hole, w, inward, sizes, bevel):
        """Voids that take a rounded or bevelled rim off one end of a prism: the waste
        section swept along the outline or a cut-out (two open halves). sizes = (on the
        end face, down the side)."""
        segs = _loop_segs(loop)
        ccw = (_signed_area(loop.points()) > 0) != hole     # which side the material is on
        frame = body.frame
        a, b = sizes
        e = min(1.0, min(a, b) / 4.0)      # the void reaches past both faces: no sliver left
        m = a - a / math.sqrt(2.0)
        back = ('L', (0.0, b), (a, 0.0)) if bevel else ('A', (0.0, b), (m, m), (a, 0.0))
        waste = Loop('poly', segs=[('L', (a, 0.0), (a, -e)), ('L', (a, -e), (-e, -e)),
                                   ('L', (-e, -e), (-e, b)), ('L', (-e, b), (0.0, b)), back])
        axis = _mul(frame.z, inward)
        out = []
        segs = [tuple([g[0]] + [frame.pt((q[0], q[1], w)) for q in g[1:]]) for g in segs]
        for path in _halves(segs):
            (_q, t), _end = _seg_ends(path[0])
            left = frame.vec((-_dot(t, frame.y), _dot(t, frame.x), 0.0))   # in the outline's own axes
            out.append(Form('sweep', False, path=path, n=frame.z, region=Region(waste),
                            pa=left if ccw else _mul(left, -1.0), pb=axis))
        return out

    def f_spline(self, pos, named):
        return ('spline', pos[0])

    def f_helix(self, pos, named):
        if 'd' not in named:                # a sweep's helix: it screws the sketch itself
            about = named.get('about')
            if isinstance(named.get('turns'), list) or isinstance(named.get('pitch'), list):
                raise Unsupported('sweep', 'a helix whose pitch changes is not converted')
            if isinstance(about, Frame):
                axis, origin = about.z, about.o
            elif _sym(about, 'z') in AXES:
                axis, origin = AXES[_sym(about, 'z')], (0.0, 0.0, 0.0)
            else:
                raise Unsupported('sweep', 'a helix about this axis')
            pitch, turns = _num(named['pitch']), _num(named['turns'])
            if pitch <= TOL or turns <= TOL:
                raise Unsupported('sweep', 'a helix needs a pitch and turns above 0')
            return ('helix', (axis, origin, pitch, turns,
                              _sym(named.get('hand'), 'right') == 'left'))
        about = _sym(named.get('about'), 'z')
        if about not in AXES:
            raise Unsupported('tube', 'this helix is not converted')
        r = _num(named['d']) / 2.0
        if isinstance(named.get('turns'), list):
            # Stretches of turns; the pitch is given at their ends and changes evenly between.
            spans = [_num(v) for v in named['turns']]
            ends = [_num(v) for v in named['pitch']] if isinstance(named.get('pitch'), list) else []
            if len(ends) != len(spans) + 1 or min(spans) <= 0:
                raise Unsupported('tube', 'a helix needs one pitch more than it has stretches')
        else:
            spans, ends = [_num(named['turns'])], [_num(named['pitch'])] * 2
        turns = sum(spans)

        def rise(n):
            z, left = 0.0, n
            for span, p0, p1 in zip(spans, ends[:-1], ends[1:]):
                d = min(span, max(0.0, left))
                z += d * p0 + (p1 - p0) * d * d / (2.0 * span)
                left -= span
            return z
        sign = -1.0 if _sym(named.get('hand'), 'right') == 'left' else 1.0
        base = {'z': (AXES['x'], AXES['y']), 'x': (AXES['y'], AXES['z']),
                'y': ((-1.0, 0.0, 0.0), (0.0, 0.0, -1.0))}[about]
        steps = max(8, int(math.ceil(turns * 12)))
        pts = []
        for k in range(steps + 1):
            a = 2 * math.pi * turns * k / steps
            p = _add(_add(_mul(base[0], r * math.cos(a)), _mul(base[1], sign * r * math.sin(a))),
                     _mul(AXES[about], rise(turns * k / float(steps))))
            pts.append([Q(c, 1) for c in p])
        return ('spline', pts)

    def f_loft(self, pos, named):
        sks = pos[0] if pos and isinstance(pos[0], list) else []
        if len(sks) != 2 or not all(isinstance(s, Sketch) for s in sks) or named:
            raise Unsupported('loft', 'only a loft between two outlines is converted')
        a, b = sks
        if len(a.shape.regions) != 1 or len(b.shape.regions) != 1 or a.shape.regions[0].holes \
                or b.shape.regions[0].holes:
            raise Unsupported('loft', 'a loft of outlines with holes or several pieces')
        if _norm(_sub(a.frame.z, b.frame.z)) > 1e-6 or _norm(_sub(a.frame.x, b.frame.x)) > 1e-6:
            raise Unsupported('loft', 'a loft between planes that are not parallel')
        rel = a.frame.inverse().pt(b.frame.o)
        if abs(rel[2]) < TOL:
            raise Unsupported('loft', 'both outlines are on one plane')
        top = b.shape.regions[0].outer.map(lambda p: (p[0] + rel[0], p[1] + rel[1]))
        return self.add(Feat('', 'loft', [Form('blend', True, frame=a.frame, region=a.shape.regions[0],
                                               w0=0.0, w1=rel[2], top=top)]))

    # cuts
    def carve(self, feat, frame, loop, w0, w1, through):
        """Remove loop x [w0, w1] (frame coords). Through cuts of parallel prisms become
        inner loops (no void needed, and a void would also cut parts that pass through)."""
        size = loop.size()
        if self.job.min_feature and size < self.job.min_feature:
            self.job.simplified.append({'part': self.file, 'feature': self.line.split('=')[0].strip(),
                                        'size_mm': round(size, 2)})
            return
        lo, hi = min(w0, w1), max(w0, w1)
        box = _box([frame.pt((p[0], p[1], w)) for p in loop.points() for w in (lo, hi)])
        hit = [f for f in self.bodies if f.solid and _boxes_meet(_box(f.corners()), box)]
        if not hit:
            self.note('cut', 'a cut that meets no converted solid was left out')
            return
        inner = []
        for f in hit:
            if f.kind != 'prism' or abs(abs(_dot(f.frame.z, frame.z)) - 1.0) > 1e-6:
                inner = None
                break
            to_f = f.frame.inverse().then(frame)
            a, b = to_f.pt((0, 0, lo))[2], to_f.pt((0, 0, hi))[2]
            if min(a, b) > min(f.w0, f.w1) + 1e-6 or max(a, b) < max(f.w0, f.w1) - 1e-6:
                inner = None
                break
            mirrored = _dot(_cross(to_f.x, to_f.y), to_f.z) < 0
            ang = math.atan2(to_f.x[1], to_f.x[0])
            moved = loop.map(lambda p, t=to_f: t.pt((p[0], p[1], 0.0))[:2], ang, mirrored)
            if not _inside(moved, f.region.outer):
                inner = None
                break
            inner.append((f, moved))
        if inner is not None:
            for f, moved in inner:
                f.region = Region(f.region.outer, f.region.holes + [moved])
                feat.loops.append((f, moved))
            return
        if loop.kind == 'circle':
            c = loop.c
            form = Form('cyl', False, p0=frame.pt((c[0], c[1], lo)), p1=frame.pt((c[0], c[1], hi)),
                        r=loop.r)
        else:
            form = Form('prism', False, frame=frame, region=Region(loop), w0=lo, w1=hi)
        feat.bodies.append(form)

    def cut_range(self, frame, on_face, named):
        """(w0, w1, through) of a cut drawn on `frame`."""
        start = _num(named.get('from', Q(0)))
        if 'depth' in named:
            d = _num(named['depth'])
            if _flag(named.get('both')):
                return -d / 2.0, d / 2.0, False
            return -start, -(start + d), False
        lo, hi = self.extent(frame.z)
        here = _dot(frame.o, frame.z)
        if on_face:
            return 0.0, lo - here - 1.0, True
        return lo - here - 1.0, hi - here + 1.0, True

    def f_cut(self, pos, named):
        if 'along' in named:
            return self.f_tube(pos, named, solid=False)
        for key in ('where', 'surface', 'skin', 'sew', 'import', 'loft', 'above', 'below', 'wrap'):
            if key in named:
                raise Unsupported('cut', 'cut({}: ...) is not converted'.format(key))
        if not pos or not isinstance(pos[0], Sketch):
            raise Unsupported('cut', 'cut of something that is not a sketch')
        sk = pos[0]
        if 'axis' in named:
            if _flag(named.get('outside')):
                raise Unsupported('cut', 'an intersecting cut (outside: true)')
            return self.f_revolve(pos, named, solid=False)
        if _flag(named.get('outside')):
            raise Unsupported('cut', 'cut(outside: true) is not converted')
        w0, w1, through = self.cut_range(sk.frame, sk.face is not None, named)
        feat = Feat('', 'cut')
        for region in sk.shape.regions:
            if region.holes:
                self.note('cut', 'islands inside a cut outline were cut away too')
            self.carve(feat, sk.frame, region.outer, w0, w1, through)
        feat.dir = _mul(sk.frame.z, -1.0)
        self.bodies.extend(feat.bodies)
        return feat

    def f_hole(self, pos, named):
        face = pos[0]
        if isinstance(face, Frame):
            raise Unsupported('hole', 'a hole on a frame is not converted')
        if not isinstance(face, Face):
            raise Unsupported('hole', 'a hole needs one flat face')
        if 'thread' in named:
            key = '{}'.format(named['thread']).split('x')[0].split(' ')[0]
            if key not in TAP_DRILL:
                raise Unsupported('hole', 'thread {} has no drill size here'.format(named['thread']))
            d = TAP_DRILL[key]
        else:
            d = _num(named['d'])
        at = named.get('at')
        many = isinstance(at, list) and at and isinstance(at[0], list)
        centers = [self.face_point(face, p) for p in (at if many else [at])]
        frame = face.frame()
        feat = Feat('', 'hole')
        feat.centers = centers
        feat.dir = _mul(face.n, -1.0)
        if 'countersink_d' in named:
            self.note('hole', 'countersinks were left out')
        for c in centers:
            local = frame.inverse().pt(c)
            spec = dict(named)
            w0, w1, through = self.cut_range(frame, True, spec)
            self.carve(feat, frame, Loop('circle', c=(local[0], local[1]), r=d / 2.0), w0, w1, through)
            if 'counterbore_d' in named and 'counterbore_depth' in named:
                self.carve(feat, frame, Loop('circle', c=(local[0], local[1]),
                                             r=_num(named['counterbore_d']) / 2.0),
                           0.0, -_num(named['counterbore_depth']), False)
        self.bodies.extend(feat.bodies)
        return feat

    def f_shell(self, pos, named):
        solids = [f for f in self.bodies if f.solid]
        face = named.get('open')
        wall = _num(named['wall'])
        if len(solids) != 1 or solids[0].kind != 'prism' or solids[0].region.holes \
                or not isinstance(face, Face) or 'except' in named:
            raise Unsupported('shell', 'only one plain extrude with one open end is hollowed here')
        body = solids[0]
        loop = body.region.outer.inset(wall)
        if loop is None or abs(abs(_dot(face.n, body.frame.z)) - 1.0) > 1e-6:
            raise Unsupported('shell', 'this outline or open face is not hollowed here')
        w_open = body.frame.inverse().pt(face.origin)[2]
        w_far = body.w0 if abs(body.w1 - w_open) < abs(body.w0 - w_open) else body.w1
        if abs(w_open - w_far) <= wall + TOL:
            raise Unsupported('shell', 'the wall is thicker than the body')
        w_floor = w_far + wall * (1.0 if w_open > w_far else -1.0)
        feat = Feat('', 'shell', [Form('prism', False, frame=body.frame, region=Region(loop),
                                       w0=min(w_floor, w_open), w1=max(w_floor, w_open))])
        return self.add(feat)

    # copies
    def copies(self, source, transforms):
        feats = source if isinstance(source, list) else [source]
        if not all(isinstance(f, Feat) for f in feats):
            raise Unsupported('repeat', 'copies of something that is not a feature')
        out = Feat('', 'copy')
        for t in transforms:
            for f in feats:
                for form in f.bodies:
                    out.bodies.append(form.moved(t))
                for prism, loop in f.loops:
                    back = prism.frame.inverse().then(t).then(prism.frame)
                    if abs(abs(back.z[2]) - 1.0) > 1e-6 or abs(back.o[2]) > 1e-6:
                        raise Unsupported('repeat', 'a copied hole leaves the face it was cut in')
                    mirrored = _dot(_cross(back.x, back.y), back.z) < 0
                    moved = loop.map(lambda p, b=back: b.pt((p[0], p[1], 0.0))[:2],
                                     math.atan2(back.x[1], back.x[0]), mirrored)
                    if not _inside(moved, prism.region.outer):
                        self.note('repeat', 'a copied hole outside its outline was left out')
                        continue
                    prism.region = Region(prism.region.outer, prism.region.holes + [moved])
                    out.loops.append((prism, moved))
                out.centers.extend(t.pt(c) for c in f.centers)
        self.bodies.extend(out.bodies)
        return out

    def f_repeat(self, pos, named):
        if 'at' in named:
            pts = [_p3(p) for p in named['at']]
            moves = [Frame(_sub(p, pts[0])) for p in pts[1:]]
        else:
            by, count = _p3(named['by']), _count(named['count'])
            moves = [Frame(_mul(by, k)) for k in range(1, count)]
        return self.copies(pos[0], moves)

    def f_spin(self, pos, named):
        count = _count(named['count'])
        axis = AXES.get(_sym(named.get('about'), 'z'))
        if axis is None:
            raise Unsupported('spin', 'spin about this axis')
        step = _num(named['step']) if 'step' in named else 2 * math.pi / count
        turns = [_rot_about(axis, step * k) for k in range(1, count)]
        if pos and isinstance(pos[0], Frame):
            return [pos[0]] + [t.then(pos[0]) for t in turns]
        return self.copies(pos[0], turns)

    def f_mirror(self, pos, named):
        plane = named.get('across')
        name = plane.name if isinstance(plane, (Sym, Plane)) else None
        offset = plane.offset if isinstance(plane, Plane) else 0.0
        if name not in ('xy', 'xz', 'yz'):
            raise Unsupported('mirror', 'mirror across this plane')
        pf = _plane_frame(name, offset)
        flip = Frame((0.0, 0.0, 0.0), AXES['x'], AXES['y'], (0.0, 0.0, -1.0))
        return self.copies(pos[0], [pf.then(flip).then(pf.inverse())])


# Features with no FamiGen form: reported with their own name, arguments unread.
_NEVER = ('sculpt', 'skin', 'sew', 'rib', 'flange', 'draft',
          'thicken', 'fill', 'lip', 'split')


# ── assemblies ───────────────────────────────────────────────────────────────

class Instance(object):
    def __init__(self, name, part, copies=1):
        self.name, self.part, self.copies = name, part, copies
        self.at = None                  # list of Frame, one per copy, once placed


class SubAsm(object):
    """use NAME = assembly("x.asm"): placed as one piece, like an Instance."""
    copies = 1

    def __init__(self, name, asm):
        self.name, self.asm = name, asm
        self.at = None


class AsmHost(object):
    """Runs one .asm file: uses, frames, joints."""

    def __init__(self, job, file_name, depth=0):
        self.job, self.file, self.depth = job, file_name, depth
        self.env = Env()
        self.instances = []
        self.joints = []
        self.title = file_name

    def note(self, kind, text):
        self.job.add_note(self.file, text)

    def run(self, title, statements):
        self.title = title or self.file
        ev = Evaluator(self.env, self)
        self.env.names['world'] = ('frames', None, [Frame()])
        for text in statements:
            word = re.match(r'[A-Za-z_]+', text)
            word = word.group(0) if word else ''
            try:
                if word == 'use':
                    self.use(ev, text)
                elif word == 'frame':
                    m = re.match(r'frame\s+(\w+)\s*=\s*(.*)$', text, re.S)
                    value = ev.ev(_Parser(m.group(2)).ranged())
                    frames = value if isinstance(value, list) else [value]
                    if not all(isinstance(f, Frame) for f in frames):
                        raise Unsupported('frame', 'this frame is not tracked')
                    self.env.names[m.group(1)] = ('frames', None, frames)
                elif word == 'joint':
                    self.joint(ev, text)
                elif word == 'param' or word == 'let':
                    m = re.match(r'(?:param|let)\s+(\w+)[^=]*=\s*(.*?)(?:\s+in\s+.*)?$', text, re.S)
                    try:
                        self.env.names[m.group(1)] = ev.ev(_Parser(m.group(2)).ranged())
                    except Unsupported as ex:
                        self.env.names[m.group(1)] = Missing(m.group(1), ex.kind)
                elif word == 'close':
                    self.note('joint', 'a closed loop (close ...) was not solved: its parts stand '
                                       'as their other joints place them')
            except Unsupported as ex:
                self.job.unconverted.append({'part': self.file, 'feature': text.split('=')[0][:50].strip(),
                                             'kind': ex.kind, 'why': ex.why,
                                             'advice': ADVICE.get(ex.kind, _DEFAULT_ADVICE)})
        self.place()
        return self

    def use(self, ev, text):
        m = re.match(r'use\s+(\w+)\s*=\s*(.*)$', text, re.S)
        node = _Parser(m.group(2)).ranged()
        if node[0] != 'call' or node[1][0] != 'name' or node[1][1] not in ('part', 'assembly'):
            raise Unsupported('import', 'this use line is not read')
        pos, named = ev.args(node)
        name = clean_name('{}'.format(pos[0]))
        if node[1][1] == 'assembly' and name.endswith('.asm'):
            if named:
                raise Unsupported('import', 'assembly("{}", {}: ...) is not converted'
                                  .format(name, sorted(named)[0]))
            if self.depth >= MAX_ASM_DEPTH or name == self.file:
                raise Unsupported('import', 'assemblies nested deeper than {}'.format(MAX_ASM_DEPTH))
            if name not in self.job.files:
                raise Unsupported('import', 'file {} was not given'.format(name))
            _fmt, kind, title, statements = _split_file(self.job.files[name])
            if kind != 'assembly':
                raise Unsupported('import', '{} is a part, an assembly was expected'.format(name))
            sub = SubAsm(m.group(1), AsmHost(self.job, name, self.depth + 1).run(title, statements))
            self.instances.append(sub)
            self.env.names[m.group(1)] = sub
            return
        if node[1][1] == 'assembly' or not name.endswith('.part'):
            raise Unsupported('import', '{} is not a Partdown file (STEP / STL files are not '
                                        'converted)'.format(name))
        if 'mirror' in named:
            raise Unsupported('mirror', 'a mirrored part ({}) is not converted'.format(name))
        copies = int(round(_num(named.pop('copies')))) if 'copies' in named else 1
        part = self.job.part(name, dict((k, _num(v)) for k, v in named.items() if isinstance(v, Q)))
        inst = Instance(m.group(1), part, copies)
        self.instances.append(inst)
        self.env.names[m.group(1)] = inst

    def function(self, fn, pos, named):
        if fn == 'place':
            return _placed(self, named)
        if fn in _JOINT_KINDS:
            return ('joint', fn, pos, named)
        raise Unsupported(fn, '{}(...) is not converted'.format(fn))

    def attr(self, base, name):
        if isinstance(base, SubAsm):
            inner = base.asm.env.names.get(name)
            if not isinstance(inner, (Instance, SubAsm)) or inner.at is None:
                raise Unsupported('frame', '{}.{} is not a part of that assembly'
                                  .format(base.name, name))
            return ('inside', base, inner, inner.at[0])
        if isinstance(base, tuple) and base and base[0] == 'inside':
            _tag, top, inner, at = base
            if isinstance(inner, SubAsm):
                deeper = self.attr(inner, name)
                return ('inside', top, deeper[2], at.then(deeper[3]))
            found = self.attr(inner, name)
            if isinstance(found, tuple) and found and found[0] == 'frames':
                return ('frames', top, [at.then(f) for f in found[2]])
            return found
        if isinstance(base, Instance):
            if name in base.part.frames:
                value = base.part.frames[name]
                return ('frames', base, value if isinstance(value, list) else [value])
            value = base.part.env.names.get(name)
            if isinstance(value, Q):
                return value
            raise Unsupported('frame', 'frame {}.{} was not converted'.format(base.name, name))
        raise Unsupported('value', '.{} of this value'.format(name))

    def method(self, base, name, pos, named):
        raise Unsupported('value', '.{}(...)'.format(name))

    def index(self, base, index):
        if isinstance(base, tuple) and base and base[0] == 'frames':
            return ('frames', base[1], [base[2][index]])
        raise Unsupported('value', 'an indexed value')

    def join(self, a, b):
        raise Unsupported('value', 'a sum of frames')

    def joint(self, ev, text):
        m = re.match(r'joint\s+(\w+)\s*=\s*(.*)$', text, re.S)
        value = ev.ev(_Parser(m.group(2)).ranged())
        if not (isinstance(value, tuple) and value and value[0] == 'joint'):
            raise Unsupported('joint', 'this joint is not read')
        _tag, kind, pos, named = value
        if len(pos) < 2 or not all(isinstance(p, tuple) and p and p[0] == 'frames' for p in pos[:2]):
            raise Unsupported('joint', 'joint {} does not name two frames'.format(m.group(1)))
        if 'offset_a' in named or 'offset_b' in named:
            self.note('joint', 'joint {}: offset_a / offset_b were left out'.format(m.group(1)))
        move = Frame()
        if kind in ('revolute', 'cylindrical', 'pin_slot', 'planar') and 'at' in named:
            move = _rot_about(AXES['z'], _num(named['at']))
        if kind == 'prismatic' and 'at' in named:
            move = Frame((0.0, 0.0, _num(named['at'])))
        shift = (_num(named.get('at_x', Q(0))), _num(named.get('at_y', Q(0))),
                 _num(named.get('at_z', Q(0))))
        move = Frame(shift).then(move)
        if not _flag(named.get('same_way')):
            move = move.then(_FLIP)
        self.joints.append((m.group(1), pos[0], pos[1], move))

    def place(self):
        """World transform of every instance: the first stands at the origin, each
        other hangs on one joint (b's frame meets a's, z opposite unless same_way)."""
        if not self.instances:
            return
        anchored = set(id(j[1][1]) for j in self.joints if j[2][1] is None) | \
            set(id(j[2][1]) for j in self.joints if j[1][1] is None)
        first = self.instances[0]
        if id(first) not in anchored:
            first.at = [Frame()] * first.copies
        pending = list(self.joints)
        progress = True
        while pending and progress:
            progress = False
            for joint in list(pending):
                name, a, b, move = joint
                ia, ib = a[1], b[1]
                done_a = ia is None or ia.at is not None
                done_b = ib is None or ib.at is not None
                if done_a and done_b:
                    pending.remove(joint)
                    continue
                if not done_a and not done_b:
                    continue
                if done_a:
                    fixed, free, free_inst, link = a, b, ib, move
                else:
                    fixed, free, free_inst, link = b, a, ia, move.inverse()
                fixed_at = fixed[1].at if fixed[1] is not None else [Frame()]
                frames = fixed[2]
                placed = []
                for k in range(free_inst.copies):
                    fa = frames[k % len(frames)]
                    host = fixed_at[k % len(fixed_at)]
                    fb = free[2][k % len(free[2])]
                    placed.append(host.then(fa).then(link).then(fb.inverse()))
                free_inst.at = placed
                pending.remove(joint)
                progress = True
        for inst in self.instances:
            if inst.at is None:
                inst.at = [Frame()] * inst.copies
                self.note('joint', '{} has no converted joint: it stands at the origin'.format(inst.name))


_JOINT_KINDS = ('fixed', 'revolute', 'prismatic', 'ball', 'cylindrical', 'pin_slot', 'planar',
                'parallel')


# ── the job: files -> family JSON ────────────────────────────────────────────

def clean_name(path):
    """'project/top.part.txt' -> 'top.part'."""
    name = '{}'.format(path).replace('\\', '/').split('/')[-1]
    return name[:-4] if name.endswith('.txt') else name


class Job(object):
    def __init__(self, files, min_feature=DEFAULT_MIN_FEATURE):
        self.files = dict((clean_name(k), v) for k, v in files.items() if isinstance(v, str))
        self.min_feature = float(min_feature or 0.0)
        self.unconverted = []
        self.simplified = []
        self.notes = []
        self.cache = {}
        self.overrides = {}             # (file, param) -> value, for sensitivity runs

    def add_note(self, part, text):
        line = '{}: {}'.format(part, text)
        if line not in self.notes:
            self.notes.append(line)

    def part(self, name, values=None):
        name = clean_name(name)
        values = dict(values or {})
        for (file_name, param), value in self.overrides.items():
            if file_name == name and param not in values:
                values[param] = value
        key = (name, tuple(sorted(values.items())))
        if key in self.cache:
            return self.cache[key]
        if name not in self.files:
            raise Unsupported('import', 'file {} was not given'.format(name))
        _fmt, kind, title, statements = _split_file(self.files[name])
        if kind != 'part':
            raise Unsupported('import', '{} is an assembly, a part was expected'.format(name))
        host = PartHost(self, name, values)
        self.cache[key] = host
        host.run(title, statements)
        return host

    def main(self, name=None):
        if name:
            name = clean_name(name)
            if name not in self.files:
                raise ValueError('main file {} is not among the files'.format(name))
            return name
        for pick in ('main.asm', 'main.part'):
            if pick in self.files:
                return pick
        asms = sorted(n for n in self.files if n.endswith('.asm'))
        parts = sorted(n for n in self.files if n.endswith('.part'))
        if len(asms) == 1:
            return asms[0]
        if not asms and len(parts) == 1:
            return parts[0]
        raise ValueError('no main.asm or main.part among the files; pass main')

    def instances(self, main):
        """[(instance name, PartHost, world Frame)] and the design title."""
        _fmt, kind, title, statements = _split_file(self.files[main])
        if kind == 'part':
            return [(main[:-5], self.part(main), Frame())], title
        asm = AsmHost(self, main).run(title, statements)
        return _flat(asm, Frame(), ''), title


def _flat(asm, at, prefix):
    """[(name, PartHost, world Frame)] of an assembly and the assemblies inside it;
    a part of a sub-assembly is named 'arm.post', as in 3D Builds."""
    out = []
    for inst in asm.instances:
        if isinstance(inst, SubAsm):
            out.extend(_flat(inst.asm, at.then(inst.at[0]), prefix + inst.name + '.'))
            continue
        for k, here in enumerate(inst.at):
            name = inst.name if inst.copies == 1 else '{}_{}'.format(inst.name, k + 1)
            out.append((prefix + name, inst.part, at.then(here)))
    return out


def _r(value):
    value = round(float(value), 3)
    return 0.0 if value == 0 else value


def _pt(p):
    return [_r(p[0]), _r(p[1]), _r(p[2])]


def _axis_of(v):
    """('x'|'y'|'z', +1|-1) when v is along a world axis, else None."""
    for key in ('x', 'y', 'z'):
        d = _dot(v, AXES[key])
        if abs(abs(d) - 1.0) < 1e-6:
            return key, (1.0 if d > 0 else -1.0)
    return None


_PLANE_AXES = {'x': ('y', 'z'), 'y': ('z', 'x'), 'z': ('x', 'y')}


def _segments(loop, to3, plane):
    """FamiGen segment objects for a Loop mapped to world by `to3`."""
    if loop.kind == 'circle':
        return [{'type': 'Circle', 'center': _pt(to3(loop.c)), 'radius': _r(loop.r)}]
    if loop.kind == 'ellipse':
        c = to3(loop.c)
        major = _sub(to3((loop.c[0] + math.cos(loop.ang), loop.c[1] + math.sin(loop.ang))), c)
        ax, ay = _PLANE_AXES[plane]
        if abs(abs(_dot(major, AXES[ax])) - 1.0) < 1e-6:
            rx, ry = loop.rx, loop.ry
        elif abs(abs(_dot(major, AXES[ay])) - 1.0) < 1e-6:
            rx, ry = loop.ry, loop.rx
        else:
            raise Unsupported('tilted', 'an ellipse turned in its plane')
        return [{'type': 'Ellipse', 'center': _pt(c), 'radius_x': _r(rx), 'radius_y': _r(ry)}]
    out = []
    for s in loop.segs:
        if s[0] == 'L':
            out.append({'type': 'Line', 'start': _pt(to3(s[1])), 'end': _pt(to3(s[2]))})
        else:
            out.append({'type': 'Arc3P', 'start': _pt(to3(s[1])), 'mid': _pt(to3(s[2])),
                        'end': _pt(to3(s[3]))})
    return out


def emit(form):
    """FamiGen geometry dict for a Form already in world coordinates."""
    out = {}
    if not form.solid:
        out['is_solid'] = False
    if form.kind == 'cyl':
        out.update(type='Cylinder', start=_pt(form.p0), end=_pt(form.p1), radius=_r(form.r))
        if form.wall and form.solid and form.wall < form.r:
            out['wall'] = _r(form.wall)
        return out
    if form.kind == 'tube':
        out.update(type='Tube', points=[_pt(p) for p in form.points], radius=_r(form.r),
                   smooth=bool(form.smooth))
        if form.bend and not form.smooth:
            out['bend_radius'] = _r(form.bend)
        if form.wall and form.solid and form.wall < form.r:
            out['wall'] = _r(form.wall)
        return out
    if form.kind == 'sweep':
        hit = _axis_of(form.n)
        if hit is None:
            raise Unsupported('tilted', 'a swept path on a plane that is not square to X, Y or Z')
        (p0, t0), _end = _seg_ends(form.path[0])
        from FamilyGen.form_frames import frame as _local_frame
        u, v = _local_frame(t0)

        def local(q):
            off = _add(_mul(form.pa, q[0]), _mul(form.pb, q[1]))
            return (_dot(off, u), _dot(off, v), 0.0)
        loop = form.region.outer
        if loop.kind == 'ellipse':
            raise Unsupported('sweep', 'an ellipse as a swept section')
        path = []
        for g in form.path:
            if g[0] == 'L':
                path.append({'type': 'Line', 'start': _pt(g[1]), 'end': _pt(g[2])})
            elif g[0] == 'A':
                path.append({'type': 'Arc3P', 'start': _pt(g[1]), 'mid': _pt(g[2]), 'end': _pt(g[3])})
            else:
                path.append({'type': 'Spline', 'points': [_pt(q) for q in g[1]]})
        out.update(type='Sweep', path=path, profile_local=True,
                   profile=_segments(loop, local, hit[0]))
        out['sketch_plane_' + hit[0]] = _r(p0[{'x': 0, 'y': 1, 'z': 2}[hit[0]]])
        return out
    frame = form.frame
    if form.kind == 'rev':
        axis_dir = frame.y if form.axis == 'y' else frame.x
        radial = frame.x if form.axis == 'y' else frame.y
        base = frame.pt((form.at, 0, 0) if form.axis == 'y' else (0, form.at, 0))
        hit = _axis_of(axis_dir)
        if hit is None:
            raise Unsupported('tilted', 'a revolve whose axis is not along X, Y or Z')
        key, sign = hit
        if form.ang is not None:
            # A part turn starts on the sketch's own plane and turns toward its normal.
            flat = _axis_of(frame.z)
            if flat is None:
                raise Unsupported('tilted', 'a part revolve whose sketch is not square to X, Y or Z')
            turn = _mul(frame.y, -1.0) if form.axis == 'y' else frame.x

            def own(p):
                return frame.pt((p[0], p[1], 0.0))
            out.update(type='Revolution', profile=_segments(form.region.outer, own, flat[0]),
                       axis_start=_pt(base), axis_end=_pt(_add(base, _mul(turn, 100.0))),
                       start_angle=0.0, end_angle=round(form.ang, 6))
            out['sketch_plane_' + flat[0]] = _r(frame.o[{'x': 0, 'y': 1, 'z': 2}[flat[0]]])
            if form.region.holes:
                out['inner_loops'] = [_segments(h, own, flat[0]) for h in form.region.holes]
            return out
        # Any plane through the axis gives the same solid: draw the section in an axis plane.
        plane, side = ('y', AXES['x']) if key == 'z' else ('z', AXES['y'] if key == 'x' else AXES['x'])
        del radial

        def to3(p):
            r = abs((p[0] if form.axis == 'y' else p[1]) - form.at)
            a = (p[1] if form.axis == 'y' else p[0]) * sign
            return _add(base, _add(_mul(side, r), _mul(AXES[key], a)))
        out.update(type='Revolution', profile=_segments(form.region.outer, to3, plane),
                   axis_start=_pt(base), axis_end=_pt(_add(base, _mul(AXES[key], 100.0))))
        out['sketch_plane_' + plane] = _r(base[{'x': 0, 'y': 1, 'z': 2}[plane]])
        if form.region.holes:
            out['inner_loops'] = [_segments(h, to3, plane) for h in form.region.holes]
        return out
    hit = _axis_of(frame.z)
    if hit is None:
        loop = form.region.outer
        if form.kind == 'prism' and loop.kind == 'circle' and not form.region.holes:
            return emit(Form('cyl', form.solid, p0=frame.pt((loop.c[0], loop.c[1], form.w0)),
                             p1=frame.pt((loop.c[0], loop.c[1], form.w1)), r=loop.r))
        raise Unsupported('tilted', 'an outline on a plane that is not square to X, Y or Z')
    key, sign = hit
    index = {'x': 0, 'y': 1, 'z': 2}[key]
    offset = frame.o[index]

    def flat(p):
        return frame.pt((p[0], p[1], 0.0))
    a, b = sign * form.w0, sign * form.w1
    out['sketch_plane_' + key] = _r(offset)
    out['profile'] = _segments(form.region.outer, flat, key)
    if form.kind == 'blend':
        out.update(type='Blend', top_profile=_segments(form.top, flat, key))
        out['profile'], out['top_profile'] = _pair_safe(out['profile'], out['top_profile'], index)
        if a > b:
            out['profile'], out['top_profile'] = out['top_profile'], out['profile']
        out.update(base_offset=_r(min(a, b)), top_offset=_r(max(a, b)))
        return out
    out.update(type='Extrusion', extrusion_start=_r(min(a, b)), extrusion_end=_r(max(a, b)))
    if form.region.holes:
        out['inner_loops'] = [_segments(h, flat, key) for h in form.region.holes]
    return out


def _safe_name(text, fallback):
    text = re.sub(r'[\\:{}\[\]|;<>?`~]', ' ', '{}'.format(text or '')).strip()
    text = re.sub(r'\s+', ' ', text)[:60].strip()
    return text or fallback


def _material_color(name):
    low = (name or '').lower()
    for key, color in MATERIAL_COLORS:
        if key in low:
            return color
    return '#B4B4B4'


def _param_entry(param):
    q, kind = param['value'], param['kind']
    if (q.L, q.A) == (1, 0):
        return 'length', _r(q.v)
    if (q.L, q.A) == (0, 1):
        return 'number', _r(math.degrees(q.v))
    if kind == 'count':
        return 'integer', int(round(q.v))
    return 'number', _r(q.v)


def convert(files, main=None, category=None, family_name=None, min_feature_mm=DEFAULT_MIN_FEATURE,
            overrides=None):
    """Family JSON and a conversion report for a 3D Builds design.

    files: {name: Partdown text} (``project/x.part.txt`` names are fine; design.json is
    read for the title). Raises ValueError when no main file can be read.
    Returns {'schema', 'report'}; report keys: main, parts, features, converted,
    unconverted[], simplified[], notes[], void_conflicts[], parameters[].
    """
    if not isinstance(files, dict) or not files:
        raise ValueError('files must map file names to their text')
    if len(files) > MAX_FILES or sum(len(v) for v in files.values() if isinstance(v, str)) > MAX_TEXT:
        raise ValueError('too many files or too much text for one design')
    job = Job(files, min_feature_mm)
    job.overrides = dict(overrides or {})
    main = job.main(main)
    try:
        instances, title = job.instances(main)
    except Unsupported as ex:
        raise ValueError('{}: {}'.format(main, ex.why))

    materials, material_of = [], {}
    geometry, used_ids = [], set()
    parameters, seen_params, param_names = [], set(), set()
    hints = []
    placed = []                         # (instance, geometry id, solid?, world box)
    components, comp_of = [], {}        # nested families: one per part and orientation
    total = converted = 0
    counted = set()
    for name, part, at in instances:
        if id(part) not in counted:
            counted.add(id(part))
            total += part.total
            converted += part.converted
        mat_key = (part.material or 'Default', part.color or _material_color(part.material))
        if mat_key not in material_of:
            base = _safe_name(part.material, 'Material')
            label, k = base, 2
            while label in [m['name'] for m in materials]:
                label = '{} {}'.format(base, k)[:60]
                k += 1
            materials.append({'name': label, 'color': mat_key[1]})
            material_of[mat_key] = label
        sub = _safe_name(part.title, name)
        comp_name = None
        if len(instances) > 1:
            # Same part, same orientation = one nested family placed by translation.
            turn = tuple(round(c, 6) for v in (at.x, at.y, at.z) for c in v)
            key = (part.file, tuple(sorted(part.overrides.items())), turn)
            if key not in comp_of:
                label, k = sub, 2
                while label in [c['name'] for c in components]:
                    label = '{} {}'.format(sub[:56], k)
                    k += 1
                comp_of[key] = label
                entry = {'name': label, 'description': part.title, 'parameters': [], 'count': 0}
                identity = {}
                if part.process:
                    entry['process'] = part.process
                    identity['Type Comments'] = 'Made by ' + part.process
                if part.bought:
                    entry['bought'] = True
                    identity['Type Comments'] = 'Bought part'
                if part.designation:
                    entry['designation'] = identity['Model'] = part.designation
                if part.material:
                    entry['material'] = part.material
                if identity:
                    entry['identity'] = identity
                for param in part.params:
                    kind, value = _param_entry(param)
                    entry['parameters'].append({'name': _safe_name(param['label'], param['name']),
                                                'type': kind, 'value': value})
                components.append(entry)
            comp_name = comp_of[key]
            next(c for c in components if c['name'] == comp_name)['count'] += 1
        world = [f.moved(at) for f in part.bodies]
        solids = [f for f in world if f.solid]
        small = False
        if job.min_feature and solids:
            box = _box([p for f in solids for p in f.corners()])
            small = max(box[1][i] - box[0][i] for i in range(3)) < 4.0 * job.min_feature
        for form in world:
            try:
                geom = emit(form)
            except Unsupported as ex:
                job.unconverted.append({'part': part.file, 'feature': form.feat, 'kind': ex.kind,
                                        'why': ex.why, 'advice': ADVICE.get(ex.kind, _DEFAULT_ADVICE)})
                continue
            gid = base_id = _safe_name('{}_{}'.format(name, form.feat or form.kind), name)
            k = 2
            while gid in used_ids:
                gid = '{}_{}'.format(base_id[:56], k)
                k += 1
            used_ids.add(gid)
            geom['id'] = gid
            placed.append((name, gid, form.solid, _form_boxes(form)))
            geom['subcategory'] = sub
            if comp_name:
                geom['component'] = {'name': comp_name, 'instance': name, 'origin': _pt(at.o)}
            if form.solid:
                geom['material'] = material_of[mat_key]
            if small:
                geom['detail_levels'] = ['fine']
            geometry.append(geom)
        if (part.file, tuple(sorted(part.overrides.items()))) in seen_params:
            continue
        seen_params.add((part.file, tuple(sorted(part.overrides.items()))))
        for param in part.params:
            kind, value = _param_entry(param)
            label = _safe_name(param['label'], param['name'])
            if label in param_names:
                label = _safe_name('{} {}'.format(part.title, label), param['name'])
            if label in param_names:
                continue
            param_names.add(label)
            parameters.append({'name': label, 'type': kind, 'value': value})
            hints.append({'parameter': label, 'part': part.file, 'title': sub, 'source': param['name'],
                          'angle': (param['value'].L, param['value'].A) == (0, 1),
                          'range': [_r(v) for v in param['range']] if param['range'] and kind == 'length' else None})

    if not geometry:
        raise ValueError('nothing in {} could be converted: {}'.format(
            main, '; '.join(u['why'] for u in job.unconverted[:3]) or 'no features'))
    schema = {'schema_version': 2,
              'family_name': _safe_name(family_name or title, 'Imported 3D Build'),
              'family_category': category or 'Generic Model',
              'materials': materials, 'parameters': parameters, 'geometry': geometry}
    if not parameters:
        del schema['parameters']
    if components:
        schema['components'] = components
    # A Revit void cuts every solid it overlaps, a Partdown cut only its own part.
    conflicts = []
    for inst, gid, solid, boxes in placed:
        if solid:
            continue
        hit = sorted(g for i, g, s, others in placed if s and i != inst
                     and any(_boxes_meet(a, b) for a in boxes for b in others))
        if hit:
            conflicts.append({'void': gid, 'also_cuts': hit, 'advice': (
                'Boxes overlap: in Revit this void may also cut these parts of other '
                'components. Check it; shorten the void or use inner_loops on its own part.')})
    report = {'main': main, 'parts': len(instances), 'features': total, 'converted': converted,
              'unconverted': job.unconverted, 'simplified': job.simplified, 'notes': job.notes,
              'void_conflicts': conflicts, 'parameters': hints}
    return {'schema': schema, 'report': report}


def with_values(files, values, **options):
    """convert() with design params set: values = {param label or name: number in
    mm / degrees / count}. Returns (result, names not found, overrides). The design text is the
    parametric model: a new size is a new conversion, exact, with no constraint to fail."""
    base = convert(files, **options)
    overrides, unknown = {}, []
    for key, value in (values or {}).items():
        low = '{}'.format(key).strip().lower()
        hits = [h for h in base['report']['parameters']
                if low in (h['parameter'].lower(), h['source'].lower())]
        if not hits or isinstance(value, bool) or not isinstance(value, (int, float)):
            unknown.append(key)
            continue
        for h in hits:
            overrides[(h['part'], h['source'])] = (math.radians(value) if h.get('angle')
                                                   else float(value))
    if not overrides:
        return base, unknown, overrides
    return convert(files, overrides=overrides, **options), unknown, overrides


def overall_box(schema):
    """((xmin, ymin, zmin), (xmax, ymax, zmax)) of the solids, from the preview mesh."""
    from FamilyGen.preview_mesh import build_preview
    model = build_preview(schema)
    return model.bbox_min, model.bbox_max


def parameter_effects(files, result, main=None, min_feature_mm=DEFAULT_MIN_FEATURE, limit=12,
                      overrides=None):
    """Which overall size each length param drives: [{parameter, drives: {'x': 1.0}}].

    Each param is moved by 10 mm and the design converted again; the ratio is the
    change of the overall size along X / Y / Z per mm. For wiring reference planes,
    dimensions and locks (the converted geometry itself holds plain numbers).
    """
    base = overall_box(result['schema'])
    if base[0] is None:
        return []
    out = []
    for hint in result['report']['parameters'][:limit]:
        value = next((p['value'] for p in result['schema'].get('parameters', [])
                      if p['name'] == hint['parameter'] and p['type'] == 'length'), None)
        if value is None:
            continue
        try:
            changed = dict(overrides or {})
            changed[(hint['part'], hint['source'])] = value + 10.0
            moved = convert(files, main=main, min_feature_mm=min_feature_mm, overrides=changed)
            box = overall_box(moved['schema'])
        except (ValueError, Unsupported, KeyError, TypeError, ZeroDivisionError):
            continue
        if box[0] is None:
            continue
        drives = {}
        for i, key in enumerate(('x', 'y', 'z')):
            ratio = ((box[1][i] - box[0][i]) - (base[1][i] - base[0][i])) / 10.0
            if abs(ratio) > 0.02:
                drives[key] = round(ratio, 2)
        if drives:
            out.append({'parameter': hint['parameter'], 'drives': drives})
    return out
