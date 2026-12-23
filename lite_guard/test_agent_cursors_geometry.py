# -*- coding: utf-8 -*-
"""Agent Cursors: real outline, size and aim point of an element
(core/agent_cursors_geometry.py) and agent_cursors._boxes on fake elements.

    python lite_guard/test_agent_cursors_geometry.py
"""

import math
import os
import sys
import types

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))

from core import agent_cursors as AC                    # noqa: E402
from core import agent_cursors_geometry as G            # noqa: E402

FAILURES = []
MM = 304.8
RECT = (100.0, 50.0, 1700.0, 950.0)         # 1600 x 900 px
PLAN = ((1, 0, 0), (0, 1, 0))
SECTION = ((1, 0, 0), (0, 0, 1))
_R2, _R6 = math.sqrt(0.5), math.sqrt(1 / 6.0)
ISO = ((_R2, _R2, 0), (-_R6, _R6, 2 * _R6))


def check(name, cond, detail=''):
    if cond:
        print('  ok   ' + name)
    else:
        print('  FAIL ' + name + (' -- ' + str(detail) if detail != '' else ''))
        FAILURES.append(name)


# ─── fake elements ───────────────────────────────────────────────────────────

class XYZ(object):
    def __init__(self, x, y, z=0.0):
        self.X, self.Y, self.Z = float(x), float(y), float(z)


class Obj(object):
    def __init__(self, **kw):
        self.__dict__.update(kw)


class Curve(object):
    IsBound = True

    def __init__(self, *pts):
        self.pts = [XYZ(*p) for p in pts]
        self.Length = sum(math.sqrt((a.X - b.X) ** 2 + (a.Y - b.Y) ** 2 + (a.Z - b.Z) ** 2)
                          for a, b in zip(self.pts, self.pts[1:]))

    def Tessellate(self):
        return self.pts

    def GetEndPoint(self, k):
        return self.pts[-k]


def turned(deg, length, width, at=(60.0, 40.0)):
    """4 corners and axis ends of a rectangle turned by deg."""
    c, s = math.cos(math.radians(deg)), math.sin(math.radians(deg))

    def p(u, v):
        return (at[0] + u * c - v * s, at[1] + u * s + v * c)
    a, b = length / 2.0, width / 2.0
    return [p(-a, -b), p(a, -b), p(a, b), p(-a, b)], p(-a, 0), p(a, 0)


def wall(deg, axis_shift=0.0, height=10.0, **extra):
    """A 5000 x 200 wall. axis_shift: its curve runs that far off the middle."""
    corners, a, b = turned(deg, 5000 / MM, 200 / MM)
    c, s = math.cos(math.radians(deg)), math.sin(math.radians(deg))
    a, b = [(p[0] - s * axis_shift, p[1] + c * axis_shift, 0) for p in (a, b)]
    x0, y0, x1, y1 = G.bounds(corners)
    elem = Obj(Location=Obj(Curve=Curve(a, b)), Width=200 / MM, **extra)
    return elem, (x0, y0, 0.0), (x1, y1, height), corners


def to_px(view, origin=(0, 0, 0), w=160.0):
    return lambda p: AC.project(p, origin, view[0], view[1], w, w * 900 / 1600.0, RECT)


def size(shape, view):
    return AC.size_label(*G.true_size(shape, *view))


def in_poly(p, poly):
    inside = False
    for (x0, y0), (x1, y1) in zip(poly, poly[1:] + poly[:1]):
        if (y0 > p[1]) != (y1 > p[1]) and p[0] < x0 + (p[1] - y0) * (x1 - x0) / (y1 - y0):
            inside = not inside
    return inside


def same_corners(got, want, tol=1e-6):
    return len(got) == len(want) and all(
        min(math.hypot(g[0] - w[0], g[1] - w[1]) for w in want) < tol for g in got)


# ─── tests ───────────────────────────────────────────────────────────────────

def test_walls():
    print('[walls at any angle: 5000 x 200, framed along the axis]')
    want = '5000 \u00d7 200'
    sizes = [size(G.read_shape(*wall(d)[:3]), PLAN) for d in (0, 15, 45, 90, 137)]
    check('the size is the same at every angle', sizes == [want] * 5, sizes)
    check('... and in 3D', size(G.read_shape(*wall(45)[:3]), ISO) == want)
    check('an elevation says length x height',
          size(G.read_shape(*wall(45)[:3]), SECTION) == '5000 \u00d7 3048')
    px = to_px(PLAN)
    elem, lo, hi, corners = wall(45)
    seen = G.on_screen(G.read_shape(elem, lo, hi), px, PLAN[0], PLAN[1], RECT)
    screen = [px((x, y, 0)) for x, y in corners]
    check('the outline is the wall itself', same_corners(seen['outline'], screen), seen)
    check('the cursor goes to the middle of its axis',
          math.hypot(seen['aim'][0] - 700, seen['aim'][1] - 550) < 1e-6, seen['aim'])
    shape = G.read_shape(*wall(30, axis_shift=100 / MM)[:3])
    seen = G.on_screen(shape, px, PLAN[0], PLAN[1], RECT)
    check('an axis along a face: the outline still sits on the wall', same_corners(
        seen['outline'], [px((x, y, 0)) for x, y in wall(30)[3]]), seen['outline'])
    flat = G.on_screen(G.read_shape(*wall(0)[:3]), px, PLAN[0], PLAN[1], RECT)
    check('a wall on axis is a plain box', flat['outline'] is None)


def test_widths():
    print('[no Width to read: from the box, said only when it is sure]')
    corners, a, b = turned(0, 20.0, 1.0)
    x0, y0, x1, y1 = G.bounds(corners)
    beam = Obj(Location=Obj(Curve=Curve(a + (9,), b + (9,))))
    shape = G.read_shape(beam, (x0, y0, 8), (x1, y1, 9))
    check('beam on axis: length x width', size(shape, PLAN) == '6096 \u00d7 305', size(shape, PLAN))
    corners, a, b = turned(30, 20.0, 1.0)
    x0, y0, x1, y1 = G.bounds(corners)
    beam = Obj(Location=Obj(Curve=Curve(a + (9,), b + (9,))))
    shape = G.read_shape(beam, (x0, y0, 8), (x1, y1, 9))
    check('skewed beam: the length only, framed along its axis',
          size(shape, PLAN) == '6096' and abs(shape['width'] - 1.0) < 1e-6, shape)

    class Pipe(object):
        Diameter = 100 / MM
        Location = Obj(Curve=Curve((0, 0, 5), (10, 10, 5)))

        @property
        def Width(self):
            raise ValueError('round')
    check('pipe: its diameter, though Width raises',
          size(G.read_shape(Pipe(), (0, 0, 4.8), (10, 10, 5.2)), PLAN) == '4311 \u00d7 100')
    grid = Obj(Curve=Curve((0, 0, 0), (30, 40, 0)))
    shape = G.read_shape(grid, (-3, -3, 0), (33, 43, 10))
    seen = G.on_screen(shape, to_px(PLAN), PLAN[0], PLAN[1], RECT)
    check('grid: a line along itself, its length, bubble ignored',
          size(shape, PLAN) == '15240' and len(seen['outline']) >= 2
          and seen['aim'] == (250.0, 750.0), seen)
    slope = Obj(Location=Obj(Curve=Curve((0, 5, 0), (30, 5, 40))), Width=1.0)
    check('sloped beam in elevation: its length only, not its rise', size(
        G.read_shape(slope, (0, 4.5, 0), (30, 5.5, 41)), SECTION) == '15240')
    riser = Obj(Location=Obj(Curve=Curve((5, 5, 0), (5, 5, 10))), Diameter=0.5)
    shape = G.read_shape(riser, (4.75, 4.75, 0), (5.25, 5.25, 10))
    check('an upright pipe falls back to its box', 'corners' in shape)


def test_curved():
    print('[curved wall: the band, and a cursor on it]')
    r = 20.0
    pts = [(60 + r * math.cos(t), 30 + r * math.sin(t), 0)
           for t in [math.pi * k / 24 for k in range(25)]]
    elem = Obj(Location=Obj(Curve=Curve(*pts)), Width=1.0)
    shape = G.read_shape(elem, (39.5, 30, 0), (80.5, 50.5, 10))
    seen = G.on_screen(shape, to_px(PLAN), PLAN[0], PLAN[1], RECT)
    centre = ((seen['box'][0] + seen['box'][2]) / 2, (seen['box'][1] + seen['box'][3]) / 2)
    check('the middle of the box is off the wall, the aim is on it',
          not in_poly(centre, seen['outline']) and in_poly(seen['aim'], seen['outline']), seen['aim'])


def test_aim():
    print('[aim: on the element, not in the hole of its box]')
    # L-shaped floor: 40 x 5 along the bottom, 5 x 40 up the left side.
    tris = [((0, 0, 0), (40, 0, 0), (40, 5, 0)), ((0, 0, 0), (40, 5, 0), (0, 5, 0)),
            ((0, 5, 0), (5, 5, 0), (5, 40, 0)), ((0, 5, 0), (5, 40, 0), (0, 40, 0))]
    x, y, _z = G.inside_point(tris, (20, 20, 0))
    check('L-shaped floor: the aim is inside the floor',
          0 <= x <= 40 and 0 <= y <= 40 and (y <= 5 or x <= 5), (x, y))
    check('a plain floor keeps its centre', G.inside_point(
        [((0, 0, 0), (10, 0, 0), (10, 10, 0)), ((0, 0, 0), (10, 10, 0), (0, 10, 0))],
        (5, 5, 0)) == (5, 5, 0))
    door = Obj(Location=Obj(Point=XYZ(10, 1, 0)))
    shape = G.read_shape(door, (9, 0, 0), (12, 4, 7))
    check('door: its own point, at mid height (not the sill)', shape['aim'] == (10.0, 1.0, 3.5))
    away = Obj(Location=Obj(Point=XYZ(90, 90, 0)))
    check('a family whose origin is outside it: the middle of its box',
          G.read_shape(away, (0, 0, 0), (2, 4, 6))['aim'] == (1, 2, 3))
    check('3D: a door says width x height', size(shape, ISO) == '1219 \u00d7 2134', size(shape, ISO))


def test_turned_family():
    print('[a family turned off axis: from its type box, only when it agrees]')
    corners, _a, _b = turned(45, 3.0, 1.0, at=(20, 20))
    x0, y0, x1, y1 = G.bounds(corners)

    def table(half):
        box = Obj(Min=XYZ(-half, -0.5, 0), Max=XYZ(half, 0.5, 2))
        c = math.sqrt(0.5)
        t = Obj(BasisX=XYZ(c, c), BasisY=XYZ(-c, c), Origin=XYZ(20, 20))
        return Obj(Location=Obj(Point=XYZ(20, 20)), GetTransform=lambda: t,
                   Symbol=Obj(get_BoundingBox=lambda _v: box))
    shape = G.read_shape(table(1.5), (x0, y0, 0), (x1, y1, 2))
    seen = G.on_screen(shape, to_px(PLAN), PLAN[0], PLAN[1], RECT)
    check('true size and a turned frame', size(shape, PLAN) == '914 \u00d7 305'
          and same_corners(seen['outline'], [to_px(PLAN)((x, y, 0)) for x, y in corners]),
          (size(shape, PLAN), seen))
    check('an instance resized by parameters: back to its real box',
          G.read_shape(table(6.0), (x0, y0, 0), (x1, y1, 2)).get('box') is True)


def test_edges():
    print('[cut by the edge of the view]')
    shape = G.read_shape(Obj(), (-10, 10, 0), (20, 20, 3))
    seen = G.on_screen(shape, to_px(PLAN), PLAN[0], PLAN[1], RECT)
    check('box stops at the view, the outline runs past it (clipped when drawn: open side)',
          seen['box'][0] == RECT[0] and min(p[0] for p in seen['outline']) == RECT[0] - G.PAD, seen)
    elem, lo, hi, _c = wall(0)
    seen = G.on_screen(G.read_shape(elem, lo, hi), to_px(PLAN, origin=(60, 0, 0)),
                       PLAN[0], PLAN[1], RECT)
    check('the cursor goes to the middle of the visible part',
          abs(seen['aim'][0] - (RECT[0] + 5000 / MM / 4 * 10)) < 1e-6, seen['aim'])
    far = G.read_shape(Obj(), (900, 900, 0), (910, 910, 3))
    check('outside the view -> None',
          G.on_screen(far, to_px(PLAN), PLAN[0], PLAN[1], RECT) is None)
    # A diagonal line whose bounding box covers the corner of the view it misses.
    line = Obj(Curve=Curve((-30, 20, 0), (20, -30, 0)))
    check('its box crosses the view, the element does not -> None', G.on_screen(
        G.read_shape(line, (-30, -30, 0), (20, 20, 0)), to_px(PLAN), PLAN[0], PLAN[1], RECT) is None)
    check('behind the eye -> None', G.on_screen(
        G.read_shape(Obj(), (0, 0, 0), (1, 1, 1)), lambda p: None, ISO[0], ISO[1], RECT) is None)
    huge = G.on_screen(G.read_shape(Obj(), (-1e5, -1e5, 0), (1e5, 1e5, 3)), to_px(PLAN),
                       PLAN[0], PLAN[1], RECT)
    check('zoomed far in: the outline stays near the view',
          max(abs(v) for p in huge['outline'] for v in p) <= RECT[2] + G.PAD)


def test_boxes():
    print('[agent_cursors._boxes end to end on a fake document]')
    db = types.ModuleType('Autodesk.Revit.DB')

    class ElementId(object):
        def __init__(self, value):
            self.Value = value
    db.ElementId = ElementId
    saved = dict((n, sys.modules.get(n)) for n in ('Autodesk', 'Autodesk.Revit', 'Autodesk.Revit.DB'))
    sys.modules.update({'Autodesk': types.ModuleType('Autodesk'),
                        'Autodesk.Revit': types.ModuleType('Autodesk.Revit'),
                        'Autodesk.Revit.DB': db})
    try:
        elem, lo, hi, corners = wall(45, Category=Obj(Name='Walls'))
        elem.get_BoundingBox = lambda _v: Obj(Min=XYZ(*lo), Max=XYZ(*hi), Transform=None)
        doc = Obj(GetElement=lambda eid: elem if eid.Value == 7 else None)
        geo = {'view': Obj(Id=1), 'rect': RECT, 'ortho': True, 'origin': (0, 0, 0),
               'right': PLAN[0], 'up': PLAN[1], 'w': 160.0, 'h': 90.0}
        out = AC._boxes(doc, geo, [7, 8])
        check('one item, its badge says the real size',
              len(out) == 1 and out[0]['label'] == 'Walls \u00b7 5000 \u00d7 200', out)
        check('it carries the outline, the aim point and the view it is clipped to',
              len(out[0]['outline']) == 4 and out[0]['clip'] == RECT and out[0]['aim'])
        geo['origin'] = (1000, 0, 0)
        check('off screen: no box, an edge arrow instead',
              AC._boxes(doc, geo, [7]) == [] and len(geo['offscreen']) == 1)
    finally:
        for name, module in saved.items():
            if module is None:
                sys.modules.pop(name, None)
            else:
                sys.modules[name] = module


class Affine(object):
    """A Revit Transform: three basis vectors and an origin."""

    def __init__(self, bx, by, bz, origin):
        self.m, self.o = (bx, by, bz), origin

    def OfPoint(self, p):
        v = (p.X, p.Y, p.Z)
        return XYZ(*[sum(v[k] * self.m[k][i] for k in range(3)) + self.o[i] for i in range(3)])


class Sheet(object):
    """A sheet window: 1600 x 900 px showing 3.2 x 1.8 ft of paper from (0, 0)."""
    Id, ports = 100, ()

    def GetAllViewports(self):
        return self.ports


def flatten(right, up, scale):
    """Model -> projection space of a view: its axes, in feet of paper."""
    normal = (right[1] * up[2] - right[2] * up[1], right[2] * up[0] - right[0] * up[2],
              right[0] * up[1] - right[1] * up[0])
    rows = [[v / scale for v in axis] for axis in (right, up, normal)]
    return Affine(*[tuple(rows[i][k] for i in range(3)) for k in range(3)], origin=(0, 0, 0))


def placed(key, axes, scale, at, outline, quarter=False, parts=None, transforms=True):
    """(viewport, view). at = where model (0, 0, 0) lands on the sheet."""
    turn = Affine((0, 1, 0), (-1, 0, 0), (0, 0, 1), at + (0,)) if quarter else \
        Affine((1, 0, 0), (0, 1, 0), (0, 0, 1), at + (0,))
    flat = flatten(axes[0], axes[1], scale)
    parts = parts or [None]
    view = Obj(Id=key, Scale=scale, HasViewTransforms=lambda: transforms,
               GetModelToProjectionTransforms=lambda: [
                   Obj(GetModelToProjectionTransform=lambda: flat, GetBoundary=lambda b=b: b)
                   for b in parts])
    port = Obj(ViewId=key, GetProjectionToSheetTransform=lambda: turn,
               GetBoxOutline=lambda: Obj(MinimumPoint=XYZ(*outline[:2]),
                                         MaximumPoint=XYZ(*outline[2:])))
    return port, view


def test_sheet():
    print('[a sheet: elements inside its placed views]')
    db = types.ModuleType('Autodesk.Revit.DB')
    db.XYZ = XYZ
    names = ('Autodesk', 'Autodesk.Revit', 'Autodesk.Revit.DB')
    saved = dict((n, sys.modules.get(n)) for n in names)
    sys.modules.update({'Autodesk': types.ModuleType('Autodesk'),
                        'Autodesk.Revit': types.ModuleType('Autodesk.Revit'),
                        'Autodesk.Revit.DB': db})
    shown_in, make = AC._shown_in, sys.modules.get('Snippets._compat')
    compat = types.ModuleType('Snippets._compat')
    compat.make_eid = lambda i: i
    compat.eid_value = lambda i: i
    sys.modules['Snippets._compat'] = compat

    elem, lo, hi, corners = wall(45, Category=Obj(Name='Walls'))
    elem.get_BoundingBox = lambda _v: Obj(Min=XYZ(*lo), Max=XYZ(*hi), Transform=None)
    sheet, things, shows = Sheet(), {7: elem}, {}
    doc = Obj(GetElement=lambda key: things.get(key), ActiveView=sheet)

    def lay(*pairs):
        sheet.ports = []
        shows.clear()
        for n, (port, view) in enumerate(pairs):
            things['p%d' % n] = port
            things[view.Id] = view
            shows[view.Id] = {7}
            sheet.ports.append('p%d' % n)

    def geo():
        return {'view': sheet, 'rect': RECT, 'ortho': True, 'origin': (0, 0, 0),
                'right': PLAN[0], 'up': PLAN[1], 'w': 3.2, 'h': 1.8}

    def paper(x, y):
        return RECT[0] + x * 500, RECT[3] - y * 500
    AC._shown_in = lambda _doc, view, ids: set(i for i in ids if i in shows.get(view.Id, ()))
    try:
        lay(placed(1, PLAN, 100.0, (1.0, 0.5), (0.5, 0.2, 2.5, 1.5)))
        g = geo()
        out = AC._boxes(doc, g, [7])
        want = [paper(1.0 + x / 100, 0.5 + y / 100) for x, y in corners]
        check('plan at 1:100: framed where the sheet shows it, badge in real size',
              len(out) == 1 and same_corners(out[0]['outline'], want)
              and out[0]['label'] == 'Walls \u00b7 5000 \u00d7 200', out)
        a, b = paper(0.5, 1.5), paper(2.5, 0.2)
        check('clipped to the viewport, not to the window',
              max(abs(p - q) for p, q in zip(out[0]['clip'], a + b)) < 1e-6, out[0]['clip'])
        check('the pointer lands on the wall', same_corners(
            [out[0]['aim']], [tuple((want[0][k] + want[2][k]) / 2 for k in (0, 1))]), out[0]['aim'])

        lay(placed(1, PLAN, 100.0, (1.0, 0.5), (0.5, 0.2, 2.5, 1.5), quarter=True))
        out = AC._boxes(doc, geo(), [7])
        check('a viewport turned a quarter', same_corners(
            out[0]['outline'], [paper(1.0 - y / 100, 0.5 + x / 100) for x, y in corners]), out)

        lay(placed(1, PLAN, 100.0, (0.2, 0.2), (0.1, 0.1, 1.0, 1.0)),
            placed(2, PLAN, 50.0, (1.5, 0.5), (1.2, 0.2, 2.8, 1.5)))
        out = AC._boxes(doc, geo(), [7])
        check('in two views: once, in the larger scale', len(out) == 1 and same_corners(
            out[0]['outline'], [paper(1.5 + x / 50, 0.5 + y / 50) for x, y in corners]), out)

        x, y = lo[0] - 5, lo[1] - 5
        loops = [[Curve(p, q) for p, q in zip(c, c[1:] + c[:1])] for c in (
            [(x + 100, y, 0), (x + 140, y, 0), (x + 140, y + 40, 0), (x + 100, y + 40, 0)],
            [(x, y, 0), (x + 40, y, 0), (x + 40, y + 40, 0), (x, y + 40, 0)])]
        lay(placed(1, PLAN, 100.0, (0.5, 0.5), (0.1, 0.1, 3.1, 1.7), parts=loops))
        out = AC._boxes(doc, geo(), [7])
        edge = (paper(0.5 + x / 100, 0.9 + y / 100) + paper(0.9 + x / 100, 0.5 + y / 100))
        check('a split crop: drawn in the part that shows it', len(out) == 1
              and max(abs(p - q) for p, q in zip(out[0]['clip'], edge)) < 1e-6, out)

        lay(placed(1, PLAN, 100.0, (9.0, 0.5), (8.5, 0.2, 10.5, 1.5)))
        g = geo()
        check('its viewport is off the window: an edge arrow',
              AC._boxes(doc, g, [7]) == [] and len(g['offscreen']) == 1
              and g['offscreen'][0][0] > RECT[2], g.get('offscreen'))
        asked = []
        ui = Obj(ViewId=100, ZoomAndCenterRectangle=lambda p, q: asked.append((p, q)))
        check('Zoom works in feet of paper', AC._zoom_to(
            Obj(Document=doc, GetOpenUIViews=lambda: [ui]), [7])
            and abs(asked[0][0].X + 0.1 - (9.0 + lo[0] / 100)) < 1e-6
            and abs(asked[0][1].Y - 0.1 - (0.5 + hi[1] / 100)) < 1e-6, [vars(p) for p in asked[0]])

        lay(placed(1, PLAN, 100.0, (1.0, 0.5), (0.5, 0.2, 2.5, 1.5), transforms=False))
        check('a legend or schedule has no map: nothing drawn, nothing raised',
              AC._boxes(doc, geo(), [7]) == [])
    finally:
        AC._shown_in = shown_in
        saved['Snippets._compat'] = make
        for name, module in saved.items():
            if module is None:
                sys.modules.pop(name, None)
            else:
                sys.modules[name] = module


if __name__ == '__main__':
    for test in (test_walls, test_widths, test_curved, test_aim, test_turned_family, test_edges,
                 test_boxes, test_sheet):
        test()
    print()
    if FAILURES:
        print('FAILED: {}'.format(', '.join(FAILURES)))
        sys.exit(1)
    print('All agent cursor geometry tests passed.')
