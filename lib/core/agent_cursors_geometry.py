# -*- coding: utf-8 -*-
"""Agent Cursors: the true outline, size and aim point of an element.

A bounding box follows the model axes: a 5000 x 200 wall at 45 degrees is a
3677 x 3677 box, and its centre can be off a curved wall or an L-shaped floor.
read_shape() reads the element (Revit's main thread, duck-typed, no imports);
the rest is plain arithmetic. Points are (x, y, z) in feet or (x, y) in screen
px. Runs in IronPython 2.7 too. Test: lite_guard/test_agent_cursors_geometry.py.
Plan: dev/plan/agent-cursors-v4.md, A1-A3 and A6.
"""

from __future__ import unicode_literals

import math

PAD = 40.0          # px an outline may run past its view: the drawing clips there
EPS_FT = 0.001
_AXIS = 0.02        # sine of the angle under which an element counts as on axis


# ─── Plain geometry ──────────────────────────────────────────────────────────

def bounds(pts):
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    return (min(xs), min(ys), max(xs), max(ys))


def convex_hull(pts):
    """Corners of the hull of screen points, in order (monotone chain)."""
    pts = sorted(set((float(p[0]), float(p[1])) for p in pts))
    if len(pts) < 3:
        return pts

    def half(points):
        out = []
        for p in points:
            while len(out) > 1 and (
                    (out[-1][0] - out[-2][0]) * (p[1] - out[-2][1])
                    - (out[-1][1] - out[-2][1]) * (p[0] - out[-2][0])) <= 1e-9:
                out.pop()
            out.append(p)
        return out[:-1]
    return half(pts) + half(reversed(pts))


def clip_polygon(pts, rect):
    """The polygon inside rect (l, t, r, b); [] when nothing is. A line given
    there and back (a zero-width polygon) works too."""
    out = list(pts)
    for axis, limit, sign in ((0, rect[0], 1), (0, rect[2], -1),
                              (1, rect[1], 1), (1, rect[3], -1)):
        src, out = out, []
        for k, p in enumerate(src):
            q = src[k - 1]
            dp, dq = (p[axis] - limit) * sign, (q[axis] - limit) * sign
            if (dp >= 0) != (dq >= 0):
                f = dq / (dq - dp)
                out.append((q[0] + f * (p[0] - q[0]), q[1] + f * (p[1] - q[1])))
            if dp >= 0:
                out.append(p)
    return out


def _clip_segment(a, b, rect):
    t0, t1 = 0.0, 1.0
    for axis, lo, hi in ((0, rect[0], rect[2]), (1, rect[1], rect[3])):
        d = b[axis] - a[axis]
        if abs(d) < 1e-12:
            if a[axis] < lo or a[axis] > hi:
                return None
            continue
        u, v = (lo - a[axis]) / d, (hi - a[axis]) / d
        t0, t1 = max(t0, min(u, v)), min(t1, max(u, v))
    if t0 > t1:
        return None
    return tuple((a[0] + t * (b[0] - a[0]), a[1] + t * (b[1] - a[1])) for t in (t0, t1))


def visible_middle(path, rect):
    """Half way along the part of a screen polyline inside rect, or None."""
    parts = [s for s in (_clip_segment(path[k - 1], path[k], rect)
                         for k in range(1, len(path))) if s is not None]
    if not parts:
        return None
    lengths = [math.hypot(b[0] - a[0], b[1] - a[1]) for a, b in parts]
    left = sum(lengths) / 2.0
    for (a, b), length in zip(parts, lengths):
        if left <= length and length > 0:
            f = left / length
            return (a[0] + f * (b[0] - a[0]), a[1] + f * (b[1] - a[1]))
        left -= length
    return parts[-1][1]


def band(path, half):
    """Outline in plan of a path (wall axis) `half` ft wide to each side."""
    left, right = [], []
    last = len(path) - 1
    for k, p in enumerate(path):
        a, b = path[max(k - 1, 0)], path[min(k + 1, last)]
        dx, dy = b[0] - a[0], b[1] - a[1]
        n = math.hypot(dx, dy) or 1.0
        ox, oy = -dy / n * half, dx / n * half
        left.append((p[0] + ox, p[1] + oy))
        right.append((p[0] - ox, p[1] - oy))
    return left + right[::-1]


def inside_point(triangles, centre):
    """centre (x, y, ...) when a triangle holds it in plan, else the middle of
    the largest triangle: a point on an L-shaped or holed floor."""
    best, best_area = None, 0.0
    for a, b, c in triangles:
        cross = [(q[0] - p[0]) * (centre[1] - p[1]) - (q[1] - p[1]) * (centre[0] - p[0])
                 for p, q in ((a, b), (b, c), (c, a))]
        area = abs((b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0]))
        if area > 1e-9 and (min(cross) >= -1e-9 or max(cross) <= 1e-9):
            return centre
        if area > best_area:
            best_area = area
            best = tuple(sum(p[i] for p in (a, b, c)) / 3.0 for i in range(3))
    return best or centre


def width_from_box(path, lo, hi):
    """(width, sure) of a straight element from its bounding box and axis. Not
    sure off the axes: a mitred or cut-back end changes the box there."""
    a, b = path[0], path[-1]
    dx, dy = abs(b[0] - a[0]), abs(b[1] - a[1])
    n = math.hypot(dx, dy)
    c, s = dx / n, dy / n
    w = (hi[1] - lo[1] - dy) / c if c >= s else (hi[0] - lo[0] - dx) / s
    return max(w, 0.0), min(c, s) < _AXIS


def view_kind(right, up):
    """'plan' (looks straight down or up) | 'elevation' | '3d'."""
    z = abs(right[0] * up[1] - right[1] * up[0])
    return 'plan' if z > 0.999 else 'elevation' if z < 0.05 else '3d'


# ─── Reading an element (main thread) ────────────────────────────────────────

def _xyz(p):
    return (p.X, p.Y, p.Z)


def _number(elem, name):
    """elem.<name> in ft, or None: MEPCurve.Width raises on a round one."""
    try:
        value = float(getattr(elem, name))
        return value if value > EPS_FT else None
    except Exception:
        return None


def _path(elem):
    """([points], length, zero width?) of a line-based element, or None."""
    curve = getattr(elem, 'Curve', None)            # grids, reference planes
    thin = curve is not None
    if curve is None:
        curve = getattr(getattr(elem, 'Location', None), 'Curve', None)
    if curve is None or not curve.IsBound:
        return None
    pts = [_xyz(p) for p in curve.Tessellate()]
    if len(pts) < 2:
        return None
    return pts, float(curve.Length), thin


def _path_shape(elem, lo, hi):
    found = _path(elem)
    if found is None:
        return None
    pts, length, thin = found
    if thin:
        return {'path': pts, 'length': length, 'width': 0.0, 'sure': True}
    a, b = pts[0], pts[-1]
    chord = math.hypot(b[0] - a[0], b[1] - a[1])
    width, sure = _number(elem, 'Width') or _number(elem, 'Diameter'), True
    if width is None:
        if len(pts) > 2 or chord < 0.05:
            return None                 # curved or upright: the box will do
        width, sure = width_from_box(pts, lo, hi)
    if chord < 0.05 and len(pts) == 2:
        return None
    if width < EPS_FT:
        return {'path': pts, 'length': length, 'width': 0.0, 'sure': sure}
    if len(pts) == 2:
        # The axis may run along a face: centre it across the element.
        nx, ny = -(b[1] - a[1]) / chord, (b[0] - a[0]) / chord
        off = (((lo[0] + hi[0]) - (a[0] + b[0])) * nx + ((lo[1] + hi[1]) - (a[1] + b[1])) * ny) / 2.0
        off = max(-width, min(width, off))
        pts = [(p[0] + nx * off, p[1] + ny * off, p[2]) for p in pts]
    return {'path': pts, 'length': length, 'width': width, 'sure': sure}


def _turned_family(elem, lo, hi):
    """Corners of a family instance turned off the model axes, from its type's
    own box; None when it is on axis or the two boxes do not agree."""
    symbol = getattr(elem, 'Symbol', None)
    if symbol is None:
        return None
    t = elem.GetTransform()
    bx, by, o = _xyz(t.BasisX), _xyz(t.BasisY), _xyz(t.Origin)
    if min(abs(bx[0]), abs(bx[1])) < _AXIS or abs(bx[2]) > _AXIS or abs(by[2]) > _AXIS:
        return None
    box = symbol.get_BoundingBox(None)
    if box is None:
        return None
    a, b = _xyz(box.Min), _xyz(box.Max)
    flat = [(o[0] + x * bx[0] + y * by[0], o[1] + x * bx[1] + y * by[1])
            for x, y in ((a[0], a[1]), (b[0], a[1]), (b[0], b[1]), (a[0], b[1]))]
    got, want = bounds(flat), (lo[0], lo[1], hi[0], hi[1])
    slack = 0.1 + 0.15 * max(want[2] - want[0], want[3] - want[1])
    if any(abs(g - w) > slack for g, w in zip(got, want)):
        return None                     # instance parameters resize it
    return {'corners': [p + (z,) for z in (lo[2], hi[2]) for p in flat],
            'dims': (b[0] - a[0], b[1] - a[1], hi[2] - lo[2])}


def _triangles(elem):
    """Triangles of the top (else bottom) faces of a floor / roof / ceiling."""
    from Autodesk.Revit.DB import HostObject, HostObjectUtils
    if not isinstance(elem, HostObject):
        return []
    out = []
    for read in (HostObjectUtils.GetTopFaces, HostObjectUtils.GetBottomFaces):
        try:
            for ref in read(elem):
                mesh = elem.GetGeometryObjectFromReference(ref).Triangulate(0.0)
                for k in range(mesh.NumTriangles):
                    tri = mesh.get_Triangle(k)
                    out.append(tuple(_xyz(tri.get_Vertex(i)) for i in range(3)))
        except Exception:
            continue
        if out:
            break
    return out


def _aim(elem, lo, hi):
    """A point (ft) on an element that has no axis."""
    centre = tuple((a + b) / 2.0 for a, b in zip(lo, hi))
    try:
        point = getattr(getattr(elem, 'Location', None), 'Point', None)
        if point is not None:
            p = _xyz(point)
            # A family's origin can be outside it. The height stays the middle:
            # a door's origin is its sill.
            if all(lo[i] <= p[i] <= hi[i] for i in (0, 1)):
                return (p[0], p[1], centre[2])
            return centre
        return inside_point(_triangles(elem), centre)
    except Exception:
        return centre


def read_shape(elem, lo, hi):
    """What outline() needs, from the element and its bounding box in model
    axes. Never raises; the plain box is the fallback."""
    try:
        shape = _path_shape(elem, lo, hi)
        if shape is not None:
            shape['lo'], shape['hi'] = lo, hi
            return shape
    except Exception:
        pass
    shape = None
    try:
        shape = _turned_family(elem, lo, hi)
    except Exception:
        pass
    if shape is None:
        shape = {'corners': [(x, y, z) for x in (lo[0], hi[0]) for y in (lo[1], hi[1])
                             for z in (lo[2], hi[2])],
                 'dims': tuple(b - a for a, b in zip(lo, hi)), 'box': True}
    shape['aim'] = _aim(elem, lo, hi)
    return shape


# ─── On screen ───────────────────────────────────────────────────────────────

def true_size(shape, right, up):
    """(a, b) ft of the size badge, b None = the length only. Plan: length x
    width; elevation: length x height; 3D: the two larger sides."""
    kind = view_kind(right, up)
    if 'path' in shape:
        if shape['width'] <= 0:
            return shape['length'], None
        if kind == 'elevation':
            if abs(shape['path'][0][2] - shape['path'][-1][2]) > 0.05:
                return shape['length'], None        # sloped: its box is as high as its rise
            return shape['length'], shape['hi'][2] - shape['lo'][2]
        return shape['length'], shape['width'] if shape['sure'] else None
    x, y, z = shape['dims']
    if kind == 'plan':
        if shape.get('box') and abs(right[1]) > abs(right[0]):
            return y, x                 # the view is turned a quarter
        return x, y
    if kind == 'elevation':
        if shape.get('box'):
            return tuple(abs(x * v[0]) + abs(y * v[1]) + abs(z * v[2]) for v in (right, up))
        return max(x, y), z
    keep = sorted(range(3), key=lambda i: shape['dims'][i])[1:]
    return tuple(shape['dims'][i] for i in sorted(keep))


def on_screen(shape, to_px, right, up, rect):
    """{'box', 'outline', 'aim'} in screen px. to_px((x, y, z)) -> (x, y) or
    None behind the eye. box is clipped to rect; outline None = the box itself
    is the outline, else its corners, up to PAD past rect (cut at the edge of
    the view, so that side stays open). None = not on screen."""
    kind = view_kind(right, up)
    middle = None
    if 'path' in shape and shape['width'] <= 0:
        pts = middle = [to_px(p) for p in shape['path']]
        if None in pts:
            return None
        poly = pts + pts[-2:0:-1]
    elif 'path' in shape:
        z0, z1 = shape['lo'][2], shape['hi'][2]
        mid = (z0 + z1) / 2.0
        flat = band(shape['path'], shape['width'] / 2.0)
        middle = [to_px((p[0], p[1], mid)) for p in shape['path']]
        if kind == 'plan':
            poly = [to_px((p[0], p[1], mid)) for p in flat]
        else:
            poly = [to_px((p[0], p[1], z)) for z in (z0, z1) for p in flat]
        if None in poly or None in middle:
            return None
        if kind != 'plan':
            poly = convex_hull(poly)
    else:
        poly = [to_px(p) for p in shape['corners']]
        if None in poly:
            return None
        poly = convex_hull(poly)
    full = bounds(poly)
    if full[2] < rect[0] or full[0] > rect[2] or full[3] < rect[1] or full[1] > rect[3]:
        return None
    seen = clip_polygon(poly, rect)
    if not seen:
        return None                     # its box crosses the view, it does not
    box = bounds(seen)
    aim = visible_middle(middle, rect) if middle else to_px(shape['aim'])
    if aim is None or not (rect[0] <= aim[0] <= rect[2] and rect[1] <= aim[1] <= rect[3]):
        aim = ((box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0)
    thin = min(full[2] - full[0], full[3] - full[1]) < 0.75     # a line on axis
    square = thin or len(poly) > 3 and all(min(abs(p[0] - full[0]), abs(p[0] - full[2])) < 0.75 and
                                           min(abs(p[1] - full[1]), abs(p[1] - full[3])) < 0.75
                                           for p in poly)
    cut = any(abs(a - b) > 0.75 for a, b in zip(full, box))
    outline = None
    if cut or not square:
        outline = clip_polygon(poly, (rect[0] - PAD, rect[1] - PAD, rect[2] + PAD, rect[3] + PAD))
    return {'box': box, 'outline': outline, 'aim': aim}


# ─── A view placed on a sheet ────────────────────────────────────────────────

def overlap(a, b):
    """The rect two rects share, None when they do not meet."""
    out = (max(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), min(a[3], b[3]))
    return out if out[0] < out[2] and out[1] < out[3] else None


def port_geo(sheet, to_sheet, area):
    """The camera of a placed view: the sheet's window seen in model units, so
    agent_cursors.project works as in any other view.

    sheet = the sheet's own geo; to_sheet((x, y, z)) -> (x, y) ft on the sheet, an affine
    map (scale, turn and place of the viewport); area = (l, b, r, t) ft on the sheet the
    view fills. 'clip' = that area in px, None when it is off the window."""
    c = to_sheet((0.0, 0.0, 0.0))
    ends = [to_sheet(tuple(1.0 if i == k else 0.0 for i in range(3))) for k in range(3)]
    axes, low = [], []
    for n in (0, 1):
        slope = [e[n] - c[n] for e in ends]
        scale = sum(v * v for v in slope) ** 0.5
        if scale < 1e-9:
            return None
        axes.append(tuple(v / scale for v in slope))
        low.append((sheet['origin'][n] - c[n]) / scale)
    right, up = axes
    l, t, r, b = sheet['rect']
    per_ft = (r - l) / sheet['w'], (b - t) / sheet['h']
    px = (l + (area[0] - sheet['origin'][0]) * per_ft[0], b - (area[3] - sheet['origin'][1]) * per_ft[1],
          l + (area[2] - sheet['origin'][0]) * per_ft[0], b - (area[1] - sheet['origin'][1]) * per_ft[1])
    return {'rect': sheet['rect'], 'ortho': True, 'right': right, 'up': up,
            'origin': tuple(right[i] * low[0] + up[i] * low[1] for i in range(3)),
            'w': sheet['w'] / scale, 'h': sheet['h'] / scale, 'scale': scale,
            'clip': overlap(px, sheet['rect'])}
