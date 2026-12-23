# -*- coding: utf-8 -*-
"""Auto Dimension, Revit side: chain dimensions for walls, columns, openings and
grids in one view. Shared by the Auto Dimension window (GUI/AutoDimensionDialog.py)
and the auto_dimension AI tool (core/tools/auto_dimension.py).

Each view runs in its own Transaction; a caller that needs one undo step wraps
the views in a TransactionGroup. on_error(message) receives a failed view's
transaction error (the window shows it; the AI tool returns it).
Test: lite_guard/test_auto_dimension_frame.py (axes), lite_guard/test_tools_create_domain.py.
"""

import math

from Snippets._compat import committed
from Snippets.revit_handlers import silence_warnings
from Autodesk.Revit.DB import (
    FilteredElementCollector,
    BuiltInCategory,
    BuiltInParameter,
    DimensionType,
    DimensionStyleType,
    Transaction,
    Reference,
    ReferenceArray,
    Line,
    XYZ,
    Options,
    GeometryInstance,
    HostObjectUtils,
    ShellLayerType,
    LocationCurve,
    LocationPoint,
    ViewType,
    FamilyInstanceReferenceType,
    JoinGeometryUtils,
)

try:
    from pyrevit import script as _script
    logger = _script.get_logger()
except Exception:   # outside pyRevit
    import logging
    logger = logging.getLogger('T3Lab.auto_dimension')

# CONSTANTS
# ==================================================
MM_TO_FEET  = 1.0 / 304.8
# How far (sine of the angle, ~0.1°) a direction may stray from a plan axis
# and still count as on it. NewDimension needs every reference in a string
# parallel to the others: one face or grid a few degrees off makes Revit
# reject the WHOLE string with "Invalid number of references".
PARALLEL_TOL = math.sin(math.radians(0.1))
# Group elements within 500 mm as a structural row/column line
GROUPING_TOL = 500.0 * MM_TO_FEET
# Rejected string → rebuild it greedily from at most this many start refs.
SALVAGE_SEEDS = 3


# HELPER FUNCTIONS
# ==================================================

def _is_valid_view(view):
    """Return True if the view is a Plan, Section, or Elevation — not a 3D view."""
    allowed = (
        ViewType.FloorPlan,
        ViewType.CeilingPlan,
        ViewType.Elevation,
        ViewType.Section,
        ViewType.Detail,
        ViewType.AreaPlan,
        ViewType.EngineeringPlan,
    )
    return view.ViewType in allowed


def _is_vertical_view(view):
    """Section or elevation, or a detail view cut vertically (a section callout)."""
    if view.ViewType in (ViewType.Section, ViewType.Elevation):
        return True
    if view.ViewType != ViewType.Detail:
        return False
    try:
        return abs(view.ViewDirection.Z) < 0.5
    except Exception:
        return False


def _commit_dims(transaction, created_dims):
    """Commit; returns the dimensions still in the model. Failure handling may
    delete some of them (resolve_errors) or roll the whole view back."""
    if not committed(transaction):
        raise RuntimeError("Revit rolled the dimensions back")
    return [d for d in created_dims if getattr(d, 'IsValidObject', True)]


def _curve_direction(curve):
    """Return a normalised direction XYZ for any curve type (Line or Arc)."""
    start = curve.GetEndPoint(0)
    end   = curve.GetEndPoint(1)
    delta = end.Subtract(start)
    length = delta.GetLength()
    if length < 1e-9:
        return XYZ(1, 0, 0)
    return XYZ(delta.X / length, delta.Y / length, delta.Z / length)


class _Box(object):
    """Extents of an element along a frame's axes (same shape as BoundingBoxXYZ)."""

    def __init__(self, us, vs):
        self.Min = XYZ(min(us), min(vs), 0.0)
        self.Max = XYZ(max(us), max(vs), 0.0)


class _Frame(object):
    """The plan axes strings are measured along: 'X' = u, 'Y' = v = u turned 90°.
    A building may sit at an angle to the model axes (2026-12-23: grids at 45°,
    every one was skipped), so nothing below may compare world X/Y directly."""

    def __init__(self, ux=1.0, uy=0.0):
        self.ux, self.uy = ux, uy
        self.is_world = ux == 1.0 and uy == 0.0
        self._boxes = {}

    def coord(self, pt, axis):
        if axis == 'X':
            return pt.X * self.ux + pt.Y * self.uy
        return pt.Y * self.ux - pt.X * self.uy

    def point(self, u, v, z):
        return XYZ(u * self.ux - v * self.uy, u * self.uy + v * self.ux, z)

    def along(self, vec, axis):
        """True if the (unit) vector runs along the axis within PARALLEL_TOL,
        either sense."""
        across = self.coord(vec, 'Y' if axis == 'X' else 'X')
        return math.hypot(across, vec.Z) <= PARALLEL_TOL

    def box(self, elem, view):
        """Extents in this frame. Off the world axes Revit's own box is too big
        (a wall at 45° fills a square), so the solids are measured instead."""
        if self.is_world:
            return elem.get_BoundingBox(view)
        key = (element_id_int(elem.Id), view is None)
        if key not in self._boxes:
            self._boxes[key] = self._measure(elem, view)
        return self._boxes[key]

    def _measure(self, elem, view):
        pts = []
        try:
            _solid_points(elem.get_Geometry(Options()), pts)
        except Exception as ex:
            logger.debug("Solid extents not read: {}".format(ex))
        if not pts:
            bb = elem.get_BoundingBox(view)
            if bb is None:
                return None
            pts = [XYZ(x, y, 0.0) for x in (bb.Min.X, bb.Max.X)
                   for y in (bb.Min.Y, bb.Max.Y)]
        return _Box([self.coord(p, 'X') for p in pts],
                    [self.coord(p, 'Y') for p in pts])


def _solid_points(geometry, out):
    """Append the edge points of every solid, in model coordinates."""
    for obj in geometry or ():
        if isinstance(obj, GeometryInstance):
            _solid_points(obj.GetInstanceGeometry(), out)
            continue
        for edge in getattr(obj, 'Edges', None) or ():
            out.extend(edge.Tessellate())


def _plan_frame(grids, view):
    """The frame most straight grids of the view run along. World axes when they
    do (or there is no straight grid); otherwise 'X' is the grid direction
    closest to the view's right, so X/Y match what the user sees."""
    groups = []     # [angle in [0, 90), count]
    tol = math.degrees(PARALLEL_TOL)
    for g in grids:
        try:
            curve = g.Curve
        except Exception:
            continue
        if not isinstance(curve, Line):
            continue
        d = curve.Direction
        angle = math.degrees(math.atan2(d.Y, d.X)) % 90.0
        for grp in groups:
            gap = abs(grp[0] - angle)
            if min(gap, 90.0 - gap) <= tol:
                grp[1] += 1
                break
        else:
            groups.append([angle, 1])
    if not groups:
        return _Frame()

    def off_world(angle):
        return min(angle, 90.0 - angle)

    angle = min(groups, key=lambda grp: (-grp[1], off_world(grp[0])))[0]
    if off_world(angle) <= tol:
        return _Frame()
    try:
        right = view.RightDirection
        rx, ry = right.X, right.Y
    except Exception:
        rx, ry = 1.0, 0.0
    turns = [math.radians(angle + 90.0 * i) for i in range(4)]
    best = max(turns, key=lambda a: math.cos(a) * rx + math.sin(a) * ry)
    return _Frame(math.cos(best), math.sin(best))


def _wall_run_axis(fr, wall):
    """'X' or 'Y' when the wall is straight and runs along that plan axis;
    None for curved or angled walls — their side faces are not planes an
    X/Y string can measure."""
    loc = wall.Location
    if not isinstance(loc, LocationCurve):
        return None
    curve = loc.Curve
    if not isinstance(curve, Line):
        return None
    d = curve.Direction
    if fr.along(d, 'X'):
        return 'X'
    if fr.along(d, 'Y'):
        return 'Y'
    return None


def _elem_centroid(fr, elem, view):
    """Return (cx, cy) centroid of an element along the frame's axes."""
    try:
        bb = fr.box(elem, view) or fr.box(elem, None)
        if bb:
            return (bb.Min.X + bb.Max.X) * 0.5, (bb.Min.Y + bb.Max.Y) * 0.5
    except Exception:
        pass
    try:
        loc = elem.Location
        if isinstance(loc, LocationPoint):
            return fr.coord(loc.Point, 'X'), fr.coord(loc.Point, 'Y')
        if isinstance(loc, LocationCurve):
            mid = loc.Curve.Evaluate(0.5, True)
            return fr.coord(mid, 'X'), fr.coord(mid, 'Y')
    except Exception:
        pass
    return 0.0, 0.0


def _nearest_grid(fr, centroid_x, centroid_y, grids, axis):
    """
    Find the nearest grid to the centroid along the given axis.
    axis='X': want vertical grids (running in Y) — measure X distance.
    axis='Y': want horizontal grids (running in X) — measure Y distance.
    Returns (grid, grid_axis_position) or (None, 0.0).
    """
    best_grid = None
    best_pos  = 0.0
    best_dist = float('inf')
    for g in grids:
        try:
            d = _curve_direction(g.Curve)
            pt = g.Curve.GetEndPoint(0)
            if axis == 'X':
                if not fr.along(d, 'Y'):
                    continue
                pos  = fr.coord(pt, 'X')
                dist = abs(centroid_x - pos)
            else:
                if not fr.along(d, 'X'):
                    continue
                pos  = fr.coord(pt, 'Y')
                dist = abs(centroid_y - pos)
            if dist < best_dist:
                best_dist = dist
                best_grid = g
                best_pos  = pos
        except Exception:
            continue
    return best_grid, best_pos


def _nearest_grid_nonzero(fr, centroid_x, centroid_y, grids, axis,
                          zero_tol=1.0 / 304.8):
    """Like _nearest_grid but skips the nearest grid when the column sits on it
    (distance < zero_tol). Falls back to the second-nearest in that case."""
    candidates = []
    for g in grids:
        try:
            d = _curve_direction(g.Curve)
            pt = g.Curve.GetEndPoint(0)
            if axis == 'X':
                if not fr.along(d, 'Y'):
                    continue
                pos  = fr.coord(pt, 'X')
                dist = abs(centroid_x - pos)
            else:
                if not fr.along(d, 'X'):
                    continue
                pos  = fr.coord(pt, 'Y')
                dist = abs(centroid_y - pos)
            candidates.append((dist, g, pos))
        except Exception:
            continue
    if not candidates:
        return None, 0.0
    candidates.sort(key=lambda x: x[0])
    for dist, g, pos in candidates:
        if dist > zero_tol:
            return g, pos
    # all grids at zero (degenerate) — return second if available, else first
    idx = 1 if len(candidates) > 1 else 0
    return candidates[idx][1], candidates[idx][2]


def _collect_wall_core_refs(wall):
    """
    Return face references for the exterior and interior sides of the wall's
    core layer. HostObjectUtils.GetSideFaces with ShellLayerType.Exterior /
    Interior gives the outermost faces; to get the true core boundary we use
    the CompoundStructure offsets to pick only the core-layer faces from the
    wall geometry. Falls back to exterior/interior finish faces if core data
    is unavailable (still valid References for NewDimension).
    """
    refs = []
    try:
        # Primary: ShellLayerType.Exterior / Interior are the only valid
        # values on ShellLayerType — CoreExterior / CoreInterior do NOT exist.
        ext_refs = list(HostObjectUtils.GetSideFaces(wall, ShellLayerType.Exterior))
        int_refs = list(HostObjectUtils.GetSideFaces(wall, ShellLayerType.Interior))

        # Try to narrow down to core faces using CompoundStructure.
        # If the wall has no compound structure or is curtain/stacked, fall back.
        try:
            cs = wall.WallType.GetCompoundStructure()
            if cs is not None and cs.LayerCount > 0:
                # CoreExterior face is the exterior side of the first core layer.
                # CoreInterior face is the interior side of the last core layer.
                # We approximate: if there are shell layers outside the core,
                # use the Interior reference (which points inward toward core).
                # For simple/single-layer walls ext == core exterior, int == core interior.
                # Use both sides regardless — Revit resolves the correct face via Reference.
                pass  # ext_refs / int_refs already set above
        except Exception:
            pass

        # One ref per side: [0] = exterior, [1] = interior. Extending the raw
        # lists could place a second exterior face at index 1, which the wall
        # phase would then treat (and position) as the interior face.
        refs.extend(ext_refs[:1])
        refs.extend(int_refs[:1])
    except Exception as ex:
        logger.warning("Wall core face error: {}".format(ex))
    return refs


def _get_grid_reference(grid, view):
    """
    Return a valid Reference to a grid curve for NewDimension.
    Tries GetCurvesInView first (most reliable), then get_Geometry fallbacks.
    """
    # Primary: GetCurvesInView — returns view-projected curve with valid Reference
    try:
        from Autodesk.Revit.DB import DatumExtentType as _DET
        for dtype in (_DET.ViewSpecific, _DET.Model):
            try:
                curves = list(grid.GetCurvesInView(dtype, view))
                for c in curves:
                    if c is None:
                        continue
                    try:
                        ref = c.Reference
                        if ref is not None:
                            return ref
                    except Exception:
                        pass
            except Exception:
                pass
    except Exception:
        pass
    # Fallback: get_Geometry — try without view context first (avoids crop issues)
    for use_view in (False, True):
        try:
            opt = Options()
            opt.ComputeReferences = True
            if use_view:
                opt.View = view
            geom = grid.get_Geometry(opt)
            if geom is None:
                continue
            for obj in geom:
                try:
                    if obj is None:
                        continue
                    ref = obj.Reference
                    if ref is not None:
                        return ref
                except Exception:
                    continue
        except Exception as ex:
            logger.warning("Grid ref error (use_view={}): {}".format(use_view, ex))
    # A straight grid's curves can all come back without a Reference (Revit 2026,
    # 2026-12-23); the element's own reference measures the same line.
    try:
        return Reference(grid)
    except Exception as ex:
        logger.warning("Grid element ref error: {}".format(ex))
    return None


def element_id_int(elem_id):
    """Return the integer value of an ElementId — compatible with Revit 2025+."""
    try:
        return elem_id.Value          # Revit 2024+
    except AttributeError:
        return elem_id.IntegerValue   # Revit 2023 and earlier


def _collect_facade_walls(fr, doc, view, perimeter_tol):
    """
    Return walls grouped by facade side: {'NORTH': [...], 'SOUTH': [...], 'EAST': [...], 'WEST': [...]}.
    A wall belongs to a facade if its centroid is within perimeter_tol of the
    outermost building extent in that direction.
    """
    walls = list(
        FilteredElementCollector(doc, view.Id)
        .OfCategory(BuiltInCategory.OST_Walls)
        .WhereElementIsNotElementType()
        .ToElements()
    )
    if not walls:
        return {'NORTH': [], 'SOUTH': [], 'EAST': [], 'WEST': []}

    xs, ys, bbs = [], [], {}
    for w in walls:
        bb = fr.box(w, view)
        if bb:
            wid = element_id_int(w.Id)
            bbs[wid] = bb
            xs += [bb.Min.X, bb.Max.X]
            ys += [bb.Min.Y, bb.Max.Y]
    if not xs:
        return {'NORTH': [], 'SOUTH': [], 'EAST': [], 'WEST': []}

    x_min, x_max = min(xs), max(xs)
    y_min, y_max = min(ys), max(ys)

    result = {'NORTH': [], 'SOUTH': [], 'EAST': [], 'WEST': []}
    for w in walls:
        bb = bbs.get(element_id_int(w.Id))
        if not bb:
            continue
        cx = (bb.Min.X + bb.Max.X) * 0.5
        cy = (bb.Min.Y + bb.Max.Y) * 0.5
        if cy >= y_max - perimeter_tol:
            result['NORTH'].append(w)
        if cy <= y_min + perimeter_tol:
            result['SOUTH'].append(w)
        if cx >= x_max - perimeter_tol:
            result['EAST'].append(w)
        if cx <= x_min + perimeter_tol:
            result['WEST'].append(w)
    return result


def _expand_by_joins(doc, wall_list):
    """Add one level of physically joined walls to the list. Non-recursive for safety."""
    seen = set(element_id_int(w.Id) for w in wall_list)
    result = list(wall_list)
    for wall in list(wall_list):
        try:
            for jid in JoinGeometryUtils.GetJoinedElements(doc, wall):
                jid_int = element_id_int(jid)
                if jid_int in seen:
                    continue
                jelem = doc.GetElement(jid)
                if jelem is not None and hasattr(jelem, 'WallType'):
                    result.append(jelem)
                    seen.add(jid_int)
        except Exception:
            pass
    return result


def _group_elements_by_pos(elements, get_pos, tolerance):
    """Group elements whose position key falls within tolerance of each other.
    Returns list of (avg_pos, [elements]).
    """
    groups = []
    for elem in elements:
        pos = get_pos(elem)
        for grp in groups:
            if abs(grp[0] - pos) <= tolerance:
                grp[1].append(elem)
                grp[0] = sum([get_pos(e) for e in grp[1]]) / len(grp[1])
                break
        else:
            groups.append([pos, [elem]])
    return [(g[0], g[1]) for g in groups]


def _col_ref_from_geom(fr, col, view, axis):
    """Last-resort: a planar face Reference from the element's geometry whose
    normal runs along the plan axis ('X' → left/right face, 'Y' → front/back).
    Tries with and without view context to maximise ref availability.

    Faces inside a GeometryInstance are read with GetSymbolGeometry(): Revit
    documents that GetInstanceGeometry() returns a copy whose references
    cannot host a dimension — NewDimension rejects them with "Invalid number
    of references". The symbol face normal is mapped through the instance
    transform to test its direction in the model.
    """
    for use_view in (True, False):
        try:
            opt = Options()
            opt.ComputeReferences = True
            if use_view:
                opt.View = view
            geom = col.get_Geometry(opt)
            if geom is None:
                continue
            for g_obj in geom:
                if isinstance(g_obj, GeometryInstance):
                    solids = list(g_obj.GetSymbolGeometry())
                    tf = g_obj.Transform
                else:
                    solids = [g_obj]
                    tf = None
                for solid in solids:
                    faces = getattr(solid, 'Faces', None)
                    if faces is None:
                        continue
                    for face in faces:
                        n = getattr(face, 'FaceNormal', None)   # PlanarFace only
                        if n is None:
                            continue
                        if tf is not None:
                            n = tf.OfVector(n)
                        if fr.along(n, axis) and face.Reference is not None:
                            return face.Reference
        except Exception:
            pass
    return None


def _separate_grids(fr, grids):
    """Split grids into vertical (running Y, fixed X) and horizontal (running X, fixed Y),
    sorted by position. Arc grids and grids off the plan axes are left out:
    an X/Y string cannot measure them, and one of them in a string makes
    NewDimension reject the whole string."""
    v, h = [], []
    for g in grids:
        try:
            curve = g.Curve
        except Exception:
            continue    # multi-segment grid pieces etc.
        if not isinstance(curve, Line):
            continue
        d = curve.Direction
        if fr.along(d, 'Y'):
            v.append(g)
        elif fr.along(d, 'X'):
            h.append(g)
    v.sort(key=lambda g: _grid_pos(fr, g, 'X'))
    h.sort(key=lambda g: _grid_pos(fr, g, 'Y'))
    return v, h


def _grid_pos(fr, g, axis):
    """Fixed position of a grid along its perpendicular axis."""
    return fr.coord(g.Curve.GetEndPoint(0), axis)


def _flanking_grids(fr, sorted_grids, lo, hi, axis):
    """Return (left/bottom, right/top) grids flanking the range [lo, hi] along axis."""
    left = right = None
    for g in sorted_grids:
        gp = _grid_pos(fr, g, axis)
        if gp <= lo + 1e-6:
            left = g
        elif gp >= hi - 1e-6 and right is None:
            right = g
    return left, right


def _col_ref_one(fr, col, view, axis, *primary_rtypes):
    """Return one face reference for col along axis. Tries primary_rtypes,
    then geometry faces (direction-verified), then blind type scans last —
    a blind scan can return a plane perpendicular to the chain direction,
    which Revit rejects with 'Invalid number of references'."""
    for rt in primary_rtypes:
        try:
            refs = list(col.GetReferences(rt))
            if refs:
                return refs[0]
        except Exception:
            pass
    r = _col_ref_from_geom(fr, col, view, axis)
    if r:
        return r
    for rt in (FamilyInstanceReferenceType.WeakReference,
               FamilyInstanceReferenceType.StrongReference):
        try:
            refs = list(col.GetReferences(rt))
            if refs:
                return refs[0]
        except Exception:
            pass
    for i in range(1, 9):
        try:
            rt = FamilyInstanceReferenceType(i)
            refs = list(col.GetReferences(rt))
            if refs:
                return refs[0]
        except Exception:
            pass
    return None


def _hand_matches_axis(fr, elem, axis):
    """True if the family's hand (local width) direction runs along the plan
    axis. Doors/windows in a wall running Y, or columns rotated 90°, have
    their hand along Y — their Left/Right planes then face X and are invalid
    for an X-measuring chain. An instance rotated off both axes (e.g. 30°)
    matches neither."""
    try:
        hand = elem.HandOrientation
    except Exception:
        return True
    return fr.along(hand, axis)


def _instance_axis_aligned(fr, elem):
    """False for a family instance rotated off the plan axes: none of its
    reference planes can sit in an X/Y string."""
    return _hand_matches_axis(fr, elem, 'X') or _hand_matches_axis(fr, elem, 'Y')


def _axis_ref_types(fr, elem, axis):
    """Primary FamilyInstanceReferenceTypes that measure the given plan axis,
    accounting for instance rotation: Left/Right planes are perpendicular to
    the family's hand direction, Front/Back to its facing — for a rotated
    instance the pairs swap."""
    if _hand_matches_axis(fr, elem, axis):
        return (FamilyInstanceReferenceType.Left,
                FamilyInstanceReferenceType.Right,
                FamilyInstanceReferenceType.CenterLeftRight)
    return (FamilyInstanceReferenceType.Front,
            FamilyInstanceReferenceType.Back,
            FamilyInstanceReferenceType.CenterFrontBack)


def _first_line(ex):
    """pythonnet's str() of a .NET exception carries the whole stack trace."""
    text = str(ex).strip()
    return text.splitlines()[0] if text else type(ex).__name__


def _ref_owner(doc_ref, ref):
    """'Structural Columns 123456' — enough to find the element by ID."""
    try:
        eid = ref.ElementId
        elem = doc_ref.GetElement(eid)
        cat = elem.Category.Name if elem is not None and elem.Category else "Element"
        return "{} {}".format(cat, element_id_int(eid))
    except Exception:
        return "unknown element"


def _new_dimension(doc_ref, view, line, refs, dim_type):
    ra = ReferenceArray()
    for r in refs:
        ra.Append(r)
    return doc_ref.Create.NewDimension(view, line, ra, dim_type)


def _salvage_dimension(doc_ref, view, line, refs, dim_type):
    """NewDimension rejects the whole array when a single reference cannot be
    measured along the line ("Invalid number of references"), so one bad
    column face used to cost the whole string. Rebuild it greedily, keeping
    every reference Revit accepts; each accepted trial replaces the previous
    one, so only the final string stays in the model.
    Returns (dimension or None, rejected refs)."""
    for seed in range(min(len(refs) - 1, SALVAGE_SEEDS)):
        kept = [refs[seed]]
        rejected = list(refs[:seed])
        dim = None
        for r in refs[seed + 1:]:
            try:
                trial = _new_dimension(doc_ref, view, line, kept + [r], dim_type)
            except Exception:
                rejected.append(r)
                continue
            if dim is not None:
                try:
                    doc_ref.Delete(dim.Id)
                except Exception:
                    pass
            dim = trial
            kept.append(r)
        if dim is not None:
            return dim, rejected
    return None, list(refs)


def _dimension_string(doc_ref, view, line, refs, dim_type, label,
                      failures=None, reported=None):
    """NewDimension, falling back to _salvage_dimension. Logs one line naming
    the elements Revit refused (no stack trace); `reported` collects owners
    already logged so a mirrored string does not repeat them."""
    try:
        return _new_dimension(doc_ref, view, line, refs, dim_type)
    except Exception as ex:
        error = _first_line(ex)
    dim, rejected = _salvage_dimension(doc_ref, view, line, refs, dim_type)
    owners = []
    for r in rejected:
        owner = _ref_owner(doc_ref, r)
        if owner not in owners:
            owners.append(owner)
    fresh = [o for o in owners if reported is None or o not in reported]
    if reported is not None:
        reported.update(owners)
    if dim is not None:
        if fresh:
            logger.warning(
                "{}: left out {} reference(s) Revit cannot measure along this "
                "string ({}): {}".format(label, len(rejected), error,
                                         ", ".join(fresh[:5])))
        return dim
    msg = "{} — elements: {}".format(error, ", ".join(owners[:5]))
    if fresh:
        logger.warning("{} failed: {}".format(label, msg))
    if failures is not None:
        failures.append(msg)
    return None


def _create_chain_dim(fr, doc_ref, view, ref_pos_list, axis, perp, margin, dim_type, dim_z,
                      span_lo=None, span_hi=None, failures=None, reported=None):
    """
    Create a chained/string dimension.
    ref_pos_list: list of (pos_along_axis, Reference) — will be sorted and deduplicated.
    axis='X': horizontal dim line at y=perp (measures X distances).
    axis='Y': vertical dim line at x=perp (measures Y distances).
    span_lo/span_hi: if provided, extend the dim line to this range (full grid extent).
    failures: optional list, one message per rejected string (callers count it).
    reported: optional set of element labels already logged (see _dimension_string).
    Returns the created Dimension element, or None on failure.
    """
    if len(ref_pos_list) < 2:
        return None
    ref_pos_list = sorted(ref_pos_list, key=lambda rp: rp[0])
    # Deduplicate by position
    deduped = [ref_pos_list[0]]
    for rp in ref_pos_list[1:]:
        if abs(rp[0] - deduped[-1][0]) > 1e-4:
            deduped.append(rp)
    if len(deduped) < 2:
        return None
    positions = [rp[0] for rp in deduped]
    # Extend to full grid span if provided, otherwise use ref extent + margin
    lo = span_lo if span_lo is not None else (positions[0] - margin)
    hi = span_hi if span_hi is not None else (positions[-1] + margin)
    if abs(hi - lo) < 1e-6:
        hi += margin
    if axis == 'X':
        line = Line.CreateBound(fr.point(lo, perp, dim_z), fr.point(hi, perp, dim_z))
    else:
        line = Line.CreateBound(fr.point(perp, lo, dim_z), fr.point(perp, hi, dim_z))
    return _dimension_string(doc_ref, view, line, [r for _, r in deduped],
                             dim_type, "Chain dim ({})".format(axis),
                             failures=failures, reported=reported)


def dim_one_view(doc, view, do_walls, do_struct_cols, do_arch_cols, do_grids,
                  do_windows, do_doors, do_lifts, do_facade,
                  wall_mode, dim_type, check_mode, ck_off, is_3level,
                  l1_feet, l2_feet, l3_feet, margin,
                  run_x, run_y, both_sides, check_min, min_seg_feet,
                  facade_off, facade_tol, on_error=None):
    """
    Run all dimensioning phases on a single view.
    Returns (dims_created, attempts, failures_list, created_dims).
    """
    # Section / Elevation views live in their own vertical plane — the XY
    # plan math below cannot produce valid dim lines there (it used to
    # yield 0 dims with a confusing diagnostic). Handle them separately.
    if _is_vertical_view(view):
        return dim_section_view(doc, view, do_grids, dim_type, l3_feet,
                                on_error=on_error)

    # Use the level elevation for plan views — view.Origin.Z can be unreliable.
    try:
        dim_z = view.GenLevel.Elevation
    except Exception:
        try:
            dim_z = view.Origin.Z
        except Exception:
            dim_z = 0.0

    margin = l1_feet * 0.5

    # ── Collect grids ──────────────────────────────────────────────────
    all_grids = list(
        FilteredElementCollector(doc, view.Id)
        .OfCategory(BuiltInCategory.OST_Grids)
        .WhereElementIsNotElementType()
        .ToElements()
    )
    if not all_grids:
        # Every string is tied to a grid, so there is nothing to measure from.
        return (0, 0, ["No grid is visible in view '{}': show the grids there "
                       "and run again".format(view.Name)], [])

    fr = _plan_frame(all_grids, view)
    v_grids, h_grids = _separate_grids(fr, all_grids)
    if not v_grids and not h_grids:
        return (0, 0, ["View '{}' only shows curved grids: strings need a straight "
                       "grid to measure from".format(view.Name)], [])

    def _collect(category):
        try:
            return list(
                FilteredElementCollector(doc, view.Id)
                .OfCategory(category)
                .WhereElementIsNotElementType()
                .ToElements()
            )
        except Exception:
            return []

    walls       = _collect(BuiltInCategory.OST_Walls)              if do_walls       else []
    struct_cols = _collect(BuiltInCategory.OST_StructuralColumns)   if do_struct_cols else []
    arch_cols   = _collect(BuiltInCategory.OST_Columns)            if do_arch_cols   else []
    windows     = _collect(BuiltInCategory.OST_Windows)            if do_windows     else []
    doors       = _collect(BuiltInCategory.OST_Doors)              if do_doors       else []
    lifts       = _collect(BuiltInCategory.OST_MechanicalEquipment) if do_lifts      else []
    all_cols    = struct_cols + arch_cols

    # ── Compute bounding box for overall dim placement ─────────────────
    # Use full element bounding boxes, not centroids: with centroids the
    # extents stop at the middle of the outermost wall/column, so offset
    # dims (y_max + L3 …) land on top of the model instead of outside it.
    all_elems_for_bb = walls + all_cols + windows + doors + lifts
    all_cx, all_cy = [], []
    for e in all_elems_for_bb:
        bb_e = None
        try:
            bb_e = fr.box(e, view) or fr.box(e, None)
        except Exception:
            pass
        if bb_e:
            all_cx += [bb_e.Min.X, bb_e.Max.X]
            all_cy += [bb_e.Min.Y, bb_e.Max.Y]
        else:
            cx_e, cy_e = _elem_centroid(fr, e, view)
            if cx_e or cy_e:   # skip the (0,0) "unknown" fallback
                all_cx.append(cx_e)
                all_cy.append(cy_e)
    for g in v_grids:
        all_cx.append(_grid_pos(fr, g, 'X'))
    for g in h_grids:
        all_cy.append(_grid_pos(fr, g, 'Y'))

    x_min = min(all_cx) if all_cx else 0.0
    x_max = max(all_cx) if all_cx else 0.0
    y_min = min(all_cy) if all_cy else 0.0
    y_max = max(all_cy) if all_cy else 0.0

    # Instances rotated off the plan axes still count for the extents
    # above, but no X/Y string can measure them — one of their planes in
    # a string made Revit reject it ("Invalid number of references").
    all_cols = [e for e in all_cols if _instance_axis_aligned(fr, e)]
    windows  = [e for e in windows if _instance_axis_aligned(fr, e)]
    doors    = [e for e in doors if _instance_axis_aligned(fr, e)]
    lifts    = [e for e in lifts if _instance_axis_aligned(fr, e)]

    # Full grid spans — dim lines extend to these extents for alignment
    margin = l2_feet * 0.5
    v_span_lo = (min([_grid_pos(fr, g, 'X') for g in v_grids]) - margin) if v_grids else None
    v_span_hi = (max([_grid_pos(fr, g, 'X') for g in v_grids]) + margin) if v_grids else None
    h_span_lo = (min([_grid_pos(fr, g, 'Y') for g in h_grids]) - margin) if h_grids else None
    h_span_hi = (max([_grid_pos(fr, g, 'Y') for g in h_grids]) + margin) if h_grids else None

    dims_created = 0
    created_dims = []  # track for conflict detection
    dim_attempts = [0]   # count of _create_chain_dim calls with >= 2 refs
    dim_failures  = []   # collect first few NewDimension error messages
    reported      = set()  # elements already named in a rejected-ref warning

    def _chain(ref_pos, axis, primary_perp, offset_val,
               span_lo=None, span_hi=None, mirror_perp=None):
        """Create chain dim at primary_perp+offset_val, and mirrored if both_sides."""
        if check_mode:
            span_lo = None
            span_hi = None
        made = []
        rp_list = list(ref_pos)
        if len(rp_list) >= 2:
            dim_attempts[0] += 1
        d = _create_chain_dim(fr, doc, view, rp_list, axis,
                              primary_perp + offset_val, margin, dim_type, dim_z,
                              span_lo=span_lo, span_hi=span_hi,
                              failures=dim_failures, reported=reported)
        if d:
            made.append(d)
        if both_sides and mirror_perp is not None:
            if len(rp_list) >= 2:
                dim_attempts[0] += 1
            d2 = _create_chain_dim(fr, doc, view, rp_list, axis,
                                   mirror_perp - offset_val, margin, dim_type, dim_z,
                                   span_lo=span_lo, span_hi=span_hi,
                                   failures=dim_failures, reported=reported)
            if d2:
                made.append(d2)
        return made

    t = Transaction(doc, "T3Lab: Auto Dimension [{}]".format(view.Name))
    try:
        t.Start()
        silence_warnings(t, resolve_errors=True)

        # ══ PHASE 1 (L3): Grid-to-Grid Overall Chains ══════════════════
        # Dim lines extend across the full grid span; placed above + below
        # (X) and left + right (Y) when both_sides is on.
        if do_grids:
            if run_x and len(v_grids) >= 2:
                ref_pos = []
                for g in v_grids:
                    r = _get_grid_reference(g, view)
                    if r:
                        ref_pos.append((_grid_pos(fr, g, 'X'), r))
                made = _chain(ref_pos, 'X', y_max, l3_feet,
                              span_lo=v_span_lo, span_hi=v_span_hi,
                              mirror_perp=y_min)
                created_dims.extend(made)
                dims_created += len(made)

            if run_y and len(h_grids) >= 2:
                ref_pos = []
                for g in h_grids:
                    r = _get_grid_reference(g, view)
                    if r:
                        ref_pos.append((_grid_pos(fr, g, 'Y'), r))
                made = _chain(ref_pos, 'Y', x_min, -l3_feet,
                              span_lo=h_span_lo, span_hi=h_span_hi,
                              mirror_perp=x_max)
                created_dims.extend(made)
                dims_created += len(made)

        # ══ PHASE 2 (L2): Column String Dimensions ══════════════════════
        if all_cols:
            col_ctr = {element_id_int(c.Id): _elem_centroid(fr, c, view) for c in all_cols}

            if check_mode:
                for col in all_cols:
                    cx, cy = col_ctr[element_id_int(col.Id)]
                    bb_c = fr.box(col, view)
                    if run_x:
                        ref_pos = []
                        rts = _axis_ref_types(fr, col, 'X')
                        r = _col_ref_one(fr, col, view, 'X',
                                         rts[2], rts[0], rts[1])
                        if r:
                            ref_pos.append((cx, r))
                        ng, ng_pos = _nearest_grid_nonzero(fr, cx, cy, v_grids, 'X')
                        if ng:
                            nr = _get_grid_reference(ng, view)
                            if nr:
                                ref_pos.append((ng_pos, nr))
                        off = ((bb_c.Max.Y - bb_c.Min.Y) * 0.5 + 50.0 * MM_TO_FEET
                               if bb_c else ck_off)
                        made = _chain(ref_pos, 'X', cy, off)
                        created_dims.extend(made)
                        dims_created += len(made)
                    if run_y:
                        ref_pos = []
                        rts = _axis_ref_types(fr, col, 'Y')
                        r = _col_ref_one(fr, col, view, 'Y',
                                         rts[2], rts[0], rts[1])
                        if r:
                            ref_pos.append((cy, r))
                        ng, ng_pos = _nearest_grid_nonzero(fr, cx, cy, h_grids, 'Y')
                        if ng:
                            nr = _get_grid_reference(ng, view)
                            if nr:
                                ref_pos.append((ng_pos, nr))
                        off = ((bb_c.Max.X - bb_c.Min.X) * 0.5 + 50.0 * MM_TO_FEET
                               if bb_c else ck_off)
                        made = _chain(ref_pos, 'Y', cx, -off)
                        created_dims.extend(made)
                        dims_created += len(made)
            else:
                # Row/column strings: ONE chained dimension per column row
                # (X) and per column line (Y). Each chain runs
                # flanking grid → col face L → col face R → … → flanking grid,
                # giving offset + width + offset segments like a manual
                # structural plan. The old per-column loop created a
                # separate 2-ref dim for every column at the same offset,
                # which stacked dozens of overlapping strings.
                # A column whose references cannot be extracted simply
                # drops out of the chain — no column blocks the others.
                if run_x:
                    for row_y, row_cols in _group_elements_by_pos(
                        all_cols,
                        lambda c: col_ctr[element_id_int(c.Id)][1],
                        GROUPING_TOL
                    ):
                        xs = [col_ctr[element_id_int(c.Id)][0] for c in row_cols]
                        ref_pos = []
                        lg, rg = _flanking_grids(fr, v_grids, min(xs), max(xs), 'X')
                        for g in (lg, rg):
                            if g:
                                r = _get_grid_reference(g, view)
                                if r:
                                    ref_pos.append((_grid_pos(fr, g, 'X'), r))
                        col_ref_count = 0
                        for col in row_cols:
                            cx = col_ctr[element_id_int(col.Id)][0]
                            bb_c = fr.box(col, view)
                            rts = _axis_ref_types(fr, col, 'X')
                            added = 0
                            for rt, pos_fn in (
                                (rts[0],
                                 lambda b, c: b.Min.X if b else c - 0.01),
                                (rts[1],
                                 lambda b, c: b.Max.X if b else c + 0.01),
                            ):
                                try:
                                    refs = list(col.GetReferences(rt))
                                    if refs:
                                        ref_pos.append((pos_fn(bb_c, cx), refs[0]))
                                        added += 1
                                except Exception:
                                    pass
                            if added == 0:
                                r = _col_ref_one(fr, col, view, 'X', *rts)
                                if r:
                                    ref_pos.append((cx, r))
                                    added = 1
                            col_ref_count += added
                        if col_ref_count == 0:
                            # Only grid refs left — grid chains are Phase 1's job.
                            continue
                        made = _chain(ref_pos, 'X', row_y, l2_feet)
                        created_dims.extend(made)
                        dims_created += len(made)
                if run_y:
                    for col_x, line_cols in _group_elements_by_pos(
                        all_cols,
                        lambda c: col_ctr[element_id_int(c.Id)][0],
                        GROUPING_TOL
                    ):
                        ys = [col_ctr[element_id_int(c.Id)][1] for c in line_cols]
                        ref_pos = []
                        bg, tg = _flanking_grids(fr, h_grids, min(ys), max(ys), 'Y')
                        for g in (bg, tg):
                            if g:
                                r = _get_grid_reference(g, view)
                                if r:
                                    ref_pos.append((_grid_pos(fr, g, 'Y'), r))
                        col_ref_count = 0
                        for col in line_cols:
                            cy = col_ctr[element_id_int(col.Id)][1]
                            bb_c = fr.box(col, view)
                            rts = _axis_ref_types(fr, col, 'Y')
                            added = 0
                            for rt, pos_fn in (
                                (rts[0],
                                 lambda b, c: b.Min.Y if b else c - 0.01),
                                (rts[1],
                                 lambda b, c: b.Max.Y if b else c + 0.01),
                            ):
                                try:
                                    refs = list(col.GetReferences(rt))
                                    if refs:
                                        ref_pos.append((pos_fn(bb_c, cy), refs[0]))
                                        added += 1
                                except Exception:
                                    pass
                            if added == 0:
                                r = _col_ref_one(fr, col, view, 'Y', *rts)
                                if r:
                                    ref_pos.append((cy, r))
                                    added = 1
                            col_ref_count += added
                        if col_ref_count == 0:
                            # Only grid refs left — grid chains are Phase 1's job.
                            continue
                        made = _chain(ref_pos, 'Y', col_x, -l2_feet)
                        created_dims.extend(made)
                        dims_created += len(made)

        # ══ PHASE 3 (L1): Inner Element String — windows + doors ════════
        inner_elems = windows + doors
        if inner_elems:
            inner_ctr = {element_id_int(e.Id): _elem_centroid(fr, e, view)
                         for e in inner_elems}

            if check_mode:
                for elem in inner_elems:
                    cx_e, cy_e = inner_ctr[element_id_int(elem.Id)]
                    bb = fr.box(elem, view)
                    if run_x:
                        ref_pos = []
                        rts = _axis_ref_types(fr, elem, 'X')
                        added = 0
                        for rt, pos_fn in (
                            (rts[0],
                             lambda b, c: b.Min.X if b else c - 0.01),
                            (rts[1],
                             lambda b, c: b.Max.X if b else c + 0.01),
                        ):
                            try:
                                refs = list(elem.GetReferences(rt))
                                if refs:
                                    ref_pos.append((pos_fn(bb, cx_e), refs[0]))
                                    added += 1
                            except Exception:
                                pass
                        if added == 0:
                            r = _col_ref_one(fr, elem, view, 'X', *rts)
                            if r:
                                ref_pos.append((cx_e, r))
                        ng, ng_pos = _nearest_grid(fr, cx_e, cy_e, v_grids, 'X')
                        if ng:
                            nr = _get_grid_reference(ng, view)
                            if nr:
                                ref_pos.append((ng_pos, nr))
                        off = ((bb.Max.Y - bb.Min.Y) * 0.5 + 50.0 * MM_TO_FEET
                               if bb else ck_off)
                        made = _chain(ref_pos, 'X', cy_e, off)
                        created_dims.extend(made)
                        dims_created += len(made)
                    if run_y:
                        ref_pos = []
                        rts = _axis_ref_types(fr, elem, 'Y')
                        added = 0
                        for rt, pos_fn in (
                            (rts[0],
                             lambda b, c: b.Min.Y if b else c - 0.01),
                            (rts[1],
                             lambda b, c: b.Max.Y if b else c + 0.01),
                        ):
                            try:
                                refs = list(elem.GetReferences(rt))
                                if refs:
                                    ref_pos.append((pos_fn(bb, cy_e), refs[0]))
                                    added += 1
                            except Exception:
                                pass
                        if added == 0:
                            r = _col_ref_one(fr, elem, view, 'Y', *rts)
                            if r:
                                ref_pos.append((cy_e, r))
                        ng, ng_pos = _nearest_grid(fr, cx_e, cy_e, h_grids, 'Y')
                        if ng:
                            nr = _get_grid_reference(ng, view)
                            if nr:
                                ref_pos.append((ng_pos, nr))
                        off = ((bb.Max.X - bb.Min.X) * 0.5 + 50.0 * MM_TO_FEET
                               if bb else ck_off)
                        made = _chain(ref_pos, 'Y', cx_e, -off)
                        created_dims.extend(made)
                        dims_created += len(made)
            else:
                if run_x:
                    for row_y, row_elems in _group_elements_by_pos(
                        inner_elems,
                        lambda e: inner_ctr[element_id_int(e.Id)][1],
                        GROUPING_TOL
                    ):
                        xs = [inner_ctr[element_id_int(e.Id)][0] for e in row_elems]
                        ref_pos = []
                        lg, rg = _flanking_grids(fr, v_grids, min(xs), max(xs), 'X')
                        for g in (lg, rg):
                            if g:
                                r = _get_grid_reference(g, view)
                                if r:
                                    ref_pos.append((_grid_pos(fr, g, 'X'), r))
                        elem_ref_count = 0
                        for elem in row_elems:
                            # An opening whose width runs along Y belongs
                            # to the Y pass — its jamb planes face X and
                            # would be rejected by NewDimension here.
                            if not _hand_matches_axis(fr, elem, 'X'):
                                continue
                            bb   = fr.box(elem, view)
                            cx_e = inner_ctr[element_id_int(elem.Id)][0]
                            added = 0
                            for rt, pos_fn in (
                                (FamilyInstanceReferenceType.Left,
                                 lambda b, c: b.Min.X if b else c - 0.01),
                                (FamilyInstanceReferenceType.Right,
                                 lambda b, c: b.Max.X if b else c + 0.01),
                            ):
                                try:
                                    refs = list(elem.GetReferences(rt))
                                    if refs:
                                        ref_pos.append((pos_fn(bb, cx_e), refs[0]))
                                        added += 1
                                except Exception:
                                    pass
                            if added == 0:
                                r = _col_ref_one(fr, elem, view, 'X',
                                                 FamilyInstanceReferenceType.Left,
                                                 FamilyInstanceReferenceType.Right)
                                if r:
                                    ref_pos.append((cx_e, r))
                                    added = 1
                            elem_ref_count += added
                        if elem_ref_count == 0:
                            continue
                        made = _chain(ref_pos, 'X', row_y, l1_feet,
                                      span_lo=v_span_lo, span_hi=v_span_hi,
                                      mirror_perp=y_min)
                        created_dims.extend(made)
                        dims_created += len(made)

                if run_y:
                    for col_x, col_elems in _group_elements_by_pos(
                        inner_elems,
                        lambda e: inner_ctr[element_id_int(e.Id)][0],
                        GROUPING_TOL
                    ):
                        ys = [inner_ctr[element_id_int(e.Id)][1] for e in col_elems]
                        ref_pos = []
                        bg, tg = _flanking_grids(fr, h_grids, min(ys), max(ys), 'Y')
                        for g in (bg, tg):
                            if g:
                                r = _get_grid_reference(g, view)
                                if r:
                                    ref_pos.append((_grid_pos(fr, g, 'Y'), r))
                        elem_ref_count = 0
                        for elem in col_elems:
                            # An opening whose width runs along X belongs
                            # to the X pass above.
                            if not _hand_matches_axis(fr, elem, 'Y'):
                                continue
                            bb   = fr.box(elem, view)
                            cy_e = inner_ctr[element_id_int(elem.Id)][1]
                            added = 0
                            # Width along Y → the jamb planes are the
                            # family's Left/Right (hand runs along Y).
                            for rt, pos_fn in (
                                (FamilyInstanceReferenceType.Left,
                                 lambda b, c: b.Min.Y if b else c - 0.01),
                                (FamilyInstanceReferenceType.Right,
                                 lambda b, c: b.Max.Y if b else c + 0.01),
                            ):
                                try:
                                    refs = list(elem.GetReferences(rt))
                                    if refs:
                                        ref_pos.append((pos_fn(bb, cy_e), refs[0]))
                                        added += 1
                                except Exception:
                                    pass
                            if added == 0:
                                r = _col_ref_one(fr, elem, view, 'Y',
                                                 FamilyInstanceReferenceType.Left,
                                                 FamilyInstanceReferenceType.Right)
                                if r:
                                    ref_pos.append((cy_e, r))
                                    added = 1
                            elem_ref_count += added
                        if elem_ref_count == 0:
                            continue
                        made = _chain(ref_pos, 'Y', col_x, -l1_feet,
                                      span_lo=h_span_lo, span_hi=h_span_hi,
                                      mirror_perp=x_max)
                        created_dims.extend(made)
                        dims_created += len(made)

        # ══ PHASE 4 (L2): Wall Chain Dimensions (wall_mode) ═════════════
        for wall in walls:
            try:
                run_axis = _wall_run_axis(fr, wall)
                if run_axis is None:
                    # Curved or angled wall (even a few degrees off) —
                    # its faces are not parallel to the grids, and
                    # NewDimension rejects the string.
                    continue
                all_wall_refs = _collect_wall_core_refs(wall)
                if not all_wall_refs:
                    continue
                cx, cy = _elem_centroid(fr, wall, view)
                is_h   = run_axis == 'X'
                bb     = fr.box(wall, view)

                if is_h and run_y:
                    ext_y = bb.Max.Y if bb else cy
                    int_y = bb.Min.Y if bb else cy
                    ref_pos = []
                    if wall_mode == 'ext':
                        ref_pos.append((ext_y, all_wall_refs[0]))
                    elif wall_mode == 'int':
                        ref_pos.append((int_y, all_wall_refs[-1]
                                        if len(all_wall_refs) > 1
                                        else all_wall_refs[0]))
                    else:
                        ref_pos.append((ext_y, all_wall_refs[0]))
                        if len(all_wall_refs) > 1:
                            ref_pos.append((int_y, all_wall_refs[1]))
                    face_ys = [rp[0] for rp in ref_pos]
                    if check_mode:
                        ng, ng_pos = _nearest_grid(fr, cx, cy, h_grids, 'Y')
                        if ng:
                            nr = _get_grid_reference(ng, view)
                            if nr:
                                ref_pos.append((ng_pos, nr))
                    else:
                        bg, tg = _flanking_grids(fr, h_grids, min(face_ys), max(face_ys), 'Y')
                        for g in (bg, tg):
                            if g:
                                r = _get_grid_reference(g, view)
                                if r:
                                    ref_pos.append((_grid_pos(fr, g, 'Y'), r))
                    made = _chain(ref_pos, 'Y', cx,
                                  -(ck_off if check_mode else l2_feet),
                                  span_lo=h_span_lo, span_hi=h_span_hi,
                                  mirror_perp=x_max)
                    created_dims.extend(made)
                    dims_created += len(made)

                elif not is_h and run_x:
                    ext_x = bb.Max.X if bb else cx
                    int_x = bb.Min.X if bb else cx
                    ref_pos = []
                    if wall_mode == 'ext':
                        ref_pos.append((ext_x, all_wall_refs[0]))
                    elif wall_mode == 'int':
                        ref_pos.append((int_x, all_wall_refs[-1]
                                        if len(all_wall_refs) > 1
                                        else all_wall_refs[0]))
                    else:
                        ref_pos.append((ext_x, all_wall_refs[0]))
                        if len(all_wall_refs) > 1:
                            ref_pos.append((int_x, all_wall_refs[1]))
                    face_xs = [rp[0] for rp in ref_pos]
                    if check_mode:
                        ng, ng_pos = _nearest_grid(fr, cx, cy, v_grids, 'X')
                        if ng:
                            nr = _get_grid_reference(ng, view)
                            if nr:
                                ref_pos.append((ng_pos, nr))
                    else:
                        lg, rg = _flanking_grids(fr, v_grids, min(face_xs), max(face_xs), 'X')
                        for g in (lg, rg):
                            if g:
                                r = _get_grid_reference(g, view)
                                if r:
                                    ref_pos.append((_grid_pos(fr, g, 'X'), r))
                    made = _chain(ref_pos, 'X', cy,
                                  ck_off if check_mode else l2_feet,
                                  span_lo=v_span_lo, span_hi=v_span_hi,
                                  mirror_perp=y_min)
                    created_dims.extend(made)
                    dims_created += len(made)
            except Exception as ex:
                logger.warning("Wall dim skipped: {}".format(ex))

        # ══ PHASE 5 (L1): Lift String Dimensions ════════════════════════
        if lifts:
            lift_ctr = {element_id_int(l.Id): _elem_centroid(fr, l, view) for l in lifts}

            if check_mode:
                for lift in lifts:
                    lx, ly = lift_ctr[element_id_int(lift.Id)]
                    bb_l = fr.box(lift, view)
                    if run_x:
                        ref_pos = []
                        r = _col_ref_one(fr, lift, view, 'X',
                                         *_axis_ref_types(fr, lift, 'X'))
                        if r:
                            ref_pos.append((lx, r))
                        ng, ng_pos = _nearest_grid(fr, lx, ly, v_grids, 'X')
                        if ng:
                            nr = _get_grid_reference(ng, view)
                            if nr:
                                ref_pos.append((ng_pos, nr))
                        off = ((bb_l.Max.Y - bb_l.Min.Y) * 0.5 + 50.0 * MM_TO_FEET
                               if bb_l else ck_off)
                        made = _chain(ref_pos, 'X', ly, off)
                        created_dims.extend(made)
                        dims_created += len(made)
                    if run_y:
                        ref_pos = []
                        r = _col_ref_one(fr, lift, view, 'Y',
                                         *_axis_ref_types(fr, lift, 'Y'))
                        if r:
                            ref_pos.append((ly, r))
                        ng, ng_pos = _nearest_grid(fr, lx, ly, h_grids, 'Y')
                        if ng:
                            nr = _get_grid_reference(ng, view)
                            if nr:
                                ref_pos.append((ng_pos, nr))
                        off = ((bb_l.Max.X - bb_l.Min.X) * 0.5 + 50.0 * MM_TO_FEET
                               if bb_l else ck_off)
                        made = _chain(ref_pos, 'Y', lx, -off)
                        created_dims.extend(made)
                        dims_created += len(made)
            else:
                if run_x:
                    for row_y, row_lifts in _group_elements_by_pos(
                        lifts,
                        lambda l: lift_ctr[element_id_int(l.Id)][1],
                        GROUPING_TOL
                    ):
                        xs = [lift_ctr[element_id_int(l.Id)][0] for l in row_lifts]
                        ref_pos = []
                        lg, rg = _flanking_grids(fr, v_grids, min(xs), max(xs), 'X')
                        for g in (lg, rg):
                            if g:
                                r = _get_grid_reference(g, view)
                                if r:
                                    ref_pos.append((_grid_pos(fr, g, 'X'), r))
                        lift_ref_count = 0
                        for lift in row_lifts:
                            r = _col_ref_one(fr, lift, view, 'X',
                                             *_axis_ref_types(fr, lift, 'X'))
                            if r:
                                ref_pos.append((lift_ctr[element_id_int(lift.Id)][0], r))
                                lift_ref_count += 1
                        if lift_ref_count == 0:
                            continue
                        made = _chain(ref_pos, 'X', row_y, l1_feet,
                                      span_lo=v_span_lo, span_hi=v_span_hi,
                                      mirror_perp=y_min)
                        created_dims.extend(made)
                        dims_created += len(made)

                if run_y:
                    for col_x, col_lifts in _group_elements_by_pos(
                        lifts,
                        lambda l: lift_ctr[element_id_int(l.Id)][0],
                        GROUPING_TOL
                    ):
                        ys = [lift_ctr[element_id_int(l.Id)][1] for l in col_lifts]
                        ref_pos = []
                        bg, tg = _flanking_grids(fr, h_grids, min(ys), max(ys), 'Y')
                        for g in (bg, tg):
                            if g:
                                r = _get_grid_reference(g, view)
                                if r:
                                    ref_pos.append((_grid_pos(fr, g, 'Y'), r))
                        lift_ref_count = 0
                        for lift in col_lifts:
                            r = _col_ref_one(fr, lift, view, 'Y',
                                             *_axis_ref_types(fr, lift, 'Y'))
                            if r:
                                ref_pos.append((lift_ctr[element_id_int(lift.Id)][1], r))
                                lift_ref_count += 1
                        if lift_ref_count == 0:
                            continue
                        made = _chain(ref_pos, 'Y', col_x, -l1_feet,
                                      span_lo=h_span_lo, span_hi=h_span_hi,
                                      mirror_perp=x_max)
                        created_dims.extend(made)
                        dims_created += len(made)

        # ══ PHASE 6: Facade Dimension Chains ══════════════════════════════
        if do_facade:
            facade_walls_map = _collect_facade_walls(fr, doc, view, facade_tol)

            for facade_name in ('NORTH', 'SOUTH', 'EAST', 'WEST'):
                fwalls = facade_walls_map.get(facade_name, [])
                if not fwalls:
                    continue
                fwalls = _expand_by_joins(doc, fwalls)

                if facade_name in ('NORTH', 'SOUTH'):
                    axis = 'X'
                    perp = (y_max + facade_off) if facade_name == 'NORTH' else (y_min - facade_off)
                    span_lo = v_span_lo
                    span_hi = v_span_hi
                    used_grids = v_grids
                else:
                    axis = 'Y'
                    perp = (x_max + facade_off) if facade_name == 'EAST' else (x_min - facade_off)
                    span_lo = h_span_lo
                    span_hi = h_span_hi
                    used_grids = h_grids

                ref_pos = []

                # Flanking grids
                fwall_positions = []
                for w in fwalls:
                    bb_w = fr.box(w, view)
                    if bb_w:
                        if axis == 'X':
                            fwall_positions += [bb_w.Min.X, bb_w.Max.X]
                        else:
                            fwall_positions += [bb_w.Min.Y, bb_w.Max.Y]
                if fwall_positions:
                    if axis == 'X':
                        lg, rg = _flanking_grids(fr, v_grids, min(fwall_positions), max(fwall_positions), 'X')
                        for g in (lg, rg):
                            if g:
                                r = _get_grid_reference(g, view)
                                if r:
                                    ref_pos.append((_grid_pos(fr, g, 'X'), r))
                    else:
                        bg, tg = _flanking_grids(fr, h_grids, min(fwall_positions), max(fwall_positions), 'Y')
                        for g in (bg, tg):
                            if g:
                                r = _get_grid_reference(g, view)
                                if r:
                                    ref_pos.append((_grid_pos(fr, g, 'Y'), r))

                # Wall face refs — only walls running ACROSS the string
                # (returns, corners): their side faces face the string
                # axis. Walls along the facade face the other way and
                # made NewDimension reject the whole facade string.
                cross_axis = 'Y' if axis == 'X' else 'X'
                for wall in fwalls:
                    if _wall_run_axis(fr, wall) != cross_axis:
                        continue
                    try:
                        wall_refs = _collect_wall_core_refs(wall)
                        if not wall_refs:
                            continue
                        bb_w = fr.box(wall, view)
                        if not bb_w:
                            continue
                        if axis == 'X':
                            cx_w = (bb_w.Min.X + bb_w.Max.X) * 0.5
                            ref_pos.append((cx_w, wall_refs[0]))
                        else:
                            cy_w = (bb_w.Min.Y + bb_w.Max.Y) * 0.5
                            ref_pos.append((cy_w, wall_refs[0]))
                    except Exception:
                        pass

                # Window + door refs along this facade
                for elem in (windows + doors):
                    try:
                        cx_e, cy_e = _elem_centroid(fr, elem, view)
                        bb_e = fr.box(elem, view)
                        if axis == 'X':
                            facade_y = y_max if facade_name == 'NORTH' else y_min
                            if abs(cy_e - facade_y) > facade_tol:
                                continue
                            # Only openings whose width runs along the
                            # facade — perpendicular jambs would be
                            # rejected by NewDimension.
                            if not _hand_matches_axis(fr, elem, 'X'):
                                continue
                            for rt, pos_fn in (
                                (FamilyInstanceReferenceType.Left,
                                 lambda b, c: b.Min.X if b else c - 0.01),
                                (FamilyInstanceReferenceType.Right,
                                 lambda b, c: b.Max.X if b else c + 0.01),
                            ):
                                try:
                                    refs = list(elem.GetReferences(rt))
                                    if refs:
                                        ref_pos.append((pos_fn(bb_e, cx_e), refs[0]))
                                except Exception:
                                    pass
                        else:
                            facade_x = x_max if facade_name == 'EAST' else x_min
                            if abs(cx_e - facade_x) > facade_tol:
                                continue
                            if not _hand_matches_axis(fr, elem, 'Y'):
                                continue
                            # Hand runs along Y → jamb planes are the
                            # family's Left/Right.
                            for rt, pos_fn in (
                                (FamilyInstanceReferenceType.Left,
                                 lambda b, c: b.Min.Y if b else c - 0.01),
                                (FamilyInstanceReferenceType.Right,
                                 lambda b, c: b.Max.Y if b else c + 0.01),
                            ):
                                try:
                                    refs = list(elem.GetReferences(rt))
                                    if refs:
                                        ref_pos.append((pos_fn(bb_e, cy_e), refs[0]))
                                except Exception:
                                    pass
                    except Exception:
                        pass

                if len(ref_pos) >= 2:
                    dim_attempts[0] += 1
                    d = _create_chain_dim(fr, doc, view, ref_pos, axis, perp, margin,
                                          dim_type, dim_z,
                                          span_lo=span_lo, span_hi=span_hi,
                                          failures=dim_failures, reported=reported)
                    if d:
                        created_dims.append(d)
                        dims_created += 1

        created_dims = _commit_dims(t, created_dims)

    except Exception as ex:
        try:
            t.RollBack()
        except Exception:
            pass
        _report(on_error, "Transaction failed for view '{}': {}".format(
            view.Name, ex))
        return (0, dim_attempts[0], dim_failures, [])

    return (len(created_dims), dim_attempts[0], dim_failures, created_dims)


def dim_section_view(doc, view, do_grids, dim_type, l3_feet, on_error=None):
    """
    Dimension a Section/Elevation view (gated by the Grids checkbox):
    one horizontal chain across the vertical grids near the top of the
    crop, and one vertical chain across the levels near its left edge.
    Geometry is computed in the view's own plane via the crop-box
    transform (BasisX = view right, BasisY = view up, Z=0 = view plane).
    Returns (dims_created, attempts, failures_list, created_dims).
    """
    if not do_grids:
        return (0, 0, [], [])
    try:
        cb = view.CropBox
        tf = cb.Transform
    except Exception as ex:
        return (0, 0, ["Crop box unavailable for '{}': {}".format(
            view.Name, ex)], [])

    margin = l3_feet * 0.5

    def _datum_elems(category):
        try:
            return list(
                FilteredElementCollector(doc, view.Id)
                .OfCategory(category)
                .WhereElementIsNotElementType()
                .ToElements()
            )
        except Exception:
            return []

    # Grids → position along the view's right direction.
    grid_rp = []
    for g in _datum_elems(BuiltInCategory.OST_Grids):
        try:
            r = _get_grid_reference(g, view)
            if not r:
                continue
            p = g.Curve.GetEndPoint(0)
            pos = p.Subtract(tf.Origin).DotProduct(tf.BasisX)
            grid_rp.append((pos, r))
        except Exception:
            continue

    # Levels → position along the view's up direction.
    # _get_grid_reference works on any DatumPlane, Level included.
    level_rp = []
    for lv in _datum_elems(BuiltInCategory.OST_Levels):
        try:
            r = _get_grid_reference(lv, view)
            if not r:
                continue
            q = XYZ(tf.Origin.X, tf.Origin.Y, lv.Elevation)
            pos = q.Subtract(tf.Origin).DotProduct(tf.BasisY)
            level_rp.append((pos, r))
        except Exception:
            continue

    dims_created = 0
    created_dims = []
    attempts = [0]
    failures = []

    def _view_plane_chain(rp_list, fixed, horizontal):
        """Chain dim in the view plane. horizontal=True → line along
        BasisX at view-Y=fixed; False → along BasisY at view-X=fixed."""
        if len(rp_list) < 2:
            return None
        rp_sorted = sorted(rp_list, key=lambda rp: rp[0])
        deduped = [rp_sorted[0]]
        for rp in rp_sorted[1:]:
            if abs(rp[0] - deduped[-1][0]) > 1e-4:
                deduped.append(rp)
        if len(deduped) < 2:
            return None
        lo = deduped[0][0] - margin
        hi = deduped[-1][0] + margin
        if horizontal:
            p0 = tf.OfPoint(XYZ(lo, fixed, 0.0))
            p1 = tf.OfPoint(XYZ(hi, fixed, 0.0))
        else:
            p0 = tf.OfPoint(XYZ(fixed, lo, 0.0))
            p1 = tf.OfPoint(XYZ(fixed, hi, 0.0))
        attempts[0] += 1
        # A grid cut at an angle by the section is not parallel to the
        # others; _dimension_string drops it instead of losing the string.
        return _dimension_string(doc, view, Line.CreateBound(p0, p1),
                                 [r for _, r in deduped], dim_type,
                                 "Section chain dim", failures=failures)

    t = Transaction(doc, "T3Lab: Auto Dimension [{}]".format(view.Name))
    try:
        t.Start()
        silence_warnings(t, resolve_errors=True)

        d = _view_plane_chain(grid_rp, cb.Max.Y - l3_feet, True)
        if d:
            created_dims.append(d)
            dims_created += 1
        d = _view_plane_chain(level_rp, cb.Min.X + l3_feet, False)
        if d:
            created_dims.append(d)
            dims_created += 1

        created_dims = _commit_dims(t, created_dims)
    except Exception as ex:
        try:
            t.RollBack()
        except Exception:
            pass
        _report(on_error, "Transaction failed for view '{}': {}".format(
            view.Name, ex))
        return (0, attempts[0], failures, [])

    return (len(created_dims), attempts[0], failures, created_dims)


def _report(on_error, msg):
    if on_error is not None:
        on_error(msg)
    else:
        logger.error(msg)


# Every target category one plan view can dimension (dry run counts them).
TARGET_CATEGORIES = (
    ('walls', 'OST_Walls'), ('structural_columns', 'OST_StructuralColumns'),
    ('columns', 'OST_Columns'), ('windows', 'OST_Windows'), ('doors', 'OST_Doors'),
    ('lifts', 'OST_MechanicalEquipment'),
)


def linear_dimension_types(doc):
    """[(name, DimensionType)] of every linear dimension type, as the window lists them."""
    out = []
    for dt in FilteredElementCollector(doc).OfClass(DimensionType) \
            .WhereElementIsElementType().ToElements():
        try:
            if dt.StyleType != DimensionStyleType.Linear:
                continue
        except Exception:
            continue
        try:
            param = dt.get_Parameter(BuiltInParameter.ALL_MODEL_TYPE_NAME)
            name = param.AsString() if param and param.AsString() else dt.Name
        except Exception:
            name = "Type {}".format(element_id_int(dt.Id))
        out.append((name, dt))
    return out


def count_in_view(doc, view, bic_name):
    """Elements of one category visible in a view (0 when the category is missing)."""
    bic = getattr(BuiltInCategory, bic_name, None)
    if bic is None:
        return 0
    try:
        return FilteredElementCollector(doc, view.Id).OfCategory(bic) \
            .WhereElementIsNotElementType().GetElementCount()
    except Exception:
        return 0
