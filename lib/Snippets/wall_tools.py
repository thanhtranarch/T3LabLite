# -*- coding: utf-8 -*-
"""Wall Adjust Base (re-host to a level, same 3D position) and Wall Cut Profile
(openings where ducts, pipes, trays, beams or columns cross walls).

Revit side of GUI/WallAdjustBaseDialog.py, GUI/WallCutProfileDialog.py and the
rehost_to_level / cut_wall_openings tools (core/tools/model.py). Revit is
imported inside functions (IronPython 2.7 server, tests without Revit).
Test: lite_guard/test_tools_model_domain.py.
"""
from Snippets._compat import committed, eid_value, level_z
from Snippets.revit_handlers import silence_warnings      # also used as wall_tools.silence_warnings


def bic_int(name):
    """int of BuiltInCategory.<name>, None when this release lacks it."""
    from Autodesk.Revit.DB import BuiltInCategory
    member = getattr(BuiltInCategory, name, None)
    return int(member) if member is not None else None


def category_int(element):
    try:
        return eid_value(element.Category.Id)
    except Exception:
        return None


# ── Wall Adjust Base ────────────────────────────────────────────────────────

def level_params(elem, adjust_base=True):
    """(level BuiltInParameter, offset BuiltInParameter) that place `elem`, or None."""
    from Autodesk.Revit.DB import (BuiltInCategory, BuiltInParameter, FamilyInstance,
                                   Floor, Wall)
    if isinstance(elem, Wall):
        return ((BuiltInParameter.WALL_BASE_CONSTRAINT if adjust_base else BuiltInParameter.WALL_HEIGHT_TYPE),
                (BuiltInParameter.WALL_BASE_OFFSET if adjust_base else BuiltInParameter.WALL_TOP_OFFSET))
    if isinstance(elem, Floor):
        if not adjust_base:                 # one level only: no top to move
            return None
        return BuiltInParameter.LEVEL_PARAM, BuiltInParameter.FLOOR_HEIGHTABOVELEVEL_PARAM
    if isinstance(elem, FamilyInstance) and elem.Category:
        cat_id = eid_value(elem.Category.Id)
        if cat_id in (BuiltInCategory.OST_StructuralColumns.value__, BuiltInCategory.OST_Columns.value__):
            return ((BuiltInParameter.FAMILY_BASE_LEVEL_PARAM if adjust_base else BuiltInParameter.FAMILY_TOP_LEVEL_PARAM),
                    (BuiltInParameter.FAMILY_BASE_LEVEL_OFFSET_PARAM if adjust_base
                     else BuiltInParameter.FAMILY_TOP_LEVEL_OFFSET_PARAM))
        if cat_id == BuiltInCategory.OST_StructuralFraming.value__ and adjust_base:
            return BuiltInParameter.INSTANCE_REFERENCE_LEVEL_PARAM, BuiltInParameter.STRUCTURAL_BEAM_END0_ELEVATION
    return None


def plan_rehost(doc, elem, new_level, adjust_base=True):
    """{'p_lvl', 'p_off', 'old_level', 'old_offset', 'new_offset'} for moving
    `elem`'s base (or top) to `new_level` at the same elevation, or
    {'reason': ...} when it cannot be done. Reads only."""
    from Autodesk.Revit.DB import Level
    params = level_params(elem, adjust_base)
    if params is None:
        return {'reason': 'not a wall, floor, column or beam' if adjust_base else
                'has no top level (only walls and columns do)'}
    p_lvl = elem.get_Parameter(params[0])
    p_off = elem.get_Parameter(params[1])
    if not p_lvl or not p_off or p_lvl.IsReadOnly or p_off.IsReadOnly:
        return {'reason': 'level or offset parameter missing or read-only'}
    old_lvl_id = p_lvl.AsElementId()
    if eid_value(old_lvl_id) < 0:
        return {'reason': 'top is unconnected' if not adjust_base else 'no level'}
    old_level = doc.GetElement(old_lvl_id)
    if not old_level or not isinstance(old_level, Level):
        return {'reason': 'no level'}
    old_offset = p_off.AsDouble()
    actual_elevation = level_z(old_level) + old_offset
    return {'p_lvl': p_lvl, 'p_off': p_off, 'old_level': old_level, 'old_offset': old_offset,
            'new_offset': actual_elevation - level_z(new_level)}


def _beam_end1(elem, plan):
    """(END1 offset parameter, its elevation) of a beam being rehosted, else None."""
    from Autodesk.Revit.DB import BuiltInCategory, FamilyInstance, BuiltInParameter
    try:
        if not (isinstance(elem, FamilyInstance) and elem.Category is not None and
                eid_value(elem.Category.Id) == BuiltInCategory.OST_StructuralFraming.value__):
            return None
        p = elem.get_Parameter(BuiltInParameter.STRUCTURAL_BEAM_END1_ELEVATION)
        if p is None or p.IsReadOnly:
            return None
        return p, level_z(plan['old_level']) + p.AsDouble()
    except Exception:
        return None


def adjust_element(doc, elem, new_level, adjust_base=True):
    """Re-host elem's base (or top) on new_level keeping its elevation; True when set.
    Call inside an open Transaction."""
    try:
        plan = plan_rehost(doc, elem, new_level, adjust_base)
        if 'reason' in plan:
            return False
        end1 = _beam_end1(elem, plan)
        steps = [(plan['p_lvl'], plan['old_level'].Id, new_level.Id),
                 (plan['p_off'], plan['old_offset'], plan['new_offset'])]
        if end1 is not None:
            # A beam has two end offsets from its reference level: keep the end too.
            steps.append((end1[0], end1[1] - level_z(plan['old_level']),
                          end1[1] - level_z(new_level)))
    except Exception:
        return False
    for i, (param, _old, new) in enumerate(steps):
        try:
            done = param.Set(new) is not False
        except Exception:
            done = False
        if not done:
            # Level without offset = a moved element: put back what was set.
            for back, old, _new in steps[:i]:
                try:
                    back.Set(old)
                except Exception:
                    pass
            return False
    return True


# ── Wall Cut Profile ────────────────────────────────────────────────────────

# Tool key -> (label in the window, BuiltInCategory name).
CUT_CATEGORIES = (
    ('ducts', 'Ducts', 'OST_DuctCurves'),
    ('pipes', 'Pipes', 'OST_PipeCurves'),
    ('cable_trays', 'Cable Trays', 'OST_CableTray'),
    ('structural_framing', 'Structural Framing', 'OST_StructuralFraming'),
    ('columns', 'Columns', 'OST_Columns'),
)
METHOD_FAMILY = "Place Opening Family"
METHOD_OPENING = "Wall Opening"
OPENING_WORDS = ("opening", "void", "cutout", "penetration", "sleeve")


def categories(keys):
    """[(label, BuiltInCategory)] for tool keys, in CUT_CATEGORIES order."""
    from Autodesk.Revit.DB import BuiltInCategory
    keys = set(keys)
    out = [(label, getattr(BuiltInCategory, bic)) for key, label, bic in CUT_CATEGORIES
           if key in keys]
    if 'columns' in keys:                   # one tick covers both kinds of column
        out.append(('Columns', BuiltInCategory.OST_StructuralColumns))
    return out


def is_cut_wall(elem):
    """Basic or curtain-free wall with a location curve (the window's wall filter)."""
    from Autodesk.Revit.DB import Wall, WallKind
    if not isinstance(elem, Wall):
        return False
    if elem.WallType and elem.WallType.Kind in (WallKind.Curtain, WallKind.Stacked):
        return False
    loc = elem.Location
    return loc is not None and hasattr(loc, 'Curve') and loc.Curve is not None


def opening_symbols(doc):
    """Wall-hosted or opening-like family types (Generic Models, Windows, Doors), unique."""
    from Autodesk.Revit.DB import (BuiltInCategory, BuiltInParameter,
                                   FilteredElementCollector, FamilySymbol)
    results = []
    cats = [
        BuiltInCategory.OST_GenericModel,
        BuiltInCategory.OST_Windows,
        BuiltInCategory.OST_Doors,
    ]
    for bic in cats:
        try:
            coll = FilteredElementCollector(doc).OfCategory(bic).OfClass(FamilySymbol)
            for sym in coll:
                fam = sym.Family
                if not fam:
                    continue
                p = fam.get_Parameter(BuiltInParameter.FAMILY_HOSTING_BEHAVIOR)
                if p and p.AsInteger() == 1:
                    results.append(sym)
                elif any(kw in fam.Name.lower() for kw in OPENING_WORDS):
                    results.append(sym)
        except Exception:
            pass
    seen, unique = set(), []
    for sym in results:
        sid = eid_value(sym.Id)
        if sid not in seen:
            seen.add(sid)
            unique.append(sym)
    return unique


def symbol_label(symbol):
    """'Family : Type' as the window lists opening families."""
    from Autodesk.Revit.DB import BuiltInParameter
    try:
        fam_name = symbol.Family.Name
    except Exception:
        fam_name = "Unknown"
    try:
        p = symbol.get_Parameter(BuiltInParameter.ALL_MODEL_TYPE_NAME)
        type_name = p.AsString() if p else symbol.Name
    except Exception:
        type_name = symbol.Name
    return "{} : {}".format(fam_name, type_name)


def _xyz(p):
    return (p.X, p.Y, p.Z)


def _dot(a, b):
    return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]


def _along(a, b, t):
    return tuple(a[i] + (b[i] - a[i]) * t for i in range(3))


def _length(elem, *names):
    """First of the BuiltInParameters `names` holding a length > 0, else None."""
    from Autodesk.Revit.DB import BuiltInParameter
    for name in names:
        try:
            value = elem.get_Parameter(getattr(BuiltInParameter, name)).AsDouble()
        except Exception:
            continue
        if value > 0:
            return value
    return None


def _axis(elem, bb):
    """[points] along the element, centred in its box; vertical through the box without a
    location curve (columns). A beam's location line may run along its top or side."""
    lo, hi = _xyz(bb.Min), _xyz(bb.Max)
    mid = _along(lo, hi, 0.5)
    curve = getattr(getattr(elem, 'Location', None), 'Curve', None)
    if curve is None:
        return [(mid[0], mid[1], lo[2]), (mid[0], mid[1], hi[2])]
    pts = [_xyz(p) for p in curve.Tessellate()]
    if len(pts) == 2:
        off = tuple(mid[i] - (pts[0][i] + pts[1][i]) * 0.5 for i in range(3))
        pts = [tuple(p[i] + off[i] for i in range(3)) for p in pts]
    return pts


def _section(elem, bb, pts):
    """((width direction, width), (height direction, height)) across the axis."""
    size = tuple(abs(h - l) for l, h in zip(_xyz(bb.Min), _xyz(bb.Max)))
    run = tuple(b - a for a, b in zip(pts[0], pts[-1]))
    total = _dot(run, run) ** 0.5 or 1.0
    t = tuple(c / total for c in run)
    flat = (t[0] ** 2 + t[1] ** 2) ** 0.5
    if flat < 0.05:                                        # vertical: the box is the section
        return ((1.0, 0.0, 0.0), size[0]), ((0.0, 1.0, 0.0), size[1])
    side = (-t[1] / flat, t[0] / flat, 0.0)
    up = (-t[2] * side[1], t[2] * side[0], flat)
    round_ = _length(elem, 'RBS_PIPE_OUTER_DIAMETER', 'RBS_CURVE_DIAMETER_PARAM')
    width = round_ or _length(elem, 'RBS_CURVE_WIDTH_PARAM', 'RBS_CABLETRAY_WIDTH_PARAM')
    height = round_ or _length(elem, 'RBS_CURVE_HEIGHT_PARAM', 'RBS_CABLETRAY_HEIGHT_PARAM')
    if width and height:
        lag = 2.0 * (_length(elem, 'RBS_REFERENCE_INSULATION_THICKNESS') or 0.0)
        return (side, width + lag), (up, height + lag)
    # No size parameters (beams): what the box has left after the run along the axis.
    height = max(0.0, (size[2] - abs(run[2])) / flat)
    i = 0 if abs(side[0]) >= abs(side[1]) else 1
    width = max(0.0, (size[i] - abs(run[i]) - abs(up[i]) * height) / abs(side[i]))
    return (side, width), (up, height)


def walls_box(walls, offset_ft=0.0):
    """((min), (max)) around all the walls, a foot + the clearance wider; None without any box."""
    margin = 1.0 + offset_ft
    boxes = [bb for bb in (w.get_BoundingBox(None) for w in walls) if bb]
    if not boxes:
        return None
    return (tuple(min(_xyz(b.Min)[i] for b in boxes) - margin for i in range(3)),
            tuple(max(_xyz(b.Max)[i] for b in boxes) + margin for i in range(3)))


def _box_of(points):
    return (tuple(min(p[i] for p in points) for i in range(3)),
            tuple(max(p[i] for p in points) for i in range(3)))


def _apart(a, b):
    return any(a[1][i] < b[0][i] or b[1][i] < a[0][i] for i in range(3))


def collect_cutters(sources, categories, within=None):
    """The cutting elements as axis + cross-section, in this model's coordinates.
    sources: [(document, transform or None)]; categories: [(label, BuiltInCategory)];
    within: walls_box(), elements outside it are left out."""
    from Autodesk.Revit.DB import FilteredElementCollector, XYZ

    def moved(transform, method, v):
        return v if transform is None else _xyz(getattr(transform, method)(XYZ(*v)))

    cutters = []
    for src_doc, transform in sources:
        area = within
        if within is not None and transform is not None:      # the box in the link's coordinates
            back = transform.Inverse
            area = _box_of([_xyz(back.OfPoint(XYZ(within[i][0], within[j][1], within[k][2])))
                            for i in (0, 1) for j in (0, 1) for k in (0, 1)])
        for cat_name, bic in categories:
            for el in FilteredElementCollector(src_doc).OfCategory(
                    bic).WhereElementIsNotElementType():
                try:
                    bb = el.get_BoundingBox(None)
                    if not bb or (area and _apart(area, (_xyz(bb.Min), _xyz(bb.Max)))):
                        continue
                    pts = _axis(el, bb)
                    cutters.append({
                        'elem': el,
                        'cat': cat_name,
                        'axis': [moved(transform, 'OfPoint', p) for p in pts],
                        'section': [(moved(transform, 'OfVector', d), size)
                                    for d, size in _section(el, bb, pts)],
                    })
                except Exception:
                    continue
    return cutters


def _clip(a, b, ranges):
    """(t0, t1) of the part of a-b inside every (direction, low, high) slab, else None."""
    t0, t1 = 0.0, 1.0
    for direction, low, high in ranges:
        pa, pb = _dot(a, direction), _dot(b, direction)
        if abs(pb - pa) < 1e-9:
            if not low <= pa <= high:
                return None
            continue
        ta, tb = sorted(((low - pa) / (pb - pa), (high - pa) / (pb - pa)))
        t0, t1 = max(t0, ta), min(t1, tb)
        if t0 > t1:
            return None
    return t0, t1


def _wall_segments(wall):
    """[(start, u, n, length)] of the wall's centre line; an arc wall gives chords."""
    pts = [_xyz(p) for p in wall.Location.Curve.Tessellate()]
    out = []
    for a, b in zip(pts, pts[1:]):
        length = ((b[0] - a[0]) ** 2 + (b[1] - a[1]) ** 2) ** 0.5
        if length > 1e-6:
            u = ((b[0] - a[0]) / length, (b[1] - a[1]) / length, 0.0)
            out.append((a, u, (-u[1], u[0], 0.0), length))
    return out


def _crossing(segment, half, z_range, cutter, offset_ft):
    """{'point', 'u', 'width', 'height'} where the cutter goes through this wall segment,
    or lies in it; None when it misses or only ends in the wall (a beam bearing on it)."""
    start, u, n, length = segment
    s0, d0 = _dot(start, u), _dot(start, n)
    limits = [(u, s0, s0 + length), ((0.0, 0.0, 1.0), z_range[0], z_range[1])]
    axis = cutter['axis']
    middle = _along(axis[0], axis[-1], 0.5) if len(axis) == 2 else axis[len(axis) // 2]
    inside = (abs(_dot(middle, n) - d0) <= half + offset_ft and
              all(low <= _dot(middle, d) <= high for d, low, high in limits))
    for a, b in zip(axis, axis[1:]):
        da, db = _dot(a, n) - d0, _dot(b, n) - d0
        through = min(da, db) <= -half * 0.98 and max(da, db) >= half * 0.98
        if not (through or inside):
            continue
        slab = half if through else half + offset_ft
        cut = _clip(a, b, [(n, d0 - slab, d0 + slab)] + limits)
        if cut is None:
            continue
        p, q = _along(a, b, cut[0]), _along(a, b, cut[1])
        run = tuple(y - x for x, y in zip(a, b))
        total = _dot(run, run) ** 0.5
        slope = _dot(run, n) / total if total else 0.0
        size = [abs(_dot(q, u) - _dot(p, u)), abs(q[2] - p[2])]
        for direction, extent in cutter['section']:
            face = direction
            if through and abs(slope) > 0.1:      # the section as it shows on the wall face
                k = _dot(direction, n) / slope
                face = tuple(direction[i] - run[i] / total * k for i in range(3))
            size[0] += abs(_dot(face, u)) * extent
            size[1] += abs(face[2]) * extent
        return {'point': _along(p, q, 0.5), 'u': u, 'width': size[0], 'height': size[1]}
    return None


def find_hits(walls, cutters, offset_ft, progress=None):
    """[(wall, cutter)] for every place a cutter crosses a wall. The cutter dict is a copy
    with 'point' (x, y, z), 'u' (wall direction), 'width' and 'height' of the crossing,
    in feet and without the clearance. progress(index) before each wall; False stops: None."""
    hits = []
    boxes = [_box_of(item['axis']) for item in cutters]
    for index, w in enumerate(walls):
        if progress is not None and not progress(index):
            return None
        w_bb = w.get_BoundingBox(None)
        if not w_bb:
            continue
        half = w.Width * 0.5
        z_range = (w_bb.Min.Z, w_bb.Max.Z)
        segments = _wall_segments(w)
        if not segments:
            continue
        # _crossing only looks at the cutter's axis inside the wall: skip axes that miss its box.
        ends = [p for start, u, _n, length in segments for p in (start, _along(
            start, tuple(start[i] + u[i] for i in range(3)), length))]
        reach = half + offset_ft + 0.01
        (x0, y0, _), (x1, y1, _) = _box_of(ends)
        box = ((x0 - reach, y0 - reach, z_range[0]), (x1 + reach, y1 + reach, z_range[1]))
        for item, item_box in zip(cutters, boxes):
            if _apart(box, item_box):
                continue
            found = []
            for segment in segments:
                hit = _crossing(segment, half, z_range, item, offset_ft)
                # Chords of an arc wall meet: one crossing near a joint shows up in both.
                if hit and not any(
                        sum((hit['point'][i] - f['point'][i]) ** 2 for i in range(3)) ** 0.5
                        < max(hit['width'], w.Width) for f in found):
                    found.append(hit)
            hits.extend((w, dict(item, **hit)) for hit in found)
    return hits


def _holes(doc, wall, symbol):
    """[(centre, half width, half height)] of what already cuts the wall: wall openings,
    doors, windows, opening families. Half sizes 0 when they cannot be read."""
    from Autodesk.Revit.DB import BuiltInCategory, Opening
    out = []
    openings = set(int(getattr(BuiltInCategory, n)) for n in ('OST_Doors', 'OST_Windows'))
    chosen = eid_value(symbol.Family.Id) if symbol is not None else None
    for eid in wall.FindInserts(True, False, False, True):
        elem = doc.GetElement(eid)
        try:
            if isinstance(elem, Opening):
                a, b = [_xyz(p) for p in list(elem.BoundaryRect)[:2]]
                flat = ((b[0] - a[0]) ** 2 + (b[1] - a[1]) ** 2) ** 0.5
                out.append((_along(a, b, 0.5), flat * 0.5, abs(b[2] - a[2]) * 0.5))
                continue
            family = elem.Symbol.Family
            if not (eid_value(elem.Category.Id) in openings or eid_value(family.Id) == chosen
                    or any(k in family.Name.lower() for k in OPENING_WORDS)):
                continue                    # a socket or a light on the wall cuts nothing
            bb = elem.get_BoundingBox(None)
            lo, hi = (_xyz(bb.Min), _xyz(bb.Max)) if bb else (_xyz(elem.Location.Point),) * 2
            u = _wall_segments(wall)[0][1]
            i = 0 if abs(u[0]) >= abs(u[1]) else 1
            wide = (hi[i] - lo[i] - wall.Width * abs(u[1 - i])) / abs(u[i])   # as in _section
            out.append((_along(lo, hi, 0.5), max(0.0, wide) * 0.5, (hi[2] - lo[2]) * 0.5))
        except Exception:
            continue
    return out


def split_cut(doc, hits, symbol=None):
    """(hits still to cut, [hits whose centre is in an existing hole], number of those where
    the hole is smaller than the crossing). A second run must not stack openings."""
    todo, cut, small, holes = [], [], 0, {}
    for w, hit in hits:
        key = eid_value(w.Id)
        if key not in holes:
            try:
                holes[key] = _holes(doc, w, symbol)
            except Exception:
                holes[key] = []
        point, found = hit['point'], None
        for centre, half_w, half_h in holes[key]:
            along = abs(_dot(tuple(point[i] - centre[i] for i in range(3)), hit['u']))
            up = abs(point[2] - centre[2])
            # A hole of unknown size counts when it sits inside the crossing.
            if along <= (half_w or hit['width'] * 0.5) and up <= (half_h or hit['height'] * 0.5):
                found = (half_w, half_h, along, up)
                break
        if found is None:
            todo.append((w, hit))
            continue
        cut.append((w, hit))
        half_w, half_h, along, up = found
        if half_w and half_h and (along + hit['width'] * 0.5 > half_w + 0.01
                                  or up + hit['height'] * 0.5 > half_h + 0.01):
            small += 1
    return todo, cut, small


def execute_openings(doc, walls, sources, categories, method, offset_ft, symbol,
                     created_ids=None, hits=None, unsized_ids=None):
    """Cut walls where cutting elements cross them; one Transaction.
    Returns (created, errors); created_ids (list) receives the new element ids;
    hits = find_hits() result already computed for a preview; unsized_ids (list) receives the
    openings whose family has no writable Width / Height, left at the family's own size."""
    from Autodesk.Revit.DB import Transaction, XYZ
    from Autodesk.Revit.DB.Structure import StructuralType
    created = 0
    errors = 0
    if hits is None:
        hits = find_hits(walls, collect_cutters(sources, categories, walls_box(walls, offset_ft)),
                         offset_ft)
        hits = split_cut(doc, hits, symbol)[0]
    new_ids, unsized = [], []

    t = Transaction(doc, "T3Lab: Wall Cut Profile")
    t.Start()
    silence_warnings(t)            # after Start, as every other T3Lab transaction
    try:
        if symbol and not symbol.IsActive:
            symbol.Activate()
            doc.Regenerate()

        for w, item in hits:
            x, y, z = item['point']
            width = item['width'] + offset_ft * 2
            height = item['height'] + offset_ft * 2
            try:
                if symbol and METHOD_FAMILY in method:
                    inst = doc.Create.NewFamilyInstance(XYZ(x, y, z), symbol, w, StructuralType.NonStructural)
                    for p_name, val in [("Width", width), ("Height", height)]:
                        p = inst.LookupParameter(p_name)
                        if p and not p.IsReadOnly:
                            p.Set(val)
                        elif eid_value(inst.Id) not in unsized:
                            unsized.append(eid_value(inst.Id))
                    new_ids.append(eid_value(inst.Id))
                    created += 1
                elif METHOD_OPENING in method:
                    dx, dy = item['u'][0] * width * 0.5, item['u'][1] * width * 0.5
                    p0 = XYZ(x - dx, y - dy, z - height * 0.5)
                    p1 = XYZ(x + dx, y + dy, z + height * 0.5)
                    opening = doc.Create.NewOpening(w, p0, p1)
                    if opening is not None:
                        new_ids.append(eid_value(opening.Id))
                        created += 1
                    else:
                        errors += 1
            except Exception:
                errors += 1

        if not committed(t):
            return 0, errors + len(new_ids)
    except Exception:
        try:
            t.RollBack()
        except Exception:
            pass
        # Rolled back: nothing from this run is left in the model.
        return 0, errors + 1

    if created_ids is not None:
        created_ids.extend(new_ids)
    if unsized_ids is not None:
        unsized_ids.extend(unsized)
    return created, errors
