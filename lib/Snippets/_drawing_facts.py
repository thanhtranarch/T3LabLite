# -*- coding: utf-8 -*-
"""Read one view into the plain dicts core/drawing_check.py judges: annotation
boxes, dimension strings and element / tag counts (read_view, read-only), and the
two writes the tools apply: move_annotations, set_cad_layers_hidden.

Boxes are in paper mm on the view plane (right, up). A dimension text has no
bounding box of its own in the API, so its box is estimated from the text size
and the value string ('estimated': True); tags and text notes use the view
bounding box. Tags of linked elements are not matched to their hosts.

NEEDS VERIFICATION in Revit (written against the API docs, run only on fakes:
lite_guard/test_drawing_check.py).
"""
from __future__ import division

from Autodesk.Revit import DB

from Snippets._compat import disposing, eid_value, make_eid

MM = 304.8
MAX_ELEMENTS = 5000          # annotation elements read per view
CHAR_WIDTH = 0.6             # average glyph width / text height
_PLAN = ('FloorPlan', 'CeilingPlan', 'EngineeringPlan', 'AreaPlan')


def view_kind(view):
    name = '{}'.format(view.ViewType)
    if name in _PLAN:
        return 'plan'
    if name == 'Section':
        return 'section'
    if name == 'Elevation':
        return 'elevation'
    if name in ('Detail', 'DraftingView'):
        return 'detail'
    return 'other'


class Frame(object):
    """Model point -> (x, y) paper mm on the view plane."""

    def __init__(self, view):
        self.right = view.RightDirection
        self.up = view.UpDirection
        self.scale = float(getattr(view, 'Scale', 0) or 100)
        self.k = MM / self.scale

    def xy(self, p):
        return p.DotProduct(self.right) * self.k, p.DotProduct(self.up) * self.k

    def box(self, bb):
        lo, hi = bb.Min, bb.Max
        pts = [self.xy(DB.XYZ(x, y, z)) for x in (lo.X, hi.X) for y in (lo.Y, hi.Y)
               for z in (lo.Z, hi.Z)]
        xs, ys = [p[0] for p in pts], [p[1] for p in pts]
        return (round(min(xs), 2), round(min(ys), 2), round(max(xs), 2), round(max(ys), 2))


def _cat(element):
    try:
        return eid_value(element.Category.Id)
    except Exception:
        return None


def _ref_kind(doc, ref, cats):
    try:
        e = doc.GetElement(ref.ElementId)
    except Exception:
        e = None
    if e is None:
        return 'other', None
    if isinstance(e, DB.Grid):
        return 'grid', e
    if isinstance(e, DB.Level):
        return 'level', e
    if isinstance(e, DB.Wall):
        return 'wall', e
    return cats.get(_cat(e), 'other'), e


def _tagged_ids(tag):
    """Ids of the local elements a tag reads (2022: one id, 2023+: a set)."""
    if isinstance(tag, DB.SpatialElementTag):
        room = getattr(tag, 'Room', None) or getattr(tag, 'Area', None) \
            or getattr(tag, 'Space', None)
        return [eid_value(room.Id)] if room is not None else []
    many = getattr(tag, 'GetTaggedLocalElementIds', None)
    if many is not None:
        return [eid_value(i) for i in many()]
    one = getattr(tag, 'TaggedLocalElementId', None)
    return [eid_value(one)] if one is not None else []


def _text_height_mm(doc, dim):
    try:
        p = doc.GetElement(dim.GetTypeId()).get_Parameter(DB.BuiltInParameter.TEXT_SIZE)
        return p.AsDouble() * MM
    except Exception:
        return 2.5


def _read_dimension(doc, fr, dim, cats, height):
    """(dim dict or None, [text items], [referenced elements])."""
    line = dim.Curve
    direction = getattr(line, 'Direction', None)
    if direction is None:
        return None, [], []                      # arc / radial: not a string
    along_x = abs(direction.DotProduct(fr.right)) >= abs(direction.DotProduct(fr.up))
    segs = []
    try:
        count = dim.Segments.Size
    except Exception:
        count = 0
    parts = [dim.Segments.get_Item(i) for i in range(count)] if count else [dim]
    texts, lo, hi = [], None, None
    dim_id = eid_value(dim.Id)
    for part in parts:
        try:
            value = part.Value
            value = float(value) if value is not None else None
        except Exception:
            value = None
        if value is None:
            continue
        segs.append(round(value * MM, 1))
        try:
            mid = fr.xy(part.Origin)
            a = mid[0 if along_x else 1]
            half = value * fr.k / 2.0
            lo = a - half if lo is None else min(lo, a - half)
            hi = a + half if hi is None else max(hi, a + half)
        except Exception:
            pass
        try:
            tx, ty = fr.xy(part.TextPosition)
            w = max(1, len('{}'.format(part.ValueString or ''))) * CHAR_WIDTH * height
            bw, bh = (w, height) if along_x else (height, w)
            texts.append({'id': dim_id, 'kind': 'dim_text', 'estimated': True,
                          'box': (round(tx - bw / 2.0, 2), round(ty - bh / 2.0, 2),
                                  round(tx + bw / 2.0, 2), round(ty + bh / 2.0, 2))})
        except Exception:
            pass
    refs, elements = [], []
    try:
        for ref in dim.References:
            kind, e = _ref_kind(doc, ref, cats)
            refs.append(kind)
            if e is not None:
                elements.append((kind, eid_value(e.Id)))
    except Exception:
        pass
    try:
        ox, oy = fr.xy(line.Origin)
    except Exception:
        ox, oy = 0.0, 0.0
    row = {'id': dim_id, 'axis': 'x' if along_x else 'y',
           'offset': round(oy if along_x else ox, 2),
           'span': (round(lo or 0.0, 2), round(hi or 0.0, 2)),
           'segments_model_mm': segs, 'refs': refs}
    return row, texts, elements


def _count(doc, view, cls=None, bic=None):
    col = DB.FilteredElementCollector(doc, view.Id).WhereElementIsNotElementType()
    col = col.OfClass(cls) if cls is not None else col.OfCategory(bic)
    return [e for e in col]


def read_view(doc, view):
    """(items, dims, facts) of one view for core.drawing_check.review."""
    fr = Frame(view)
    bic = DB.BuiltInCategory
    cats = {int(bic.OST_Doors): 'door', int(bic.OST_Windows): 'window',
            int(bic.OST_Columns): 'column', int(bic.OST_StructuralColumns): 'column'}
    items, dims = [], []
    tagged, dimensioned = set(), set()
    counts = {'dims': 0, 'text_notes': 0, 'tags': 0, 'spot_elevations': 0}
    truncated = False
    seen = 0
    for el in DB.FilteredElementCollector(doc, view.Id).WhereElementIsNotElementType():
        kind = None
        if isinstance(el, DB.SpotDimension):
            counts['spot_elevations'] += 1
            continue
        if isinstance(el, DB.Dimension):
            counts['dims'] += 1
            row, texts, elements = _read_dimension(doc, fr, el, cats, _text_height_mm(doc, el))
            if row is not None:
                dims.append(row)
                items.extend(texts)
                dimensioned.update(elements)
            continue
        if isinstance(el, DB.TextNote):
            kind = 'text'
            counts['text_notes'] += 1
        elif isinstance(el, (DB.IndependentTag, DB.SpatialElementTag)):
            kind = 'tag'
            counts['tags'] += 1
            try:
                tagged.update(_tagged_ids(el))
            except Exception:
                pass
        elif isinstance(el, DB.AnnotationSymbol):
            kind = 'symbol'
        if kind is None:
            continue
        seen += 1
        if seen > MAX_ELEMENTS:
            truncated = True
            continue
        try:
            bb = el.get_BoundingBox(view)
        except Exception:
            bb = None
        if bb is not None:
            items.append({'id': eid_value(el.Id), 'kind': kind, 'box': fr.box(bb)})

    def ids(elements):
        return set(eid_value(e.Id) for e in elements)

    grids, levels = ids(_count(doc, view, cls=DB.Grid)), ids(_count(doc, view, cls=DB.Level))
    doors, windows = ids(_count(doc, view, bic=bic.OST_Doors)), ids(
        _count(doc, view, bic=bic.OST_Windows))
    rooms = ids(e for e in _count(doc, view, bic=bic.OST_Rooms)
                if getattr(e, 'Area', 0) > 0)
    dim_grids = set(i for k, i in dimensioned if k == 'grid')
    dim_levels = set(i for k, i in dimensioned if k == 'level')
    counts.update({
        'grids': len(grids), 'grids_dimensioned': len(grids & dim_grids),
        'levels': len(levels), 'levels_dimensioned': len(levels & dim_levels),
        'doors': len(doors), 'doors_tagged': len(doors & tagged),
        'windows': len(windows), 'windows_tagged': len(windows & tagged),
        'rooms': len(rooms), 'rooms_tagged': len(rooms & tagged),
        'walls': len(_count(doc, view, cls=DB.Wall)),
    })
    sheet = ''
    try:
        p = view.get_Parameter(DB.BuiltInParameter.VIEWPORT_SHEET_NUMBER)
        sheet = (p.AsString() or '') if p is not None else ''
    except Exception:
        sheet = ''
    facts = {'view_kind': view_kind(view), 'scale': int(fr.scale), 'on_sheet': bool(sheet),
             'counts': counts}
    if sheet:
        facts['sheet'] = sheet
    if truncated:
        facts['truncated'] = 'only the first {} annotations were boxed'.format(MAX_ELEMENTS)
    return items, dims, facts


# ── writes (core/tools/drawing.py: tidy_annotations, hide_cad_layers) ────

def move_annotations(doc, view, moves):
    """Move elements by paper mm on the view plane, one transaction.
    moves: [{'id', 'dx_mm', 'dy_mm'}] -> (moved ids, [{'id', 'reason'}])."""
    fr = Frame(view)
    k = fr.scale / MM                           # paper mm -> model feet
    moved, skipped = [], []
    with disposing(DB.Transaction(doc, 'T3Lab: Tidy annotations')) as t:
        t.Start()
        try:
            for m in moves:
                el = doc.GetElement(make_eid(int(m['id'])))
                if el is None:
                    skipped.append({'id': m['id'], 'reason': 'no longer in the model'})
                    continue
                if getattr(el, 'Pinned', False):
                    skipped.append({'id': m['id'], 'reason': 'pinned'})
                    continue
                vec = fr.right.Multiply(m.get('dx_mm', 0.0) * k).Add(
                    fr.up.Multiply(m.get('dy_mm', 0.0) * k))
                try:
                    DB.ElementTransformUtils.MoveElement(doc, el.Id, vec)
                    moved.append(eid_value(el.Id))
                except Exception as ex:
                    skipped.append({'id': m['id'],
                                    'reason': '{}'.format(ex).splitlines()[0][:120]})
            t.Commit()
        except Exception:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            raise
    return moved, skipped


def cad_layer_categories(cad):
    """{layer name: subcategory} of a CAD import or link."""
    out = {}
    cat = getattr(cad, 'Category', None)
    if cat is None:
        return out
    for sub in cat.SubCategories:
        out[sub.Name] = sub
    return out


def set_cad_layers_hidden(doc, view, cad, names, hidden, dry_run=False):
    """Hide or show CAD layers in one view (Visibility/Graphics > Imported
    Categories); the layers stay in the file. -> rows [{'layer', 'state'}] with
    state changed | already | not_found | cannot_hide | failed."""
    subs = cad_layer_categories(cad)
    rows, todo = [], []
    for name in names:
        sub = subs.get(name)
        if sub is None:
            rows.append({'layer': name, 'state': 'not_found'})
        elif not view.CanCategoryBeHidden(sub.Id):
            rows.append({'layer': name, 'state': 'cannot_hide'})
        elif bool(view.GetCategoryHidden(sub.Id)) == bool(hidden):
            rows.append({'layer': name, 'state': 'already'})
        else:
            row = {'layer': name, 'state': 'would_change' if dry_run else 'changed'}
            rows.append(row)
            todo.append((sub, row))
    if dry_run or not todo:
        return rows
    with disposing(DB.Transaction(doc, 'T3Lab: CAD layer visibility')) as t:
        t.Start()
        try:
            for sub, row in todo:
                try:
                    view.SetCategoryHidden(sub.Id, bool(hidden))
                except Exception as ex:
                    row['state'] = 'failed'
                    row['reason'] = '{}'.format(ex).splitlines()[0][:120]
            t.Commit()
        except Exception:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            raise
    for sub, row in todo:                       # read back: a view template may refuse
        if row['state'] == 'changed' and bool(view.GetCategoryHidden(sub.Id)) != bool(hidden):
            row['state'] = 'failed'
            row['reason'] = 'the view did not take it (view template?)'
    return rows
