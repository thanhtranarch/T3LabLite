# -*- coding: utf-8 -*-
"""Rules the AI edit tools in core/server.py share, so that a wrong argument or a
rolled back transaction is an error and never a "success" (review 2026-12-28).
Runs in the MCP server: IronPython 2.7 safe. Test: lite_guard/test_safe_edits.py.
"""
from Snippets._compat import committed, eid_value, elem_name, fold, make_eid

ROLLED_BACK = 'Revit rolled the change back; nothing was changed.'
_YES_NO = {'true': 1, 'yes': 1, 'false': 0, 'no': 0}


def _text(value):
    return u'{}'.format(value)


# ── transactions ────────────────────────────────────────────────────────────

def commit(transaction):
    """Commit, or raise: Revit can roll back while it processes failures."""
    if not committed(transaction):
        raise RuntimeError(ROLLED_BACK)


def abort(transaction):
    """RollBack for an except block; harmless when commit() already ended it."""
    if transaction.HasStarted() and not transaction.HasEnded():
        transaction.RollBack()


# ── parameters ──────────────────────────────────────────────────────────────

def set_value(param, value):
    """Write a value the way a person types it; raises ValueError when it does not fit.

    A length Revit cannot read is refused, never written as feet: 3000 (mm) once
    meant 3000 ft.
    """
    from Autodesk.Revit.DB import StorageType
    kind = param.StorageType
    text = _text('' if value is None else value).strip()
    if kind == StorageType.String:
        done = param.Set(_text('' if value is None else value))
    elif kind == StorageType.Double:
        try:
            done = param.SetValueString(text)
        except Exception:
            done = False
        if not done:
            raise ValueError(u'Revit could not read "{}" for "{}" (now {}). Give it in the '
                             u'project units, as in the Properties palette.'.format(
                                 text, param.Definition.Name, _shown(param)))
    elif kind == StorageType.Integer:
        done = param.Set(_YES_NO[text.lower()] if text.lower() in _YES_NO else int(float(text)))
    elif kind == StorageType.ElementId:
        done = param.Set(make_eid(int(text)))
    else:
        raise ValueError('unsupported storage type')
    if done is False:
        raise ValueError(u'Revit refused "{}" for "{}".'.format(text, param.Definition.Name))


def _shown(param):
    try:
        return param.AsValueString() or 'empty'
    except Exception:
        return 'empty'


def bind_parameter(doc, definition, binding, group_id):
    """Bind a shared parameter; True when new, False when it was there and got the
    missing categories. ReInsert replaces the whole binding: the categories already
    bound must go along, or their values are lost."""
    from Snippets import param_transfer as pt
    known, old = pt._binding_of(doc, _text(definition.GUID))
    if old is None:
        if not doc.ParameterBindings.Insert(definition, binding, group_id):
            raise RuntimeError('Revit refused the parameter binding.')
        return True
    if type(old).__name__ != type(binding).__name__:
        raise ValueError(u'"{}" is already in this project with the other binding (instance / '
                         u'type); changing it would clear its values.'.format(definition.Name))
    for category in binding.Categories:
        if not old.Categories.Contains(category):
            old.Categories.Insert(category)
    if not pt._reinsert(doc, known, old):
        raise RuntimeError('Revit refused the new categories.')
    return False


# ── levels, types, rotation ─────────────────────────────────────────────────

def pick_level(doc, wanted=None):
    """(level, None) or (None, error dict). A name that matches no single level is an
    error; no name = the level of the active view, else the lowest."""
    from Autodesk.Revit.DB import FilteredElementCollector, Level
    levels = sorted(FilteredElementCollector(doc).OfClass(Level).ToElements(),
                    key=lambda level: level.Elevation)
    if not levels:
        return None, {'error': 'No levels found in the document'}
    if wanted:
        key = fold(_text(wanted).strip())
        hits = [level for level in levels if fold(level.Name) == key] or \
            [level for level in levels if key in fold(level.Name)]
        if len(hits) == 1:
            return hits[0], None
        return None, {'error': u'{} level named "{}". Nothing was created.'.format(
                          'More than one' if hits else 'No', wanted),
                      'levels': [level.Name for level in hits or levels]}
    try:
        level = doc.ActiveView.GenLevel
        if level is not None:
            return level, None
    except Exception:
        pass                                # no active view, or a view without a level
    return levels[0], None


def pick_type(doc, element, type_name, family_name='', cache=None):
    """The type `type_name` this element can take; ValueError when none or several.

    Same family first: "600x600" is a type of many families.
    """
    from Autodesk.Revit.DB import ElementType
    now = element.GetTypeId()
    key = eid_value(now)
    if cache is not None and key in cache:
        return cache[key]
    current = doc.GetElement(now)
    family = _family(current)
    hits = []
    for type_id in element.GetValidTypes():
        kind = doc.GetElement(type_id)
        if isinstance(kind, ElementType) and elem_name(kind) == type_name and (
                not family_name or _family(kind) == family_name):
            hits.append(kind)
    if current is not None and elem_name(current) == type_name and (
            not family_name or family == family_name):
        hits = [current]                    # GetValidTypes may leave the current type out
    if len(hits) > 1:
        hits = [k for k in hits if _family(k) == family] or hits
    if not hits:
        raise ValueError(u'cannot take a type named "{}"'.format(type_name))
    if len(hits) > 1:
        raise ValueError(u'"{}" is a type of several families: {}. Give family_name.'.format(
            type_name, u', '.join(sorted(_family(k) for k in hits))))
    if cache is not None:
        cache[key] = hits[0]
    return hits[0]


def _family(kind):
    return getattr(kind, 'FamilyName', '') or ''


def rotation_centre(elements):
    """(x, y) in feet to turn elements about: the point of a single one, else the
    centre of their boxes; None when none has a place."""
    if len(elements) == 1:
        try:
            point = elements[0].Location.Point
            return point.X, point.Y
        except Exception:
            pass                            # a line-based or sketched element
    boxes = [box for box in (e.get_BoundingBox(None) for e in elements) if box is not None]
    if not boxes:
        return None
    return ((min(b.Min.X for b in boxes) + max(b.Max.X for b in boxes)) / 2.0,
            (min(b.Min.Y for b in boxes) + max(b.Max.Y for b in boxes)) / 2.0)


# ── purge ───────────────────────────────────────────────────────────────────

def unused_family_types(doc):
    """Family types nothing uses. A placed tag is no FamilyInstance and a profile is
    named only by other types, so Snippets.usage decides."""
    from Autodesk.Revit.DB import FamilySymbol, FilteredElementCollector
    from Snippets import usage
    used = usage.types_in_use(doc)
    return [s for s in FilteredElementCollector(doc).OfClass(FamilySymbol)
            if eid_value(s.Id) not in used]


def unused_view_templates(doc):
    """View templates no view and no view type names."""
    from Autodesk.Revit.DB import FilteredElementCollector, View
    from Snippets import usage
    used = usage.template_views(doc)
    return [v for v in FilteredElementCollector(doc).OfClass(View)
            if v.IsTemplate and eid_value(v.Id) not in used]


def delete_all(doc, ids):
    """Delete ids one by one inside an open transaction: (gone, [(id, reason)]).
    An id that went with an earlier one (a door with its wall) counts as gone."""
    alive = [i for i in ids if doc.GetElement(make_eid(i)) is not None]
    gone, failed = [], [(i, 'not in this model') for i in ids if i not in alive]
    for value in alive:
        try:
            if doc.GetElement(make_eid(value)) is not None:
                doc.Delete(make_eid(value))
            gone.append(value)
        except Exception as ex:
            failed.append((value, _text(ex)))
    return gone, failed
