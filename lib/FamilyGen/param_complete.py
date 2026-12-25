# -*- coding: utf-8 -*-
"""Give a family built from fixed geometry the parameters its category needs.

An imported design (FamilyGen/partdown_import.py) has exact forms but no Revit
intent. ``complete()`` adds, without an AI:

* the origin a family is placed by: centre of the footprint, base on Ref. Level;
* every required size of the category's profile (param_profiles) with its real
  value, a reference plane pair and a labelled dimension, so the size is a
  driven parameter and not loose data;
* face locks, only on main-body Extrusions with a flat face on an outer plane -
  a small part that happens to stick out furthest is left alone;
* the identity parameters every family has (Description, Model, Manufacturer ...).

Pure Python, IronPython-safe. Test: lite_guard/test_famigen_3d_build.py.
"""
from __future__ import division, unicode_literals

import copy

AXES = ('x', 'y', 'z')
# (low plane, high plane) per axis; z starts at the template's Ref. Level.
SIZE_PLANES = {'x': ('Size Left', 'Size Right'), 'y': ('Size Front', 'Size Back'),
               'z': ('Ref. Level', 'Size Top')}
MAIN_BODY = 0.5             # a form this share of the overall size may be locked
FLAT = 0.01                 # mm: a point this close to a plane lies on it
# Built-in identity parameters of every family: listed so they are never missing
# from the JSON; the builder sets the ones that carry a value.
IDENTITY = ('Description', 'Model', 'Manufacturer', 'Type Comments', 'URL')


def _box(schema, geometry):
    from FamilyGen.preview_mesh import build_preview
    model = build_preview(dict(schema, geometry=geometry))
    if model.bbox_min is None:
        return None
    return list(model.bbox_min), list(model.bbox_max)


def _sketch_axis(geom):
    for axis in AXES:
        if 'sketch_plane_' + axis in geom:
            return axis
    return 'z'


def _flat_face(geom, axis, coordinate):
    """True when the Extrusion has a planar face at `coordinate` across `axis`."""
    if axis == _sketch_axis(geom):
        return True
    index = AXES.index(axis)
    for seg in geom.get('profile') or []:
        if isinstance(seg, dict) and seg.get('type') == 'Line':
            a, b = seg.get('start'), seg.get('end')
            if (isinstance(a, list) and isinstance(b, list) and len(a) == 3 and len(b) == 3
                    and abs(a[index] - coordinate) <= FLAT and abs(b[index] - coordinate) <= FLAT):
                return True
    return False


def _unique(name, taken):
    out, k = name[:60], 2
    while out.strip().lower() in taken:
        out = '{} {}'.format(name[:56], k)
        k += 1
    return out


def complete(schema, title=None, identity=None, owners=None, recenter=True):
    """(new schema, report). `schema` is not modified.

    owners: {parameter name: part title} - a design parameter that carries a
    profile name with another value ("Width" of the table top) is renamed after
    its part, so the profile name can mean the overall size.
    report: origin_shift_mm, sizes[{parameter, axis, value, resizes[] | note}],
    renamed[{from, to}], identity[], fit (param_profiles.evaluate summary).
    """
    from FamilyGen import param_profiles
    from Intelligence.family_schema import shift_geometry
    out = copy.deepcopy(schema)
    report = {'origin_shift_mm': [0.0, 0.0, 0.0], 'sizes': [], 'renamed': [], 'identity': []}
    geometry = [g for g in out.get('geometry') or [] if isinstance(g, dict)]
    solids = [g for g in geometry if g.get('is_solid', True) is not False]
    box = _box(out, solids or geometry)
    if box is None:
        return out, report

    if recenter:
        lo, hi = box
        d = [round(-(lo[0] + hi[0]) / 2.0, 3), round(-(lo[1] + hi[1]) / 2.0, 3), round(-lo[2], 3)]
        if any(abs(v) > FLAT for v in d):
            out['geometry'] = [shift_geometry(g, d) if isinstance(g, dict) else g
                               for g in out.get('geometry') or []]
            for g in out['geometry']:                   # nested placement moves with its forms
                comp = g.get('component') if isinstance(g, dict) else None
                if isinstance(comp, dict) and isinstance(comp.get('origin'), list) \
                        and len(comp['origin']) == 3:
                    g['component'] = dict(comp, origin=[round(comp['origin'][k] + d[k], 3)
                                                        for k in range(3)])
            geometry = [g for g in out['geometry'] if isinstance(g, dict)]
            solids = [g for g in geometry if g.get('is_solid', True) is not False]
            box = _box(out, solids or geometry)
            report['origin_shift_mm'] = d
    lo, hi = box
    size = dict((axis, round(hi[i] - lo[i], 3)) for i, axis in enumerate(AXES))

    params = [p for p in out.get('parameters') or [] if isinstance(p, dict)
              and isinstance(p.get('name'), str)]
    taken = set(p['name'].strip().lower() for p in params)
    owners = owners or {}
    spec = param_profiles.profile(out.get('family_category'))
    may_drive = not out.get('dimensions') and not out.get('reference_planes')
    planes, dimensions, added, used_axes, lows = [], [], [], set(), {}
    for name, axis, _why, scope in param_profiles._entries(spec, 'required'):
        if axis in AXES:
            value, note = size[axis], None
        elif 'diameter' in name.lower():
            value, note = min(size['x'], size['y']), 'estimated from the footprint; check it'
        else:
            continue
        if value < 1.0:
            continue
        # The profile name must mean this size: move any other parameter out of the way.
        for alias in param_profiles._names(name):
            for p in params:
                if p['name'].strip().lower() != alias:
                    continue
                same = p.get('type', 'length') == 'length' and isinstance(p.get('value'), (int, float)) \
                    and abs(p['value'] - value) <= 0.5
                if same and alias == name.lower():
                    continue
                taken.discard(alias)
                owner = owners.get(p['name'])
                new = _unique('{} {}'.format(owner, p['name']) if owner else p['name'] + ' (design)',
                              taken)
                report['renamed'].append({'from': p['name'], 'to': new})
                p['name'] = new
                taken.add(new.strip().lower())
        entry = next((p for p in params if p['name'].strip().lower() == name.lower()), None)
        if entry is None:
            entry = {'name': name, 'type': 'length', 'value': value}
            added.append(entry)
            taken.add(name.lower())
        entry['value'] = value
        if scope == 'instance':
            entry['instance'] = True
        row = {'parameter': name, 'axis': axis, 'value': value}
        if note:
            row['note'] = note
        if axis in AXES and may_drive and axis not in used_axes:
            used_axes.add(axis)
            index = AXES.index(axis)
            low, high = SIZE_PLANES[axis]
            if axis == 'z' and abs(lo[index]) > FLAT:
                low = 'Size Bottom'                     # the base is not on Ref. Level
            lows[axis] = low
            if low != 'Ref. Level':
                planes.append({'name': low, 'axis': axis, 'offset': round(lo[index], 3)})
            planes.append({'name': high, 'axis': axis, 'offset': round(hi[index], 3)})
            dimensions.append({'parameter': name, 'from': low, 'to': high})
            row['resizes'] = []
        report['sizes'].append(row)
    out['parameters'] = added + params

    if planes:
        out['reference_planes'] = planes
        out['dimensions'] = dimensions
        rows = dict((r['axis'], r) for r in report['sizes'] if 'resizes' in r)
        for geom in solids:
            if geom.get('type') != 'Extrusion' or geom.get('locks'):
                continue
            own = _box(out, [geom])
            if own is None:
                continue
            locks = {}
            for axis, row in rows.items():
                index = AXES.index(axis)
                if own[1][index] - own[0][index] < MAIN_BODY * size[axis]:
                    continue
                low, high = lows[axis], SIZE_PLANES[axis][1]
                for key, plane, at, mine in ((axis + '_min', low, lo[index], own[0][index]),
                                             (axis + '_max', high, hi[index], own[1][index])):
                    if abs(mine - at) <= FLAT and _flat_face(geom, axis, at):
                        locks[key] = plane
                if locks.get(axis + '_max') and geom.get('id') not in row['resizes']:
                    row['resizes'].append(geom.get('id'))
            if locks:
                geom['locks'] = locks
        for row in rows.values():
            if not row['resizes']:
                del row['resizes']
                row['note'] = ('reference planes and a labelled dimension only: no main-body '
                               'face lies on its outer plane, so no part follows it yet')

    identity = dict(identity or {})
    identity.setdefault('Description', title or out.get('family_name'))
    for name in IDENTITY:
        value = identity.get(name)
        entry = next((p for p in out['parameters'] if p['name'].strip().lower() == name.lower()), None)
        if entry is None:
            entry = {'name': name, 'type': 'text'}
            out['parameters'].append(entry)
        if isinstance(value, str) and value.strip() and entry.get('type') == 'text':
            entry['value'] = value.strip()[:250]
        report['identity'].append(name)

    fit = param_profiles.evaluate(out)
    report['fit'] = {'category': fit['category'], 'score': fit['score'],
                     'driven': fit['driven'], 'required': fit['required']}
    return out, report
