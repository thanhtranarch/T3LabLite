# -*- coding: utf-8 -*-
"""Split a family into a host and nested families, one per component.

The family JSON stays flat (every form in host coordinates), so validation, the
preview and FamiGen Studio work unchanged. A form may carry
``"component": {"name", "instance", "origin": [x, y, z]}``; with top-level
``"nested": true`` the builder makes one nested family per component name and
places it once per instance, by translation only - instances of one component
are the same forms moved, never turned (an importer names a turned copy as
another component), so no instance rotation has to be right in Revit.

Pure Python, IronPython-safe. Tests: lite_guard/test_famigen_3d_build.py,
lite_guard/test_famigen_builder.py (NestedTests).
"""
from __future__ import division, unicode_literals

import copy

MAX_COMPONENTS = 60
HOSTED = ('Door', 'Window')         # hosted templates: their parts nest as Generic Model
_BAD = '\\:{}[]|;<>?`~'


def _clean(text, fallback):
    out = ''.join(' ' if c in _BAD else c for c in '{}'.format(text or '')).strip()
    return ' '.join(out.split())[:60].strip() or fallback


def _component(geom):
    comp = geom.get('component') if isinstance(geom, dict) else None
    if not isinstance(comp, dict) or not isinstance(comp.get('name'), str) or not comp['name'].strip():
        return None
    origin = comp.get('origin')
    if not (isinstance(origin, list) and len(origin) == 3
            and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in origin)):
        return None
    return comp['name'].strip(), '{}'.format(comp.get('instance') or comp['name']), origin


def _strip(geom):
    out = dict(geom)
    out.pop('component', None)
    return out


SAME_MM = 0.05
_NOT_SHAPE = ('id', 'name', 'label', 'note', 'component', 'locks', 'subcategory')


def _same_shape(a, b):
    """Equal forms, numbers within SAME_MM: one nested family can stand for both."""
    if isinstance(a, dict) and isinstance(b, dict):
        keys = set(a) | set(b)
        return all(_same_shape(a.get(k), b.get(k)) for k in keys if k not in _NOT_SHAPE)
    if isinstance(a, (list, tuple)) and isinstance(b, (list, tuple)):
        return len(a) == len(b) and all(_same_shape(x, y) for x, y in zip(a, b))
    if isinstance(a, bool) or isinstance(b, bool):
        return a is b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= SAME_MM
    return a == b


def plan(schema):
    """(host schema, components, notes). `schema` is not modified.

    components: [{'name', 'schema' (the nested family), 'at' [[x, y, z] mm],
    'flat' (its forms in host coordinates, for a fallback), 'ids'}]. Without
    ``nested: true`` or without components: (schema, [], []).
    """
    from Intelligence.family_schema import shift_geometry
    if not isinstance(schema, dict) or not schema.get('nested'):
        return schema, [], []
    source = schema                 # Tube / repeat stay as written: the builder expands them
    groups, order, keep, notes = {}, [], [], []
    for geom in source.get('geometry') or []:
        found = _component(geom)
        if found is None:
            keep.append(_strip(geom) if isinstance(geom, dict) else geom)
            continue
        name, instance, origin = found
        if name not in groups:
            if len(order) >= MAX_COMPONENTS:
                keep.append(_strip(geom))
                continue
            groups[name] = {'order': [], 'forms': {}, 'origin': {}}
            order.append(name)
        group = groups[name]
        if instance not in group['forms']:
            group['order'].append(instance)
            group['forms'][instance] = []
            group['origin'][instance] = origin
        group['forms'][instance].append(geom)
    if not order:
        return schema, [], []

    meta = dict((m['name'].strip(), m) for m in schema.get('components') or []
                if isinstance(m, dict) and isinstance(m.get('name'), str))
    category = schema.get('family_category')
    if category in HOSTED:
        category = 'Generic Model'
    host_name = _clean(schema.get('family_name'), 'Family')
    components, used = [], set()
    for name in order:
        group = groups[name]
        first = group['order'][0]

        def at_zero(instance):
            back = [-float(v) for v in group['origin'][instance]]
            return [shift_geometry(g, back) for g in group['forms'][instance]]
        shape = at_zero(first)
        at, flat, ids = [], [], []
        for instance in group['order']:
            forms = group['forms'][instance]
            if not _same_shape(at_zero(instance), shape):
                keep.extend(_strip(g) for g in forms)       # not the same part: stays in the host
                notes.append("'{}' ({}) differs from the first '{}' and stays in the host family"
                             .format(instance, name, name))
                continue
            at.append([round(float(v), 3) for v in group['origin'][instance]])
            flat.extend(_strip(g) for g in forms)
            ids.extend(g.get('id') for g in forms)
        origin = group['origin'][first]
        back = [-origin[0], -origin[1], -origin[2]]
        geometry = []
        for geom in group['forms'][first]:
            moved = _strip(shift_geometry(geom, back))
            moved.pop('locks', None)                         # host planes do not exist in there
            moved.pop('subcategory', None)
            geometry.append(moved)
        names = set(g.get('material') for g in geometry if g.get('material'))
        info = meta.get(name) or {}
        family_name = _clean('{} - {}'.format(host_name, name), name)
        k = 2
        while family_name.lower() in used:
            family_name = '{} {}'.format(_clean('{} - {}'.format(host_name, name), name)[:56], k)
            k += 1
        used.add(family_name.lower())
        nested = {'schema_version': 2, 'family_name': family_name, 'family_category': category,
                  'materials': [copy.deepcopy(m) for m in schema.get('materials') or []
                                if isinstance(m, dict) and m.get('name') in names],
                  'parameters': copy.deepcopy([p for p in info.get('parameters') or []
                                               if isinstance(p, dict)]),
                  'geometry': geometry}
        if info.get('shared', True):
            nested['shared_family'] = True
        try:
            from FamilyGen import param_complete
            nested, _report = param_complete.complete(
                nested, title=info.get('description') or name, identity=info.get('identity'),
                recenter=False)
        except Exception as ex:                             # sizes are an extra, never a blocker
            notes.append("'{}': sizes not added ({})".format(name, ex))
        components.append({'name': name, 'schema': nested, 'at': at, 'flat': flat, 'ids': ids})

    host = dict((k, copy.deepcopy(v)) for k, v in schema.items()
                if k not in ('geometry', 'components', 'nested'))
    host['geometry'] = keep
    return host, components, notes
