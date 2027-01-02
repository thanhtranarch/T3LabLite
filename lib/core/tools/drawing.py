# -*- coding: utf-8 -*-
"""Drawing quality tools as specs. Read: review_drawing (what a view lacks,
clashing and almost-aligned annotations, what each dimension string is for),
triage_cad_layers (keep / hide / ask per trade). Write: tidy_annotations (apply
the moves), hide_cad_layers (layer visibility in one view, nothing deleted).
Rules: core/drawing_check.py, core/cad_triage.py. Doc: docs/drawing-quality.md.
Test: lite_guard/test_drawing_check.py, lite_guard/test_cad_triage.py."""
from __future__ import unicode_literals

from core.tool_specs import ToolSpec
from core.tools._common import MAX_ROWS, int_ids

MAX_VIEWS = 20


def _views(doc, raw, make_eid):
    """(views, skipped) from ids; a template or a non-view is skipped with its reason."""
    ids, bad = int_ids(raw)
    views, skipped = [], [{'view': b, 'reason': 'not an id'} for b in bad]
    for i in ids:
        v = doc.GetElement(make_eid(i))
        if v is None or not hasattr(v, 'ViewType'):
            skipped.append({'view': i, 'reason': 'not a view'})
        elif getattr(v, 'IsTemplate', False):
            skipped.append({'view': i, 'reason': 'a view template'})
        else:
            views.append(v)
    return views, skipped

SUMMARY_OVER = 3        # more views than this: counts only unless detail="full"


def review_drawing(doc, args, reader=None):
    from core import drawing_check as dc
    from Snippets._compat import eid_value, elem_name, make_eid

    views, skipped = _views(doc, args.get('view_ids'), make_eid)
    if not args.get('view_ids') and doc.ActiveView is not None:
        views = [doc.ActiveView]
    if not views:
        return {'error': 'No view to review. Pass view_ids or activate a view.',
                'skipped_views': skipped[:MAX_ROWS]}
    refs, ref_skipped = _views(doc, args.get('reference_view_ids'), make_eid)
    if len(views) > MAX_VIEWS or len(refs) > MAX_VIEWS:
        return {'error': 'At most {} views and {} reference views per call.'.format(
            MAX_VIEWS, MAX_VIEWS)}
    if reader is None:
        from Snippets._drawing_facts import read_view as reader
    detail = '{}'.format(args.get('detail') or '').lower()
    if detail not in ('', 'summary', 'full'):
        return {'error': 'detail must be "summary" or "full".'}
    brief = detail == 'summary' or (not detail and len(views) > SUMMARY_OVER)
    import time
    seen, spent = {}, {'read': 0.0, 'check': 0.0}

    def read(v):
        # A view that is both reviewed and a reference is read from Revit once.
        key = eid_value(v.Id)
        if key not in seen:
            t0 = time.time()
            seen[key] = reader(doc, v)
            spent['read'] += time.time() - t0
        return seen[key]

    profile = dc.learn_profile([read(v)[2] for v in refs]) if refs else None
    out = {'views': []}
    for v in views:
        items, dims, facts = read(v)
        t0 = time.time()
        row = {'view_id': eid_value(v.Id), 'view': elem_name(v)}
        row.update(facts)
        found = dc.review(items, dims, facts, profile)
        if brief:
            # Counts and what is missing only; the lists come with detail="full".
            found = {'findings': found['findings'], 'missing': found['missing']}
        row.update(found)
        spent['check'] += time.time() - t0
        out['views'].append(row)
    # Where the time goes (read = Revit API, check = the rules): measure before tuning.
    out['timing_ms'] = {'read_revit': int(round(spent['read'] * 1000)),
                        'check': int(round(spent['check'] * 1000)), 'views_read': len(seen)}
    if profile is not None:
        out['learned_from'] = profile
    if skipped or ref_skipped:
        out['skipped_views'] = (skipped + ref_skipped)[:MAX_ROWS]
    out['detail'] = 'summary' if brief else 'full'
    if brief:
        out['next'] = 'detail="full" with the view_ids worth a closer look.'
    out['units'] = 'paper mm (move_mm, gaps); model mm = paper mm x scale'
    out['note'] = ('Dimension text boxes are estimated from text size; confirm a dim_text '
                   'overlap with export_image before moving anything.')
    return out


def triage_cad_layers(doc, args):
    from core import cad_triage as ct
    from core.tools.from_source import layer_rows, pick_cad
    from Snippets import _cad_revit as cr

    trade = '{}'.format(args.get('trade') or 'architecture').lower()
    if trade not in ct.TRADES:
        return {'error': 'trade must be one of: {}.'.format(', '.join(sorted(ct.TRADES)))}
    cad, err = pick_cad(cr.get_cad_instances(doc), args.get('cad_id'))
    if err:
        return err
    result = ct.triage(layer_rows(cr.scan_cad(doc, cad['element'])), trade)
    out = {'cad': {'id': cad['id'], 'name': cad['name']}, 'trade': trade,
           'totals': result['totals']}
    for bucket in ('keep', 'ask', 'hide'):
        out[bucket] = result[bucket][:MAX_ROWS]
        if len(result[bucket]) > MAX_ROWS:
            out[bucket + '_more'] = len(result[bucket]) - MAX_ROWS
    out['next'] = ('Nothing changed. Show the ask list to the user; hide only what they '
                   'confirm (layers stay in the file). Only curves are counted: text, '
                   'hatches and blocks without curves read as empty layers.')
    return out


def _one_view(doc, raw, make_eid):
    """(view, None) or (None, error dict): view_id, or the active view."""
    if raw in (None, ''):
        view = doc.ActiveView
        return (view, None) if view is not None else (None, {'error': 'No active view.'})
    views, skipped = _views(doc, [raw], make_eid)
    if not views:
        return None, {'error': 'view_id {}: {}.'.format(raw, skipped[0]['reason'])}
    return views[0], None


def tidy_annotations(doc, args, reader=None, mover=None):
    from core import drawing_check as dc
    from Snippets._compat import eid_value, elem_name, make_eid

    fixes = [f for f in (args.get('fix') or list(dc.FIXES))]
    bad = [f for f in fixes if f not in dc.FIXES]
    if bad or not fixes:
        return {'error': 'fix is a list of: {}.'.format(', '.join(dc.FIXES))}
    view, err = _one_view(doc, args.get('view_id'), make_eid)
    if err:
        return err
    if reader is None:
        from Snippets._drawing_facts import read_view as reader
    items, dims, facts = reader(doc, view)
    plan = dc.plan_moves(items, fixes)
    before = dc.review(items, dims, facts)['findings']
    out = {'view_id': eid_value(view.Id), 'view': elem_name(view), 'fix': fixes,
           'moves': plan['moves'][:MAX_ROWS], 'planned': len(plan['moves']),
           'before': before, 'units': 'paper mm'}
    if plan['cannot_clear']:
        out['cannot_clear'] = ('{} overlap(s) are between dimension texts: nothing here '
                               'moves those.'.format(plan['cannot_clear']))
    if args.get('dry_run'):
        out.update(dry_run=True, applied=False, overlaps_after_plan=plan['overlaps_after'])
        return out
    if not plan['moves']:
        out.update(applied=False, success=True, moved=0, note='Nothing to move.')
        return out
    if mover is None:
        from Snippets._drawing_facts import move_annotations as mover
    moved, skipped = mover(doc, view, plan['moves'])
    items, dims, facts = reader(doc, view)
    out.update(applied=bool(moved), success=bool(moved), moved=len(moved),
               element_ids=moved[:MAX_ROWS], after=dc.review(items, dims, facts)['findings'])
    if skipped:
        out['skipped'] = skipped[:MAX_ROWS]
    return out


def hide_cad_layers(doc, args, setter=None):
    from core.tools._common import names as _names
    from core.tools.from_source import pick_cad
    from Snippets._compat import eid_value, elem_name, make_eid

    layers = _names(args.get('layers'))
    if not layers:
        return {'error': 'layers: the layer names to hide or show (triage_cad_layers lists '
                         'them).'}
    view, err = _one_view(doc, args.get('view_id'), make_eid)
    if err:
        return err
    from Snippets import _cad_revit as cr
    cad, err = pick_cad(cr.get_cad_instances(doc), args.get('cad_id'))
    if err:
        return err
    if setter is None:
        from Snippets._drawing_facts import set_cad_layers_hidden as setter
    hidden = args.get('hidden') is not False
    dry = bool(args.get('dry_run'))
    rows = setter(doc, view, cad['element'], layers, hidden, dry)
    counts = {}
    for r in rows:
        counts[r['state']] = counts.get(r['state'], 0) + 1
    changed = counts.get('changed', 0)
    out = {'cad': {'id': cad['id'], 'name': cad['name']}, 'view_id': eid_value(view.Id),
           'view': elem_name(view), 'hidden': hidden, 'counts': counts,
           'layers': rows[:MAX_ROWS],
           'not_in_model_after': [r['layer'] for r in rows if r['state'] == 'failed'][:MAX_ROWS]}
    if dry:
        out.update(dry_run=True, applied=False)
    else:
        out.update(applied=changed > 0, success=not counts.get('failed'), changed=changed)
    out['note'] = ('This view only; the layers stay in the file. Undo: the same call with '
                   'hidden={}.'.format('false' if hidden else 'true'))
    return out


SPECS = [
    ToolSpec(
        'review_drawing',
        ('Review views as drawings, read-only: what is missing (dimensions, tags, sheet), '
         'annotations that overlap (with the move that clears them), text almost aligned, '
         'dimension strings too close / uneven / out of order / duplicated, and what each '
         'string is for. reference_view_ids: finished views to learn the expected tags from.'),
        review_drawing,
        properties={
            'view_ids': {'type': 'array', 'items': {'type': ['integer', 'string']},
                         'description': 'Default: active view.'},
            'reference_view_ids': {'type': 'array', 'items': {'type': ['integer', 'string']},
                                   'description': 'Accepted views.'},
            'detail': {'type': 'string', 'enum': ['summary', 'full'],
                       'description': 'summary = counts only (default over 3 views).'},
        },
        effect='read', placement=('qa', 'read'), main_thread=True,
        title_vi='Rà soát bản vẽ: thiếu thông tin, chồng lấn, căn chỉnh',
        keywords=['review drawing', 'overlap', 'align', 'chồng lấn', 'căn chữ', 'thiếu dim',
                  'thiếu tag', 'kiểm tra bản vẽ', 'hoàn thiện bản vẽ'],
        requires=('Snippets/_drawing_facts.py', 'core/drawing_check.py')),
    ToolSpec(
        'triage_cad_layers',
        ('Sort the layers of an imported or linked CAD file into keep / hide / ask for one '
         'trade, by layer name and content; unsure = ask. Read-only: nothing is hidden or '
         'deleted.'),
        triage_cad_layers,
        properties={
            'cad_id': {'type': ['integer', 'string'],
                       'description': 'Id or name.'},
            'trade': {'type': 'string',
                      'enum': ['architecture', 'structure', 'mechanical', 'plumbing',
                               'electrical', 'fire_alarm', 'fire_protection']},
        },
        effect='read', placement=('read',), main_thread=True,
        title_vi='Phân loại layer CAD: giữ, ẩn, hỏi lại',
        keywords=['dwg', 'cad', 'layer', 'clean dwg', 'dọn dwg', 'lọc layer', 'scan dwg'],
        requires=('Snippets/_cad_revit.py', 'Snippets/_cad_plan.py', 'core/cad_triage.py')),
    ToolSpec(
        'tidy_annotations',
        ('Move tags, text notes and symbols in one view so they stop overlapping and text '
         'notes share one edge (the moves review_drawing reports); dimensions are never '
         'moved. One undo. Returns the findings before and after. dry_run returns the moves.'),
        tidy_annotations,
        properties={
            'view_id': {'type': ['integer', 'string'], 'description': 'Default: active view.'},
            'fix': {'type': 'array', 'items': {'type': 'string', 'enum': ['align', 'overlaps']},
                    'description': 'Default: both.'},
            'dry_run': {'type': 'boolean'},
        },
        effect='write', placement='modify', verify=('ids',),
        title_vi='Dời tag, text hết chồng lấn và căn thẳng hàng',
        keywords=['tidy', 'overlap', 'align text', 'chồng lấn', 'căn chữ', 'dời tag',
                  'sắp xếp annotation'],
        requires=('Snippets/_drawing_facts.py', 'core/drawing_check.py')),
    ToolSpec(
        'hide_cad_layers',
        ('Hide or show layers of an imported or linked CAD file in one view (Imported '
         'Categories). The layers stay in the file; hidden=false shows them again. One undo. '
         'dry_run lists what would change.'),
        hide_cad_layers,
        properties={
            'layers': {'type': 'array', 'items': {'type': 'string'}},
            'cad_id': {'type': ['integer', 'string'], 'description': 'Id or name.'},
            'view_id': {'type': ['integer', 'string'], 'description': 'Default: active view.'},
            'hidden': {'type': 'boolean', 'description': 'Default true.'},
            'dry_run': {'type': 'boolean'},
        },
        required=['layers'], effect='write', placement='modify', verify=('self',),
        title_vi='Ẩn, hiện layer CAD trong view',
        keywords=['dwg', 'cad', 'layer', 'ẩn layer', 'hiện layer', 'hide layer', 'clean dwg'],
        requires=('Snippets/_drawing_facts.py', 'Snippets/_cad_revit.py')),
]
