# -*- coding: utf-8 -*-
"""Family tools as specs: transfer_families (Family Transfer window, headless; test
dev/test_tools_standards_domain.py) and famigen_import_3d_build (a Claude 3D Builds
design -> FamiGen proposal; docs/famigen-3d-builds.md, test dev/test_famigen_3d_build.py)."""
from __future__ import unicode_literals

import os

from core.tool_specs import ToolSpec
from core.tools._common import MAX_ROWS, names as _names, norm as _norm
from core.tools.views import match_documents


def pick_families(families, family_names, type_names):
    """([(FamilyInfo, [type names])], families not found, types not found).
    No type_names = every type of each family."""
    by_name = {}
    for f in families:
        by_name.setdefault(_norm(f.name), []).append(f)
    wanted = set(_norm(t) for t in type_names)
    selections, missing = [], []
    for n in family_names:
        hits = by_name.get(_norm(n))
        if not hits:
            missing.append(n)
            continue
        for f in hits:
            if f in [s[0] for s in selections]:
                continue
            selections.append((f, [t for t in f.type_names if not wanted or _norm(t) in wanted]))
    found = set(_norm(t) for _f, types in selections for t in types)
    return selections, missing, [t for t in type_names if _norm(t) not in found]


def plan_rows(actions):
    """{'copy': [...], 'overwrite': [...], 'skip': [...]} as 'Family (types)' / 'Family: reason'."""
    out = {'copy': [], 'overwrite': [], 'skip': []}
    for a in actions:
        if a.kind == 'skip':
            out['skip'].append('{}: {}'.format(a.family.name, a.reason))
        else:
            out.setdefault(a.kind, []).append('{} ({})'.format(a.family.name, ', '.join(a.types)))
    return dict((k, v[:MAX_ROWS]) for k, v in out.items())


def lost_after(title, actions, results, index_after):
    """'Doc: Family[: Type]' for every family / type reported ok but not in the target."""
    wanted = dict((a.family.name, a.types) for a in actions if a.kind != 'skip')
    lost = []
    for r in results or []:
        if r.status != 'ok':
            continue
        have = index_after.get(r.family)
        if have is None:
            lost.append('{}: {}'.format(title, r.family))
            continue
        lost += ['{}: {}: {}'.format(title, r.family, t) for t in wanted.get(r.family, [])
                 if t not in have]
    return lost


def _run_plans(ft, src_doc, plans, overwrite_values):
    """[(target doc, [Result], error text or None)], one undo step per target.
    family_transfer.execute_plans when it exists; T3Lab Lite's family_transfer
    has only execute_plan, which raises when a whole target was rolled back."""
    many = getattr(ft, 'execute_plans', None)
    if many is not None:
        return many(src_doc, plans, overwrite_values=overwrite_values)
    out = []
    for dst, actions in plans:
        try:
            out.append((dst, ft.execute_plan(src_doc, dst, actions,
                                             overwrite_values=overwrite_values), None))
        except Exception as ex:
            text = '{}'.format(getattr(ex, 'Message', None) or ex).strip()
            out.append((dst, [], text.splitlines()[0] if text else ex.__class__.__name__))
    return out


def transfer_families(doc, args):
    from Snippets import family_transfer as ft
    try:
        from Snippets import doc_transfer as dt
    except ImportError:         # T3Lab Lite: sources and targets live in family_transfer
        dt = ft

    mode = '{}'.format(args.get('mode') or ft.SKIP).lower()
    if mode not in ft.CONFLICT_MODES:
        return {'error': 'mode must be skip, add or overwrite.'}
    family_names = _names(args.get('family_names'))
    if not family_names:
        return {'error': 'Name the families to copy in family_names.'}
    projects = dt.open_projects(doc.Application)
    sources = dt.list_sources(projects)
    src_title = args.get('source_document') or doc.Title
    src, _missing = match_documents([src_title], sources, lambda e: e.doc.Title)
    if not src:
        return {'error': 'Source "{}" is not an open project or a loaded link.'.format(src_title),
                'sources': [e.label for e in sources]}
    src_doc = src[0].doc
    targets, missing = match_documents(_names(args.get('target_documents')), projects)
    targets = [t for t in targets if not dt.same_doc(t, src_doc)]
    if missing or not targets:
        return {'error': 'Target project(s) not open: {}.'.format(', '.join(missing) or
                                                                  'none other than the source'),
                'open_projects': [p.Title for p in projects if not dt.same_doc(p, src_doc)]}
    selections, no_family, no_type = pick_families(
        ft.collect_families(src_doc), family_names, _names(args.get('type_names')))
    if no_family or no_type:
        return {'error': 'Not in "{}": {}.'.format(src_doc.Title, ', '.join(
                    ['family ' + n for n in no_family] + ['type ' + n for n in no_type])),
                'hint': 'Family and type names are exact (case-insensitive).'}
    plans = [(t, ft.plan_transfer(selections, ft.target_index(t), mode)) for t in targets]
    out = {'source': src_doc.Title, 'mode': mode, 'families': len(selections)}
    if args.get('dry_run'):
        out.update(dry_run=True, applied=False,
                   plans=[dict(plan_rows(actions), document=t.Title) for t, actions in plans])
        return out

    rows, missing_after = [], []
    actions_of = dict((id(t), actions) for t, actions in plans)
    for dst, results, error in _run_plans(ft, src_doc, plans,
                                          bool(args.get('overwrite_values'))):
        row = {'document': dst.Title, 'summary': ft.summarize(results or [])}
        if error:
            row['error'] = '{} All changes to this project were undone.'.format(error)
        failed = [{'family': r.family, 'detail': r.detail} for r in results or []
                  if r.status == 'failed']
        if failed:
            row['failed'] = failed[:MAX_ROWS]
        if results:
            missing_after += lost_after(dst.Title, actions_of.get(id(dst), []), results,
                                        ft.target_index(dst))
        rows.append(row)
    ok = sum(r['summary'].get('ok', 0) for r in rows)
    out.update(success=ok > 0 or all(not r.get('error') and not r.get('failed') for r in rows),
               applied=True, transferred=ok, targets=rows)
    if missing_after:
        out['not_in_model_after'] = missing_after[:MAX_ROWS]
    return out


MAX_REPORT_ROWS = 25
MAX_DESIGN_CHARS = 400000       # a design larger than this is not kept with its proposal
# Arguments that decide the conversion: kept with the proposal, reused on a re-import.
DESIGN_ARGS = ('main', 'category', 'family_name', 'min_feature_mm', 'nested', 'identity',
               'complete_parameters', 'values')
_PROBLEM_KEYS = ('unconverted', 'simplified', 'void_conflicts', 'warnings', 'size_check')


def _stored_design(args):
    """(args with the stored files and options under the new ones, was_patched) or an error dict."""
    from FamilyGen.proposals import ProposalStore
    record = ProposalStore().load(args.get('proposal_id'))
    design = record.get('design') if isinstance(record, dict) else None
    if not isinstance(design, dict) or not isinstance(design.get('files'), dict):
        return {'success': False, 'error': (
            'This proposal_id has no stored 3D Builds design (unknown, older than this '
            'feature, or not an import). Pass files.')}
    merged = dict(design.get('args') or {})
    values = dict(merged.get('values') or {})
    values.update(args.get('values') if isinstance(args.get('values'), dict) else {})
    merged.update(dict((k, v) for k, v in args.items() if k != 'values'))
    merged['values'] = values
    merged['files'] = design['files']
    return merged, bool(design.get('patched'))


def _is_clean(out):
    """Nothing left for the AI to fix or the user to decide before building."""
    check = out.get('size_check')
    return bool(out.get('success') and not out.get('unconverted')
                and not out.get('void_conflicts') and (check is None or check.get('match')))


def import_3d_build(doc, args):
    """A 3D Builds design (Partdown files) -> validated FamiGen proposal + conversion report."""
    from FamilyGen import partdown_import
    from FamilyGen.preview_mesh import build_preview
    from FamilyGen.proposals import ProposalStore
    from Intelligence.family_schema import schema_summary, validate_family_schema
    files = args.get('files')
    again = patched = False
    if (not isinstance(files, dict) or not files) and args.get('proposal_id'):
        stored = _stored_design(args)
        if isinstance(stored, dict):
            return stored
        (args, patched), again = stored, True
        files = args['files']
    if not isinstance(files, dict) or not files:
        return {'success': False, 'error': (
            'files must be an object {file name: text} with the design\'s main.asm / '
            '*.part files (the text files under project/ of the 3D Builds artifact), or '
            'pass the proposal_id of an earlier import to convert that design again.')}
    min_feature = args.get('min_feature_mm')
    min_feature = partdown_import.DEFAULT_MIN_FEATURE if min_feature is None else float(min_feature)
    values = args.get('values') if isinstance(args.get('values'), dict) else {}
    try:
        result, unknown, overrides = partdown_import.with_values(
            files, values, main=args.get('main'), category=args.get('category'),
            family_name=args.get('family_name'), min_feature_mm=min_feature)
    except ValueError as ex:
        return {'success': False, 'error': '{}'.format(ex)}
    if unknown:
        return {'success': False, 'error': 'values: no such design parameter: {}'.format(
            ', '.join('{}'.format(u) for u in unknown)),
            'design_parameters': [h['parameter'] for h in result['report']['parameters']]}
    schema, report = result['schema'], result['report']
    try:
        effects = partdown_import.parameter_effects(
            files, result, main=args.get('main'), min_feature_mm=min_feature,
            overrides=overrides)
    except Exception:                   # a hint only: never fail the import for it
        effects = []
    completed = None
    if args.get('complete_parameters', True):
        from FamilyGen import param_complete
        schema, completed = param_complete.complete(
            schema, title=schema.get('family_name'), identity=args.get('identity'),
            owners=dict((h['parameter'], h['title']) for h in report['parameters']))
        renamed = dict((r['from'], r['to']) for r in completed['renamed'])
        for row in effects:
            row['parameter'] = renamed.get(row['parameter'], row['parameter'])
    nest = bool(schema.get('components')) and args.get('nested', True) is not False
    if nest:
        schema['nested'] = True
    else:
        schema.pop('components', None)
        for geom in schema['geometry']:
            geom.pop('component', None)
    errors, warnings = validate_family_schema(schema)
    out = {'success': not errors, 'valid': not errors, 'model_changed': False,
           'summary': schema_summary(schema),
           'converted': '{} of {} features, {} part(s)'.format(
               report['converted'], report['features'], report['parts']),
           'unconverted': report['unconverted'][:MAX_REPORT_ROWS],
           'simplified': report['simplified'][:MAX_REPORT_ROWS],
           'notes': report['notes'][:MAX_REPORT_ROWS],
           # A void inside a nested family cuts its own part only.
           'void_conflicts': [] if nest else report['void_conflicts'][:MAX_REPORT_ROWS]}
    if nest:
        out['nested_families'] = [
            dict((k, c[k]) for k in ('name', 'count', 'material', 'process', 'bought',
                                     'designation') if k in c)
            for c in schema['components']][:MAX_REPORT_ROWS]
    if errors:
        out.update(errors=errors[:MAX_REPORT_ROWS], schema=schema, hint=(
            'The converted family did not pass the schema check; nothing was stored. '
            'Fix the listed paths in the returned schema and call famigen_propose_family.'))
        return out
    preview = build_preview(schema)
    size = [round(v, 1) for v in preview.size_mm()]
    out['size_mm'] = size
    out['warnings'] = (list(warnings) + list(preview.warnings))[:MAX_REPORT_ROWS]
    expect = args.get('expect_size_mm')
    if isinstance(expect, list) and len(expect) == 3:
        diff = [round(size[i] - float(expect[i]), 1) for i in range(3)]
        out['size_check'] = {'expected': expect, 'difference_mm': diff,
                             'match': all(abs(d) <= max(1.0, 0.01 * float(e))
                                          for d, e in zip(diff, expect))}
    out['parameter_effects'] = effects
    if completed is not None:
        out['parameters'] = {
            'sizes': completed['sizes'], 'renamed': completed['renamed'],
            'identity': completed['identity'], 'fit': completed['fit'],
            'origin_shift_mm': completed['origin_shift_mm'],
            'all': [p['name'] for p in schema.get('parameters') or []]}
    design = None
    if sum(len(u'{}'.format(v)) for v in files.values()) <= MAX_DESIGN_CHARS:
        design = {'files': files,
                  'args': dict((k, args[k]) for k in DESIGN_ARGS if args.get(k) is not None)}
    out['proposal_id'] = ProposalStore().save(
        schema, source='mcp', design=design,
        note='Imported from a 3D Builds design ({})'.format(report['main']))
    out['ready'] = _is_clean(out)
    if again:
        # A re-import answers "what changed": the full report was given the first time.
        brief = dict((k, out[k]) for k in ('success', 'proposal_id', 'ready', 'size_mm',
                                           'converted') if k in out)
        brief.update(dict((k, out[k]) for k in _PROBLEM_KEYS if out.get(k)))
        brief['values'] = args.get('values') or {}
        if patched:
            brief['patches_dropped'] = (
                'Converted again from the design: famigen_patch_family edits of the '
                'earlier proposal are not in this one.')
        out = brief
    if args.get('include_schema'):
        out['schema'] = schema
    out['next'] = (
        'Stored, not built. ready=true: famigen_create_family(proposal_id, '
        'load_into_project=true). Else fix void_conflicts and the unconverted items that '
        'matter with famigen_patch_family (proposal_id), then create. Another size later: '
        'this tool with proposal_id + values, no files; the same family_name loads over '
        'the old family.')
    return out


def _family_in(doc, name):
    from Autodesk.Revit.DB import Family, FilteredElementCollector
    return any(f.Name == name for f in FilteredElementCollector(doc).OfClass(Family))


def build_3d_design(doc, args):
    """Import a 3D Builds design and, when nothing needs a decision, build its family."""
    from FamilyGen import builder
    from FamilyGen.proposals import ProposalStore
    load = args.get('load_into_project', True) is not False
    out = import_3d_build(doc, dict((k, v) for k, v in args.items()
                                    if k not in ('load_into_project', 'output_folder', 'dry_run')))
    if args.get('dry_run') or not out.get('ready'):
        out.update(built=False, model_changed=False)
        if args.get('dry_run'):
            out['dry_run'] = True
        elif out.get('success'):
            out['next'] = ('Not built: the items listed need a decision first. Fix them with '
                           'famigen_patch_family (proposal_id), then famigen_create_family.')
        return out
    schema = ProposalStore().load(out['proposal_id'])['schema']
    try:
        report = builder.create_family(
            doc.Application, schema, args.get('output_folder') or builder.default_output_folder(),
            project_doc=doc, load_into_project=load and not doc.IsFamilyDocument)
    except builder.FamilyBuildError as ex:
        return {'success': False, 'built': False, 'model_changed': False,
                'proposal_id': out['proposal_id'], 'error': '{}'.format(ex)}
    done = {'success': True, 'built': True, 'proposal_id': out['proposal_id'],
            'family_name': schema.get('family_name'), 'size_mm': out.get('size_mm'),
            'saved_path': report['saved_path'],
            'forms': '{} of {}'.format(report['built'], report['total']),
            'loaded_into_project': bool(report.get('loaded')),
            'replaced_existing_file': bool(report.get('replaced')),
            'model_changed': bool(report.get('loaded'))}
    for key in ('skipped', 'warnings'):
        if report.get(key):
            done[key] = report[key][:MAX_REPORT_ROWS]
    # verify='self': the file is on disk, and a loaded family is in the project.
    missing = [] if os.path.isfile(report['saved_path'] or '') else ['file ' + report['saved_path']]
    if done['loaded_into_project'] and not _family_in(doc, done['family_name']):
        missing.append('family ' + u'{}'.format(done['family_name']))
    if missing:
        done.update(success=False, not_in_model_after=missing)
    for key in ('simplified', 'nested_families'):
        if out.get(key):
            done[key] = out[key]
    return done


SPECS = [
    ToolSpec(
        'transfer_families',
        ('Copy loadable families, all types or only type_names, from an open project or a '
         'loaded link into other open projects (the Family Transfer window, without the '
         'window). One undo step per target. Families already in a target: skip, add the '
         'missing types, or overwrite (reloads the source definition). dry_run returns the '
         'plan only.'),
        transfer_families,
        properties={
            'source_document': {'type': 'string', 'description': (
                'Title of an open project or loaded link. Default: active document.')},
            'target_documents': {'type': 'array', 'items': {'type': 'string'},
                                 'description': 'Titles of open projects to copy into.'},
            'family_names': {'type': 'array', 'items': {'type': 'string'}},
            'type_names': {'type': 'array', 'items': {'type': 'string'},
                           'description': 'Only these types. Omit for every type.'},
            'mode': {'type': 'string', 'enum': ['skip', 'add', 'overwrite'], 'default': 'skip'},
            'overwrite_values': {'type': 'boolean',
                                 'description': 'overwrite: also replace parameter values.'},
            'dry_run': {'type': 'boolean', 'description': 'Return the plan, change nothing.'},
        },
        required=['target_documents', 'family_names'], effect='write',
        placement=('modify', 'multidoc'), verify=('self',),
        destructive=('mode', ('overwrite',)),       # the target's family definition is replaced
        title_vi='Chuyển family sang dự án khác',
        keywords=['chuyển family', 'copy family', 'family transfer', 'nạp family'],
        ribbon='FamiTransfer.pushbutton'),
    ToolSpec(
        'famigen_import_3d_build',
        ('Convert a Claude 3D Builds design (its Partdown text: main.asm + *.part files) into '
         'a FamiGen family of native Revit forms with exact sizes, materials, parameters '
         'and part placement; no mesh import. Returns a proposal_id and every feature NOT '
         'converted, with advice. Pass the real category. Stores a proposal only: nothing '
         'is built. To build in the same call: famigen_build_3d_design.'),
        import_3d_build,
        properties={
            'files': {'type': 'object', 'additionalProperties': {'type': 'string'},
                      'description': ('{file name: text} of the design, e.g. "main.asm", '
                                      '"top.part" (a "project/" prefix and ".txt" are fine).')},
            'proposal_id': {'type': 'string', 'description': (
                'Instead of files: convert the design of that earlier import again '
                '(with values for another size). Options not given stay as they were.')},
            'main': {'type': 'string',
                     'description': 'File to convert. Default: main.asm, else main.part.'},
            'category': {'type': 'string',
                         'description': 'Revit family category. Default: Generic Model.'},
            'family_name': {'type': 'string', 'description': 'Default: the design title.'},
            'min_feature_mm': {'type': 'number', 'description': (
                'Holes and pockets smaller than this are left out (default 5; 0 keeps all).')},
            'expect_size_mm': {'type': 'array', 'items': {'type': 'number'}, 'description': (
                'Overall [x, y, z] size the 3D Builds check reported; compared with the result.')},
            'values': {'type': 'object', 'additionalProperties': {'type': 'number'},
                       'description': ('Design parameters to change before converting, '
                                       '{label or name: mm / degrees / count}: a size variant.')},
            'nested': {'type': 'boolean', 'description': (
                'Default true for an assembly: each part becomes its own nested family '
                '(own sizes, material, process), placed once per copy. false = one flat family.')},
            'identity': {'type': 'object', 'description': (
                'Text for Description, Model, Manufacturer, Type Comments, URL.')},
            'complete_parameters': {'type': 'boolean', 'description': (
                'Default true: origin at the footprint centre on Ref. Level, the '
                "category's sizes as driven parameters, identity parameters.")},
            'include_schema': {'type': 'boolean',
                               'description': 'Also return the family JSON (large).'},
        },
        effect='read', placement=('modeling',), needs_doc=False,
        title_vi='Chuyển thiết kế 3D Builds thành family',
        keywords=['3d builds', '3d builder', 'partdown', 'artifact', 'cad to family',
                  'chuyển 3d sang family', 'famigen'],
        requires=('FamilyGen/partdown_import.py', 'FamilyGen/param_complete.py',
                  'FamilyGen/nested.py'),
        ribbon='FamiGen.pushbutton'),
    ToolSpec(
        'famigen_build_3d_design',
        ('A Claude 3D Builds design -> an editable Revit family in ONE call: converts as '
         'famigen_import_3d_build does, then builds the .rfa and loads it into the project '
         '(over a family of the same name, so placed instances update). Builds only when '
         'nothing needs a decision; otherwise returns the report and a proposal_id, and '
         'nothing is built.'),
        build_3d_design,
        properties={
            'files': {'type': 'object', 'additionalProperties': {'type': 'string'},
                      'description': '{file name: text} of the design.'},
            'proposal_id': {'type': 'string', 'description': (
                'Instead of files: the design of an earlier import (update / another size).')},
            'values': {'type': 'object', 'additionalProperties': {'type': 'number'},
                       'description': 'Design parameters to change, {label: value}.'},
            'category': {'type': 'string', 'description': 'Revit family category.'},
            'family_name': {'type': 'string'},
            'expect_size_mm': {'type': 'array', 'items': {'type': 'number'}},
            'load_into_project': {'type': 'boolean', 'description': 'Default true.'},
            'dry_run': {'type': 'boolean', 'description': 'Convert and report only; build nothing.'},
        },
        effect='write', placement=('modeling',), verify=('self',),
        title_vi='Dựng family từ thiết kế 3D Builds',
        keywords=['3d builds', 'build it to revit', 'partdown', 'dựng family từ 3d', 'famigen'],
        requires=('FamilyGen/partdown_import.py', 'FamilyGen/param_complete.py',
                  'FamilyGen/nested.py', 'FamilyGen/builder.py'),
        ribbon='FamiGen.pushbutton'),
]
