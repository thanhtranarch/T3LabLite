# -*- coding: utf-8 -*-
"""FamilyGen/partdown_import.py + the famigen_import_3d_build tool: a Claude 3D Builds
design (Partdown text) becomes a FamiGen family of native forms.

The expected boxes below are what the 3D Builds kernel itself reported for the designs
in dev/fixtures/3d_builds/ (2026-12-25; the kernel is not available here), and each
probe.tsv holds points the kernel measured as inside / outside (dev/famigen_probe.py).

Run:  python lite_guard/test_famigen_3d_build.py      (no Revit)
"""

import io
import math
import os
import sys
import tempfile

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))
os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_3d_build_test_')

from FamilyGen import partdown_import as pi                      # noqa: E402
from FamilyGen.preview_mesh import build_preview                 # noqa: E402
from FamilyGen.proposals import ProposalStore                    # noqa: E402
from Intelligence.family_schema import validate_family_schema    # noqa: E402
from core import jsonsafe, tool_specs                            # noqa: E402

FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok    {}'.format(name))
    else:
        FAILURES.append(name)
        print('  FAIL  {}  {}'.format(name, detail))


def design(folder):
    root = os.path.join(REPO, 'lite_guard', 'fixtures', '3d_builds', folder)
    out = {}
    for name in os.listdir(root):
        with io.open(os.path.join(root, name), encoding='utf-8') as handle:
            out['project/' + name] = handle.read()
    return out


def box_of(schema, prefix):
    parts = [g for g in schema['geometry'] if g['id'].startswith(prefix)]
    model = build_preview(dict(schema, geometry=parts))
    return list(model.bbox_min) + list(model.bbox_max)


def near(got, want, tol=0.5):
    return len(got) == len(want) and all(abs(a - b) <= tol for a, b in zip(got, want))


# Kernel: "<part>: about x a..b, y c..d, z e..f mm" -> [xmin, ymin, zmin, xmax, ymax, zmax].
# Round parts are faceted there, so they read up to 0.15 mm smaller than the true size.
KERNEL_TABLE = {
    'top_': [-250, -200, 0, 250, 200, 25],
    'leg_a_': [180, -169.85, -450, 220, -130.15, 0],
    'leg_b_': [-220, -169.85, -450, -180, -130.15, 0],
    'leg_c_': [-220, 130.15, -450, -180, 169.85, 0],
    'leg_d_': [180, 130.15, -450, 220, 169.85, 0],
    'rail_': [-206, -160, -320, 206, -144.02, 0],
    'tray_': [145.06, -184.96, 25, 390.88, -5.01, 45],
    'cup_': [312.89, -82.98, 32, 378.88, -17.02, 122],
}
KERNEL_PROBE = {
    'block_': [-60, -47, -6, 88, 45, 130],
    'p1_': [10, -1, 30, 40, 11, 80],                 # fixed, same_way
    'p2_': [20, 2.95, 9.36, 70, 35.24, 30.9],        # revolute at 20 deg on a +X frame
    'p3_': [-30, 20, 9, 0, 70, 21],                  # prismatic at 25 mm on the back face
}

print('[side table: 8 parts, joints, kernel boxes]')
TABLE = design('side_table')
res = pi.convert(TABLE)
schema, report = res['schema'], res['report']
errors, _warnings = validate_family_schema(schema)
check('schema is valid', not errors, errors)
check('family name = design title', schema['family_name'] == 'FamiGen sample side table')
check('8 parts placed', report['parts'] == 8 and report['main'] == 'main.asm', report['parts'])
for prefix, want in sorted(KERNEL_TABLE.items()):
    got = box_of(schema, prefix)
    check('box of {} matches the kernel'.format(prefix), near(got, want), got)
by_id = dict((g['id'], g) for g in schema['geometry'])
check('native forms only', set(g['type'] for g in schema['geometry'])
      <= set(['Extrusion', 'Revolution', 'Cylinder', 'Tube', 'Blend']))
check('through hole -> inner loop, no void', len(by_id['top_slab'].get('inner_loops', [])) == 1
      and 'top_cable' not in by_id)
check('blind pocket -> void', by_id['top_dish'].get('is_solid') is False
      and by_id['top_dish']['extrusion_end'] - by_id['top_dish']['extrusion_start'] == 8)
check('rounded corners kept as arcs',
      sum(1 for s in by_id['top_slab']['profile'] if s['type'] == 'Arc3P') == 4)
check('bent rod -> one Tube with its bend radius', by_id['rail_bar']['type'] == 'Tube'
      and by_id['rail_bar']['bend_radius'] == 30 and len(by_id['rail_bar']['points']) == 4)
check('turned leg -> Revolution about Z', by_id['leg_a_leg']['type'] == 'Revolution'
      and by_id['leg_a_leg']['axis_start'][:2] == by_id['leg_a_leg']['axis_end'][:2])
check('shell -> void 3 mm inside', by_id['cup_hollow'].get('is_solid') is False
      and by_id['cup_hollow']['profile'][0]['radius'] == 30)
check('a 4 mm rim fillet is below min_feature_mm: left out and listed, nothing unconverted',
      report['unconverted'] == []
      and {'part': 'top.part', 'feature': 'soft', 'size_mm': 4.0} in report['simplified'],
      (report['unconverted'], report['simplified']))
fine = pi.convert(design('side_table'), min_feature_mm=0)['schema']
check('min_feature_mm 0: the same fillet becomes two void Sweeps along the rim',
      [g['type'] for g in fine['geometry'] if g['id'].startswith('top_soft')] == ['Sweep', 'Sweep']
      and all(g.get('is_solid') is False and g.get('profile_local') is True
              for g in fine['geometry'] if g['id'].startswith('top_soft')))
check('materials with the design colours',
      {'name': 'Oak', 'color': '#B08050'} in schema['materials']
      and len(set(m['name'] for m in schema['materials'])) == len(schema['materials']))
names = [p['name'] for p in schema['parameters']]
check('params -> family parameters by label', 'Width' in names and 'Leg length' in names
      and len(names) == len(set(names)), names)
check('one parameter set per part file (4 legs share one)', names.count('Leg length') == 1)
check('subcategory per part', by_id['tray_tray']['subcategory'] == 'Swing tray')
check('a void that would also cut another part is flagged (tray well under the cup)',
      report['void_conflicts'] and report['void_conflicts'][0]['void'] == 'tray_well'
      and report['void_conflicts'][0]['also_cuts'] == ['cup_body'], report['void_conflicts'])
effects = dict((e['parameter'], e['drives']) for e in pi.parameter_effects(TABLE, res))
check('Width drives X, Leg length drives Z',
      effects.get('Width') == {'x': 1.0} and effects.get('Leg length') == {'z': 1.0}, effects)

print('[probe: planes, faces, copies, loft, joint kinds]')
PROBE = design('probe')
res2 = pi.convert(PROBE)
check('schema is valid', not validate_family_schema(res2['schema'])[0])
check('everything converted', not res2['report']['unconverted'], res2['report']['unconverted'])
for prefix, want in sorted(KERNEL_PROBE.items()):
    got = box_of(res2['schema'], prefix)
    check('box of {} matches the kernel'.format(prefix), near(got, want), got)
ids2 = dict((g['id'], g) for g in res2['schema']['geometry'])
check('loft of two outlines -> Blend', ids2['block_cap']['type'] == 'Blend'
      and ids2['block_cap']['top_offset'] - ids2['block_cap']['base_offset'] == 40)
check('blind side hole -> void Cylinder along X', ids2['block_side_hole']['type'] == 'Cylinder'
      and ids2['block_side_hole'].get('is_solid') is False)
check('hole pattern through the base -> inner loops',
      len(ids2['block_base'].get('inner_loops', [])) == 3)
check('mirror copies the feature', 'block_feet' in ids2)

print('[options and refusals]')
small = pi.convert(TABLE, min_feature_mm=100)
check('min_feature_mm leaves small cuts out and lists them',
      set(s['feature'] for s in small['report']['simplified']) >= set(['cable', 'well'])
      and not small['schema']['geometry'][0].get('inner_loops'), small['report']['simplified'])
one = pi.convert({'leg.part': TABLE['project/leg.part.txt']}, category='Furniture',
                 family_name='Leg: A')
check('a single part converts; category and safe name applied',
      one['schema']['family_category'] == 'Furniture' and one['schema']['family_name'] == 'Leg A'
      and one['report']['parts'] == 1)
tilted = pi.convert({
    'main.asm': ('partdown 3\nassembly "T" {\n use a = part("a.part")\n use b = part("b.part")\n'
                 ' joint j = revolute(a.f, b.g, at: 30 deg)\n}'),
    'a.part': ('partdown 3\npart "A" {\n sketch s on xy { o = rect(40 mm, 40 mm) }\n'
               ' body = extrude(s, 10 mm)\n frame f = place(origin: [0, 0, 5 mm], z: [1, 0, 0], '
               'x: [0, 1, 0])\n}'),
    'b.part': ('partdown 3\npart "B" {\n sketch s on xy { o = rect(20 mm, 8 mm) }\n'
               ' arm = extrude(s, 6 mm)\n sketch c on xy { o = circle(d: 10 mm) }\n'
               ' pin = extrude(c, 30 mm, from: 6 mm)\n frame g = place(origin: [0, 0, 0], '
               'z: [0, 1, 0], x: [1, 0, 0])\n}')})
kinds = dict((g['id'], g['type']) for g in tilted['schema']['geometry'])
check('tilted round extrude -> Cylinder', kinds.get('b_pin') == 'Cylinder', kinds)
check('tilted outline reported as unconverted, not skewed',
      'b_arm' not in kinds and [u['kind'] for u in tilted['report']['unconverted']] == ['tilted'])
for bad, why in (({}, 'empty'), ({'notes.txt': 'hello'}, 'no main'),
                 ({'main.part': 'not partdown'}, 'not partdown')):
    try:
        pi.convert(bad)
        check('refuses: ' + why, False)
    except ValueError:
        check('refuses: ' + why, True)
junk = pi.convert({'main.part': ('partdown 3\npart "J" {\n sketch s on xy { o = rect(10 mm, 10 mm) }\n'
                                 ' a = extrude(s, 5 mm)\n b = sculpt(blob: ???)\n c = sweep(s, 1)\n'
                                 ' d = sweep(s, along: [[0, 0, 0], [0, 0, 9 mm], [9 mm, 0, 9 mm]])\n'
                                 ' e = fillet(edges(a.top, a.sides), [1 mm, 2 mm])\n'
                                 ' f = fillet(between: [a.top, a.right], r: 2 mm)\n'
                                 ' g = chamfer(edges(a.top, a.sides, near: [0, 0, 5 mm]), 1 mm)\n'
                                 ' h = fillet(edges(a.top, a.sides), 9 mm)\n}')})
check('an unreadable line never stops the rest',
      len(junk['schema']['geometry']) == 1
      and [u['feature'] for u in junk['report']['unconverted']] == list('bcdefgh')
      and all(u['why'] and u['advice'] for u in junk['report']['unconverted']),
      junk['report']['unconverted'])
check('each refusal says why',
      ['needs bend' in junk['report']['unconverted'][2]['why'],
       'larger than the extrude' in junk['report']['unconverted'][6]['why']] == [True, True],
      junk['report']['unconverted'])

print('[famigen_import_3d_build tool]')
spec = tool_specs.get('famigen_import_3d_build')
check('registered as a read tool that needs no document',
      spec is not None and spec.effect == 'read' and not spec.needs_doc)
out = tool_specs.run('famigen_import_3d_build', None,
                     {'files': TABLE, 'expect_size_mm': [640.82, 400, 572]})
check('success with a stored proposal', out.get('success') and out.get('proposal_id'), out)
record = ProposalStore().load(out.get('proposal_id') or '')
check('the proposal holds the family', bool(record)
      and len(record['schema']['geometry']) == len(schema['geometry']))
check('size reported and matched', out.get('size_mm') == [640.9, 400.0, 572.0]
      and out['size_check']['match'], out.get('size_check'))
check('schema left out unless asked', 'schema' not in out and 'schema' in tool_specs.run(
    'famigen_import_3d_build', None, {'files': TABLE, 'include_schema': True}))
check('next step names patch + create', 'famigen_patch_family' in out['next']
      and 'famigen_create_family' in out['next'])
check('model untouched', out.get('model_changed') is False)
off = tool_specs.run('famigen_import_3d_build', None,
                     {'files': TABLE, 'expect_size_mm': [500, 400, 572]})
check('a wrong size is flagged', off['size_check']['match'] is False)

print('[again from the stored design: no text resent]')
check('the proposal keeps the design text', record['design']['files'] == TABLE
      and 'values' not in record['design']['args'])
check('ready: nothing to decide', out.get('ready') is True and off.get('ready') is False)
names = tool_specs.run('famigen_import_3d_build', None,
                       {'files': TABLE, 'values': {'no such': 1}})['design_parameters']
first = out['size_mm']
again = tool_specs.run('famigen_import_3d_build', None,
                       {'proposal_id': out['proposal_id'], 'values': {names[0]: 1234}})
check('converted again by proposal_id + values', again.get('success')
      and again['proposal_id'] != out['proposal_id']
      and again['values'] == {names[0]: 1234}, again)
check('the short answer: no summary, no parameters, no empty lists',
      not [k for k in ('summary', 'parameters', 'parameter_effects', 'unconverted',
                       'void_conflicts', 'notes') if k in again]
      and len(jsonsafe.dumps(again)) < len(jsonsafe.dumps(out)) // 2, sorted(again))
third = tool_specs.run('famigen_import_3d_build', None, {'proposal_id': again['proposal_id']})
check('values stay for the next re-import', third.get('values') == {names[0]: 1234}
      and third.get('size_mm') == again.get('size_mm'), third)
check('files win over proposal_id', 'summary' in tool_specs.run(
    'famigen_import_3d_build', None, {'files': TABLE, 'proposal_id': out['proposal_id']}))
bare = ProposalStore().save(record['schema'])
check('a proposal without a design asks for files',
      'Pass files' in tool_specs.run('famigen_import_3d_build', None,
                                     {'proposal_id': bare}).get('error', ''))
carried = ProposalStore().save(record['schema'], design=dict(record['design'], patched=True))
check('a patched proposal says its edits are not carried', 'patches_dropped' in tool_specs.run(
    'famigen_import_3d_build', None, {'proposal_id': carried}))

print('[famigen_build_3d_design: one call]')
import types                                                     # noqa: E402
import FamilyGen                                                 # noqa: E402
from core.tools import families as F                             # noqa: E402
BUILT = []


class _BuildError(Exception):
    pass


def _create_family(app, family, folder, project_doc=None, load_into_project=False):
    BUILT.append((family['family_name'], load_into_project))
    path = os.path.join(tempfile.gettempdir(), 't3lab_build_test.rfa')
    io.open(path, 'w').close()
    return {'saved_path': path, 'built': 3, 'total': 3, 'loaded': load_into_project,
            'replaced': False, 'skipped': [], 'warnings': []}


fake = types.ModuleType('FamilyGen.builder')
fake.create_family, fake.FamilyBuildError = _create_family, _BuildError
fake.default_output_folder = tempfile.gettempdir
sys.modules['FamilyGen.builder'] = FamilyGen.builder = fake
F._family_in = lambda doc, name: True
DOC = types.SimpleNamespace(Application=None, IsFamilyDocument=False)
spec = tool_specs.get('famigen_build_3d_design')
check('a write tool with a dry run that checks itself',
      spec.effect == 'write' and spec.needs_doc and 'dry_run' in spec.properties
      and spec.verify == ('self',) and not spec.problems(), spec.problems())
dry = tool_specs.run('famigen_build_3d_design', DOC, {'files': TABLE, 'dry_run': True})
check('dry run builds nothing', dry.get('built') is False and not BUILT and dry.get('proposal_id'))
done = tool_specs.run('famigen_build_3d_design', DOC, {'files': TABLE})
check('a clean design is built and loaded', done.get('success') and done.get('built')
      and done.get('loaded_into_project') and BUILT == [(record['schema']['family_name'], True)],
      done)
check('the answer is short', len(jsonsafe.dumps(done)) < 1200, len(jsonsafe.dumps(done)))
del BUILT[:]
held = tool_specs.run('famigen_build_3d_design', DOC,
                      {'files': TABLE, 'expect_size_mm': [500, 400, 572]})
check('a design that needs a decision is not built', held.get('built') is False and not BUILT
      and held.get('proposal_id') and 'famigen_patch_family' in held['next'], held.get('next'))
update = tool_specs.run('famigen_build_3d_design', DOC,
                        {'proposal_id': done['proposal_id'], 'values': {names[0]: 1234}})
check('an update needs no text and keeps the family name', update.get('built')
      and BUILT == [(record['schema']['family_name'], True)], update)
F._family_in = lambda doc, name: False
check('a family that did not reach the project is reported',
      tool_specs.run('famigen_build_3d_design', DOC, {'files': TABLE}).get('not_in_model_after'))
check('bad input -> friendly error',
      'error' in tool_specs.run('famigen_import_3d_build', None, {'files': 'x'})
      and 'error' in tool_specs.run('famigen_import_3d_build', None, {'files': {'a.txt': 'x'}}))

print('[parameters: always complete, driven, variants]')
from FamilyGen import flex, param_complete                    # noqa: E402
full = tool_specs.run('famigen_import_3d_build', None, {
    'files': TABLE, 'category': 'Furniture', 'include_schema': True,
    'identity': {'Manufacturer': 'T3Lab'}})
fs, info = full['schema'], full['parameters']
names = [p['name'] for p in fs['parameters']]
check('category sizes first, with the overall values',
      names[:2] == ['Width', 'Height'] and 'Depth' in names
      and [r['value'] for r in info['sizes']] == [640.885, 400.0, 572.0], info['sizes'])
check('a design parameter with a profile name is renamed after its part',
      {'from': 'Width', 'to': 'Table top Width'} in info['renamed']
      and {'from': 'Height', 'to': 'Cup Height'} in info['renamed'], info['renamed'])
check('identity parameters always listed', all(n in names for n in param_complete.IDENTITY)
      and next(p for p in fs['parameters'] if p['name'] == 'Manufacturer')['value'] == 'T3Lab'
      and next(p for p in fs['parameters'] if p['name'] == 'Description')['value'])
check('every size is a labelled dimension (parameter fit 100)',
      info['fit'] == {'category': 'Furniture', 'score': 100, 'driven': 3, 'required': 3}
      and len(fs['dimensions']) == 3, info['fit'])
check('origin: footprint centre on Ref. Level', info['origin_shift_mm'] == [-70.442, -0.0, 450.0]
      and near(list(build_preview(fs).bbox_min), [-320.44, -200, 0], 0.01))
slab = next(g for g in fs['geometry'] if g['id'] == 'top_slab')
check('only the main body is locked; a part that sticks out is not',
      slab.get('locks') == {'x_min': 'Size Left', 'y_min': 'Size Front', 'y_max': 'Size Back'}
      and not any(g.get('locks') for g in fs['geometry'] if g['id'] != 'top_slab'))
check('says which size resizes what', info['sizes'][1].get('resizes') == ['top_slab']
      and 'note' in info['sizes'][0] and 'note' in info['sizes'][2], info['sizes'])
check('still a valid family', not validate_family_schema(fs)[0], validate_family_schema(fs)[0])
moved = flex.plane_offsets(fs, dict(flex.parameter_values(fs), depth=500.0))
check('preview flex: Depth moves the back plane', moved['size back'] == (200.0, 300.0), moved)
variant = tool_specs.run('famigen_import_3d_build', None, {
    'files': TABLE, 'values': {'Leg length': 600, 'width': 700}})
check('values -> a size variant, re-converted exactly',
      variant.get('size_mm') == [840.9, 400.0, 722.0], variant.get('size_mm'))
check('unknown value name -> error naming the design parameters',
      'Leg length' in tool_specs.run('famigen_import_3d_build', None, {
          'files': TABLE, 'values': {'nope': 1}}).get('design_parameters', []))
raw = tool_specs.run('famigen_import_3d_build', None, {
    'files': TABLE, 'complete_parameters': False, 'include_schema': True})
check('complete_parameters false leaves the design as converted',
      'reference_planes' not in raw['schema'] and 'parameters' not in raw)

print('[nested families: one per part]')
from FamilyGen import nested                                   # noqa: E402
from Intelligence.family_schema import shift_geometry          # noqa: E402
check('assembly -> nested by default, parts listed', fs.get('nested') is True
      and [(c['name'], c['count']) for c in full['nested_families']]
      == [('Table top', 1), ('Leg', 4), ('Stretcher', 1), ('Swing tray', 1), ('Cup', 1)],
      full.get('nested_families'))
check('part info kept (material, process)', full['nested_families'][0].get('material') == 'Oak'
      and full['nested_families'][0].get('process') == 'cnc_router then coat'
      and full['nested_families'][1].get('process') == 'turn', full['nested_families'][:2])
check('nested: voids cut their own part only', full['void_conflicts'] == [])
host, comps, notes = nested.plan(fs)
check('host keeps no part geometry; 5 nested families', host['geometry'] == []
      and [c['name'] for c in comps] == ['Table top', 'Leg', 'Stretcher', 'Swing tray', 'Cup']
      and not notes, notes)
leg = comps[1]
check('4 legs = one family, four placements', len(leg['at']) == 4
      and len(leg['schema']['geometry']) == 1, leg['at'])
rebuilt = [shift_geometry(g, at) for c in comps for at in c['at'] for g in c['schema']['geometry']]
b0, b1 = build_preview(dict(fs, geometry=rebuilt)), build_preview(fs)
check('placing the nested families gives the flat model back',
      near(list(b0.bbox_min) + list(b0.bbox_max), list(b1.bbox_min) + list(b1.bbox_max), 0.01)
      and len(rebuilt) == len(fs['geometry']))
check('every nested family is valid and has its own sizes and identity',
      all(not validate_family_schema(c['schema'])[0] for c in comps)
      and all(set(['Width', 'Depth', 'Height', 'Description', 'Type Comments'])
              <= set(p['name'] for p in c['schema']['parameters']) for c in comps))
legp = dict((p['name'], p.get('value')) for p in leg['schema']['parameters'])
check('part parameters live in its family', legp.get('Leg length') == 450.0
      and legp.get('Height') == 450.0 and legp.get('Type Comments') == 'Made by turn', legp)
check('nested families are marked shared', all(c['schema'].get('shared_family') for c in comps))
flat = tool_specs.run('famigen_import_3d_build', None, {
    'files': TABLE, 'nested': False, 'include_schema': True})
check('nested false -> one flat family', 'nested' not in flat['schema']
      and not any('component' in g for g in flat['schema']['geometry'])
      and flat['void_conflicts'], flat.get('void_conflicts'))
check('a single part is never nested',
      'components' not in pi.convert(design('windmill'))['schema'])

print('[bracket: fillet, chamfer, sweep, sub-assembly - kernel boxes and measured points]')
sys.path.insert(0, os.path.join(REPO, 'lite_guard'))
import famigen_probe                                            # noqa: E402

KERNEL_BRACKET = {
    'base': [-80, -50, 0, 80, 50, 24],
    'knob': [25, -24.99, 24, 75, 24.99, 54],
    'rail': [-46, 50, 8, 46, 116, 16],                # sweep, bend 15, path in a vertical plane
    'tray': [-45, -64, -18, 45, -50, 42],             # closed mitred sweep of an L section
    'arm.post': [-65, -10, 24, -35, 10, 94],          # part of the sub-assembly arm.asm
    'arm.lever': [-57.99, -16, 66, 9.96, -10, 111.97],  # ... placed by its own revolute joint
}


def body(schema, name):
    return [g for g in schema['geometry'] if g['component']['instance'] == name]


def measured(folder, schema, bodies=None):
    """[(body, points checked, wrong)] against the kernel's own inside / outside answers."""
    points = famigen_probe.read_points(os.path.join(REPO, 'lite_guard', 'fixtures', '3d_builds',
                                                    folder, 'probe.tsv'))
    return [(name,) + tuple(len(v) if isinstance(v, list) else v for v in famigen_probe.compare(
        dict(schema, geometry=body(schema, name)), rows)) for name, rows in sorted(points.items())
        if bodies is None or name in bodies]


br = pi.convert(design('bracket'))
bs, brep = br['schema'], br['report']
check('bracket: valid, every feature converted', validate_family_schema(bs)[0] == []
      and brep['unconverted'] == [] and brep['simplified'] == []
      and (brep['parts'], brep['features'], brep['converted']) == (6, 12, 12), brep)
for name, want in sorted(KERNEL_BRACKET.items()):
    model = build_preview(dict(bs, geometry=[g for g in body(bs, name) if g.get('is_solid', True)]))
    check('kernel box: ' + name, near(list(model.bbox_min) + list(model.bbox_max), want),
          (model.bbox_min, model.bbox_max))
result = measured('bracket', bs)
check('kernel points: 280 per part, none on the wrong side',
      [r[0] for r in result] == sorted(KERNEL_BRACKET) and all(r[1] > 250 and r[2] == 0 for r in result),
      result)
no_voids = dict(bs, geometry=[g for g in bs['geometry'] if g.get('is_solid', True)])
check('... and the check can fail: without the rim voids base, knob and post are wrong',
      [r[0] for r in measured('bracket', no_voids) if r[2]] == ['arm.post', 'base', 'knob'])
host, comps, _notes = nested.plan(dict(bs, nested=True))
check('bracket: every nested family is valid (local sweeps moved with their planes)',
      comps and all(validate_family_schema(c['schema'])[0] == [] for c in comps),
      [validate_family_schema(c['schema'])[0] for c in comps])
for name in ('rail', 'tray'):
    want = KERNEL_BRACKET[name]
    comp = [c for c in comps if name in str(c.get('name', '')).lower()
            or name in str(c.get('instances', '')).lower()]
    if comp:
        model = build_preview(comp[0]['schema'])
        check('nested {} keeps its size'.format(name), near(
            [b - a for a, b in zip(model.bbox_min, model.bbox_max)],
            [want[i + 3] - want[i] for i in range(3)]), (model.bbox_min, model.bbox_max))
plate = [g for g in body(bs, 'base') if g['type'] == 'Extrusion'][0]
check('fillet of vertical edges -> the outline itself is rounded (no extra form)',
      sum(1 for seg in plate['profile'] if seg['type'] == 'Arc3P') == 4 and len(plate['inner_loops']) == 1
      and [g['type'] for g in body(bs, 'base')] == ['Extrusion'] + ['Sweep'] * 4)
check('rim chamfer / fillet -> void Sweeps (two open halves each), local section',
      all(g.get('is_solid') is False and g['profile_local'] and 'sketch_plane_z' in g
          for g in body(bs, 'base')[1:]))
rail = body(bs, 'rail')[0]
check('sweep with bend -> one Sweep: Line, Arc3P, Line, Arc3P, Line',
      [seg['type'] for seg in rail['path']] == ['Line', 'Arc3P', 'Line', 'Arc3P', 'Line']
      and rail.get('is_solid', True) and rail['profile_local'] is True)
check('closed mitred sweep -> two open Sweeps that meet mid-side',
      [g['type'] for g in body(bs, 'tray')] == ['Sweep', 'Sweep']
      and body(bs, 'tray')[0]['path'][-1]['end'] == body(bs, 'tray')[1]['path'][0]['start'])
check('sub-assembly parts are named through it and nest like any part',
      [(c['name'], c['count']) for c in bs['components']]
      == [('Base plate', 1), ('Knob', 1), ('Handle rail', 1), ('Tray frame', 1), ('Post', 1),
          ('Lever', 1)], bs['components'])
host, comps, notes = nested.plan(dict(bs, nested=True))
instance_of = dict((g['component']['name'], g['component']['instance']) for g in bs['geometry'])
rebuilt = [dict(shift_geometry(g, c['at'][0]), component={'instance': instance_of[c['name']]})
           for c in comps for g in c['schema']['geometry']]
again = measured('bracket', dict(bs, geometry=rebuilt))
check('nested families (Sweeps moved with their part) still match every kernel point',
      not notes and len(comps) == 6 and all(r[2] == 0 and r[1] > 250 for r in again), again)
bt = tool_specs.run('famigen_import_3d_build', None, {'files': design('bracket'),
                                                     'category': 'Generic Model'})
check('tool: bracket imported, nothing left out', bt['success'] and bt['unconverted'] == []
      and len(bt['nested_families']) == 6, bt.get('unconverted'))
flat_b = tool_specs.run('famigen_import_3d_build', None, {'files': design('bracket'), 'nested': False})
hits = dict((c['void'], c['also_cuts']) for c in flat_b['void_conflicts'])
check('one flat family: the rim void under the knob (it overhangs the bevel) is reported, '
      'piece by piece - the far-side rim is not', bt['void_conflicts'] == []
      and 'knob_knob' in hits.get('base_top_rim', []) and 'base_top_rim_2' not in hits, hits)

print('[edges: all edges of an L plate; what is refused]')
ed = pi.convert(design('edges'))
check('fillet(edges(plate)) -> rounded outline (5 convex + 1 concave arc) + both rims',
      sum(1 for seg in body(ed['schema'], 'b')[0]['profile'] if seg['type'] == 'Arc3P') == 6
      and len(body(ed['schema'], 'b')) == 5)
check('... and matches the kernel points', measured('edges', ed['schema'], ['b'])[0][2] == 0,
      measured('edges', ed['schema'], ['b']))
check('vertical edges of an extrude that does not run along Z: reported, not guessed',
      [(u['part'], u['feature'], u['kind']) for u in ed['report']['unconverted']]
      == [('c.part', 'v', 'chamfer')] and 'along Z' in ed['report']['unconverted'][0]['why'],
      ed['report']['unconverted'])

print('[screw: fillet / chamfer on a revolve, sweep along a helix]')
KERNEL_SCREW = {
    'knob': [-30, -30, 0, 30, 30, 50],
    'pin': [-130, -29.98, 0, -70, 29.98, 40],
    'auger': [-33, -183, 0, 33, -117, 120],           # flat blade, 3 turns about Z
    'worm': [0, 130, -20, 90, 170, 20],               # left-hand tooth about X, 144 deg wide
    'coil': [79.5, -20.5, 1.5, 120.5, 20.5, 54.5],    # round wire
}
sc = pi.convert(design('screw'))
ss, srep = sc['schema'], sc['report']
check('screw: valid, every feature converted', validate_family_schema(ss)[0] == []
      and srep['unconverted'] == [] and (srep['features'], srep['converted']) == (10, 10), srep)
for name, want in sorted(KERNEL_SCREW.items()):
    model = build_preview(dict(ss, geometry=body(ss, name)))
    check('kernel box: ' + name, near(list(model.bbox_min) + list(model.bbox_max), want),
          (model.bbox_min, model.bbox_max))
result = measured('screw', ss)
check('kernel points: none on the wrong side',
      [r[0] for r in result] == sorted(KERNEL_SCREW) and all(r[1] > 250 and r[2] == 0 for r in result),
      result)
knob = body(ss, 'knob')
check('fillet + chamfer of a revolve -> its half section is rounded / bevelled, one Revolution',
      [g['type'] for g in knob] == ['Revolution']
      and [seg['type'] for seg in knob[0]['profile']].count('Arc3P') == 1
      and len(knob[0]['profile']) == 8, knob[0]['profile'])
check('fillet(edges(body)) of a revolve: every corner off the axis, inner ones too',
      [seg['type'] for seg in body(ss, 'pin')[0]['profile']].count('Arc3P') == 6)
auger = [g for g in body(ss, 'auger') if g['type'] == 'Blend']
check('helix, rectangular section -> twisted Blends of at most 22.5 deg, stacked without a gap',
      len(auger) == 52 and all(a['top_offset'] == b['base_offset'] for a, b in zip(auger[:-1], auger[1:]))
      and (auger[0]['base_offset'], auger[-1]['top_offset']) == (8.0, 102.0)
      and any('52 short twisted Blends' in n for n in srep['notes']), srep['notes'])
check('helix, round section -> a Tube along the helix',
      [g['type'] for g in body(ss, 'coil')] == ['Tube'] and body(ss, 'coil')[0]['radius'] == 2.5)
host, comps, notes = nested.plan(dict(ss, nested=True))
instance_of = dict((g['component']['name'], g['component']['instance']) for g in ss['geometry'])
rebuilt = [dict(shift_geometry(g, c['at'][0]), component={'instance': instance_of[c['name']]})
           for c in comps for g in c['schema']['geometry']]
again = measured('screw', dict(ss, geometry=rebuilt))
check('as nested families: still every kernel point', not notes and all(r[2] == 0 for r in again), again)
no = pi.convert({'main.part': ('partdown 3\npart "J" {\n sketch h on xz { p = polygon([[0, 0], [9 mm, 0], [9 mm, 9 mm], [0, 9 mm]]) }\n'
                               ' a = revolve(h, axis: y)\n b = fillet(edges(a, vertical), 2 mm)\n'
                               ' sketch t on xz { q = polygon([[20 mm, 0], [30 mm, 0], [25 mm, 6 mm]]) }\n'
                               ' c = sweep(t, along: helix(pitch: 20 mm, turns: 2))\n'
                               ' sketch u on xy { r = rect(4 mm, 4 mm, center: [20 mm, 0]) }\n'
                               ' d = sweep(u, along: helix(pitch: 20 mm, turns: 2))\n'
                               ' sketch v on xz { w = rect(4 mm, 30 mm, center: [20 mm, 15 mm]) }\n'
                               ' e = sweep(v, along: helix(pitch: 20 mm, turns: 2))\n}')})
check('refused with a reason: vertical edges of a revolve, a triangle on a helix, a sketch off '
      'the axis plane, a section taller than the pitch',
      [u['feature'] for u in no['report']['unconverted']] == list('bcde')
      and ['no vertical edges' in no['report']['unconverted'][0]['why'],
           'rectangle' in no['report']['unconverted'][1]['why'],
           'through the helix axis' in no['report']['unconverted'][2]['why'],
           'taller than the pitch' in no['report']['unconverted'][3]['why']] == [True] * 4,
      no['report']['unconverted'])

print('[more: part revolve, cut-out corners, uneven chamfer, extrude to a face, thread, changing pitch]')
KERNEL_MORE = {
    'wedge': [0, -50, 0, 50, 0, 30],                  # revolve(axis: y, angle: 90) from xz
    'elbow': [0, -232.5, -14.98, 64.99, -135, 15],    # hollow section from yz, 120 deg
    'arc': [-200, -190, 0, -160, -155, 38.97],        # revolve(axis: x, angle: 60) from xy
    'plate': [-60, 160, 0, 60, 240, 16],
    'cap': [-240, -30, 0, -160, 30, 48],
    'stud': [194, -6, 0, 206, 6, 40],
    'spring': [183.5, -216.5, -1.5, 216.5, -183.5, 50],
}
mo = pi.convert(design('more'))
ms, mrep = mo['schema'], mo['report']
check('more: valid, every feature converted', validate_family_schema(ms)[0] == []
      and mrep['unconverted'] == [] and (mrep['features'], mrep['converted']) == (12, 12), mrep)
for name, want in sorted(KERNEL_MORE.items()):
    model = build_preview(dict(ms, geometry=[g for g in body(ms, name) if g.get('is_solid', True)]))
    check('kernel box: ' + name, near(list(model.bbox_min) + list(model.bbox_max), want),
          (model.bbox_min, model.bbox_max))
result = measured('more', ms)
check('kernel points: none on the wrong side',
      [r[0] for r in result] == sorted(KERNEL_MORE) and all(r[1] > 60 and r[2] == 0 for r in result),
      result)
wedge = body(ms, 'wedge')[0]
check('part revolve -> Revolution on the sketch plane, turning toward its normal',
      (wedge['start_angle'], wedge['end_angle']) == (0.0, round(math.pi / 2, 6))
      and 'sketch_plane_y' in wedge and wedge['axis_end'][2] < wedge['axis_start'][2], wedge)
plate = body(ms, 'plate')
check('fillet of vertical edges also rounds the cut-out; a rim chamfer also follows it',
      [seg['type'] for seg in plate[0]['inner_loops'][0]].count('Arc3P') == 4
      and [g['type'] for g in plate] == ['Extrusion'] + ['Sweep'] * 4)
section = [seg for seg in plate[1]['profile'] if seg['type'] == 'Line']
check('uneven chamfer: 3 on the along: face, 7 down the side',
      sorted(set(round(abs(v), 3) for seg in plate[1]['profile'] for v in seg['start'][:2]))[-2:]
      == [3.0, 7.0], plate[1]['profile'])
check('extrude(to: face) -> its length is the distance to that face',
      [(g['extrusion_start'], g['extrusion_end']) for g in body(ms, 'cap')][2] == (0.0, 40.0))
check('a cut thread is left out and listed, with its pitch',
      mrep['simplified'] == [{'part': 'stud.part', 'feature': 'turns', 'size_mm': 1.07,
                              'thread_pitch_mm': 1.75}], mrep['simplified'])

print('[windmill: ngon, loft cone, tilted tubes, closed rail]')
MILL = design('windmill')
mill = pi.convert(MILL)
got = box_of(mill['schema'], 'main_')
check('box matches the kernel', near(got, [-112.97, -112.97, 0, 112.97, 112.97, 348.89]), got)
kinds = dict((g['id'], g['type']) for g in mill['schema']['geometry'])
check('forms', kinds == {'main_base': 'Extrusion', 'main_tower': 'Blend',
                         'main_cap': 'Revolution', 'main_blade_a': 'Tube',
                         'main_blade_b': 'Tube', 'main_rail': 'Tube',
                         'main_door': 'Extrusion'}, kinds)
check('nothing left out', not mill['report']['unconverted'] and not mill['report']['notes'])
done, rep = param_complete.complete(mill['schema'])
check('Width / Depth / Height added', [(r['parameter'], r['value']) for r in rep['sizes']]
      == [('Width', 226.0), ('Depth', 226.0), ('Height', 348.898)], rep['sizes'])
check('input schema untouched', 'reference_planes' not in mill['schema'])

print('')
if FAILURES:
    print('{} FAILED: {}'.format(len(FAILURES), ', '.join(FAILURES)))
    sys.exit(1)
print('all passed')
