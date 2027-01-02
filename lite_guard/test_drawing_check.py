# -*- coding: utf-8 -*-
"""core/drawing_check.py (rules) + core/tools/drawing.py review_drawing with a fake
view reader. The Revit reader (Snippets/_drawing_facts.py) is only parsed here.

Run:  python lite_guard/test_drawing_check.py      (no Revit)
"""
import ast
import io
import os
import sys
import types

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

from core import drawing_check as dc          # noqa: E402

FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok    {}'.format(name))
    else:
        FAILURES.append(name)
        print('  FAIL  {}  {}'.format(name, detail))


def item(i, box, kind='text'):
    return {'id': i, 'kind': kind, 'box': box}


def rules(rows):
    return sorted(r['rule'] for r in rows)


print('[overlaps]')
a, b, c = item(1, (0, 0, 20, 5)), item(2, (18, 2, 40, 7), 'tag'), item(3, (60, 0, 80, 5))
got = dc.overlaps([c, b, a])
check('one clash, far box untouched', len(got) == 1 and {got[0]['a'], got[0]['b']} == {1, 2}, got)
check('overlap size', got[0]['overlap_mm'] == [2.0, 3.0], got)
check('kinds reported', sorted(got[0]['kinds']) == ['tag', 'text'], got)
moved = dict(b, box=(18 + got[0]['move_mm'][0], 2 + got[0]['move_mm'][1],
                     40 + got[0]['move_mm'][0], 7 + got[0]['move_mm'][1]))
check('the move clears the clash', dc.overlaps([a, moved]) == [], (got[0]['move_mm'], moved))
check('shortest move is along x here', got[0]['move_mm'] == [2.5, 0.0], got[0]['move_mm'])
check('touching boxes clash', len(dc.overlaps([item(1, (0, 0, 10, 5)), item(2, (10.2, 0, 20, 5))])) == 1)
check('a clear gap does not', dc.overlaps([item(1, (0, 0, 10, 5)), item(2, (11, 0, 20, 5))]) == [])
check('texts of one dimension are not a clash',
      dc.overlaps([item(7, (0, 0, 10, 5), 'dim_text'), item(7, (8, 0, 18, 5), 'dim_text')]) == [])
check('reversed box corners accepted', len(dc.overlaps([item(1, (20, 5, 0, 0)), b])) == 1)
check('no items', dc.overlaps([]) == [])

print('[near_aligned]')
notes = [item(1, (10.0, 0, 50, 4)), item(2, (10.0, 10, 40, 14)), item(3, (11.4, 20, 60, 24)),
         item(4, (80.0, 40, 90, 44))]
got = [g for g in dc.near_aligned(notes) if g['edge'] == 'left']
check('one nearly aligned column', len(got) == 1 and got[0]['ids'] == [1, 2, 3], got)
check('snaps to the edge most share', got[0]['at_mm'] == 10.0, got)
check('only the odd one moves', got[0]['moves'] == [{'id': 3, 'dx_mm': -1.4}], got)
check('aligned text is silent', [g for g in dc.near_aligned(notes[:2]) if g['edge'] == 'left'] == [])
check('tags are left out by default',
      dc.near_aligned([item(1, (0, 0, 5, 5), 'tag'), item(2, (1, 9, 5, 14), 'tag')]) == [])
rows = [g for g in dc.near_aligned([item(1, (0, 0, 5, 4)), item(2, (30, 0.9, 40, 5))])
        if g['edge'] == 'bottom']
check('bottom edges too', len(rows) == 1 and rows[0]['moves'][0].get('dy_mm') is not None, rows)

print('[purpose]')
check('grid chain', dc.purpose({'refs': ['grid'] * 4})[0] == 'grid')
check('two grids, outermost = overall',
      dc.purpose({'refs': ['grid', 'grid'], 'outermost': True})[0] == 'overall')
check('two grids inside a stack stay grid', dc.purpose({'refs': ['grid', 'grid']})[0] == 'grid')
check('levels', dc.purpose({'refs': ['level', 'level', 'level']})[0] == 'level')
check('openings', dc.purpose({'refs': ['wall', 'door', 'wall', 'window']})[0] == 'openings')
check('walls', dc.purpose({'refs': ['wall', 'wall', 'grid']})[0] == 'wall')
check('no reference read', dc.purpose({'refs': []})[0] == 'element')
check('every purpose has a reason', all(why for _, why in dc.PURPOSES))

print('[dimension_findings]')


def dim(i, offset, refs, segs, axis='x', span=(0, 100)):
    return {'id': i, 'axis': axis, 'offset': offset, 'span': span, 'refs': refs,
            'segments_model_mm': segs}


good = [dim(1, -10, ['wall', 'door', 'wall'], [2000, 900, 3100]),
        dim(2, -18, ['grid'] * 3, [3000, 3000]),
        dim(3, -26, ['grid', 'grid'], [6000])]
dc.mark_outermost(good, (50, 40))
check('outermost marked', [d['outermost'] for d in good] == [False, False, True])
check('a clean stack has no finding', dc.dimension_findings(good, 100, (50, 40)) == [],
      dc.dimension_findings(good, 100, (50, 40)))
swapped = [dim(1, -26, ['wall', 'door', 'wall'], [2000, 900, 3100]),
           dim(2, -18, ['grid'] * 3, [3000, 3000]),
           dim(3, -10, ['grid', 'grid', 'grid', 'grid'], [2000, 2000, 2000])]
dc.mark_outermost(swapped, (50, 40))
got = dc.dimension_findings(swapped, 100, (50, 40))
check('detail outside grid = wrong order', rules(got) == ['string_order'], got)
tight = [dim(1, -10, ['grid'] * 3, [3000, 3000]), dim(2, -13, ['grid', 'grid'], [6000])]
dc.mark_outermost(tight, (50, 40))
check('strings 3 mm apart', 'strings_too_close' in rules(dc.dimension_findings(tight, 100, (50, 40))))
uneven = [dim(1, -10, ['wall', 'door'], [900, 5100]), dim(2, -18, ['grid'] * 3, [3000, 3000]),
          dim(3, -32, ['grid', 'grid'], [6000])]
dc.mark_outermost(uneven, (50, 40))
check('gaps 8 and 14', rules(dc.dimension_findings(uneven, 100, (50, 40))) == ['uneven_string_spacing'])
got = dc.dimension_findings([dim(1, 0, ['grid'] * 3, [0.0, 3000])], 100)
check('zero segment', rules(got) == ['zero_segment'] and got[0]['count'] == 1, got)
got = dc.dimension_findings([dim(1, 0, ['wall'] * 3, [150, 3000])], 100)
check('150 mm at 1:100 is 1.5 mm of paper', rules(got) == ['segment_too_short_for_text'], got)
check('the same 150 mm fits at 1:20',
      dc.dimension_findings([dim(1, 0, ['wall'] * 3, [150, 3000])], 20) == [])
got = dc.dimension_findings([dim(1, 0, ['grid'] * 2, [6000]), dim(2, 60, ['grid'] * 2, [6000])], 100)
check('same string twice', rules(got) == ['duplicate_dimension'] and got[0]['same_as'] == 1, got)
check('x and y strings never stack',
      dc.dimension_findings([dim(1, 0, ['grid'] * 2, [6000]),
                             dim(2, 2, ['grid'] * 2, [5000], axis='y')], 100) == [])
check('strings on opposite sides do not stack',
      dc.dimension_findings([dim(1, -10, ['grid'] * 3, [3000, 3000]),
                             dim(2, 95, ['wall', 'door'], [900, 5100])], 100, (50, 40)) == [])

print('[missing_info]')
plan = {'view_kind': 'plan', 'scale': 100, 'on_sheet': True,
        'counts': {'grids': 6, 'grids_dimensioned': 6, 'doors': 10, 'doors_tagged': 4,
                   'windows': 8, 'windows_tagged': 8, 'rooms': 5, 'rooms_tagged': 0,
                   'walls': 30, 'dims': 4}}
got = dc.missing_info(plan)
check('doors and rooms', rules(got) == ['doors_not_tagged', 'rooms_not_tagged'], got)
door = [r for r in got if r['rule'] == 'doors_not_tagged'][0]
check('counts and reason', door['missing'] == 6 and door['of'] == 10 and '6 of 10' in door['why'], door)
check('names the tool that fixes it', door['fix'] == 'tag_elements' and door['basis'] == 'default')
bare = {'view_kind': 'plan', 'on_sheet': False, 'counts': {'walls': 12}}
check('bare plan', rules(dc.missing_info(bare)) == ['no_dimensions', 'no_grids', 'not_on_sheet'],
      dc.missing_info(bare))
section = {'view_kind': 'section', 'on_sheet': True,
           'counts': {'levels': 4, 'levels_dimensioned': 0, 'doors': 3, 'doors_tagged': 0}}
check('a section asks for levels, not door tags',
      rules(dc.missing_info(section)) == ['levels_not_dimensioned'], dc.missing_info(section))
check('a 3D view asks for nothing',
      dc.missing_info({'view_kind': 'other', 'on_sheet': False, 'counts': {'doors': 3}}) == [])
check('on_sheet unknown is not a finding',
      dc.missing_info({'view_kind': 'plan', 'counts': {}}) == [])

print('[learn_profile]')
refs = [{'view_kind': 'plan', 'counts': {'doors': 10, 'doors_tagged': 10, 'windows': 10,
                                         'windows_tagged': 1, 'rooms': 4, 'rooms_tagged': 3}},
        {'view_kind': 'plan', 'counts': {'doors': 5, 'doors_tagged': 5, 'windows': 10,
                                         'windows_tagged': 0, 'rooms': 4, 'rooms_tagged': 3}},
        {'view_kind': 'section', 'counts': {'levels': 3, 'levels_dimensioned': 3}}]
profile = dc.learn_profile(refs)
check('kinds and view counts', profile['plan']['views'] == 2 and profile['section']['views'] == 1)
check('shares', profile['plan']['shares'] == {'doors_not_tagged': 1.0, 'windows_not_tagged': 0.05,
                                              'rooms_not_tagged': 0.75}, profile['plan'])
view = {'view_kind': 'plan', 'on_sheet': True,
        'counts': {'doors': 10, 'doors_tagged': 9, 'windows': 8, 'windows_tagged': 0,
                   'rooms': 4, 'rooms_tagged': 3}}
got = dc.missing_info(view, profile)
check('the office does not tag windows on plans: no finding; 3 of 4 rooms is their normal',
      rules(got) == ['doors_not_tagged'], got)
check('basis says where the rule came from', got[0]['basis'] == 'learned from 2 reference view(s)')
check('without the profile the defaults ask for all three', len(dc.missing_info(view)) == 3)

print('[review]')
items = [a, b, item(5, (10.0, 30, 50, 34)), item(6, (11.0, 40, 50, 44))]
got = dc.review(items, [dict(d) for d in swapped], plan)
check('counts per group', got['findings'] == {'overlaps': 1, 'near_aligned': 1,
                                              'dimension_problems': 1, 'missing': 2}, got['findings'])
check('each string says what it is for',
      [s['purpose'] for s in got['dimension_strings']] == ['openings', 'grid', 'grid'],
      got['dimension_strings'])
clean = dc.review([a, c], [dict(d) for d in good], dict(plan, counts=dict(
    plan['counts'], doors_tagged=10, rooms_tagged=5)))
check('a finished view is all zeros', set(clean['findings'].values()) == {0}, clean['findings'])
check('empty view', dc.review([], [], {'view_kind': 'other'})['findings']['overlaps'] == 0)

print('[review_drawing tool]')
fake = types.ModuleType('Snippets._compat')
fake.eid_value = lambda i: i
fake.elem_name = lambda e: e.Name
fake.make_eid = lambda i: i
sys.modules.setdefault('Snippets', types.ModuleType('Snippets'))
sys.modules['Snippets._compat'] = fake
from core.tools import drawing as D          # noqa: E402


class View(object):
    ViewType = 'FloorPlan'
    IsTemplate = False

    def __init__(self, i, name):
        self.Id, self.Name = i, name


class Doc(object):
    def __init__(self):
        self.views = {1: View(1, 'L1'), 2: View(2, 'L2 done'), 9: View(9, 'Template')}
        self.views[9].IsTemplate = True
        self.ActiveView = self.views[1]

    def GetElement(self, i):
        return self.views.get(i)


FACTS = {1: plan, 2: refs[0]}


def reader(doc, view):
    return ([a, b] if view.Id == 1 else []), [], dict(FACTS[view.Id])


out = D.review_drawing(Doc(), {}, reader)
check('active view by default', [v['view'] for v in out['views']] == ['L1'], out)
check('facts and findings on the row', out['views'][0]['view_kind'] == 'plan'
      and out['views'][0]['findings']['overlaps'] == 1)
out = D.review_drawing(Doc(), {'view_ids': [1], 'detail': 'summary'}, reader)
row = out['views'][0]
check('summary: counts and missing, no lists', out['detail'] == 'summary' and 'overlaps' not in row
      and row['findings']['overlaps'] == 1 and 'missing' in row and 'next' in out, row)
check('one view defaults to full', D.review_drawing(Doc(), {'view_ids': [1]}, reader)['detail'] == 'full')
check('bad detail refused', 'error' in D.review_drawing(Doc(), {'detail': 'x'}, reader))
big = [{'id': 1, 'kind': 'tag', 'box': [0, 0, 10, 3]}, {'id': 2, 'kind': 'tag', 'box': [9.8, 0, 20, 3]},
       {'id': 3, 'kind': 'tag', 'box': [50, 0, 60, 3]}, {'id': 4, 'kind': 'tag', 'box': [52, 0, 62, 3]}]
check('largest overlap first', [c['a'] for c in dc.review(big, [], {'scale': 100}, None)['overlaps']]
      == [3, 1])
READS = []


def counting(doc, view):
    READS.append(view.Id)
    return reader(doc, view)


out = D.review_drawing(Doc(), {'view_ids': [1, 2], 'reference_view_ids': [2, 1]}, counting)
check('a view that is also a reference is read once', sorted(READS) == [1, 2], READS)
check('timing says where the time went', out['timing_ms']['views_read'] == 2
      and set(out['timing_ms']) == set(['read_revit', 'check', 'views_read']), out.get('timing_ms'))
out = D.review_drawing(Doc(), {'view_ids': [1, 9, 77, 'x'], 'reference_view_ids': ['2']}, reader)
check('template, missing id and junk are skipped with a reason',
      sorted(s['reason'] for s in out['skipped_views']) == ['a view template', 'not a view', 'not an id'],
      out.get('skipped_views'))
check('reference views change the rules', 'learned_from' in out and all(
    r['basis'].startswith('learned') for r in out['views'][0]['missing'] if r['rule'] == 'doors_not_tagged'))
check('no view', 'error' in D.review_drawing(Doc(), {'view_ids': [77]}, reader))
many = Doc()
many.views.update((i, View(i, 'V{}'.format(i))) for i in range(100, 130))
check('too many views is refused before any is read',
      'error' in D.review_drawing(many, {'view_ids': list(range(100, 130))}, None))
names = [s.name for s in D.SPECS]
check('two read specs, two write specs',
      names == ['review_drawing', 'triage_cad_layers', 'tidy_annotations', 'hide_cad_layers']
      and [s.effect for s in D.SPECS] == ['read', 'read', 'write', 'write']
      and all(s.main_thread for s in D.SPECS))
check('specs are complete', all(not s.problems() for s in D.SPECS), [s.problems() for s in D.SPECS])

print('[plan_moves]')
p1, p2, p3 = item(1, (0, 0, 20, 5)), item(2, (18, 2, 40, 7), 'tag'), item(3, (38, 2, 60, 7), 'tag')
plan = dc.plan_moves([p1, p2, p3], ('overlaps',))
check('a chain of overlaps ends clear', plan['overlaps_before'] == 2 and plan['overlaps_after'] == 0,
      plan)


def applied(items, plan):
    by = dict((m['id'], m) for m in plan['moves'])
    out = []
    for it in items:
        m = by.get(it['id'], {'dx_mm': 0, 'dy_mm': 0})
        b = it['box']
        out.append(dict(it, box=(b[0] + m['dx_mm'], b[1] + m['dy_mm'],
                                 b[2] + m['dx_mm'], b[3] + m['dy_mm'])))
    return out


check('applying the rounded moves really clears them',
      dc.overlaps(applied([p1, p2, p3], plan)) == [], plan['moves'])
dimtext = item(9, (0, 0, 20, 5), 'dim_text')
plan = dc.plan_moves([dimtext, item(2, (18, 2, 40, 7), 'tag')])
check('the tag moves, never the dimension text', [m['id'] for m in plan['moves']] == [2], plan)
plan = dc.plan_moves([item(2, (18, 2, 40, 7), 'tag'), dimtext])
check('... whichever comes first', [m['id'] for m in plan['moves']] == [2], plan)
plan = dc.plan_moves([dimtext, item(8, (10, 0, 30, 5), 'dim_text')])
check('two dimension texts: nothing moves, said so',
      plan['moves'] == [] and plan['cannot_clear'] == 1 and plan['overlaps_after'] == 1, plan)
plan = dc.plan_moves(notes, ('align',))
check('align only', plan['moves'] == [{'id': 3, 'kind': 'text', 'dx_mm': -1.4, 'dy_mm': 0.0}], plan)
check('align then overlap add up on one element', len(dc.plan_moves(
    [item(1, (10, 0, 50, 4)), item(2, (10, 10, 40, 14)), item(3, (11.4, 12, 60, 16))])['moves']) >= 1)
check('a clean view plans nothing', dc.plan_moves([a, c])['moves'] == [])
check('tags are not aligned, only text',
      dc.plan_moves([item(1, (0, 0, 5, 5), 'tag'), item(2, (1, 9, 5, 14), 'tag')])['moves'] == [])

print('[tidy_annotations tool]')
STATE = {'items': [a, b]}


def live_reader(doc, view):
    return list(STATE['items']), [], dict(plan_facts)


def mover(doc, view, moves):
    STATE['items'] = applied(STATE['items'], {'moves': moves})
    return [m['id'] for m in moves], []


plan_facts = {'view_kind': 'plan', 'scale': 100, 'on_sheet': True, 'counts': {}}
out = D.tidy_annotations(Doc(), {'dry_run': True}, live_reader, mover)
check('dry run moves nothing', out['dry_run'] and out['applied'] is False
      and STATE['items'] == [a, b] and out['planned'] == 1 and out['overlaps_after_plan'] == 0, out)
out = D.tidy_annotations(Doc(), {}, live_reader, mover)
check('run: before 1 overlap, after 0', out['before']['overlaps'] == 1
      and out['after']['overlaps'] == 0 and out['moved'] == 1 and out['element_ids'] == [2], out)
out = D.tidy_annotations(Doc(), {}, live_reader, mover)
check('second run has nothing to move', out['moved'] == 0 and out['applied'] is False, out)
check('unknown fix refused', 'error' in D.tidy_annotations(Doc(), {'fix': ['dims']}, live_reader, mover))
check('a template is refused', 'error' in D.tidy_annotations(Doc(), {'view_id': 9}, live_reader, mover))

print('[hide_cad_layers tool]')
cadmod = types.ModuleType('Snippets._cad_revit')
cadmod.get_cad_instances = lambda doc: [{'element': 'CAD', 'id': 500, 'name': 'plan.dwg'}]
sys.modules['Snippets._cad_revit'] = cadmod
HIDDEN = {'A-FURN': False, 'A-TEXT': True, 'A-LOCK': False}
CALLS = []


def setter(doc, view, cad, names, hidden, dry_run):
    CALLS.append((view.Id, cad, list(names), hidden, dry_run))
    rows = []
    for n in names:
        if n not in HIDDEN:
            rows.append({'layer': n, 'state': 'not_found'})
        elif HIDDEN[n] == hidden:
            rows.append({'layer': n, 'state': 'already'})
        elif n == 'A-LOCK':
            rows.append({'layer': n, 'state': 'would_change' if dry_run else 'failed'})
        else:
            rows.append({'layer': n, 'state': 'would_change' if dry_run else 'changed'})
    return rows


check('layers are required', 'error' in D.hide_cad_layers(Doc(), {}, setter) and not CALLS)
out = D.hide_cad_layers(Doc(), {'layers': ['A-FURN', 'A-TEXT', 'NOPE'], 'dry_run': True}, setter)
check('dry run: counts per state, nothing applied', out['applied'] is False and out['dry_run']
      and out['counts'] == {'would_change': 1, 'already': 1, 'not_found': 1}, out)
check('active view, the only CAD, hide by default', CALLS[-1][:2] == (1, 'CAD') and CALLS[-1][3] is True)
out = D.hide_cad_layers(Doc(), {'layers': ['A-FURN', 'A-LOCK'], 'view_id': 2}, setter)
check('a layer the view refused is reported, not counted as done',
      out['changed'] == 1 and out['success'] is False and out['not_in_model_after'] == ['A-LOCK'], out)
check('the note says how to undo', 'hidden=false' in out['note'])
out = D.hide_cad_layers(Doc(), {'layers': ['A-TEXT'], 'hidden': False}, setter)
check('show again', CALLS[-1][3] is False and out['changed'] == 1 and 'hidden=true' in out['note'], out)

print('[Revit reader parses, imports Revit only at module top]')
src = io.open(os.path.join(LIB, 'Snippets', '_drawing_facts.py'), encoding='utf-8').read()
tree = ast.parse(src)
check('read_view defined', any(isinstance(n, ast.FunctionDef) and n.name == 'read_view' for n in tree.body))
read_src = ast.get_source_segment(src, [n for n in tree.body if isinstance(n, ast.FunctionDef)
                                            and n.name == 'read_view'][0])
check('no transaction in the read', 'Transaction(' not in read_src)
check('writes use disposing()', src.count('with disposing(DB.Transaction(') == 2
      and 'with DB.Transaction' not in src)

print('\n{} failed'.format(len(FAILURES)) if FAILURES else '\nall passed')
sys.exit(1 if FAILURES else 0)
