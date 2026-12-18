# -*- coding: utf-8 -*-
"""Snippets/param_transfer.py (Parameter Manager > Transfer Parameters, file to file):
what happens to each ticked parameter, and the window's XAML <-> Python wiring.
Linux, no Revit.

Run:  python3 lite_guard/test_param_transfer.py      Exit 0 = all pass.
"""
import io
import os
import re
import sys

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))

from Snippets import param_transfer as pt  # noqa: E402

FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok    {}'.format(name))
    else:
        FAILURES.append(name)
        print('  FAIL  {}  {}'.format(name, detail))


G1 = 'aaaaaaaa-0000-0000-0000-000000000001'
WALLS, DOORS, ROOMS = -2000011, -2000023, -2000160


def shared(name, guid, cats, instance=True):
    return pt.ParamInfo(name, True, guid, instance, cats, spec_key='autodesk.spec:spec.string-2.0.0')


def project(name, cats, spec='autodesk.spec:spec.string-2.0.0'):
    return pt.ParamInfo(name, False, None, True, cats, spec_key=spec)


print('plan_one')
empty = pt.TargetIndex()
a = pt.plan_one(shared('Fire Rating', G1, [WALLS]), empty)
check('new shared parameter is added with its own GUID', a.kind == pt.ADD and a.guid == G1)

target = pt.TargetIndex([shared('Fire Rating', G1.upper(), [WALLS])])
a = pt.plan_one(shared('Fire Rating', G1, [WALLS, DOORS]), target, pt.MODE_MERGE)
check('existing GUID (any case) + merge -> missing categories added',
      a.kind == pt.MERGE and a.missing_ids == [DOORS], a.kind)
a = pt.plan_one(shared('Fire Rating', G1, [WALLS, DOORS]), target, pt.MODE_SKIP)
check('existing GUID + skip -> skipped', a.kind == pt.SKIP)
a = pt.plan_one(shared('Fire Rating', G1, [WALLS]), target, pt.MODE_MERGE)
check('existing with every category -> skipped', a.kind == pt.SKIP)

other = pt.TargetIndex([project('Fire Rating', [WALLS])])
a = pt.plan_one(shared('Fire Rating', G1, [WALLS]), other)
check('same name, different parameter in target -> blocked', a.kind == pt.BLOCKED)

a = pt.plan_one(project('Room Code', [ROOMS]), empty, project_as_shared=False)
check('project parameter without "as shared" -> blocked', a.kind == pt.BLOCKED)
a = pt.plan_one(project('Room Code', [ROOMS]), empty, project_as_shared=True)
check('project parameter as shared -> added', a.kind == pt.ADD and a.guid)
check('project GUID is stable across files',
      a.guid == pt.project_param_guid('Room Code', 'autodesk.spec:spec.string-2.0.0'))
check('project GUID depends on data type',
      pt.project_param_guid('Room Code', 'x') != pt.project_param_guid('Room Code', 'y'))

again = pt.TargetIndex([pt.ParamInfo('Room Code', True, a.guid, True, [ROOMS])])
b = pt.plan_one(project('Room Code', [ROOMS]), again)
check('project parameter copied before is recognised by its derived GUID', b.kind == pt.SKIP)

a = pt.plan_one(shared('Loose', G1, []), empty)
check('no category -> blocked', a.kind == pt.BLOCKED)

print('plan_transfer')
acts = pt.plan_transfer([shared('Mark X', G1, [WALLS]), project('Mark X', [WALLS])], empty)
check('two picks with one name: second is blocked',
      [x.kind for x in acts] == [pt.ADD, pt.BLOCKED], [x.kind for x in acts])

print('labels')
check('status labels', pt.status_label(pt.Action(None, pt.ADD)) == 'New'
      and pt.status_label(pt.Action(None, pt.SKIP)) == 'Exists'
      and pt.status_label(pt.Action(None, pt.BLOCKED)) == 'Cannot copy')
check('summarize', pt.summarize([('a', 'added', ''), ('b', 'merged', ''), ('c', 'failed', 'x'),
                                 ('d', 'skipped', '')]) == (1, 1, 1, 1))

print('execute without work')
res = pt.execute(None, [pt.Action(project('P', [WALLS]), pt.BLOCKED, 'why'),
                        pt.Action(shared('S', G1, [WALLS]), pt.SKIP, 'Already in target')])
check('nothing to write -> no transaction, results listed',
      res == [('P', 'failed', 'why'), ('S', 'skipped', 'Already in target')], res)

print('window wiring')
xaml = io.open(os.path.join(REPO, 'lib', 'GUI', 'Tools', 'ManaPara.xaml'), encoding='utf-8').read()
code = io.open(os.path.join(REPO, 'lib', 'GUI', 'ManaParaDialog.py'), encoding='utf-8').read()
for name in ('cmb_xfer_source', 'cmb_xfer_target', 'btn_xfer_browse', 'btn_xfer_run',
             'dg_xfer_params', 'rb_xfer_skip', 'rb_xfer_merge', 'chk_xfer_project_as_shared',
             'txt_xfer_search', 'cmb_xfer_kind', 'cmb_xfer_show', 'btn_nav_values',
             'btn_xfer_browse_target'):
    check('x:Name {} in XAML and used in Python'.format(name),
          'x:Name="{}"'.format(name) in xaml and 'self.{}'.format(name) in code)
for handler in set(re.findall(r'Click="(\w*xfer\w*)"', xaml)):
    check('XAML Click {} has a method'.format(handler), 'def {}('.format(handler) in code)
tabs = xaml.count('<TabItem>')
check('four tabs (browse, transfer, copy values, loader)', tabs == 4, tabs)
check('loader rail selects tab 3', 'self.tab_main.SelectedIndex = 3' in code)

print('')
if FAILURES:
    print('{} FAILED'.format(len(FAILURES)))
    sys.exit(1)
print('all passed')
