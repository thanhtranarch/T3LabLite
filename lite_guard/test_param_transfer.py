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

print('presence over several targets')
add, skip_ = pt.Action(None, pt.ADD), pt.Action(None, pt.SKIP, existing=object())
merge = pt.Action(None, pt.MERGE, missing_ids=[1], existing=object())
block = pt.Action(None, pt.BLOCKED)
check('no target -> dash', pt.presence_label([]) == u'\u2014')
check('new everywhere', pt.presence_label([add, add]) == 'New')
check('exists everywhere', pt.presence_label([skip_, skip_]) == 'Exists')
check('exists, categories missing', pt.presence_label([skip_, merge]) == 'Exists - categories missing')
check('in 1 of 2', pt.presence_label([add, skip_]) == 'In 1 of 2')
check('cannot copy anywhere', pt.presence_label([block]) == 'Cannot copy')
check('cannot copy to some', pt.presence_label([block, add]) == 'Cannot copy to 1 of 2')
skip_missing = pt.plan_one(shared('Fire Rating', G1, [WALLS, DOORS]),
                           pt.TargetIndex([shared('Fire Rating', G1, [WALLS])]), pt.MODE_SKIP)
check('skip keeps the missing categories for the label', skip_missing.missing_ids == [DOORS])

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
for name in ('cmb_xfer_source', 'btn_xfer_browse', 'btn_xfer_run',
             'dg_xfer_params', 'rb_xfer_skip', 'rb_xfer_merge', 'chk_xfer_project_as_shared',
             'txt_xfer_search', 'cmb_xfer_kind', 'cmb_xfer_show', 'btn_nav_values',
             'btn_xfer_browse_target', 'chk_xfer_include_links', 'pnl_xfer_targets',
             'txt_xfer_targets_empty', 'txt_xfer_status'):
    check('x:Name {} in XAML and used in Python'.format(name),
          'x:Name="{}"'.format(name) in xaml and 'self.{}'.format(name) in code)
for handler in set(re.findall(r'Click="(\w*xfer\w*)"', xaml)):
    check('XAML Click {} has a method'.format(handler), 'def {}('.format(handler) in code)
tabs = xaml.count('<TabItem>')
check('four tabs (browse, transfer, copy values, loader)', tabs == 4, tabs)
check('loader rail selects tab 3', 'self.tab_main.SelectedIndex = 3' in code)
check('targets are a tick list like View Template Transfer', 'ProjectChecklist(self, self.pnl_xfer_targets' in code)
check('side panel labels match View Template Transfer',
      'Text="FROM PROJECT OR LINK"' in xaml and 'Text="TO PROJECTS"' in xaml
      and 'Content="Include Revit links"' in xaml)

print('mana para fixes')
import ast
_tree = ast.parse(code)
_ns = {}
for _node in _tree.body:
    if isinstance(_node, ast.FunctionDef) and _node.name == '_loader_summary':
        exec(compile(ast.Module(body=[_node], type_ignores=[]), 'ManaParaDialog', 'exec'), _ns)
summary = _ns['_loader_summary']
check('loader: an existing parameter is skipped, not failed',
      summary([{'status': 'OK'}, {'status': 'SKIP'}, {'status': 'UPDATED'}])
      == 'Done: 1 added, 1 got more categories, 1 skipped, 0 failed.',
      summary([{'status': 'OK'}, {'status': 'SKIP'}, {'status': 'UPDATED'}]))
check('loader: errors are counted', summary([{'status': 'ERROR'}]) == 'Done: 0 added, 1 failed.')
check('loader: already_exists is set from the project', 'r.already_exists = r.name in names' in code)
check('loader: user shared parameter file is put back in finally',
      'finally:\n            self._restore_shared_param_file()' in code
      and 'self._original_sp_path or ""' in code)
check('browse: shared/project decided by the element, not by name',
      '_get_shared_parameter_guids' not in code
      and 'isinstance(doc.GetElement(definition.Id), DB.SharedParameterElement)' in code)
check('copy values: deselect resets the text colour',
      'self._paint_param_item(b, t, False)' in code
      and code.count('self._paint_param_item(b, t, False)') == 2)
check('copy values: text into a number goes through display units',
      'tgt_param.SetValueString(src_str)' in code and 'tgt_param.Set(float(src_str))' not in code)
check('copy values: search keeps the selection', code.count('self._reselect(') == 2)
check('copy values is not called Transfer', 'Content="Copy Values"' in xaml
      and 'Transfer Values' not in xaml and '"Confirm Transfer"' not in code)

print('')
if FAILURES:
    print('{} FAILED'.format(len(FAILURES)))
    sys.exit(1)
print('all passed')
