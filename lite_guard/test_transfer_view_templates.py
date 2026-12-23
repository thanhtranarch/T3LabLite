# -*- coding: utf-8 -*-
"""core/tools/views.py: View Template Transfer as an MCP tool.

Run:  python lite_guard/test_transfer_view_templates.py      (no Revit: Snippets calls are faked)
"""

import os
import sys
import tempfile

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)
os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_headless_test_')

from core import tool_specs as TS               # noqa: E402
from core.tools import views as HV              # noqa: E402
from core import write_verify as W             # noqa: E402
from Snippets import view_template_transfer as VTT   # noqa: E402
from Snippets import doc_transfer as DT        # noqa: E402

FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok    {}'.format(name))
    else:
        FAILURES.append(name)
        print('  FAIL  {}  {}'.format(name, detail))


class Doc(object):
    def __init__(self, title, path=''):
        self.Title, self.PathName = title, path
        self.Application = None

    def Equals(self, other):
        return self is other


# ── pure helpers ────────────────────────────────────────────────────────────
print('[helpers]')
a, b = Doc('Tower A.rvt'), Doc('Podium')
found, missing = HV.match_documents(['tower a', 'PODIUM.rvt', 'Nope'], [a, b])
check('match_documents: case, spaces, .rvt optional', found == [a, b] and missing == ['Nope'],
      (found, missing))
T = VTT.TemplateInfo
tpls = [T('A - Plan', 'Floor Plan', 1), T('A - Plan', 'Section', 2), T('B', 'Floor Plan', 3)]
picked, miss = HV.pick_templates(tpls, ['a - plan', 'Zed'], [])
check('pick_templates: same name in two view types, missing reported',
      [t.element_id for t in picked] == [1, 2] and miss == ['Zed'])
picked, _m = HV.pick_templates(tpls, [], ['floor plan'])
check('pick_templates: view type filter, no names = all of them',
      [t.element_id for t in picked] == [1, 3])
rows = HV.plan_rows(VTT.plan_transfer(tpls, {('Floor Plan', 'B'): 9}, VTT.SKIP))
check('plan_rows', rows['copy'] == ['Floor Plan: A - Plan', 'Section: A - Plan']
      and rows['skip'] == ['Floor Plan: B'], rows)
# ── transfer_view_templates (fake Revit) ────────────────────────────────────
print('[transfer_view_templates]')
src, dst, other = Doc('Standards.rvt', 'C:/s.rvt'), Doc('Tower.rvt', 'C:/t.rvt'), \
    Doc('Podium.rvt', 'C:/p.rvt')
src.Application = object()
INDEX = {'Tower.rvt': {('Floor Plan', 'B'): 9}, 'Podium.rvt': {}}
LANDED = {'Tower.rvt': set(), 'Podium.rvt': set()}
DT.open_projects = lambda app: [src, dst, other]
VTT.collect_templates = lambda d: tpls


def _index(d):
    out = dict(INDEX[d.Title])
    out.update((('Floor Plan', n), 1) for n in LANDED[d.Title])
    return out


VTT.target_index = _index


def fake_execute(src_doc, plans, step=None):
    out = []
    for d, actions in plans:
        res = []
        for act in actions:
            if act.kind == 'skip':
                res.append(VTT.Result(act.template.name, 'skipped', act.reason))
            else:
                res.append(VTT.Result(act.template.name, 'ok', ''))
                if d.Title != 'Podium.rvt':             # Podium "loses" its copies
                    LANDED[d.Title].add(act.template.name)
        out.append((d, res, None))
    return out


VTT.execute_plans = fake_execute
r = TS.run('transfer_view_templates', src, {'target_documents': ['Tower'], 'dry_run': True})
check('dry run: plan per target, nothing applied', r.get('dry_run') and not r['applied']
      and r['plans'][0]['skip'] == ['Floor Plan: B'] and not LANDED['Tower.rvt'], r)
r = TS.run('transfer_view_templates', src, {'target_documents': ['Nowhere']})
check('unknown target -> error with open projects', 'Nowhere' in r['error']
      and r['open_projects'] == ['Tower.rvt', 'Podium.rvt'], r)
r = TS.run('transfer_view_templates', src, {'target_documents': ['Standards']})
check('source is not a target', 'error' in r, r)
r = TS.run('transfer_view_templates', src, {'target_documents': ['Tower'], 'template_names': ['X']})
check('unknown template -> error', 'No view template named: X' in r['error'], r)
r = TS.run('transfer_view_templates', src, {'target_documents': ['Tower'], 'mode': 'merge'})
check('bad mode', r['error'].startswith('mode must'), r)
r = TS.run('transfer_view_templates', src, {'target_documents': ['Tower', 'Podium']})
check('run: copied counted, ok targets verified', r['applied'] and r['copied'] == 5
      and r['targets'][0]['summary'] == {'ok': 2, 'skipped': 1, 'failed': 0}, r)
check('read-back: templates missing in Podium reported',
      r['not_in_model_after'] == ['Podium.rvt: A - Plan', 'Podium.rvt: A - Plan',
                                  'Podium.rvt: B'], r.get('not_in_model_after'))
v = W.verify('transfer_view_templates', {}, r, 0, lambda i: True)
check('write_verify fails on not_in_model_after', v['verified'] is False, v)
LANDED['Podium.rvt'] = {'A - Plan', 'B'}
VTT.execute_plans = lambda s, plans, step=None: [
    (d, [VTT.Result(a.template.name, 'ok', '') for a in acts], None) for d, acts in plans]
r = TS.run('transfer_view_templates', src, {'target_documents': ['Podium']})
check('all landed -> verified', W.verify('transfer_view_templates', {}, r, 0,
                                         lambda i: True)['verified'], r)

print('[registered]')
import server_registry                         # noqa: E402
import core.server as S                        # noqa: E402
srv = object.__new__(S.T3LabAIServer)
check('in the MCP registry', 'transfer_view_templates' in server_registry.registry())
check('overwrite asks first, skip and dry run do not',
      srv.is_destructive('transfer_view_templates', {'mode': 'overwrite'})
      and not srv.is_destructive('transfer_view_templates', {})
      and not srv.is_destructive('transfer_view_templates', {'mode': 'overwrite', 'dry_run': True}))

print('')
if FAILURES:
    print('{} FAILED: {}'.format(len(FAILURES), ', '.join(FAILURES)))
    sys.exit(1)
print('all passed')
