# -*- coding: utf-8 -*-
"""dry_run + before/after diff (server._run_with_diff) and edit_text_notes.

Run:  python lite_guard/test_dry_run_diff.py      (no Revit: a fake TransactionGroup)
"""
import os
import sys
import tempfile

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))
os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_dry_run_test_')

import core.server as S                        # noqa: E402
from core import call_summary as CS, mcp_policy as P   # noqa: E402
import server_registry                         # noqa: E402

FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok    {}'.format(name))
    else:
        FAILURES.append(name)
        print('  FAIL  {}  {}'.format(name, detail))


# ── server: dry run + diff (fake TransactionGroup, no Revit) ────────────────
print('[server: dry run + diff]')
import copy    # noqa: E402
import types   # noqa: E402

STATE = {}
TG_LOG = []


class _FakeTG(object):
    def __init__(self, doc, name):
        self.started = self.ended = False

    def Start(self):
        self.saved = copy.deepcopy(STATE)
        self.started = True
        TG_LOG.append('start')

    def RollBack(self):
        STATE.clear()
        STATE.update(self.saved)
        self.ended = True
        TG_LOG.append('rollback')

    def Assimilate(self):
        self.ended = True
        TG_LOG.append('assimilate')

    def HasStarted(self):
        return self.started

    def HasEnded(self):
        return self.ended


_db = types.ModuleType('Autodesk.Revit.DB')
_db.TransactionGroup = _FakeTG
for _name, _mod in (('Autodesk', types.ModuleType('Autodesk')),
                    ('Autodesk.Revit', types.ModuleType('Autodesk.Revit')),
                    ('Autodesk.Revit.DB', _db)):
    sys.modules.setdefault(_name, _mod)
sys.modules['Autodesk.Revit.DB'].TransactionGroup = _FakeTG


class _Id(object):
    def __init__(self, v):
        self.Value = v


class _Elem(object):
    def __init__(self, v):
        self.Id = _Id(v)


ELEMS = [_Elem(101), _Elem(102), _Elem(103)]
inner_calls = []


def _fake_targets(doc, uidoc, tool_name, arguments):
    return ELEMS, {'Mark': lambda e: STATE[e.Id.Value]}


def _fake_tool(tool_name, arguments, uiapp=None, expect_document=None, _target=None):
    inner_calls.append(dict(arguments))
    if arguments.get('value') == 'boom':
        raise RuntimeError('tool crashed')
    if arguments.get('value') == 'bad':
        return {'error': 'Parameter is read-only: Mark'}
    for e in ELEMS[:2]:                       # the tool changes two of three
        STATE[e.Id.Value] = arguments['value']
    return {'success': True, 'modified': 2}


D = object.__new__(S.T3LabAIServer)
D._diff_targets = _fake_targets
D._execute_tool_in_context = _fake_tool


def _reset():
    STATE.clear()
    STATE.update({101: 'A', 102: 'A', 103: 'C'})
    del TG_LOG[:]
    del inner_calls[:]


_reset()
dry = D._run_with_diff('doc', None, 'bulk_set_parameter',
                       {'parameter_name': 'Mark', 'value': 'B', 'dry_run': True}, None)
check('dry run: group started and rolled back', TG_LOG == ['start', 'rollback'], TG_LOG)
check('dry run: model unchanged', STATE == {101: 'A', 102: 'A', 103: 'C'}, STATE)
check('dry run: verified by re-reading', dry.get('verified_unchanged') is True, dry)
check('dry run: flags', dry['dry_run'] is True and dry['applied'] is False)
check('dry run: diff lists only changed fields', dry['diff'] == [
    {'element_id': 101, 'field': 'Mark', 'before': 'A', 'after': 'B'},
    {'element_id': 102, 'field': 'Mark', 'before': 'A', 'after': 'B'}], dry['diff'])
check('inner call: dry_run stripped, inner flag set',
      'dry_run' not in inner_calls[0] and inner_calls[0].get(S.T3LabAIServer._DIFF_INNER))
_reset()
real = D._run_with_diff('doc', None, 'bulk_set_parameter',
                        {'parameter_name': 'Mark', 'value': 'B'}, None)
check('real run: assimilated', TG_LOG == ['start', 'assimilate'], TG_LOG)
check('real run: model changed', STATE[101] == 'B' and STATE[103] == 'C')
check('real run diff == dry-run diff', real['diff'] == dry['diff'])
check('real run: applied', real['applied'] is True and real['dry_run'] is False)
_reset()
err = D._run_with_diff('doc', None, 'set_parameter', {'value': 'bad'}, None)
check('tool error: rolled back, error returned as is',
      TG_LOG == ['start', 'rollback'] and 'diff' not in err and err.get('error'), err)
_reset()
try:
    D._run_with_diff('doc', None, 'set_parameter', {'value': 'boom'}, None)
    raised = False
except RuntimeError:
    raised = True
check('tool exception: rolled back and re-raised', raised and TG_LOG == ['start', 'rollback'],
      TG_LOG)
_reset()
D.DIFF_ROWS = 1
cut = D._run_with_diff('doc', None, 'bulk_set_parameter',
                       {'parameter_name': 'Mark', 'value': 'B', 'dry_run': True}, None)
check('diff capped with real total', len(cut['diff']) == 1 and cut['diff_total'] == 2
      and cut.get('diff_truncated'), cut)

R = S.T3LabAIServer._replace_text
check('replace: case-insensitive by default', R(u'Tầng 1 / tầng 2', u'TẦNG', u'Lvl', False)
      == u'Lvl 1 / Lvl 2')
check('replace: match_case', R(u'Wall wall', u'wall', u'X', True) == u'Wall X')
check('replace: backslash in replacement kept literally',
      R(u'a-b', u'-', u'\\1', False) == u'a\\1b')
check('replace: regex chars in find are literal', R(u'1.5 x 1x5', u'1.5', u'2', False)
      == u'2 x 1x5')

print('[registered and routed]')
REG = server_registry.registry()
for name in sorted(S.T3LabAIServer._DIFF_TOOLS):
    check(name + ' declares dry_run', 'dry_run' in REG[name]['inputSchema']['properties'])
check('edit_text_notes runs on the main thread', 'edit_text_notes' in S.T3LabAIServer._WRITE_TOOLS)
check('edit_text_notes needs the active model (it may read the view)',
      'edit_text_notes' not in S.T3LabAIServer._BACKGROUND_DOC_TOOLS)
r = D._run_with_diff('doc', None, 'edit_text_notes', {'find': 'a', 'view_only': True}, None)
check('view_only without a view: refused, never the whole model',
      r.get('nothing_ran') and 'active view' in r['error'], r)
_db.FilteredElementCollector = lambda *a: types.SimpleNamespace(OfClass=lambda c: ELEMS)
_db.TextNote = _Elem
check('element_ids=[] edits nothing, never the whole model',
      D._text_note_targets('doc', None, {'element_ids': []}) == []
      and len(D._text_note_targets('doc', None, {})) == 3)
_db.FilteredElementCollector = lambda *a: types.SimpleNamespace(
    WhereElementIsNotElementType=lambda: ELEMS)
check('bulk_set_parameter: element_ids=[] changes nothing, never the whole model',
      D._bulk_targets('doc', {'element_ids': []}) == ([], None)
      and len(D._bulk_targets('doc', {})[0]) == 3)
head, _d = CS.summarize('bulk_set_parameter', {'category': 'Walls', 'parameter_name': 'Mark',
                                               'value': 'A', 'dry_run': True})
check('the question says a dry run changes nothing', head.startswith('Preview only'), head)
head, _d = CS.summarize('edit_text_notes', {'find': 'LVL', 'replace': 'Level'})
check('edit_text_notes summary names its reach', 'every text note in the model' in head, head)

print('')
if FAILURES:
    print('{} FAILED: {}'.format(len(FAILURES), ', '.join(FAILURES)))
    sys.exit(1)
print('all passed')
