#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""run_as_one_undo: one group, all or nothing (fake group; no Revit).

    python lite_guard/test_tools_batch.py
"""
import os
import sys

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))

from core import tool_specs                      # noqa: E402
from core.tools import batch as B                # noqa: E402

FAILURES = []


def check(name, ok, detail=''):
    print('  {}  {}'.format('ok  ' if ok else 'FAIL', name))
    if not ok:
        FAILURES.append(name)
        if detail != '':
            print('        {}'.format(detail))


class Group(object):
    def __init__(self):
        self.log = []

    def Start(self):
        self.log.append('start')

    def Assimilate(self):
        self.log.append('assimilate')

    def RollBack(self):
        self.log.append('rollback')

    def HasStarted(self):
        return 'start' in self.log

    def HasEnded(self):
        return self.log[-1] in ('assimilate', 'rollback')


class Spec(object):
    def __init__(self, effect='write', destructive=False):
        self.effect, self._d = effect, destructive

    def is_destructive(self, args):
        return self._d


SPECS = {'move': Spec(), 'tag': Spec(), 'read': Spec('read'), 'export': Spec('file'),
         'wipe': Spec(destructive=True)}
CALLS = []


def runner(tool, doc, args):
    CALLS.append((tool, args))
    if args.get('boom'):
        raise RuntimeError('boom')
    return {'error': 'no'} if args.get('fail') else {'success': True}


def run(steps, **extra):
    g = Group()
    del CALLS[:]
    out = B.run_as_one_undo(None, dict(extra, steps=steps), group=lambda d, t: g,
                            runner=runner, specs=SPECS.get)
    return out, g.log


print('[steps]')
out, log = run([{'tool': 'move', 'args': {}}, {'tool': 'tag', 'args': {'a': 1}}])
check('all ok: one group, assimilated', log == ['start', 'assimilate'] and out['applied']
      and out['undo_steps'] == 1 and [c[0] for c in CALLS] == ['move', 'tag'], (out, log))
out, log = run([{'tool': 'move', 'args': {}}, {'tool': 'tag', 'args': {'fail': 1}},
                {'tool': 'move', 'args': {}}])
check('a failed step: rolled back, later steps not run', log == ['start', 'rollback']
      and out['failed_step'] == 2 and out['rolled_back'] and not out['applied']
      and len(CALLS) == 2 and 'error' in out, (out, log))
out, log = run([{'tool': 'move', 'args': {}}], dry_run=True)
check('dry run: ran, rolled back', log == ['start', 'rollback'] and out['dry_run']
      and not out['applied'] and out['success'] and out['undo_steps'] == 0, (out, log))
try:
    run([{'tool': 'move', 'args': {'boom': 1}}])
    check('an exception rolls back and is raised', False)
except RuntimeError:
    check('an exception rolls back and is raised', True)

print('[refused before the group opens]')
for steps, word in (([], 'list'), ('x', 'list'), ([{'tool': 'move'}] * 21, 'At most'),
                    ([{'tool': 'export', 'args': {}}], 'files'),
                    ([{'tool': 'wipe', 'args': {}}], 'destructive'),
                    ([{'tool': B.NAME, 'args': {}}], 'itself'),
                    ([{'tool': 'send_code_to_revit', 'args': {}}], 'not available'),
                    ([{'tool': 'move', 'args': [1]}], 'needs'), ([{'args': {}}], 'needs')):
    out, log = run(steps)
    check('refused: {}'.format(word), out.get('nothing_ran') and log == [] and not CALLS
          and word in out['steps'][0]['error'], (out, log))

print('[spec]')
spec = tool_specs.get(B.NAME)
check('registered as a write tool with dry_run', spec is not None and spec.effect == 'write'
      and 'dry_run' in spec.properties and spec.required == ['steps'])
check('real specs: a file tool and itself are refused', [b['step'] for b in B.check_steps(
    [{'tool': 'export_sheets', 'args': {}}, {'tool': B.NAME, 'args': {}},
     {'tool': 'tidy_annotations', 'args': {}}], tool_specs.get)] == [1, 2],
      B.check_steps([{'tool': 'export_sheets', 'args': {}}], tool_specs.get))

print('')
if FAILURES:
    print('{} FAILED: {}'.format(len(FAILURES), ', '.join(FAILURES)))
    sys.exit(1)
print('all passed')
