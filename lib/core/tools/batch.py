# -*- coding: utf-8 -*-
"""Several tool calls as one undo step (docs/cli.md, `batch --one-undo`).

One TransactionGroup inside ONE ExternalEvent.Execute, assimilated at the end: a
group cannot outlive the Execute that opened it (server.py, withdrawn B4,
2026-08-11), so the steps come in one call. NEEDS VERIFICATION in Revit.
Test: lite_guard/test_tools_batch.py.
"""
from __future__ import unicode_literals

from core.tool_specs import ToolSpec

NAME = 'run_as_one_undo'
MAX_STEPS = 20


def _revit_group(doc, title):
    from Autodesk.Revit.DB import TransactionGroup
    return TransactionGroup(doc, title)


def check_steps(steps, specs):
    """Problems of a step list, as [{'step', 'tool', 'error'}]; [] = may run.
    Only tools declared as ToolSpec, no file tools (save / sync / export cannot
    run inside a group), nothing destructive, no nesting."""
    if not isinstance(steps, list) or not steps:
        return [{'step': 0, 'tool': '', 'error': 'steps must be a list of {"tool", "args"}.'}]
    if len(steps) > MAX_STEPS:
        return [{'step': 0, 'tool': '', 'error': 'At most {} steps ({} given).'.format(
            MAX_STEPS, len(steps))}]
    bad = []
    for n, step in enumerate(steps, 1):
        tool = step.get('tool') if isinstance(step, dict) else None
        args = step.get('args', {}) if isinstance(step, dict) else None
        spec = specs(tool) if tool else None
        if not tool or not isinstance(args, dict):
            error = 'needs "tool" and "args" (an object).'
        elif tool == NAME:
            error = 'cannot contain itself.'
        elif spec is None:
            error = 'is not available inside one undo step (call it on its own).'
        elif spec.effect == 'file':
            error = 'writes files; it cannot run inside an undo group.'
        elif spec.is_destructive(args):
            error = 'is destructive here; call it on its own so it is confirmed.'
        else:
            continue
        bad.append({'step': n, 'tool': tool or '', 'error': error})
    return bad


def run_as_one_undo(doc, args, group=None, runner=None, specs=None):
    from core import tool_specs
    specs = specs or tool_specs.get
    runner = runner or tool_specs.run
    steps = args.get('steps')
    bad = check_steps(steps, specs)
    if bad:
        return {'error': 'Steps are wrong. Nothing ran.', 'nothing_ran': True, 'steps': bad}
    dry = bool(args.get('dry_run'))
    title = '{}'.format(args.get('name') or 'T3Lab AI batch')[:60]
    tg = (group or _revit_group)(doc, title)
    tg.Start()
    rows, failed = [], None
    try:
        for n, step in enumerate(steps, 1):
            result = runner(step['tool'], doc, dict(step.get('args') or {}))
            ok = isinstance(result, dict) and not result.get('error')
            rows.append({'step': n, 'tool': step['tool'], 'state': 'ok' if ok else 'failed',
                         'result': result})
            if not ok:
                failed = n
                break
        if failed or dry:
            tg.RollBack()
        else:
            tg.Assimilate()
    except Exception:
        try:
            if tg.HasStarted() and not tg.HasEnded():
                tg.RollBack()
        except Exception:
            pass
        raise
    out = {'steps': rows, 'total': len(steps), 'dry_run': dry,
           'applied': not dry and not failed, 'success': not failed, 'undo_steps': 0}
    if failed:
        out.update(error='Step {} ({}) failed: every step was rolled back.'.format(
            failed, steps[failed - 1]['tool']), failed_step=failed, rolled_back=True)
    elif dry:
        out['note'] = 'Dry run: every step ran and was rolled back.'
    else:
        out['undo_steps'] = 1
        out['undo_name'] = title
    return out


SPECS = [
    ToolSpec(
        NAME,
        ('Run several tool calls as ONE undo step: all succeed, or all are rolled back. '
         'steps: [{"tool", "args"}] (max 20). Not for tools that save, sync or export '
         'files, nor destructive calls. dry_run: run every step, then roll back.'),
        run_as_one_undo,
        properties={
            'steps': {'type': 'array', 'items': {'type': 'object'},
                      'description': '[{"tool": name, "args": {...}}], in order.'},
            'name': {'type': 'string', 'description': 'Name shown in Revit\'s Undo list.'},
            'dry_run': {'type': 'boolean', 'description': 'Run, then roll everything back.'},
        },
        required=('steps',), effect='write', placement=('modify',), verify=('self',),
        title_vi='Chạy nhiều lệnh thành một bước Undo',
        keywords=['one undo', 'batch', 'undo group', 'một undo', 'gom undo', 'atomic']),
]
