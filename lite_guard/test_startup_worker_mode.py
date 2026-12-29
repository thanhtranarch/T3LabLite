#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""startup.py in the Revit BatchOut starts to export: only the export, no dialog or patch."""
import os
import sys
import unittest
from types import SimpleNamespace
from unittest import mock

from batchout_fakes import JobCase, worker

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STARTUP = os.path.join(ROOT, 'startup.py')


class Event(object):
    def __init__(self):
        self.handlers = []

    def __iadd__(self, handler):
        self.handlers.append(handler)
        return self

    def __isub__(self, handler):
        self.handlers.remove(handler)
        return self


class Startup(JobCase):
    def start(self, env):
        with open(STARTUP, encoding='utf-8') as f:
            source = f.read()
        # main() reports instead of patching this machine's pyRevit
        source = source.replace('\n# No dialog, patch', '\ndef main():\n    RAN.append(1)\n\n\n# No dialog, patch')
        self.revit = SimpleNamespace(Idling=Event(), ApplicationClosing=Event(),
                                     GetRibbonPanels=lambda: [])
        scope = {'__name__': 'startup', '__file__': STARTUP, '__revit__': self.revit, 'RAN': []}
        with mock.patch.dict(os.environ, env):
            exec(compile(source, STARTUP, 'exec'), scope)
        return scope['RAN']

    def test_normal_start_is_untouched(self):
        self.assertEqual(self.start({}), [1])
        self.assertEqual(self.revit.Idling.handlers, [])

    def test_worker_start_runs_the_job_once_and_ends_the_process(self):
        folder = self.make_job(1)
        self.assertEqual(self.start({'T3LAB_BATCHOUT_JOB': folder}), [])
        self.assertEqual(len(self.revit.Idling.handlers), 1)
        process = mock.Mock()
        diagnostics = SimpleNamespace(Process=process)
        sender = object()
        with mock.patch.object(worker, 'RevitAdapter') as adapter, \
                mock.patch.object(worker, 'run') as run, \
                mock.patch.dict(sys.modules, {'System': SimpleNamespace(Diagnostics=diagnostics),
                                              'System.Diagnostics': diagnostics}):
            self.revit.Idling.handlers[0](sender, None)
        adapter.assert_called_once_with(sender, folder)
        run.assert_called_once_with(folder, adapter.return_value)
        process.GetCurrentProcess.return_value.Kill.assert_called_once_with()
        self.assertEqual(self.revit.Idling.handlers, [])

    def test_a_worker_that_never_starts_closes_itself(self):
        folder = self.make_job(1)
        process, timers = mock.Mock(), []
        modules = {'System': SimpleNamespace(),
                   'System.Diagnostics': SimpleNamespace(Process=process),
                   'System.Threading': SimpleNamespace(
                       Timer=lambda *a: timers.append(a), TimerCallback=lambda f: f)}
        with mock.patch.dict(sys.modules, modules):
            self.start({'T3LAB_BATCHOUT_JOB': folder})
            self.assertEqual(timers[0][2], 600000)
            timers[0][0](None)
            self.assertEqual(process.GetCurrentProcess.return_value.Kill.call_count, 1)
            with open(os.path.join(folder, 'events.jsonl'), 'a') as f:     # it did start
                f.write('{"e": "worker_started"}\n')
            timers[0][0](None)
        self.assertEqual(process.GetCurrentProcess.return_value.Kill.call_count, 1)

    def test_a_job_that_is_gone_still_means_no_dialogs(self):
        self.assertEqual(self.start({'T3LAB_BATCHOUT_JOB': os.path.join(self.tmp, 'gone')}), [])
        self.assertEqual(self.revit.Idling.handlers, [])


class Hooks(unittest.TestCase):
    """pyRevit runs hooks in every Revit; opening the copy must not start an MCP server."""

    def server_calls(self, hook, env):
        paths = SimpleNamespace(load_settings=lambda: {})
        service = mock.Mock()
        modules = {'core': SimpleNamespace(paths=paths), 'core.paths': paths,
                   'Services.mcp_service': SimpleNamespace(MCPService=service)}
        path = os.path.join(os.path.dirname(STARTUP), 'hooks', hook)
        with open(path, encoding='utf-8') as f, mock.patch.dict(sys.modules, modules), \
                mock.patch.dict(os.environ, env):
            exec(compile(f.read(), path, 'exec'), {'__name__': 'hook', '__file__': path})
        return service.start_server.call_count

    def test_no_mcp_server_in_the_export_process(self):
        for hook in ('doc-opened.py', 'doc-created.py'):
            self.assertEqual(self.server_calls(hook, {}), 1, hook)
            self.assertEqual(self.server_calls(hook, {'T3LAB_BATCHOUT_JOB': 'x'}), 0, hook)


if __name__ == '__main__':
    unittest.main()
