# -*- coding: utf-8 -*-
"""The call log of Agent Studio (core/studio_log.py): only while a Studio is open, no
arguments or code, readable by agent_studio.AuditTail; and `bridge.py studio` end to end.
The Revit side (DocumentChanged) must be checked in Revit. Plain CPython 3."""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import types
import unittest
import urllib.request

sys.dont_write_bytecode = True
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(ROOT, 'lib')
sys.path.insert(0, LIB)
from core import agent_studio as A     # noqa: E402
from core import studio_log as L       # noqa: E402


class Ids(object):
    def __init__(self, n):
        self.Count = n


class LogTests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir, True)
        os.environ['T3LAB_STUDIO_DIR'] = self.dir
        self.addCleanup(os.environ.pop, 'T3LAB_STUDIO_DIR', None)
        self.app = types.SimpleNamespace(Application=None, ActiveUIDocument=types.SimpleNamespace(
            Document=types.SimpleNamespace(Title='Tower')))

    def open_studio(self):
        with open(os.path.join(self.dir, L.RUNNING_FILE), 'w') as f:
            f.write('{}')

    def run_tool(self, result=None, exception=None, agent='claude-ai'):
        L.begin(self.app)
        L._on_changed(None, types.SimpleNamespace(
            GetAddedElementIds=lambda: Ids(2), GetModifiedElementIds=lambda: Ids(1),
            GetDeletedElementIds=lambda: Ids(0)))
        L.end(self.app, types.SimpleNamespace(
            tool_name='create_wall', arguments={'secret': 'S3'}, agent=agent,
            result=result, exception=exception), time.time())

    def calls(self):
        tail = A.AuditTail(os.path.join(self.dir, 'log'))
        tail.poll()
        return list(tail.calls)

    def test_nothing_without_a_studio(self):
        self.run_tool({'success': True})
        self.assertEqual(os.listdir(self.dir), [])

    def test_a_call(self):
        self.open_studio()
        self.run_tool({'success': True, 'note': 'S3'})
        self.run_tool({'error': 'No level'})
        self.run_tool(exception=ValueError('boom'), agent=None)
        ok, bad, crash = self.calls()
        self.assertEqual((ok['agent'], ok['status'], ok['added'], ok['modified'], ok['document']),
                         ('claude-desktop', 'ok', 2, 1, 'Tower'))
        self.assertLess(abs(ok['at'] - time.time()), 5)
        self.assertEqual((bad['status'], bad['error']), ('error', 'No level'))
        self.assertEqual((crash['agent'], crash['status']), ('t3lab-assistant', 'error'))
        name = os.listdir(os.path.join(self.dir, 'log'))[0]
        with open(os.path.join(self.dir, 'log', name)) as f:
            self.assertNotIn('S3', f.read())

    def test_older_days_go(self):
        self.open_studio()
        os.makedirs(os.path.join(self.dir, 'log'))
        old = os.path.join(self.dir, 'log', 'audit-2020-01-01.jsonl')
        open(old, 'w').close()
        self.run_tool({})
        self.assertFalse(os.path.exists(old))

    def test_same_places_as_the_studio(self):
        self.assertEqual(L.RUNNING_FILE, A.RUNNING_FILE)
        self.assertEqual(L.studio_dir(), A.studio_dir())

    def test_server_wraps_the_tool_run(self):
        with open(os.path.join(LIB, 'core', 'server.py'), encoding='utf-8') as f:
            src = f.read()
        run = src.split('        def Execute(self, app):', 1)[1].split('        def GetName', 1)[0]
        self.assertLess(run.index('studio_log.begin(app)'), run.index('_execute_tool_in_context('))
        self.assertLess(run.index('task.done.set()\n                studio_log'),
                        run.index('agent_cursors.notify(app, task)', run.index('studio_log.end')))

    def test_deployed_studio_runs(self):
        """The files bridge_deploy copies are enough: no import from the extension."""
        import bridge_deploy as D
        target = os.path.join(self.dir, 'deployed')
        path, error, _names = D.deploy(target)
        self.assertIsNone(error)
        proc = subprocess.Popen([sys.executable, '-E', path, 'studio', '--no-open'], cwd=self.dir,
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        self.addCleanup(proc.stdout.close)
        self.addCleanup(proc.wait)
        self.addCleanup(proc.kill)
        line = proc.stdout.readline().decode()
        url, token = re.search(r'(http://127\.0\.0\.1:\d+/)#(\w+)', line).groups()
        ask = urllib.request.build_opener(urllib.request.ProxyHandler({})).open
        self.assertIn(b'three.min.js', ask(url, timeout=10).read())
        self.assertGreater(len(ask(url + 'three.min.js', timeout=10).read()), 500000)
        state = json.loads(ask(urllib.request.Request(
            url + 'api/state', headers={A.TOKEN_HEADER: token}), timeout=10).read().decode())
        self.assertEqual(state['approvals'], [])
        self.assertIn('claude-code', state['can_start'])


if __name__ == '__main__':
    unittest.main()
