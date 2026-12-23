# -*- coding: utf-8 -*-
"""
CPython 3 test for core/file_watcher.py: the task watcher runs code with no
token, so it starts on its own only after an opt-in, never runs a task file
left from before start(), and never runs code off Revit's main thread.

Run:  python lite_guard/test_file_watcher.py
Exit 0 = all pass. Temp APPDATA + HOME, no Revit.
"""
import json
import os
import re
import shutil
import sys
import tempfile
import time
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

TMP = tempfile.mkdtemp(prefix='t3lab_file_watcher_')
os.environ['APPDATA'] = TMP
os.environ['HOME'] = TMP
os.environ['USERPROFILE'] = TMP

from core import file_watcher as fw          # noqa: E402
from Services.mcp_service import MCPService  # noqa: E402


class WatcherOptIn(unittest.TestCase):

    def setUp(self):
        os.makedirs(fw.T3LAB_DATA_DIR, exist_ok=True)
        for p in (fw.TASK_FILE, fw.RESULT_FILE, fw.TASK_PY_FILE, fw.RESULT_TXT):
            if os.path.exists(p):
                os.remove(p)
        self.w = fw.TaskFileWatcher()

    def tearDown(self):
        self.w.stop()
        time.sleep(0.6)
        fw.set_auto_start(False)

    def _wait(self, path, timeout=3.0):
        deadline = time.time() + timeout
        while time.time() < deadline:
            if os.path.exists(path):
                time.sleep(0.05)
                with open(path) as f:
                    return f.read()
            time.sleep(0.1)
        return None

    def test_data_dir_is_temp(self):
        self.assertTrue(os.path.abspath(fw.T3LAB_DATA_DIR).startswith(TMP))

    def test_off_by_default(self):
        self.assertFalse(fw.auto_start_enabled())
        self.assertFalse(self.w.start_if_enabled())
        self.assertFalse(self.w.is_running)
        fw.set_auto_start(True)
        self.assertTrue(fw.auto_start_enabled())
        self.assertTrue(self.w.start_if_enabled())
        self.assertTrue(self.w.is_running)

    def test_only_true_opts_in(self):
        from core import paths
        for value in ('true', 1, 'yes', None):
            paths.set_setting(fw.AUTO_START_KEY, value)
            self.assertFalse(fw.auto_start_enabled(), repr(value))

    def test_old_json_task_is_not_run(self):
        with open(fw.TASK_FILE, 'w') as f:
            json.dump({'task_id': 'left-over', 'code': 'result = "old"'}, f)
        self.w.start()
        self.assertIsNone(self._wait(fw.RESULT_FILE, 1.5),
                          'a task written before start() ran')
        with open(fw.TASK_FILE, 'w') as f:
            json.dump({'task_id': 'new', 'code': 'result = "new"'}, f)
        res = json.loads(self._wait(fw.RESULT_FILE) or 'null')
        self.assertIsNotNone(res)
        self.assertEqual((res['task_id'], res['output']), ('new', 'new'))

    def test_old_py_task_is_not_run(self):
        with open(fw.TASK_PY_FILE, 'w') as f:
            f.write('result = "old"\n')
        self.w.start()
        self.assertIsNone(self._wait(fw.RESULT_TXT, 1.5),
                          'a task.py written before start() ran')
        with open(fw.TASK_PY_FILE, 'w') as f:
            f.write('result = "newer"\n')
        self.assertEqual(self._wait(fw.RESULT_TXT), 'newer')

    def test_no_direct_run_inside_revit(self):
        # HAS_REVIT_UI without an ExternalEvent = the watcher's own thread.
        ran = []
        old = fw.HAS_REVIT_UI
        fw.HAS_REVIT_UI = True
        try:
            self.w._exec_direct({'task_id': 't1', 'code': 'ran.append(1)'})
        finally:
            fw.HAS_REVIT_UI = old
        res = json.loads(self._wait(fw.RESULT_FILE) or 'null')
        self.assertEqual(res['status'], 'error')
        self.assertIn('main thread', res['error'])
        self.assertEqual(ran, [])


    def test_utf8_task_and_result(self):
        """2.7 / Windows: open() used the ANSI page, Vietnamese came out broken."""
        self.w.start()
        with open(fw.TASK_PY_FILE, 'wb') as f:
            f.write(b'\xef\xbb\xbf' + u'result = u"T\u01b0\u1eddng"\n'.encode('utf-8'))
        self.assertIsNotNone(self._wait(fw.RESULT_TXT))
        with open(fw.RESULT_TXT, 'rb') as f:
            self.assertEqual(f.read(), u'T\u01b0\u1eddng'.encode('utf-8'))

    def test_task_that_is_not_utf8_gets_an_answer(self):
        self.w.start()
        with open(fw.TASK_PY_FILE, 'wb') as f:
            f.write(b'result = "T\xd0"\n')
        self.assertIn('UTF-8', self._wait(fw.RESULT_TXT) or '')


class PlainTaskIsReadWhole(unittest.TestCase):
    """task.py is read only once its writer is done (2026-12-23: a poll between
    truncate and write ran empty code). Polls by hand, so no timing."""

    def setUp(self):
        os.makedirs(fw.T3LAB_DATA_DIR, exist_ok=True)
        for p in (fw.TASK_FILE, fw.RESULT_FILE, fw.TASK_PY_FILE, fw.RESULT_TXT):
            if os.path.exists(p):
                os.remove(p)
        self.w = fw.TaskFileWatcher()
        self.ran = []
        self.w._dispatch = lambda task: self.ran.append(task['code'])

    def _poll(self, times=1):
        for _ in range(times):
            self.w._check_plain_task()

    @staticmethod
    def _write(code, mtime=None):
        with open(fw.TASK_PY_FILE, 'w') as f:
            f.write(code)
        if mtime is not None:
            os.utime(fw.TASK_PY_FILE, (mtime, mtime))

    def test_truncate_then_write(self):
        with open(fw.TASK_PY_FILE, 'w') as f:      # truncated, nothing written
            self._poll(3)
            self.assertEqual(self.ran, [], 'an empty task.py ran')
            f.write('result = 1\n')
            f.flush()
            self._poll()
            f.write('result = 2\n')
            f.flush()
            self._poll()
            self.assertEqual(self.ran, [], 'half a task.py ran')
        self._poll(4)
        self.assertEqual(self.ran, ['result = 1\nresult = 2\n'])

    def test_write_finished_within_one_mtime_tick(self):
        """Truncate and write can share one mtime: the size tells them apart."""
        self._write('', mtime=1000)
        self._poll(2)
        self._write('result = 1\n', mtime=1000)
        self._poll(3)
        self.assertEqual(self.ran, ['result = 1\n'])

    def test_write_during_the_read(self):
        self._write('result = "old"\n')
        real = fw._read_text

        def racing_read(path):
            fw._read_text = real
            text = real(path)
            self._write('result = "newer"\n')
            return text
        fw._read_text = racing_read
        try:
            self._poll(4)
        finally:
            fw._read_text = real
        self.assertEqual(self.ran, ['result = "newer"\n'])

    def test_file_locked_by_its_writer_is_tried_again(self):
        self._write('result = 1\n')
        real = fw._read_text

        def locked(path):
            raise IOError('sharing violation')
        fw._read_text = locked
        try:
            self._poll(3)
        finally:
            fw._read_text = real
        self._poll(2)
        self.assertEqual(self.ran, ['result = 1\n'])

    def test_each_rewrite_runs_once(self):
        self._write('result = 1\n', mtime=1000)
        self._poll(4)
        self._write('result = 2\n', mtime=1001)    # same size, new mtime
        self._poll(4)
        self._write('result = 2\n', mtime=1002)    # same code written again
        self._poll(4)
        self.assertEqual(self.ran, ['result = 1\n', 'result = 2\n', 'result = 2\n'])


class CPythonInRevit(unittest.TestCase):
    """A CPython thread freezes while Revit is idle (CLAUDE.md rule 8)."""

    def setUp(self):
        from Services import mcp_service as S
        self.S, self.calls = S, []
        self.old = (S._cpython_in_revit, S._run_ipy_host, fw.HAS_REVIT_UI)
        S._cpython_in_revit = lambda: True
        S._run_ipy_host = lambda action, *a, **k: (self.calls.append(action), (True, None))[1]
        fw.HAS_REVIT_UI = True
        self.anchor = getattr(sys, fw._PROCESS_WATCHER_KEY, None)
        if self.anchor is not None:
            delattr(sys, fw._PROCESS_WATCHER_KEY)

    def tearDown(self):
        self.S._cpython_in_revit, self.S._run_ipy_host, fw.HAS_REVIT_UI = self.old
        if self.anchor is not None:
            setattr(sys, fw._PROCESS_WATCHER_KEY, self.anchor)
        fw.set_auto_start(False)

    def test_start_and_stop_go_to_ironpython(self):
        self.assertEqual(MCPService.start_watcher(), (True, None))
        self.assertEqual(MCPService.stop_watcher(), (True, None))
        self.assertEqual(self.calls, ['start_watcher', 'stop_watcher'])

    def test_auto_start_only_after_the_opt_in(self):
        self.assertEqual(MCPService.auto_start_watcher(), (False, None))
        self.assertEqual(self.calls, [])
        fw.set_auto_start(True)
        self.assertEqual(MCPService.auto_start_watcher(), (True, None))
        self.assertEqual(self.calls, ['start_watcher'])

    def test_reading_the_status_creates_no_watcher(self):
        watcher = fw._get_process_watcher()
        self.assertIsInstance(watcher, fw._ForeignWatcher)
        self.assertFalse(watcher.get_status()['running'])


class ServiceOptIn(unittest.TestCase):

    def tearDown(self):
        MCPService.stop_watcher()
        time.sleep(0.6)
        fw.set_auto_start(False)

    def test_auto_start_respects_opt_in(self):
        self.assertEqual(MCPService.auto_start_watcher(), (False, None))
        self.assertFalse(MCPService.watcher_status()['running'])

    def test_toggle_is_the_opt_in(self):
        state, err = MCPService.toggle_watcher()
        self.assertEqual((state, err), ('running', None))
        self.assertTrue(fw.auto_start_enabled())
        state, err = MCPService.toggle_watcher()
        self.assertEqual((state, err), ('stopped', None))
        self.assertFalse(fw.auto_start_enabled())


class CallSites(unittest.TestCase):

    def test_automatic_starts_go_through_the_opt_in(self):
        """Only MCP Control's toggle may call start_watcher() / start()."""
        allowed = {os.path.join('Services', 'mcp_service.py'),
                   os.path.join('core', 'file_watcher.py'),
                   # what MCP Control's toggle runs, in IronPython
                   os.path.join('core', 'mcp_ipy_host.py')}
        pat = re.compile(r'\bstart_watcher\(\)|get_task_watcher\(\)\.start\(\)')
        hits = []
        for root, _dirs, files in os.walk(os.path.join(REPO, '')):
            for name in files:
                if not name.endswith('.py') or name == os.path.basename(__file__):
                    continue
                path = os.path.join(root, name)
                rel = os.path.relpath(path, LIB)
                if rel in allowed:
                    continue
                with open(path, encoding='utf-8', errors='replace') as f:
                    if pat.search(f.read()):
                        hits.append(rel)
        self.assertEqual(hits, [])


def tearDownModule():
    shutil.rmtree(TMP, ignore_errors=True)


if __name__ == '__main__':
    unittest.main(verbosity=1)
