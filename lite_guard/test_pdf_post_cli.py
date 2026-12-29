#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pdf_post in an external Python: the CLI, the queue and its fallbacks."""
import os
import sys
import tempfile
import time
import unittest
from unittest import mock

import pdf_samples
from Services import pdf_post_runner as R


class QueueTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(prefix='t3 việt ')     # space + non-ASCII, like a user name
        self.addCleanup(tmp.cleanup)
        self.dir = tmp.name
        self.done = {}

    def run_queue(self, queue, *names):
        for name in names:
            path = pdf_samples.write(os.path.join(self.dir, name + '.pdf'), (name,))
            queue.add(name, {'op': 'finish', 'path': path, 'pages': 1, 'has_viewports': True})
        end = time.time() + 60
        while queue.pending:
            self.assertLess(time.time(), end)
            for key, _request, result in queue.pump():
                self.done[key] = result
            time.sleep(0.02)
        return self.done

    def queue(self, python, **kwargs):
        return R.Queue(os.path.join(self.dir, 'post'), python, **kwargs)

    def test_a_result_of_an_earlier_queue_is_not_read(self):
        os.makedirs(os.path.join(self.dir, 'post'))
        with open(os.path.join(self.dir, 'post', 'request-1.json.result.json'), 'w') as f:
            f.write('{"status": "failed", "problems": ["old"]}')
        self.assertEqual(self.run_queue(self.queue(sys.executable), 'A1')['A1']['status'], 'ok')

    def test_external_python_does_the_full_job(self):
        done = self.run_queue(self.queue(sys.executable), 'A1', 'Tầng 2', 'A3')
        self.assertEqual(len(done), 3)
        for result in done.values():
            self.assertEqual((result['status'], result['note']), ('ok', ''))
            self.assertLess(result['after'], result['before'])

    def test_without_python_the_light_step_runs_and_says_so(self):
        result = self.run_queue(self.queue(None), 'A1')['A1']
        self.assertEqual((result['status'], result['note']), ('ok', R.NO_PYTHON))

    def test_python_that_cannot_be_started_or_dies_falls_back(self):
        result = self.run_queue(self.queue('/no/such/python'), 'A1')['A1']
        self.assertEqual(result['status'], 'ok')
        with mock.patch.object(R, 'CLI', '/no/such/cli.py'):
            result = self.run_queue(self.queue(sys.executable), 'A2')['A2']
        self.assertEqual(result['status'], 'ok')
        self.assertIn('stopped without a result', result['note'])

    def test_timeout_kills_the_process(self):
        slow = os.path.join(self.dir, 'slow.py')
        with open(slow, 'w') as f:
            f.write('import time; time.sleep(60)')
        with mock.patch.object(R, 'CLI', slow):
            began = time.time()
            result = self.run_queue(self.queue(sys.executable, timeout_s=0.3), 'A1')['A1']
        self.assertLess(time.time() - began, 20)
        self.assertIn('timeout', result['note'])

    def test_the_store_stub_is_not_a_python(self):
        self.assertFalse(R._usable('C:\\Users\\x\\AppData\\Local\\Microsoft\\WindowsApps\\python.exe'))


if __name__ == '__main__':
    unittest.main()
