#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Services/batchout_remote.py: export_sheets isolated=true, polled by job_id."""
import os
import time
import unittest
from types import SimpleNamespace
from unittest import mock

from batchout_fakes import FakeAdapter, FakeLauncher, JobCase, job
from Services import batchout_remote as R
from Services import pdf_post_runner


class Remote(JobCase):
    def setUp(self):
        super().setUp()
        for patcher in (mock.patch.object(pdf_post_runner, 'find_python', return_value=None),
                        mock.patch.object(R.sheet_export, 'sheet_values', lambda doc, sheet, p: sheet),
                        mock.patch.object(R.sheet_export, 'file_stem', lambda p, sheet: sheet.SheetNumber)):
            patcher.start()
            self.addCleanup(patcher.stop)
        self.model = os.path.join(self.tmp, 'm.rvt')
        with open(self.model, 'wb') as f:
            f.write(b'x' * 100)
        self.info = {'title': 'M', 'path': self.model, 'workshared': False, 'cloud': False,
                     'modified': False, 'guid': '', 'open_worksets': None, 'links': []}

    def start(self, launcher=None, fmt='pdf', **settings):
        self.launcher = launcher or FakeLauncher()
        rows = [{'number': n, 'name': 'Plan', 'sheet': SimpleNamespace(UniqueId='u' + n, SheetNumber=n)}
                for n in ('A1', 'A2')]
        doc = SimpleNamespace(Application=SimpleNamespace(VersionNumber='2026'))
        with mock.patch.object(R.batchout_snapshot, 'doc_info', return_value=self.info):
            return R.start(doc, fmt, rows, self.out, dict({'pattern': '{SheetNumber}'}, **settings),
                           self.launcher)

    def poll_out(self, first):
        end = time.time() + 30
        while time.time() < end:
            out = R.poll(first['job_id'])
            if out['done']:
                return out
        self.fail(out)

    def test_start_poll_done(self):
        first = self.start()
        self.assertEqual((first['done'], first['phase']), (False, 'starting'))
        out = self.poll_out(first)
        self.assertTrue(out['success'])
        self.assertEqual([os.path.basename(p) for p in out['files']], ['A1.pdf', 'A2.pdf'])
        self.assertIn('error', R.poll(first['job_id']))
        self.assertFalse(os.path.exists(os.path.join(job.jobs_root(), first['job_id'])))

    def test_dwg_with_its_xrefs(self):
        out = self.poll_out(self.start(fmt='dwg'))
        self.assertTrue(out['success'])
        self.assertEqual([os.path.basename(p) for p in out['files']], ['A1.dwg', 'A2.dwg'])
        self.assertTrue(os.path.isfile(os.path.join(self.out, 'A1-View-1.dwg')))

    def test_crashing_sheet_is_named(self):
        out = self.poll_out(self.start(FakeLauncher(FakeAdapter(crash={1: None})), combined=True))
        self.assertFalse(out['success'])
        self.assertEqual(out['failed'], [{'sheet': 'A2', 'reason': job.CRASH_REASON}])
        self.assertEqual([os.path.basename(p) for p in out['files']], ['A1-A2_Combined (INCOMPLETE).pdf'])

    def test_a_restarted_server_finds_the_job_again(self):
        first = self.start()
        R._RUNNING.clear()
        with mock.patch.object(R.batchout_supervisor, 'Launcher', return_value=self.launcher):
            self.assertEqual(self.poll_out(first)['exported'], 2)

    def test_cannot_start(self):
        self.info['path'] = ''
        self.assertIn('never been saved', self.start()['error'])
        launcher = FakeLauncher()
        launcher.free = 100.0
        self.assertIn('memory', self.start(launcher)['error'])
        self.assertEqual(job.unfinished(), [])

    def test_unsaved_changes_are_said(self):
        self.info['modified'] = True
        self.assertIn('unsaved changes', self.start()['notes'][0])

    def test_a_job_id_is_not_a_path(self):
        self.assertIn('error', R.poll('../../etc'))


if __name__ == '__main__':
    unittest.main()
