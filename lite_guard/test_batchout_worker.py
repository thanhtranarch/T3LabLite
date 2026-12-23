#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Services/batchout_worker.py: the export loop of the second Revit (fake Revit)."""
import os
import sys
import unittest
from types import SimpleNamespace
from unittest import mock

from batchout_fakes import Crash, FakeAdapter, JobCase, job, worker, write_cad


class Loop(JobCase):
    def test_happy_path(self):
        folder = self.make_job(2)
        self.assertEqual(worker.run(folder, FakeAdapter()), 'finished')
        self.assertEqual(self.events(folder), [
            'worker_started', 'doc_opened', 'sheet_started', 'sheet_done', 'sheet_started',
            'sheet_done', 'finished'])
        files = [r['file'] for r in self.state(folder)['items'].values()]
        self.assertTrue(all(os.path.isfile(os.path.join(folder, f)) for f in files))

    def test_the_sheet_is_on_disk_before_the_native_call(self):
        folder = self.make_job(1)
        seen = []
        adapter = FakeAdapter(on_export=lambda index: seen.append(self.events(folder)[-1]))
        worker.run(folder, adapter)
        self.assertEqual(seen, ['sheet_started'])

    def test_refused_sheet_does_not_stop_the_others(self):
        folder = self.make_job(3)
        worker.run(folder, FakeAdapter(refuse=(1,)))
        state = self.state(folder)
        self.assertEqual((state['done'], state['failed']), (2, 1))
        self.assertEqual(state['items'][1]['reason'], 'Revit refused')

    def test_nothing_is_written_after_a_crash_and_the_next_run_goes_on(self):
        folder = self.make_job(3)
        with self.assertRaises(Crash):
            worker.run(folder, FakeAdapter(crash={1: None}))
        self.assertEqual(self.events(folder)[-1], 'sheet_started')
        job.append_event(folder, 'worker_lost', reason='crashed')
        second = FakeAdapter()
        worker.run(folder, second)
        self.assertEqual(second.calls, [(1, None), (2, None)])

    def test_stop_and_memory_limit_end_between_two_sheets(self):
        folder = self.make_job(3)
        adapter = FakeAdapter(on_export=lambda index: job.request_stop(folder))
        self.assertEqual(worker.run(folder, adapter), 'stopped')
        self.assertEqual(self.state(folder)['done'], 1)
        folder = self.make_job(3, limits={'recycle_mb': 500})
        self.assertEqual(worker.run(folder, FakeAdapter(mb=600)), 'recycle')
        self.assertEqual(self.state(folder)['queued'], 2)

    def test_a_model_that_cannot_be_opened_is_fatal_not_a_crash(self):
        folder = self.make_job(1)
        self.assertEqual(worker.run(folder, FakeAdapter(
            open_error=worker.WorkerFatal('links missing'))), 'fatal')
        self.assertEqual(self.state(folder)['fatal'], 'links missing')

    def test_the_elements_rung_is_skipped_when_nothing_is_named(self):
        folder = self.make_job(1)
        job.append_event(folder, 'safe_mode', items=[0])
        adapter = FakeAdapter()
        worker.run(folder, adapter)
        self.assertEqual(adapter.calls, [(0, 'wireframe')])
        self.assertEqual(self.state(folder)['items'][0]['safe'], 'wireframe')

    def test_only_one_extension_takes_the_job(self):
        folder = self.make_job(1)
        self.assertEqual([worker.claim(folder), worker.claim(folder)], [True, False])


class Cad(JobCase):
    """RevitAdapter._export with a fake document: DWG files as Revit names them."""

    def export(self, cad, fmt='dwg'):
        from Services import batchout_safe, sheet_export
        folder = self.make_job(1, formats=(fmt,), cad=cad)
        self.asked, self.hidden = [], []

        def native(out_dir, stem, ids, options):
            self.asked.append((stem, options))
            write_cad(out_dir, stem, fmt, beside=('-View-1.dwg', 'logo.png'))
            return True
        adapter = worker.RevitAdapter.__new__(worker.RevitAdapter)
        adapter.folder, adapter._cad = folder, {}
        adapter.doc = SimpleNamespace(GetElement=lambda key: key, Export=native)
        manifest = job.read_manifest(folder)
        modules = {'Autodesk': mock.Mock(), 'Autodesk.Revit': mock.Mock(),
                   'Autodesk.Revit.Exceptions': SimpleNamespace(InvalidOperationException=KeyError)}
        with mock.patch.dict(sys.modules, modules), \
                mock.patch.object(sheet_export, '_ids', list), \
                mock.patch.object(sheet_export, 'cad_options',
                                  lambda doc, f, s, for_sheets: ((f, s, for_sheets), ['no setup'])), \
                mock.patch.object(batchout_safe, 'hide_images',
                                  lambda doc, element, group: self.hidden.append(element)):
            path = adapter._export(dict(manifest['items'][0], rung=None), manifest,
                                   os.path.join(folder, 'out'))
        self.assertEqual(self.state(folder)['notes'], ['no setup'])
        return sorted(os.listdir(os.path.dirname(path)))

    def test_final_name_in_a_folder_of_its_own(self):
        cad = {'export_setup': 'ISO'}
        self.assertEqual(self.export(cad), ['A1-View-1.dwg', 'A1.dwg', 'logo.png'])
        self.assertEqual(self.asked, [('A1', ('dwg', cad, True))])
        self.assertEqual(self.hidden, [])

    def test_skip_images(self):
        self.assertEqual(self.export({'skip_images': True}), ['A1-View-1.dwg', 'A1.dwg'])
        self.assertEqual(self.hidden, ['uid-0'])

    def test_dgn(self):
        self.assertEqual(self.export({}, 'dgn'), ['A1.dgn'])


if __name__ == '__main__':
    unittest.main()
