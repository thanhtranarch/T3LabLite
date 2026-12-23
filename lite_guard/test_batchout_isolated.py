#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""GUI/BatchOutIsolated.py: the window side of the second Revit, with a fake window."""
import os
import sys
import time
import unittest
from types import SimpleNamespace
from unittest import mock

from batchout_fakes import FakeAdapter, FakeLauncher, JobCase, job, worker
from Services import batchout_supervisor

choose = mock.Mock()
with mock.patch.dict(sys.modules, {'GUI.T3Dialog': SimpleNamespace(choose=choose)}):
    from GUI import BatchOutIsolated as I


class Window(object):
    """What IsolatedExport uses of ExportManagerWindow."""

    def __init__(self, out):
        self.out, self.failed, self.delivered = out, [], {}
        self._failed_items, self._run_notes, self._failure_reasons = [], [], {}
        self._crash_history, self.safe = [], []
        self._used_filenames, self.left = set(), []
        self._overall_counter, self._input_lock, self._isolated = 0, None, None
        self.IsEnabled = True
        for name in ('stop_button', 'next_button', 'back_button', 'nav_toggle_selection',
                     'nav_toggle_format', 'nav_toggle_queue', 'progress_text'):
            setattr(self, name, SimpleNamespace(IsEnabled=True))
        self.queue = {}

    def _label_of(self, item):
        return item.SheetNumber

    def _queue_row(self, item, fmt):
        return self.queue.setdefault(item.SheetNumber, SimpleNamespace(Progress=0, Format=fmt))

    def _note_failure(self, item, fmt, reason):
        self.failed.append((item.SheetNumber, str(reason)))
        self._failed_items.append('{} ({}): {}'.format(item.SheetNumber, fmt, reason))

    def _pdf_delivered(self, event, item, exported, fmt='PDF'):
        if event['status'] == 'failed':
            exported.discard(event['key'])
            self._note_failure(item, fmt, event['problems'])
            return
        exported.add(event['key'])
        self.delivered[item.SheetNumber] = os.path.basename(event['path'])

    def _pdf_result(self, delivery, exported):
        return (1 if delivery.combined_path else 0) if delivery.combined else len(exported)

    def _note_safe_mode(self, number, fmt, rung, applied):
        self.safe.append((number, rung))

    def _set_row_reason(self, *args):
        pass

    _write_crash_history = _update_progress = update_export_item_progress = _set_row_reason

    def _reserve_filename(self, folder, stem, ext):
        return stem

    def export_to_dwg(self, items, folder):
        self.left += [i.SheetNumber for i in items]
        return len(items)

    def _run_in_api_context(self, work):
        work()
        return True

    def _ask_safe_mode(self, items):
        pass

    def _export_pdf_sheets(self, pairs, delivery, folder):
        import pdf_samples
        for key, item in pairs:
            delivery.add(key, pdf_samples.write(os.path.join(folder, item.SheetNumber + '.pdf')),
                         item.SheetNumber, item.SheetNumber, True)
        return set(key for key, _item in pairs)


class Isolated(JobCase):
    def setUp(self):
        super().setUp()
        choose.reset_mock(side_effect=True)
        choose.side_effect = AssertionError('unexpected dialog')
        visibility = SimpleNamespace(Visibility=SimpleNamespace(Visible=1, Collapsed=0))
        patcher = mock.patch.dict(sys.modules, {'System': SimpleNamespace(Windows=visibility),
                                                'System.Windows': visibility})
        patcher.start()
        self.addCleanup(patcher.stop)

    def make(self, adapter=None, count=3, combined=None, hold=False, formats=('pdf',), **fields):
        self.folder = self.make_job(count, combined, formats, **fields)
        self.w, self.count = Window(self.out), []
        self.launcher = FakeLauncher(adapter, hold)
        sheets = [SimpleNamespace(SheetNumber='A{}'.format(i + 1), SheetName='S', Sheet=1)
                  for i in range(count)]
        items = dict((i, sheets[i % count]) for i in range(count * len(formats)))
        e = I.IsolatedExport(
            self.w, self.folder, items,
            supervisor=batchout_supervisor.Supervisor(self.folder, self.launcher), python=None)
        e._timer, e._done, e.started = mock.Mock(), self.count.append, True
        return e

    def run_out(self, e, limit=200):
        for _ in range(limit):
            e._on_tick(None, None)
            if self.count:
                return self.count
        self.fail('not finished')

    def test_all_good(self):
        e = self.make()
        self.assertEqual(self.run_out(e), [3])
        self.assertEqual(sorted(os.listdir(self.out)), ['A1.pdf', 'A2.pdf', 'A3.pdf'])
        self.assertEqual((self.w._failed_items, self.w._run_notes), ([], []))
        self.assertFalse(os.path.exists(self.folder))
        self.assertTrue(self.w.next_button.IsEnabled)
        self.assertEqual(self.w.queue['A1'].Engine, 'Second Revit')

    def test_crashed_sheet_saved_by_safe_mode(self):
        choose.side_effect = ['Export in Safe Mode']
        e = self.make(FakeAdapter(crash={1: (None, 'wireframe')}), combined='Set')
        self.assertEqual(self.run_out(e), [1])
        self.assertEqual(os.listdir(self.out), ['Set.pdf'])
        self.assertEqual(self.w._failed_items, [])
        self.assertEqual(self.w.safe, [('A2', 'coarse')])
        self.assertEqual([c['sheet'] for c in self.w._crash_history], ['A2'])

    def test_pdf_and_dwg_in_one_job(self):
        e = self.make(formats=('pdf', 'dwg', 'dgn'), count=2, combined='Set')
        self.assertEqual(self.run_out(e), [5])
        self.assertEqual(sorted(os.listdir(self.out)), [
            'A1-View-1.dwg', 'A1.dgn', 'A1.dwg', 'A2-View-1.dwg', 'A2.dgn', 'A2.dwg', 'Set.pdf'])
        self.assertEqual((self.w._failed_items, self.w._run_notes), ([], []))

    def test_a_sheet_that_crashes_the_dwg_export(self):
        choose.side_effect = ['Finish Without Them']
        e = self.make(FakeAdapter(crash={3: None}), count=2, formats=('pdf', 'dwg'))
        self.assertEqual(self.run_out(e), [3])
        self.assertIn('A2 (DWG)', choose.call_args.args[0])
        self.assertEqual(self.w.failed, [('A2', job.CRASH_REASON)])
        self.assertEqual([(c['sheet'], c['format']) for c in self.w._crash_history], [('A2', 'DWG')])
        self.assertIn('DWG: 1 of 2 expected output(s) confirmed', self.w._failed_items)

    def test_dwg_crash_saved_by_safe_mode(self):
        choose.side_effect = ['Export in Safe Mode']
        e = self.make(FakeAdapter(crash={0: (None,)}), count=1, formats=('dwg',))
        self.assertEqual(self.run_out(e), [1])
        self.assertEqual(sorted(os.listdir(self.out)), ['A1-View-1.dwg', 'A1.dwg'])
        self.assertEqual(self.w._failed_items, [])

    def test_gave_up_then_the_dwgs_are_made_here_under_their_own_names(self):
        choose.side_effect = [I.IN_SESSION]
        e = self.make(FakeAdapter(open_error=worker.WorkerFatal('no links')), count=2,
                      formats=('pdf', 'dwg'))
        self.w._used_filenames = set(os.path.join(self.out, n).lower() for n in ('A1.dwg', 'A2.dwg'))
        self.assertEqual(self.run_out(e), [4])
        self.assertEqual((self.w.left, self.w._used_filenames), (['A1', 'A2'], set()))
        self.assertEqual(self.w._failed_items, [])

    def test_a_missing_export_setup_is_said_once(self):
        e = self.make(FakeAdapter(on_export=lambda i: job.append_event(
            self.folder, 'note', text='setup not found')), formats=('dwg',))
        self.run_out(e)
        self.assertEqual(self.w._run_notes, ['All DWG / DGN files: setup not found'])

    def test_crashed_sheet_left_out(self):
        choose.side_effect = ['Finish Without Them']
        e = self.make(FakeAdapter(crash={1: None}), combined='Set')
        self.run_out(e)
        self.assertEqual(os.listdir(self.out), ['Set (INCOMPLETE).pdf'])
        self.assertEqual(self.w.failed, [('A2', job.CRASH_REASON)])
        self.assertIn('Log of the protected export', self.w._run_notes[0])

    def test_lossy_safe_mode_is_in_the_file_name(self):
        choose.side_effect = ['Export in Safe Mode']
        e = self.make(FakeAdapter(crash={0: (None, 'wireframe', 'coarse')}), count=1)
        self.run_out(e)
        self.assertEqual(os.listdir(self.out), ['A1_INCOMPLETE.pdf'])

    def test_gave_up_then_this_session_does_the_rest(self):
        for combined in (None, 'Set'):
            choose.side_effect = [I.IN_SESSION]
            e = self.make(FakeAdapter(open_error=worker.WorkerFatal('no links')), combined=combined)
            self.run_out(e)
            self.assertEqual(self.w._failed_items, [])
            self.assertTrue(self.w.IsEnabled)
        self.assertEqual(sorted(os.listdir(self.out)), ['A1.pdf', 'A2.pdf', 'A3.pdf', 'Set.pdf'])

    def test_gave_up_and_cancel_names_every_sheet(self):
        choose.side_effect = [I.CANCEL]
        e = self.make(FakeAdapter(open_error=worker.WorkerFatal('no links')))
        self.assertEqual(self.run_out(e), [0])
        self.assertEqual(self.w.failed, [('A{}'.format(i), 'no links') for i in (1, 2, 3)])

    def test_stop_keeps_what_is_done_and_continue_goes_on(self):
        choose.side_effect = ['Continue Export']
        e = self.make(FakeAdapter(on_export=lambda i: i == 0 and len(self.launcher.adapter.calls) == 1
                                  and e.stop()))
        self.assertEqual(self.run_out(e), [3])
        choose.side_effect = ['Finish Now']
        e = self.make(FakeAdapter(on_export=lambda i: e.stop() if i == 0 else None), combined='Set')
        self.assertEqual(self.run_out(e), [1])
        self.assertIn('Set (INCOMPLETE).pdf', os.listdir(self.out))
        self.assertEqual(len(self.w.failed), 2)

    def test_second_press_ends_revit_now(self):
        choose.side_effect = ['Finish Now']
        e = self.make(hold=True)
        e._on_tick(None, None)
        e.stop()
        self.assertEqual(self.launcher.kills, 0)
        e.stop()
        self.assertEqual(self.launcher.kills, 1)
        self.assertEqual(self.run_out(e), [0])

    def test_a_bug_in_a_step_keeps_the_exported_files(self):
        e = self.make()
        e._on_tick(None, None)
        e._on_tick(None, None)                  # sheets handed over
        with mock.patch.object(e.supervisor, 'tick', side_effect=KeyError('bug')):
            self.run_out(e)
        self.assertEqual(len(os.listdir(self.out)), 3)

    def test_unwritable_output_keeps_the_pdfs_with_the_logs(self):
        e = self.make(count=1)
        with mock.patch.object(I.batchout_delivery.shutil, 'copyfile', side_effect=OSError('full')):
            with mock.patch.object(job.shutil, 'copyfile', side_effect=OSError('full')):
                self.run_out(e)
        self.assertTrue(os.path.isfile(os.path.join(self.folder, 'out', '0000.pdf')))
        self.assertIn(self.folder, self.w._run_notes[0])

    def test_closing_the_window_leaves_the_job_for_later(self):
        e = self.make(hold=True)
        e._on_tick(None, None)
        e.detach()
        e._timer.Stop.assert_called_once_with()
        self.launcher.work()                    # the second Revit finishes alone
        self.assertEqual([s['done'] for _f, _m, s in job.unfinished()], [3])


class Prepare(JobCase):
    def test_every_no_asks_before_using_this_session(self):
        window = SimpleNamespace(doc=SimpleNamespace(Application=SimpleNamespace(VersionNumber='2026')))
        launcher = FakeLauncher()
        info = {'cloud': False, 'path': '', 'modified': False}
        with mock.patch.object(I.batchout_supervisor, 'Launcher', return_value=launcher), \
                mock.patch.object(I.batchout_snapshot, 'doc_info', return_value=info):
            choose.side_effect = [I.CANCEL, I.IN_SESSION]
            self.assertEqual(I.prepare(window, [], {'PDF': self.out}), 'cancel')      # never saved
            launcher.free = 100.0
            self.assertEqual(I.prepare(window, [], {'PDF': self.out}), 'session')     # no memory
        self.assertEqual(job.unfinished(), [])

    def test_unsaved_changes_ask(self):
        path = os.path.join(self.tmp, 'm.rvt')
        with open(path, 'wb') as f:
            f.write(b'x')
        window = SimpleNamespace(doc=SimpleNamespace(Application=SimpleNamespace(VersionNumber='2026')))
        info = {'cloud': False, 'path': path, 'modified': True}
        with mock.patch.object(I.batchout_supervisor, 'Launcher', return_value=FakeLauncher()), \
                mock.patch.object(I.batchout_snapshot, 'doc_info', return_value=info):
            for answer, expected in (('Export Everything in This Session', 'session'),
                                     (I.CANCEL, 'cancel'), (None, 'cancel')):
                choose.side_effect = [answer]
                self.assertEqual(I.prepare(window, [], {'PDF': self.out}), expected)


    def test_the_job_carries_names_folders_and_cad_settings(self):
        path = os.path.join(self.tmp, 'm.rvt')
        with open(path, 'wb') as f:
            f.write(b'x')
        box = lambda on: SimpleNamespace(IsChecked=on)
        taken = []
        w = SimpleNamespace(
            doc=SimpleNamespace(Application=SimpleNamespace(VersionNumber='2026')),
            output_folder=SimpleNamespace(Text=self.out),
            _element_of=lambda i: (SimpleNamespace(UniqueId='u' + i.SheetNumber), i.SheetNumber),
            _export_name=lambda i: i.SheetNumber + '.dwg', combine_pdf=box(True),
            _reserve_filename=lambda folder, stem, ext: taken.append((folder, stem, ext)) or stem,
            _bad_geometry_ids=lambda: [], _bad_geometry_category_ids=lambda: [],
            _update_progress=lambda *a: None,
            cad_export_setup=SimpleNamespace(SelectedIndex=1, SelectedItem=SimpleNamespace(
                Tag=SimpleNamespace(Name='ISO'))),
            dwg_version=SimpleNamespace(SelectedItem=SimpleNamespace(Content='AutoCAD 2010')),
            cad_match_revit_display=box(True), cad_export_views_on_sheets=box(False),
            cad_export_links_as_external=box(True), cad_skip_image_references=box(True))
        for name in ('hide_ref_planes', 'hide_scope_boxes', 'hide_crop_boundaries',
                     'hide_unreferenced_tags', 'view_links_blue', 'optimise'):
            setattr(w, 'pdf_' + name, box(False))
        info = {'title': 'M', 'cloud': False, 'path': path, 'modified': False}
        sheets = [SimpleNamespace(SheetNumber=n, Sheet=1) for n in ('A1', 'A2')]
        folders = {'DWG': os.path.join(self.out, 'DWG'), 'DGN': os.path.join(self.out, 'DGN')}
        with mock.patch.object(I.batchout_supervisor, 'Launcher', return_value=FakeLauncher()), \
                mock.patch.object(I.batchout_snapshot, 'doc_info', return_value=info):
            e = I.prepare(w, sheets, folders)
        self.assertEqual(e.formats, ['DWG', 'DGN'])
        self.assertEqual([(r['index'], r['number'], r['format']) for r in e.manifest['items']],
                         [(0, 'A1', 'dwg'), (1, 'A2', 'dwg'), (2, 'A1', 'dgn'), (3, 'A2', 'dgn')])
        self.assertIs(e.items[3], sheets[1])
        self.assertEqual(taken[0], (folders['DWG'], 'A1', '.dwg'))
        self.assertIsNone(e.manifest['output']['combined'])
        self.assertEqual(e.manifest['cad'], {
            'export_setup': 'ISO', 'dwg_version': 'AutoCAD 2010', 'match_display': True,
            'views_on_sheets': False, 'links_external': True, 'skip_images': True})


if __name__ == '__main__':
    unittest.main()
