#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Services/batchout_job.py: the job folder and the state rebuilt from its events."""
import io
import os
import time
import unittest

from batchout_fakes import JobCase, job


def ev(kind, **fields):
    return dict(fields, e=kind, t=fields.get('t', 1.0))


class State(JobCase):
    def reduce(self, *events, **kwargs):
        folder = self.make_job(**kwargs)
        return job.reduce_state(job.read_manifest(folder), list(events))

    def test_a_crash_is_the_running_sheets_and_it_gets_one_more_try(self):
        once = [ev('worker_started'), ev('doc_opened'), ev('sheet_started', index=1),
                ev('worker_lost', reason='crashed')]
        state = self.reduce(*once)
        self.assertEqual((state['items'][1]['status'], state['items'][1]['crashes']), ('queued', 1))
        state = self.reduce(*(once * 2))
        self.assertEqual((state['items'][1]['status'], state['items'][1]['reason']),
                         ('failed', job.CRASH_REASON))
        self.assertEqual(state['queued'], 2)
        self.assertEqual(job.crashed_items(state), [1])

    def test_the_crashed_sheet_goes_first_in_the_fresh_revit(self):
        folder = self.make_job()
        manifest = job.read_manifest(folder)
        state = job.reduce_state(manifest, [ev('sheet_started', index=2),
                                            ev('worker_lost', reason='crashed')])
        self.assertEqual([i['index'] for i in job.pending(manifest, state)], [2, 0, 1])

    def test_hung_sheet_is_not_tried_again(self):
        state = self.reduce(ev('worker_started'), ev('sheet_started', index=0),
                            ev('worker_lost', reason='hung'))
        self.assertEqual(state['items'][0]['reason'], job.HUNG_REASON)
        self.assertEqual(job.crashed_items(state), [])

    def test_stop_now_is_not_a_crash(self):
        state = self.reduce(ev('worker_started'), ev('sheet_started', index=0),
                            ev('worker_lost', reason='stopped'))
        self.assertEqual((state['crashes'], state['stopped'], state['items'][0]['status']),
                         (0, True, 'queued'))

    def test_safe_mode_climbs_one_rung_per_crash_then_gives_up(self):
        events = [ev('safe_mode', items=[0])]
        seen = []
        for _ in range(len(job.SAFE_LADDER)):
            state = self.reduce(*events)
            seen.append(state['items'][0]['rung'])
            events += [ev('worker_started'), ev('sheet_started', index=0, rung=seen[-1]),
                       ev('worker_lost', reason='crashed')]
        self.assertEqual(tuple(seen), job.SAFE_LADDER)
        state = self.reduce(*events)
        self.assertEqual(state['items'][0]['status'], 'failed')
        self.assertEqual(job.crashed_items(state), [])       # not offered a second time
        self.assertLessEqual(state['crashes'], state['max_crashes'])


class Files(JobCase):
    def test_half_a_line_of_a_killed_worker_costs_only_that_line(self):
        folder = self.make_job()
        job.append_event(folder, 'worker_started', note=u'Kiến trúc')
        with io.open(os.path.join(folder, 'events.jsonl'), 'a', encoding='utf-8') as f:
            f.write('{"e": "sheet_sta')
        job.append_event(folder, 'finished')
        self.assertEqual(self.events(folder), ['worker_started', 'finished'])
        self.assertEqual(job.read_events(folder)[0]['note'], u'Kiến trúc')

    def test_stop_request(self):
        folder = self.make_job()
        self.assertFalse(job.stop_requested(folder))
        job.request_stop(folder)
        self.assertTrue(job.stop_requested(folder))
        job.clear_stop(folder)
        job.clear_stop(folder)
        self.assertFalse(job.stop_requested(folder))

    def test_archive_keeps_logs_and_named_files_and_drops_the_model_copy(self):
        folder = self.make_job()
        job.append_event(folder, 'finished')
        os.mkdir(os.path.join(folder, 'snapshot'))
        for name in ('snapshot/model.rvt', 'out/0001.pdf'):
            with open(os.path.join(folder, name), 'wb') as f:
                f.write(b'x')
        target = job.archive(folder, [os.path.join(folder, 'out', '0001.pdf')])
        self.assertFalse(os.path.exists(folder))
        self.assertEqual(sorted(os.listdir(target)), ['0001.pdf', 'events.jsonl', 'job.json'])

    def test_files_to_keep_survive_a_failed_archive(self):
        folder = self.make_job()
        part = os.path.join(folder, 'out', '0001.pdf')
        with open(part, 'wb') as f:
            f.write(b'x')
        os.makedirs(os.path.dirname(job.logs_root()), exist_ok=True)
        with open(job.logs_root(), 'w') as f:      # a file where the folder should be
            f.write('')
        self.assertEqual(job.archive(folder, [part]), folder)
        self.assertTrue(os.path.isfile(part))

    def test_unfinished_and_purge(self):
        fresh = self.make_job()
        old = self.make_job(job_id='20200101-000000-abcd', created=time.time() - 30 * 86400)
        other = os.path.join(job.jobs_root(), 'my notes')
        os.mkdir(other)
        self.assertEqual([f for f, _m, _s in job.unfinished()], [fresh])
        job.purge()
        self.assertEqual([os.path.exists(p) for p in (fresh, old, other)], [True, False, True])


if __name__ == '__main__':
    unittest.main()
