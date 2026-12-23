#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Services/batchout_supervisor.py: start, watch, restart, give up (fake processes)."""
import unittest

from batchout_fakes import FakeAdapter, FakeLauncher, JobCase, job, worker
from Services import batchout_supervisor as sup


class Supervise(JobCase):
    def make(self, count=3, adapter=None, hold=False, **fields):
        folder = self.make_job(count, **fields)
        self.now = job.read_manifest(folder)['created'] + 1
        self.launcher = FakeLauncher(adapter, hold)
        return folder, sup.Supervisor(folder, self.launcher, clock=lambda: self.now)

    def run_out(self, supervisor, limit=60):
        for _ in range(limit):
            state = supervisor.tick()
            if state['phase'] in ('done', 'stopped', 'gave_up'):
                return state
        self.fail('no end after {} ticks: {}'.format(limit, state['phase']))

    def test_one_revit_does_everything(self):
        _folder, s = self.make()
        self.assertEqual(s.tick()['message'], 'Starting Revit...')
        state = self.run_out(s)
        self.assertEqual((state['phase'], state['done'], self.launcher.starts), ('done', 3, 1))

    def test_a_fatal_sheet_costs_itself_only(self):
        _folder, s = self.make(4, FakeAdapter(crash={1: None}))
        state = self.run_out(s)
        self.assertEqual((state['phase'], state['done'], state['failed']), ('done', 3, 1))
        self.assertEqual(job.crashed_items(state), [1])
        self.assertEqual(self.launcher.starts, 3)

    def test_safe_mode_brings_the_sheet_back(self):
        _folder, s = self.make(2, FakeAdapter(crash={1: (None, 'wireframe')}))
        state = self.run_out(s)
        s.safe_mode(job.crashed_items(state))
        state = self.run_out(s)
        self.assertEqual((state['done'], state['items'][1]['safe']), (2, 'coarse'))

    def test_three_crashes_stop_the_run_and_continue_goes_on(self):
        _folder, s = self.make(6, FakeAdapter(crash={0: None, 1: None}))
        state = self.run_out(s)
        self.assertEqual(state['phase'], 'stopped')
        self.assertIn('crashed 3 times', state['problem'])
        s.resume()
        state = self.run_out(s)
        self.assertEqual((state['phase'], state['done'], state['failed']), ('done', 4, 2))

    def test_recycled_revit_is_replaced_and_the_new_one_is_left_alone(self):
        _folder, s = self.make(2, FakeAdapter(mb=600), limits={'recycle_mb': 500})
        s.tick()
        self.launcher.hold = True
        s.tick()
        self.assertEqual(self.launcher.starts, 2)
        self.now += 100                             # Revit needs minutes to start
        self.assertEqual(s.tick()['phase'], 'starting')
        self.assertEqual(self.launcher.kills, 0)

    def test_dies_or_never_reports_while_starting(self):
        _folder, s = self.make(hold=True)
        s.tick()
        self.launcher.running = False
        self.assertIn('closed before it could start', self.run_out(s)['problem'])
        _folder, s = self.make(hold=True)
        s.tick()
        self.now += sup.START_TIMEOUT_S + 1
        self.assertIn('did not start', self.run_out(s)['problem'])
        self.assertEqual(self.launcher.kills, 1)

    def test_fatal_gives_up_with_the_reason(self):
        _folder, s = self.make(adapter=FakeAdapter(open_error=worker.WorkerFatal('no links')))
        state = self.run_out(s)
        self.assertEqual((state['phase'], state['problem']), ('gave_up', 'no links'))

    def busy(self):
        folder, s = self.make(hold=True)
        s.tick()
        job.append_event(folder, 'worker_started')
        job.append_event(folder, 'doc_opened')
        job.append_event(folder, 'sheet_started', index=0)
        return folder, s

    def test_slow_sheet_is_waited_for_and_a_dead_dialog_is_not(self):
        _folder, s = self.busy()
        for _ in range(20):                         # 20 minutes of real work
            self.now += 60
            self.launcher.cpu += 50
            self.assertEqual(s.tick()['phase'], 'exporting')
        self.assertIn('Still exporting', s.tick()['message'])
        self.assertEqual(self.launcher.kills, 0)
        self.now += sup.IDLE_KILL_S + 1
        s.tick()
        self.assertEqual(self.launcher.kills, 1)
        self.assertEqual(s.tick()['items'][0]['reason'], job.HUNG_REASON)

    def test_stop_waits_for_the_sheet_and_stop_now_does_not(self):
        folder, s = self.busy()
        s.stop()
        self.assertEqual((self.launcher.kills, s.tick()['phase']), (0, 'exporting'))
        s.stop(now=True)
        state = s.tick()
        self.assertEqual((state['phase'], state['problem'], state['crashes']),
                         ('stopped', 'stopped by you', 0))
        self.assertEqual(state['queued'], 3)

    def test_stop_now_while_revit_starts(self):
        _folder, s = self.make(hold=True)
        s.tick()
        s.stop(now=True)
        self.assertEqual(s.tick()['phase'], 'stopped')

    def test_resume_after_everything_died(self):
        folder, _s = self.busy()
        self.launcher.running = self.launcher.hold = False
        again = sup.Supervisor(folder, self.launcher, clock=lambda: self.now)
        again.resume()
        self.assertEqual(self.run_out(again)['done'], 3)

    def test_memory_and_second_job(self):
        folder, _s = self.busy()
        self.assertEqual(sup.other_job(launcher=self.launcher), folder)
        self.assertIsNone(sup.other_job(folder, self.launcher))
        self.assertIsNone(sup.ram_problem(self.launcher))
        self.launcher.free = 2000.0
        self.assertIn('Not enough free memory', sup.ram_problem(self.launcher))


if __name__ == '__main__':
    unittest.main()
