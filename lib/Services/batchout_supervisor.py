# -*- coding: utf-8 -*-
"""Runs the second Revit of a protected export: start, watch, restart, give up.

tick() is called about once a second from the BatchOut window's timer (or from an
MCP poll) and never calls the Revit API of the user's session. CPython 3 and
IronPython 2.7. Design §5.5. Test: lite_guard/test_batchout_supervisor.py.
"""
from __future__ import unicode_literals

import io
import os
import time

from Services import batchout_job as job
from Services import batchout_proc

JOB_ENV = 'T3LAB_BATCHOUT_JOB'
START_TIMEOUT_S = 300.0         # Revit + pyRevit must report in by then
IDLE_KILL_S = 120.0             # no processor time for this long = stuck on a dialog
IDLE_CPU_S = 1.0
EXIT_GRACE_S = 30.0
SLOW_SHEET_S = 600.0
MIN_FREE_RAM_MB = 4096.0


class Launcher(object):
    """The real processes; tests pass a fake with the same methods."""

    def revit_exe(self):
        return batchout_proc.own_executable()

    def start(self, exe, folder):
        return batchout_proc.spawn([exe, '/nosplash'], env={JOB_ENV: folder}, window='minimised')

    def alive(self, worker):
        return batchout_proc.alive(worker)

    def cpu_seconds(self, worker):
        return batchout_proc.cpu_seconds(worker)

    def kill(self, worker):
        return batchout_proc.kill(worker)

    def free_ram_mb(self):
        return batchout_proc.free_ram_mb()

    def own_ram_mb(self):
        return batchout_proc.own_ram_mb()


def ram_problem(launcher):
    """Text when a second Revit would not fit in memory, else None."""
    free, own = launcher.free_ram_mb(), launcher.own_ram_mb()
    if free is None:
        return None
    need = max(MIN_FREE_RAM_MB, (own or 0) * 0.5)
    if free >= need:
        return None
    return 'Not enough free memory to start a second Revit (about {:.0f} GB needed, ' \
           '{:.0f} GB free).'.format(need / 1024.0, free / 1024.0)


def other_job(folder=None, launcher=None):
    """Folder of another job whose Revit is running on this machine, or None."""
    launcher = launcher or Launcher()
    for path, _manifest, _state in job.unfinished():
        if path != folder and launcher.alive(job.read_worker(path)):
            return path
    return None


class Supervisor(object):
    def __init__(self, folder, launcher=None, clock=time.time):
        self.folder, self.launcher, self.clock = folder, launcher or Launcher(), clock
        self.manifest = job.read_manifest(folder)
        self._cpu = self._cpu_at = None
        self._gone_wrong = None         # reason this job cannot go on in a second Revit

    # ─── one step ───

    def tick(self):
        """Advance the job one step. Returns the state of batchout_job.reduce_state
        plus 'phase' (starting | opening | exporting | done | stopped | gave_up),
        'message' for the user and 'problem' (why it gave up or stopped)."""
        state = job.reduce_state(self.manifest, job.read_events(self.folder))
        worker = job.read_worker(self.folder)
        alive = self.launcher.alive(worker)
        now = self.clock()

        if self._gone_wrong:
            return self._result(state, 'gave_up', self._gone_wrong)
        if state['fatal']:
            self._end(worker, alive, now, state)
            return self._result(state, 'gave_up', state['fatal'])

        if state['worker'] in ('starting', 'open') and not alive:
            job.append_event(self.folder, 'worker_lost', reason='crashed')
            self._cpu = None
            return self.tick()

        left = state['queued']
        if state['worker'] in ('starting', 'open'):
            if self._stuck(worker, now):
                self.launcher.kill(worker)
                job.append_event(self.folder, 'worker_lost', reason='hung')
                self._cpu = None
                return self.tick()
            phase = 'exporting' if state['worker'] == 'open' else 'opening'
            return self._result(state, phase)

        # No Revit is working for this job now.
        launched = worker.get('launched')
        if launched is not None and not self._reported(worker):
            if not alive:
                return self._give_up(state, 'the second Revit closed before it could start')
            if now - launched > START_TIMEOUT_S:
                self.launcher.kill(worker)
                return self._give_up(state, 'the second Revit did not start the export')
            return self._result(state, 'starting')
        if not self._end(worker, alive, now, state):
            return self._result(state, 'exporting' if left else 'done')
        if state['stopped'] or job.stop_requested(self.folder):
            return self._result(state, 'stopped' if left else 'done', 'stopped by you')
        if not left:
            return self._result(state, 'done')
        if not state['opened'] and state['crashes'] >= 2:
            return self._give_up(state, 'the second Revit closed while opening the model')
        if state['crashes'] >= state['max_crashes']:
            return self._result(state, 'stopped', 'Revit crashed {} times in this export'.format(
                state['crashes']))
        return self._launch(state)

    def _reported(self, worker):
        return any(e['e'] == 'worker_started'
                   for e in job.read_events(self.folder)[worker.get('events') or 0:])

    def _launch(self, state):
        exe = self.launcher.revit_exe()
        if not exe:
            return self._give_up(state, 'Revit.exe was not found')
        try:
            os.rmdir(os.path.join(self.folder, 'worker.claim'))
        except EnvironmentError:
            pass
        before = len(job.read_events(self.folder))
        try:
            worker = dict(self.launcher.start(exe, self.folder), events=before)
        except Exception as ex:
            return self._give_up(state, 'a second Revit could not be started ({})'.format(ex))
        worker['launched'] = self.clock()
        job.write_worker(self.folder, worker)
        self._cpu = None
        return self._result(state, 'starting')

    def _end(self, worker, alive, now, state):
        """True once the Revit that said it was done has really closed."""
        if not alive:
            return True
        if now - (state['last'] or 0) > EXIT_GRACE_S:
            self.launcher.kill(worker)
            return True
        return False

    def _stuck(self, worker, now):
        """No processor time for IDLE_KILL_S: a dialog nobody can answer, or a real hang.
        A slow sheet uses the processor, so it is never killed for being slow."""
        cpu = self.launcher.cpu_seconds(worker)
        if cpu is None:
            return False
        if self._cpu is None or cpu - self._cpu >= IDLE_CPU_S:
            self._cpu, self._cpu_at = cpu, now
            return False
        return now - self._cpu_at > IDLE_KILL_S

    def _give_up(self, state, reason):
        self._gone_wrong = reason
        return self._result(state, 'gave_up', reason)

    def _result(self, state, phase, problem=''):
        state.update(phase=phase, problem=problem, message=self.message(state, phase))
        return state

    def message(self, state, phase):
        names = {}
        for i in self.manifest['items']:
            fmt = i.get('format') or 'pdf'
            names[i['index']] = (i.get('number') or i.get('name') or '') + (
                '' if fmt == 'pdf' else ' to ' + fmt.upper())
        if phase == 'starting':
            return 'Revit restarted after a problem - continuing...' if state['crashes'] \
                else 'Starting Revit...'
        if phase == 'opening':
            return 'Opening the model...'
        if phase == 'exporting':
            finished = state['done'] + state['failed']
            if state['running'] is None:
                return 'Exported {} of {}...'.format(finished, state['total'])
            spent = self.clock() - (state['running_since'] or self.clock())
            slow = spent > max(SLOW_SHEET_S, 8 * (state['median_s'] or 0))
            return '{} {} ({} of {}){}'.format(
                'Still exporting' if slow else 'Exporting', names.get(state['running'], ''),
                finished + 1, state['total'],
                ' - {:.0f} min...'.format(spent / 60.0) if slow else '...')
        return ''

    # ─── user actions ───

    def stop(self, now=False):
        """After the current sheet, or right away by ending the second Revit."""
        job.request_stop(self.folder)
        if not now:
            return
        worker = job.read_worker(self.folder)
        state = job.reduce_state(self.manifest, job.read_events(self.folder))
        if self.launcher.alive(worker):
            self.launcher.kill(worker)
        job.write_worker(self.folder, {})
        if state['worker'] in ('starting', 'open') or not state['finished']:
            job.append_event(self.folder, 'worker_lost', reason='stopped')

    def resume(self):
        """Go on with a stopped or interrupted job."""
        job.clear_stop(self.folder)
        self._gone_wrong = None
        state = job.reduce_state(self.manifest, job.read_events(self.folder))
        if not self.launcher.alive(job.read_worker(self.folder)):
            if state['worker'] in ('starting', 'open'):     # died while nobody was watching
                job.append_event(self.folder, 'worker_lost', reason='crashed')
            job.write_worker(self.folder, {})
            job.append_event(self.folder, 'resumed')

    def safe_mode(self, indexes):
        """Export these sheets again, simplified a little more after every crash."""
        job.clear_stop(self.folder)
        job.write_worker(self.folder, {})
        job.append_event(self.folder, 'safe_mode', items=list(indexes))

    def notes(self):
        """What the second Revit could not do as asked, for every file."""
        return job.reduce_state(self.manifest, job.read_events(self.folder))['notes']

    def close(self, keep=()):
        """End the job for good; returns the folder its logs (and `keep` files) are in."""
        worker = job.read_worker(self.folder)
        if self.launcher.alive(worker):
            self.launcher.kill(worker)
        return job.archive(self.folder, keep)

    def save_journal_tail(self, lines=120):
        """Keep the end of the crashed Revit's journal: it names the failing geometry."""
        path = None
        for ev in job.read_events(self.folder):
            if ev['e'] == 'worker_started' and ev.get('journal'):
                path = ev['journal']
        if not path or not os.path.isfile(path):
            return None
        try:
            with io.open(path, 'rb') as f:
                f.seek(max(0, os.path.getsize(path) - 200000))
                tail = f.read().split(b'\n')[-lines:]
            target = os.path.join(self.folder, 'journal_tail.txt')
            with io.open(target, 'ab') as f:
                f.write(b'\n'.join(tail) + b'\n\n')
            return target
        except EnvironmentError:
            return None
