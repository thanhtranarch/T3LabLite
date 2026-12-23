# -*- coding: utf-8 -*-
"""Files and state of one protected BatchOut export (second Revit).

A job is a folder: job.json (written once), events.jsonl (append only: the single
source of truth), control.json (stop request), worker.json (the running Revit),
final.json (what was delivered). Everything is recomputed from those files, so a
closed window or a dead Revit loses nothing.
Runs in IronPython 2.7 (worker, MCP) and CPython 3 (window). No Revit API.
Design: docs/batchout-pdf.md §4. Test: lite_guard/test_batchout_job.py.
"""
from __future__ import unicode_literals

import io
import json
import os
import shutil
import time
import uuid

from Snippets._compat import replace_file, write_json
from core.paths import settings_dir

# Off until the Revit checks R2 (PDF) / R4 (DWG, DGN) of the design doc have passed.
ISOLATED_DEFAULT = False
ISOLATED_CAD_DEFAULT = False

SAFE_LADDER = ('elements', 'wireframe', 'coarse', 'categories', 'links')
LOSSY_RUNGS = ('categories', 'links')       # these remove content from the drawing
CRASHES_PER_SHEET = 2       # first crash: once more in a fresh Revit; second: failed
MAX_CRASHES = 3             # per run of a job
MAX_AGE_DAYS = 7
LOG_DAYS = 14
CRASH_REASON = "crashes Revit's renderer"
HUNG_REASON = 'Revit stopped responding'
ENDED = ('finished', 'recycle', 'fatal', 'worker_lost')


def jobs_root():
    return os.path.join(settings_dir(), 'batchout', 'jobs')


def logs_root():
    return os.path.join(settings_dir(), 'batchout', 'logs')


def new_job_id():
    return '{}-{}'.format(time.strftime('%Y%m%d-%H%M%S'), uuid.uuid4().hex[:4])


def read_json(path, default=None):
    try:
        with io.open(path, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return default


def _write(folder, name, data):
    problem = write_json(os.path.join(folder, name), data)
    if problem:
        raise EnvironmentError('{} could not be written: {}'.format(name, problem))


def create(manifest, root=None):
    """New job folder with its manifest; returns the folder."""
    manifest = dict(manifest)
    manifest.setdefault('version', 1)
    manifest.setdefault('job_id', new_job_id())
    manifest.setdefault('created', time.time())
    folder = os.path.join(root or jobs_root(), manifest['job_id'])
    os.makedirs(os.path.join(folder, 'out'))
    _write(folder, 'job.json', manifest)
    return folder


def update_manifest(folder, **fields):
    """Only before the first worker starts."""
    manifest = read_manifest(folder)
    manifest.update(fields)
    _write(folder, 'job.json', manifest)
    return manifest


def read_manifest(folder):
    return read_json(os.path.join(folder, 'job.json'))


# ─── Events ───

def append_event(folder, event, **fields):
    """One line, on disk before this returns: the next line may be a crash."""
    row = dict(fields, e=event, t=time.time())
    line = json.dumps(row, ensure_ascii=False)
    if isinstance(line, bytes):                  # IronPython 2.7, ASCII-only content
        line = line.decode('utf-8')
    path = os.path.join(folder, 'events.jsonl')
    cut = _ends_cut_off(path)
    with io.open(path, 'a', encoding='utf-8') as f:
        f.write(('\n' if cut else '') + line + '\n')
        f.flush()
        try:
            os.fsync(f.fileno())
        except Exception:
            pass


def _ends_cut_off(path):
    """True when a killed writer left half a line at the end."""
    try:
        with io.open(path, 'rb') as f:
            f.seek(0, 2)
            if f.tell() == 0:
                return False
            f.seek(-1, 2)
            return f.read(1) != b'\n'
    except Exception:
        return False


def read_events(folder):
    out = []
    try:
        with io.open(os.path.join(folder, 'events.jsonl'), encoding='utf-8',
                     errors='replace') as f:
            lines = f.read().split('\n')
    except Exception:
        return out
    for line in lines:
        if not line.strip():
            continue
        try:
            row = json.loads(line)
        except ValueError:
            continue                              # half a line of a killed worker
        if isinstance(row, dict) and row.get('e'):
            out.append(row)
    return out


# ─── State ───

def reduce_state(manifest, events):
    """State of the job from its events alone.

    items[index]: status queued | running | done | failed, crashes, rung, file,
    reason, seconds. 'worker': none | starting | open | idle. 'crashes' counts since
    the last safe_mode request.
    """
    items = {}
    for item in manifest.get('items') or []:
        items[item['index']] = {'status': 'queued', 'crashes': 0, 'rung': item.get('rung'),
                                'file': None, 'reason': '', 'seconds': None, 'safe': None}
    state = {'items': items, 'crashes': 0, 'running': None, 'running_since': None,
             'worker': 'none', 'opened': False, 'fatal': None, 'stopped': False,
             'finished': False, 'links': [], 'dialogs': [], 'notes': [], 'last': None,
             'max_crashes': (manifest.get('limits') or {}).get('max_crashes', MAX_CRASHES)}

    def crashed(index):
        row = items[index]
        row['crashes'] += 1
        rung = row['rung']
        if rung is not None:                      # Safe Mode: each rung is tried once
            step = SAFE_LADDER.index(rung) + 1 if rung in SAFE_LADDER else len(SAFE_LADDER)
            if step < len(SAFE_LADDER):
                row['rung'], row['status'] = SAFE_LADDER[step], 'queued'
                return
        elif row['crashes'] < CRASHES_PER_SHEET:
            row['status'] = 'queued'
            return
        row['status'], row['reason'] = 'failed', CRASH_REASON

    for ev in events:
        kind, index = ev.get('e'), ev.get('index')
        state['last'] = ev.get('t')
        row = items.get(index)
        if kind == 'worker_started':
            state.update(worker='starting', finished=False)
        elif kind == 'doc_opened':
            state.update(worker='open', opened=True, links=ev.get('links') or [])
        elif kind == 'sheet_started' and row is not None:
            row['status'] = 'running'
            if row['rung'] is not None and ev.get('rung'):
                row['rung'] = ev['rung']          # the worker may have skipped an empty rung
            state.update(running=index, running_since=ev.get('t'))
        elif kind == 'sheet_done' and row is not None:
            row.update(status='done', file=ev.get('file'), seconds=ev.get('seconds'),
                       reason='', safe=ev.get('rung'))
            state.update(running=None, running_since=None)
        elif kind == 'sheet_failed' and row is not None:
            row.update(status='failed', reason=ev.get('reason') or 'Revit refused the export')
            state.update(running=None, running_since=None)
        elif kind == 'dialog':
            state['dialogs'].append(ev.get('id') or '')
        elif kind == 'note':
            if ev.get('text') not in state['notes']:     # every restarted worker says it again
                state['notes'].append(ev.get('text'))
        elif kind == 'worker_lost':
            why, current = ev.get('reason'), state['running']
            if why == 'stopped':                  # the user's Stop Now is nobody's crash
                state['stopped'] = True
                if current is not None:
                    items[current]['status'] = 'queued'
            else:
                state['crashes'] += 1
                if current is not None:
                    if why == 'hung':
                        items[current].update(status='failed', reason=HUNG_REASON)
                    else:
                        crashed(current)
            state.update(worker='none', running=None, running_since=None)
        elif kind == 'fatal':
            state.update(fatal=ev.get('reason') or 'unknown', worker='idle')
        elif kind in ('finished', 'recycle'):
            state.update(worker='idle', finished=kind == 'finished',
                         stopped=bool(ev.get('stopped')))
        elif kind == 'resumed':
            state.update(stopped=False, fatal=None, crashes=0)
        elif kind == 'safe_mode':
            wanted = [i for i in ev.get('items') or [] if i in items]
            for i in wanted:
                items[i].update(status='queued', crashes=0, rung=SAFE_LADDER[0], reason='')
            state.update(crashes=0, finished=False, stopped=False, fatal=None,
                         max_crashes=max(MAX_CRASHES, len(wanted) * len(SAFE_LADDER)))
    for name in ('done', 'failed', 'queued'):
        state[name] = sum(1 for r in items.values() if r['status'] == name)
    state['total'] = len(items)
    times = sorted(r['seconds'] for r in items.values() if r['seconds'])
    state['median_s'] = times[len(times) // 2] if times else None
    return state


def pending(manifest, state):
    """Manifest items still to export, with the Safe Mode rung to use; a sheet that
    crashed once goes first, so it meets a fresh Revit."""
    out = []
    for item in manifest.get('items') or []:
        row = state['items'][item['index']]
        if row['status'] in ('queued', 'running'):
            out.append((0 if row['crashes'] else 1, item['index'], dict(item, rung=row['rung'])))
    return [entry[2] for entry in sorted(out, key=lambda e: e[:2])]


def crashed_items(state):
    """Indexes of the sheets that kill Revit (Safe Mode can still be offered)."""
    return sorted(i for i, r in state['items'].items()
                  if r['status'] == 'failed' and r['reason'] == CRASH_REASON
                  and r['rung'] is None)


# ─── Control, lock, cleanup ───

def request_stop(folder):
    _write(folder, 'control.json', {'stop': 'after_sheet'})


def clear_stop(folder):
    try:
        os.remove(os.path.join(folder, 'control.json'))
    except EnvironmentError:
        pass


def stop_requested(folder):
    return bool((read_json(os.path.join(folder, 'control.json')) or {}).get('stop'))


def read_worker(folder):
    return read_json(os.path.join(folder, 'worker.json'), {}) or {}


def write_worker(folder, worker):
    _write(folder, 'worker.json', worker)


def read_final(folder):
    return read_json(os.path.join(folder, 'final.json'), {}) or {}


def write_final(folder, data):
    _write(folder, 'final.json', data)


def unfinished(root=None, max_age_days=MAX_AGE_DAYS):
    """[(folder, manifest, state)] of jobs that were never closed, newest first."""
    root = root or jobs_root()
    out = []
    try:
        names = os.listdir(root)
    except EnvironmentError:
        return out
    for name in sorted(names, reverse=True):
        folder = os.path.join(root, name)
        manifest = read_manifest(folder)
        if not manifest or not manifest.get('items'):
            continue
        if time.time() - (manifest.get('created') or 0) > max_age_days * 86400.0:
            continue
        out.append((folder, manifest, reduce_state(manifest, read_events(folder))))
    return out


def archive(folder, keep=()):
    """Close a job: keep its logs, delete the model copy and the working files."""
    target = os.path.join(logs_root(), os.path.basename(folder))
    try:
        if not os.path.isdir(target):
            os.makedirs(target)
        for name in ('job.json', 'events.jsonl', 'final.json', 'worker.log',
                     'journal_tail.txt') + tuple(keep):
            source = os.path.join(folder, name)     # a `keep` path is absolute and wins
            if os.path.isfile(source):
                shutil.copyfile(source, os.path.join(target, os.path.basename(name)))
    except Exception:
        if keep:
            return folder                         # the only copy of the user's files
    shutil.rmtree(folder, ignore_errors=True)
    manifest = os.path.join(folder, 'job.json')
    if os.path.isfile(manifest):                  # something is still locked: not a job any more
        try:
            replace_file(manifest, manifest + '.closed')
        except Exception:
            pass
    return target


def purge(root=None, logs=None):
    """Delete job folders and logs past their age. Only folders this module names."""
    for base, days in ((root or jobs_root(), MAX_AGE_DAYS), (logs or logs_root(), LOG_DAYS)):
        try:
            names = os.listdir(base)
        except EnvironmentError:
            continue
        for name in names:
            path = os.path.join(base, name)
            try:
                born = time.mktime(time.strptime(name[:15], '%Y%m%d-%H%M%S'))
            except ValueError:
                continue
            if time.time() - born > days * 86400.0 and os.path.isdir(path):
                shutil.rmtree(path, ignore_errors=True)
