# -*- coding: utf-8 -*-
"""Protected export without the BatchOut window (MCP export_sheets, isolated=true).

start() copies the model and starts the second Revit; poll() does one step and says
how far it is. Restarts after a crash therefore happen when the agent polls.
IronPython 2.7 and CPython 3. Test: lite_guard/test_batchout_remote.py.
"""
from __future__ import unicode_literals

import os

from Services import (batchout_delivery, batchout_job as job, batchout_snapshot,
                      batchout_supervisor, sheet_export)

_RUNNING = {}               # job_id -> Remote, for the life of the server
POLL_S = 15


class Remote(object):
    def __init__(self, folder, supervisor=None, delivery=None):
        self.folder = folder
        self.supervisor = supervisor or batchout_supervisor.Supervisor(folder)
        manifest = self.supervisor.manifest
        self.rows = dict((r['index'], r) for r in manifest['items'])
        out = manifest['output']
        self.delivery = delivery or batchout_delivery.Delivery(
            out['folder'], folder, optimise=out['optimise'], combined=out['combined'],
            ext='.' + out['format'])
        self.files, self.failed, self._known = {}, {}, set()
        self.notes = []
        self._closed = False

    def step(self):
        """dict for the caller; 'done' True on the last one (the job is then closed)."""
        state = self.supervisor.tick()
        for index, now in state['items'].items():
            if index in self._known or now['status'] not in ('done', 'failed'):
                continue
            self._known.add(index)
            if now['status'] == 'failed':
                self._lost(index, now['reason'])
            else:
                row = self.rows[index]
                self.delivery.add(index, os.path.join(self.folder, now['file']), row['stem'],
                                  '{} - {}'.format(row['number'], row['name']),
                                  row.get('has_viewports'))
        ended = state['phase'] in ('done', 'stopped', 'gave_up')
        if ended and not self._closed:
            self._closed = True
            for index in self.rows:
                if index not in self._known:
                    self._lost(index, state['problem'] or 'not exported')
            self.delivery.close(sorted(self.rows))
        for event in self.delivery.pump():
            if event['status'] == 'failed':
                self.failed[event['key']] = '; '.join(event['problems']) or 'no usable file'
            else:
                self.files[event['key']] = event['path']
                if self.delivery.ext != '.pdf':
                    self.notes += ['{}: {}'.format(self.rows[event['key']]['number'], p)
                                   for p in event['problems']]
        out = {'phase': state['phase'], 'exported_sheets': state['done'],
               'sheets': len(self.rows), 'message': state['message'], 'done': False,
               'failed': [{'sheet': self.rows[i]['number'], 'reason': r}
                          for i, r in sorted(self.failed.items())]}
        if state['problem']:
            out['problem'] = state['problem']
        if self._closed and not self.delivery.pending:
            files = []
            for index in sorted(self.files):
                if self.files[index] not in files:
                    files.append(self.files[index])
            out.update(done=True, files=files, exported=len(files),
                       success=bool(files) and not self.failed,
                       log=self.supervisor.close(self.delivery.unplaced))
            notes = list(state['notes'])
            if self.delivery.combine_problem:
                notes.append('Not combined, one PDF per sheet: {}'.format(
                    self.delivery.combine_problem))
            if notes or self.notes:
                out['notes'] = notes + self.notes
        return out

    def _lost(self, index, reason):
        self.delivery.fail(index)
        self.failed[index] = reason


def start(doc, fmt, sheets, folder, s, launcher=None):
    """{'job_id', ...} or {'error'}. Revit thread."""
    launcher = launcher or batchout_supervisor.Launcher()
    if batchout_supervisor.other_job(launcher=launcher):
        return {'error': 'Another protected export is still running on this computer.'}
    problem = batchout_supervisor.ram_problem(launcher)
    if problem:
        return {'error': problem}
    info = batchout_snapshot.doc_info(doc)
    source, problem = batchout_snapshot.source_file(
        info, batchout_snapshot.cloud_cache_roots(doc.Application.VersionNumber))
    if source is None:
        return {'error': 'isolated needs a saved copy of the model, but {}.'.format(problem)}
    used, items = set(), []
    for index, row in enumerate(sheets):
        stem = sheet_export.file_stem(
            s['pattern'], sheet_export.sheet_values(doc, row['sheet'], s['pattern']))
        items.append({'index': index, 'key': '{}'.format(row['sheet'].UniqueId),
                      'number': row['number'], 'name': row['name'], 'kind': 'sheet',
                      'format': fmt, 'stem': sheet_export.reserve(used, folder, stem, '.' + fmt),
                      'has_viewports': None})
    combined = None
    if fmt == 'pdf' and s.get('combined'):
        combined = '{}-{}_Combined'.format(sheets[0]['number'], sheets[-1]['number'])
        combined = sheet_export.reserve(used, folder, combined, '.pdf')
    settings = dict((k, v) for k, v in s.items() if isinstance(v, (bool, int, float, type(''), str)))
    path = job.create({'items': items, 'doc': info, 'pdf': settings, 'cad': settings,
                       'limits': {'max_crashes': job.MAX_CRASHES},
                       'output': {'folder': folder, 'combined': combined, 'optimise': True,
                                  'format': fmt}})
    try:
        info['snapshot'] = batchout_snapshot.copy(source, path)
        job.update_manifest(path, doc=info)
        job_id = os.path.basename(path)
        remote = _RUNNING[job_id] = Remote(path, batchout_supervisor.Supervisor(path, launcher))
        out = remote.step()
    except Exception as ex:
        job.archive(path)
        return {'error': 'The protected export could not start: {}'.format(ex)}
    out.update(job_id=job_id, output_folder=folder, poll_after_s=POLL_S)
    if info['modified']:
        out['notes'] = ['The model has unsaved changes; they are not in this export.']
    return out


def poll(job_id):
    """One step of a running job; {'error'} when it is unknown or already closed."""
    remote = _RUNNING.get(job_id)
    if remote is None:
        path = os.path.join(job.jobs_root(), os.path.basename('{}'.format(job_id)))
        manifest = job.read_manifest(path)
        if not manifest or 'format' not in (manifest.get('output') or {}):
            return {'error': 'No running export job "{}".'.format(job_id)}
        remote = _RUNNING[job_id] = Remote(path)
    out = remote.step()
    out['job_id'] = job_id
    if out['done']:
        _RUNNING.pop(job_id, None)
    else:
        out['poll_after_s'] = POLL_S
    return out
