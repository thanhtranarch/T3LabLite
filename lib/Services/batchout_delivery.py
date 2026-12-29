# -*- coding: utf-8 -*-
"""From the files Revit wrote to the files the user gets: check, shrink, combine, place.

One Delivery per export, for both engines (this session, second Revit). Nothing here
touches Revit, so it can be polled from a UI timer or by the MCP server (IronPython). Every failure falls back to what
Revit wrote: no smaller file, or single files instead of a combined one.
Test: lite_guard/test_batchout_delivery.py.
"""
from __future__ import unicode_literals

import os
import shutil

from Services import pdf_post_runner
from Snippets._compat import replace_file

INCOMPLETE = ' (INCOMPLETE)'
FIND = object()             # look for an external Python


def _checked(path):
    """Result of a file that has no post-processing step."""
    if not os.path.isfile(path):
        return {'status': 'failed'}
    from core import tool_cli
    seen = tool_cli.verify_file(path)
    if seen.get('ok'):
        return {'status': 'ok'}
    return {'status': 'check', 'problems': ['{}'.format(seen.get('problem') or 'unreadable file')]}


class Delivery(object):
    """`combined`: file name without extension of the single PDF, or None.

    `reserve(stem)` returns a name free in this run. Events are dicts: key, status
    (ok | check | failed), path, problems, before, after, note.
    """

    def __init__(self, folder, work_dir, reserve=None, optimise=True, combined=None,
                 python=FIND, queue=None, ext='.pdf'):
        self.folder, self.work_dir, self.combined = folder, work_dir, combined
        # Another format is only checked and placed, with every file beside it: the
        # xrefs and images of a DWG. So each such file comes in a folder of its own.
        self.ext = ext
        self.optimise = optimise
        self.reserve = reserve or (lambda stem: stem)
        self.queue = queue or pdf_post_runner.Queue(
            os.path.join(work_dir, 'post'),
            pdf_post_runner.find_python() if python is FIND else python)
        self.parts = {}             # key -> part dict
        self.missing = []           # keys with no usable file
        self.unplaced = []          # good files the output folder did not take
        self.combined_path = None
        self.combine_problem = ''
        self._placed = set()        # targets written by this delivery
        self._raw = []
        self._order = None
        self._merging = False
        self._closed = False

    # ─── input ───

    def add(self, key, path, stem, title, has_viewports=None):
        """A file Revit wrote. `stem`: its own name, also used when combining fails."""
        self.parts[key] = {'path': path, 'stem': stem, 'title': title, 'result': None}
        if self.ext != '.pdf':
            self._raw.append(key)
            return
        self.queue.add(key, {'op': 'finish', 'path': path, 'pages': 1,
                             'has_viewports': has_viewports, 'optimise': self.optimise})

    def fail(self, key):
        """A sheet without a file: a combined PDF is then named incomplete."""
        self.parts.pop(key, None)
        if key not in self.missing:
            self.missing.append(key)

    def close(self, order):
        """No more input; `order`: every key in page order."""
        self._order, self._closed = list(order), True

    @property
    def pending(self):
        """True while pump() still has something to do."""
        return bool(self.queue.pending or self._raw) or (self._closed and self._order is not None)

    # ─── output ───

    def pump(self):
        raw, self._raw = self._raw, []
        events = [e for key in raw if key in self.parts
                  for e in self._finished(key, _checked(self.parts[key]['path']))]
        for key, _request, result in self.queue.pump():
            if key == 'merge':
                events += self._merged(result)
            else:
                events += self._finished(key, result)
        if self._closed and self._order is not None and not self.queue.pending:
            events += self._last_step()
        return events

    def drain(self, on_event, idle=None, pause=0.05):
        import time
        while self.pending:
            events = self.pump()
            for event in events:
                on_event(event)
            if idle is not None:
                idle()
            if not events:
                time.sleep(pause)

    def _finished(self, key, result):
        part = self.parts.get(key)
        if part is None:
            return []
        if result.get('error'):
            # The step itself broke, which says nothing about the file.
            result = {'status': 'ok', 'problems': [], 'before': None, 'after': None,
                      'note': result['error']}
            try:
                result['before'] = result['after'] = os.path.getsize(part['path'])
            except EnvironmentError:
                result.update(status='failed', problems=['no PDF file'])
        part['result'] = result
        if result['status'] == 'failed':
            self.fail(key)
            return [self._event(key, result, part['path'])]
        return [] if self.combined else [self._place(key, part)]

    def _last_step(self):
        order = [k for k in self._order if k in self.parts]
        if not self.combined or not order or self._merging:
            self._order = None
            return []
        self._merging = True
        self.queue.add('merge', {'op': 'merge', 'parts': [self.parts[k]['path'] for k in order],
                                 'titles': [self.parts[k]['title'] for k in order],
                                 'out': os.path.join(self.work_dir, 'combined.pdf')})
        return []

    def _merged(self, result):
        order, self._order = [k for k in self._order if k in self.parts], None
        if not result.get('error'):
            try:
                self.combined_path = self._copy(
                    os.path.join(self.work_dir, 'combined.pdf'),
                    self.reserve(self.combined + (INCOMPLETE if self.missing else '')))
            except EnvironmentError as ex:
                result = {'error': '{}'.format(ex)}
        if self.combined_path:
            return [self._event(k, self.parts[k]['result'], self.combined_path) for k in order]
        self.combine_problem = result['error']
        return [self._place(k, self.parts[k]) for k in order]

    def _place(self, key, part):
        try:
            result, lost = part['result'], []
            for source in self._beside(part['path']):       # before the file that needs them
                try:
                    self._put(source, os.path.join(self.folder, os.path.basename(source)))
                except EnvironmentError:
                    self.unplaced.append(source)
                    lost.append(os.path.basename(source))
            if lost:
                result = dict(result, status='check', problems=(result.get('problems') or []) + [
                    'referenced file(s) could not be saved: {}'.format(', '.join(lost[:10]))])
            path = self._copy(part['path'], part['stem'])
            name = os.path.basename(path)
            if name != part['stem'] + self.ext:
                result = dict(result, note='; '.join(t for t in (result.get('note'), (
                    'saved as {}: the earlier file is open in another program'.format(name))) if t))
            return self._event(key, result, path)
        except EnvironmentError as ex:
            self.fail(key)
            self.unplaced.append(part['path'])
            return self._event(key, {'status': 'failed', 'problems': [
                'could not be saved in the output folder ({})'.format(ex)]}, part['path'])

    def _beside(self, path):
        if self.ext == '.pdf':
            return []
        folder, own = os.path.split(path)
        return [p for p in (os.path.join(folder, n) for n in sorted(os.listdir(folder))
                            if n.lower() != own.lower()) if os.path.isfile(p)]

    def _put(self, source, target):
        """Replace `target` whole or not at all."""
        if not os.path.isdir(self.folder):
            os.makedirs(self.folder)
        tmp = target + '.t3new'
        try:
            shutil.copyfile(source, tmp)
            replace_file(tmp, target)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)

    @staticmethod
    def _event(key, result, path):
        return {'key': key, 'status': result.get('status') or 'ok', 'path': path,
                'problems': result.get('problems') or [], 'before': result.get('before'),
                'after': result.get('after'), 'note': result.get('note') or ''}

    def _copy(self, source, stem):
        """Put `source` in the output folder whole or not at all. A file that is open in
        a PDF reader cannot be replaced: the new one then gets the next free name."""
        target = os.path.join(self.folder, stem + self.ext)
        if os.path.abspath(source) == os.path.abspath(target):
            return target
        if not os.path.isdir(self.folder):
            os.makedirs(self.folder)
        tmp = target + '.t3new'
        try:
            shutil.copyfile(source, tmp)
            for number in range(1, 100):
                if number > 1:
                    target = os.path.join(self.folder, '{} ({}){}'.format(stem, number, self.ext))
                    if os.path.exists(target):          # someone's file: never replace it
                        continue
                if target.lower() in self._placed:
                    continue
                try:
                    replace_file(tmp, target)
                    self._placed.add(target.lower())
                    return target
                except EnvironmentError:
                    continue
            raise EnvironmentError('the existing file is open in another program')
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)
