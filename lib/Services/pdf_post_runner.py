# -*- coding: utf-8 -*-
"""Runs pdf_post requests in an external Python 3, a few at a time.

No Python 3 on the machine (or it fails): the same request runs in this process
without the slow content rewrite. Test: lite_guard/test_pdf_post_cli.py.
Revit is never called here, so it may be polled from a UI timer.
"""
from __future__ import unicode_literals

import glob
import io
import json
import os
import re
import time

from Services import batchout_proc

TIMEOUT_S = 300.0
WORKERS = 2
CLI = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'pdf_post_cli.py')
NO_PYTHON = 'Python 3 not found: only light compression was applied'


def _usable(path):
    """A real interpreter: not missing, not the Microsoft Store stub."""
    return bool(path) and os.path.isfile(path) and \
        '\\windowsapps\\' not in path.replace('/', '\\').lower()


def find_python():
    """Path of a Python 3 interpreter, or None."""
    try:
        from core import paths
        saved = paths.load_settings().get('python_executable')
        if _usable(saved):
            return saved
    except Exception:
        pass
    names = ('python.exe', 'python3.exe') if os.name == 'nt' else ('python3',)
    for folder in os.environ.get('PATH', '').split(os.pathsep):
        for name in names:
            path = os.path.join(folder, name)
            if _usable(path):
                return path
    found = []
    for root, pattern in ((os.environ.get('LOCALAPPDATA'), 'Programs\\Python\\Python3*'),
                          (os.environ.get('ProgramFiles'), 'Python3*')):
        if root:
            found += [p for p in glob.glob(os.path.join(root, pattern, 'python.exe')) if _usable(p)]

    def version(path):
        m = re.search(r'python3(\d+)', os.path.dirname(path).lower())
        return int(m.group(1)) if m else 0
    return max(found, key=version) if found else None


def run_inline(request):
    """The request in this process, without the content rewrite (seconds per sheet)."""
    try:
        # By name: the server's IronPython gate follows static imports, and pdf_post is
        # CPython only. Under IronPython this raises, and the raw file is used.
        import importlib
        pdf_post = importlib.import_module('Services.pdf_post')
        light = dict(request, rewrite=False)
        return pdf_post.run_request(light)
    except Exception as ex:
        return {'error': '{}: {}'.format(type(ex).__name__, ex)}


class Queue(object):
    """Requests by key; pump() starts what fits and returns what is done."""

    def __init__(self, work_dir, python=None, inline=run_inline, workers=WORKERS,
                 timeout_s=TIMEOUT_S, clock=time.time):
        self.work_dir, self.python, self.inline = work_dir, python, inline
        self.workers, self.timeout_s, self.clock = workers, timeout_s, clock
        self._waiting, self._running, self._count = [], {}, 0

    def add(self, key, request):
        self._waiting.append((key, request))

    @property
    def pending(self):
        return len(self._waiting) + len(self._running)

    def _start(self, key, request):
        if not os.path.isdir(self.work_dir):
            os.makedirs(self.work_dir)
        self._count += 1
        path = os.path.join(self.work_dir, 'request-{}.json'.format(self._count))
        if os.path.exists(path + '.result.json'):       # of an earlier queue in this folder
            os.remove(path + '.result.json')
        with io.open(path, 'w', encoding='utf-8') as f:
            f.write('{}'.format(json.dumps(request, ensure_ascii=False)))
        proc = batchout_proc.spawn([self.python, '-I', CLI, path])
        self._running[key] = (proc, path, request, self.clock())

    def _result(self, key):
        """Result dict of a running request, None while it works."""
        proc, path, _request, since = self._running[key]
        done = path + '.result.json'
        working = batchout_proc.alive(proc)     # before the file: it may finish in between
        if os.path.isfile(done):
            with io.open(done, encoding='utf-8') as f:
                return json.load(f)
        if working and self.clock() - since <= self.timeout_s:
            return None
        batchout_proc.kill(proc)
        return {'error': 'timeout' if working else 'the PDF step stopped without a result'}

    def pump(self):
        """[(key, request, result)] finished since the last call. Without an external
        Python one request runs here per call, so the window can repaint between two."""
        out = []
        for key in list(self._running):
            try:
                result = self._result(key)
            except Exception as ex:
                result = {'error': '{}'.format(ex)}
            if result is None:
                continue
            _proc, _path, request, _since = self._running.pop(key)
            if result.get('error'):
                first = result['error']
                result = self.inline(request)
                if not result.get('error') and not result.get('note'):
                    result['note'] = 'light compression only ({})'.format(first)
            out.append((key, request, result))
        while self._waiting and len(self._running) < self.workers:
            if self.python:
                key, request = self._waiting.pop(0)
                try:
                    self._start(key, request)
                    continue
                except Exception:
                    self.python = None
                    self._waiting.insert(0, (key, request))
            if out:
                break
            key, request = self._waiting.pop(0)
            result = self.inline(request)
            if (request.get('op') == 'finish' and request.get('optimise', True)
                    and not result.get('error') and not result.get('note')):
                result['note'] = NO_PYTHON
            out.append((key, request, result))
            break
        return out

    def drain(self, on_done, idle=None, pause=0.05):
        """Block until everything is done; `idle` runs between two looks."""
        while self.pending:
            done = self.pump()
            for item in done:
                on_done(*item)
            if idle is not None:
                idle()
            if not done:
                time.sleep(pause)
