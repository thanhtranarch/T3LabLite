# -*- coding: utf-8 -*-
"""A second Revit without Revit: real job files, real worker loop, fake processes."""
import os
import shutil
import tempfile
import unittest

import pdf_samples  # noqa: F401  (puts lib + vendor on sys.path)
from Services import batchout_job as job
from Services import batchout_worker as worker


class Crash(BaseException):
    """What 0xc0000005 looks like from outside: nothing after it runs."""


def write_cad(folder, stem, fmt, beside=('-View-1.dwg',)):
    """A drawing and the files Revit writes next to it."""
    if not os.path.isdir(folder):
        os.makedirs(folder)
    path = os.path.join(folder, stem + '.' + fmt)
    for name in [path] + [
            os.path.join(folder, stem + n if n[0] == '-' else n) for n in beside if fmt == 'dwg']:
        with open(name, 'wb') as f:
            f.write(b'AC1027' if fmt == 'dwg' else b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1')
    return path


class FakeAdapter(object):
    """`crash`: {index: rungs that still crash (None = always)}."""

    def __init__(self, crash=None, refuse=(), open_error=None, mb=100, on_export=None):
        self.crash, self.refuse, self.open_error = crash or {}, refuse, open_error
        self.mb, self.on_export, self.calls = mb, on_export, []

    def describe(self):
        return {'pid': 4242, 'revit': 'fake', 'journal': ''}

    def memory_mb(self):
        return self.mb

    def open(self, folder, manifest):
        if self.open_error:
            raise self.open_error
        return {'seconds': 1, 'links': []}

    def export(self, item, manifest, out_dir):
        index, rung = item['index'], item['rung']
        self.calls.append((index, rung))
        if self.on_export:
            self.on_export(index)
        if index in self.refuse:
            raise worker.ExportRefused('Revit refused')
        if index in self.crash and (self.crash[index] is None or rung in self.crash[index]):
            raise Crash()
        fmt = item.get('format', 'pdf')
        if fmt != 'pdf':
            return write_cad(os.path.join(out_dir, '{:04d}'.format(index)), item['stem'], fmt)
        return pdf_samples.write(os.path.join(out_dir, '{:04d}.pdf'.format(index)), [item['number']])


class FakeLauncher(object):
    """start() runs the whole worker at once unless `hold`; a crash leaves a dead process."""

    def __init__(self, adapter=None, hold=False):
        self.adapter, self.hold = adapter or FakeAdapter(), hold
        self.starts, self.kills, self.running = 0, 0, False
        self.cpu, self.free, self.own, self.exe = 0.0, 64000.0, 8000.0, 'Revit.exe'

    def revit_exe(self):
        return self.exe

    def start(self, exe, folder):
        self.starts += 1
        self.running = True
        self.folder = folder
        if not self.hold:
            self.work()
        return {'pid': 1000 + self.starts, 'started': self.starts}

    def work(self):
        try:
            worker.run(self.folder, self.adapter)
        except Crash:
            pass
        self.running = False

    def alive(self, process):
        return self.running and bool(process)

    def cpu_seconds(self, process):
        return self.cpu

    def kill(self, process):
        self.kills += 1
        self.running = False

    def free_ram_mb(self):
        return self.free

    def own_ram_mb(self):
        return self.own


class JobCase(unittest.TestCase):
    """A temporary %APPDATA% and an output folder."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix='t3_job_')
        self.addCleanup(shutil.rmtree, self.tmp, True)
        before = os.environ.get('APPDATA')
        os.environ['APPDATA'] = self.tmp
        self.addCleanup(lambda: os.environ.pop('APPDATA') if before is None
                        else os.environ.__setitem__('APPDATA', before))
        self.out = os.path.join(self.tmp, 'pdf')
        os.mkdir(self.out)

    def make_job(self, count=3, combined=None, formats=('pdf',), **fields):
        items = [{'index': f * count + i, 'key': 'uid-{}'.format(i), 'number': 'A{}'.format(i + 1),
                  'name': 'Sheet {}'.format(i + 1), 'kind': 'sheet', 'format': fmt,
                  'stem': 'A{}'.format(i + 1), 'has_viewports': True}
                 for f, fmt in enumerate(formats) for i in range(count)]
        manifest = {'items': items, 'doc': {'title': 'M', 'path': 'M.rvt',
                                            'snapshot': 'snapshot/model.rvt'},
                    'limits': {'max_crashes': job.MAX_CRASHES}, 'pdf': {},
                    'output': {'folder': self.out, 'combined': combined, 'optimise': True,
                               'format': formats[0],
                               'folders': dict((fmt.upper(), self.out) for fmt in formats)}}
        manifest.update(fields)
        return job.create(manifest)

    def events(self, folder):
        return [e['e'] for e in job.read_events(folder)]

    def state(self, folder):
        return job.reduce_state(job.read_manifest(folder), job.read_events(folder))
