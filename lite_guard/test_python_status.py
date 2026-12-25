"""
CPython 3 test: MCP Control's Python row (MCPService.python_status and the
dialog text built from it). The silent install: test_python_installer.py.

Run:  python3 lite_guard/test_python_status.py
Exit 0 = all pass. Temp HOME / APPDATA only; nothing is downloaded or installed.
"""
import ast
import io
import os
import shutil
import sys
import tempfile
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

import Services.mcp_service as M  # noqa: E402
from Services import python_installer as PI  # noqa: E402
from core import paths  # noqa: E402


def read(*parts):
    with io.open(os.path.join(LIB, *parts), encoding='utf-8') as f:
        return f.read()


class StatusTests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix='t3lab_pystat_')
        self.env = dict(os.environ)
        os.environ.update(HOME=self.dir, USERPROFILE=self.dir, APPDATA=os.path.join(self.dir, 'Roaming'))
        self.saved = (M._find_python_executable, M._interpreter_version)

    def tearDown(self):
        M._find_python_executable, M._interpreter_version = self.saved
        os.environ.clear()
        os.environ.update(self.env)
        shutil.rmtree(self.dir, ignore_errors=True)

    def status(self, path):
        M._find_python_executable = lambda: path
        return M.MCPService.python_status()

    def touch(self, *parts):
        path = os.path.join(self.dir, *parts)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        open(path, 'w').close()
        return path

    def test_version_of_this_interpreter(self):
        self.assertEqual(M._interpreter_version(sys.executable), sys.version_info[:3])

    def test_found_on_this_pc(self):
        s = self.status(sys.executable)
        self.assertEqual((s['state'], s['path']), ('ok', sys.executable))
        self.assertEqual(s['version'], '%d.%d.%d' % sys.version_info[:3])

    def test_private_copy(self):
        exe = self.touch(PI.private_dir(), '3.13.1', 'tools', 'python.exe')
        M._interpreter_version = lambda p: (3, 13, 1)
        self.assertEqual(self.status(exe)['state'], 'private')

    def test_missing_follows_the_settings(self):
        s = self.status('python')
        self.assertEqual((s['state'], s['download'], s['at_start']), ('missing', True, True))
        paths.set_setting('auto_install_python', False)
        paths.set_setting('auto_connect_clients', False)
        s = self.status('python')
        self.assertEqual((s['download'], s['at_start']), (False, False))

    def test_store_placeholder_is_never_run(self):
        stub = self.touch('python.exe')
        was, M._is_store_stub = M._is_store_stub, lambda p: True
        M._interpreter_version = lambda p: self.fail('ran the placeholder')
        try:
            self.assertEqual(self.status(stub)['state'], 'placeholder')
        finally:
            M._is_store_stub = was

    def test_does_not_run(self):
        self.assertEqual(self.status(self.touch('python.exe'))['state'], 'broken')


class RowTests(unittest.TestCase):
    def setUp(self):
        self.src = read('GUI', 'MCPControlDialog.py')
        self.funcs = dict((n.name, n) for n in ast.walk(ast.parse(self.src))
                          if isinstance(n, ast.FunctionDef))

    def row(self, info):
        """(text, tone) the dialog shows for a python_status() result."""
        shown = {}

        class Label(object):
            pass

        class Service(object):
            python_status = staticmethod(lambda: info)

        class Window(object):
            _py_dot, _py_label = None, Label()

            def _set_dot(self, dot, tone):
                shown['tone'] = tone

        ns = {'MCPService': Service, 'HAS_SERVICE': True}
        exec(compile(ast.Module([self.funcs['_refresh_python']], []), 'row', 'exec'), ns)
        window = Window()
        ns['_refresh_python'](window)
        return window._py_label.Text, shown['tone']

    def test_texts(self):
        info = {'version': '3.13.1', 'path': 'p', 'download': True, 'at_start': True}
        self.assertEqual(self.row(dict(info, state='ok')), ('Python 3.13.1', 'T3.Success.Accent'))
        self.assertEqual(self.row(dict(info, state='private')),
                         (u"Python 3.13.1 · T3Lab's own copy", 'T3.Success.Accent'))
        self.assertIn('at Revit start', self.row(dict(info, state='missing'))[0])
        self.assertTrue(self.row(dict(info, state='missing', at_start=False))[0].endswith('Connect all.'))
        self.assertIn('turned off', self.row(dict(info, state='missing', download=False))[0])
        self.assertNotIn('downloads', self.row(dict(info, state='placeholder'))[0])
        self.assertEqual(self.row(dict(info, state='ok', version='2.7.18'))[1], 'T3.Danger.Accent')

    def test_wired(self):
        xaml = read('GUI', 'Tools', 'MCPControl.xaml')
        for name in ('python_indicator', 'python_status_label'):
            self.assertIn('x:Name="{}"'.format(name), xaml)
            self.assertIn("FindName('{}')".format(name), self.src)
        for func in ('_configure_one', '_on_configure_all'):
            self.assertIn('self._refresh_python()', ast.unparse(self.funcs[func]), func)
        self.assertEqual(self.src.count('self._refresh_python()'), 3)       # + window open


if __name__ == '__main__':
    unittest.main()
