# -*- coding: utf-8 -*-
"""CPython 3 test for Services/bg_theme_service.py: a refused background, a
rolled-back 3D background and an unsaved theme are reported, not swallowed.

Run:  python3 lite_guard/test_bg_theme.py
Exit 0 = all pass. Fakes only, no Revit.
"""
import builtins
import os
import sys
import tempfile
import types
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))
os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_bg_')

from Services import bg_theme_service as S  # noqa: E402


class _App(object):
    """Revit's Application: refuses a new background while `locked`."""
    locked = False
    colour = types.SimpleNamespace(Red=1, Green=2, Blue=3)

    @property
    def BackgroundColor(self):
        return self.colour

    @BackgroundColor.setter
    def BackgroundColor(self, value):
        if self.locked:
            raise RuntimeError('refused')
        self.colour = value


class BgTheme(unittest.TestCase):
    def setUp(self):
        self.app = _App()
        builtins.__revit__ = types.SimpleNamespace(Application=self.app)
        sys.modules['pyrevit'] = types.ModuleType('pyrevit')
        sys.modules['pyrevit'].revit = types.SimpleNamespace(app=self.app)
        S.DB = types.SimpleNamespace(
            Color=lambda r, g, b: types.SimpleNamespace(Red=r, Green=g, Blue=b))

    def tearDown(self):
        del builtins.__revit__
        del sys.modules['pyrevit']

    def test_refused_background_raises(self):
        S.apply_background(9, 9, 9)
        self.assertEqual(self.app.colour.Red, 9)
        self.app.locked = True
        with self.assertRaises(RuntimeError):
            S.apply_background(0, 0, 0)

    def test_the_picker_opens_on_the_real_background(self):
        self.assertTrue(S.save_config({'r': 200, 'g': 200, 'b': 200}))
        cfg = S.load_config()
        self.assertEqual((cfg['r'], cfg['g'], cfg['b']), (1, 2, 3))

    def test_unsaved_config_is_reported(self):
        real = S.CONFIG_PATH
        S.CONFIG_PATH = os.path.join(os.environ['APPDATA'], 'no', 'such', 'dir', 'x.json')
        try:
            self.assertFalse(S.save_config({}))
        finally:
            S.CONFIG_PATH = real

    def test_rolled_back_change_is_a_failure(self):
        class Transaction(object):
            def __init__(self, *a):
                pass

            def Start(self):
                pass

            def Commit(self):
                return 'RolledBack'
        S.DB.Transaction = Transaction
        db = types.ModuleType('Autodesk.Revit.DB')
        db.TransactionStatus = types.SimpleNamespace(Committed='Committed')
        fakes = {'Autodesk': types.ModuleType('Autodesk'),
                 'Autodesk.Revit': types.ModuleType('Autodesk.Revit'),
                 'Autodesk.Revit.DB': db}
        view = types.SimpleNamespace(SetBackground=lambda bg: None)
        real = S._target_3d_views
        S._target_3d_views = lambda all_: (types.SimpleNamespace(IsReadOnly=False), [view])
        sys.modules.update(fakes)
        try:
            ok, msg = S._set_views_background(object(), False, 'Gradient applied')
        finally:
            S._target_3d_views = real
            for name in fakes:
                sys.modules.pop(name, None)
        self.assertFalse(ok)
        self.assertIn('rolled', msg)


if __name__ == '__main__':
    unittest.main()
