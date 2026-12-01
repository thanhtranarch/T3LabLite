# -*- coding: utf-8 -*-
"""T3Lab Assistant dock pane opens only on the button click.

Run: python lite_guard/test_assistant_pane_hidden.py
Revit reopens a pane left open in the last session; lib/assistant_pane.py
closes it on the first Idling while it still shows only the hint.
"""
import io
import os
import re
import sys
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
PANE = os.path.join(LIB, 'assistant_pane.py')


def _read(path):
    with io.open(path, encoding='utf-8') as fh:
        return fh.read()


def _function(src, name):
    m = re.search(r'^def %s\(.*?(?=^\S|\Z)' % re.escape(name), src, re.S | re.M)
    return m.group() if m else ''


class PaneOpensOnlyOnClick(unittest.TestCase):
    """Revit reopens a pane left open last session; T3Lab closes it while it
    only holds the hint (2026-12-01)."""

    def setUp(self):
        sys.path.insert(0, LIB)
        import importlib
        self.pane = importlib.import_module('assistant_pane')
        self._saved = (self.pane.get_host, self.pane.pane_id)

    def tearDown(self):
        self.pane.get_host, self.pane.pane_id = self._saved
        sys.path.remove(LIB)

    def _fakes(self, child_text, shown=True):
        pane_mod = self.pane

        class Text(object):
            pass
        hint = Text()
        hint.Text = child_text

        class Host(object):
            Child = hint

        class Pane(object):
            hidden = False

            def IsShown(self):
                return shown

            def Hide(self):
                Pane.hidden = True

        class UIApp(object):
            def __init__(self):
                self.handlers = []

            def RegisterDockablePane(self, *a):
                pass

            def GetDockablePane(self, _id):
                return Pane()

            def _add(self, h):
                self.handlers.append(h)
                return self

            def _remove(self, h):
                self.handlers.remove(h)
                return self

        app = UIApp()
        UIApp.Idling = property(lambda s: _Event(s), lambda s, v: None)
        pane_mod.get_host = lambda: Host()
        pane_mod.pane_id = lambda: 'id'
        return app, Pane

    def test_placeholder_pane_is_hidden_on_first_idling(self):
        app, Pane = self._fakes(self.pane.PLACEHOLDER_TEXT)
        self.assertTrue(self.pane.hide_until_loaded(app))
        self.assertEqual(len(app.handlers), 1)
        app.handlers[0](app, None)
        self.assertTrue(Pane.hidden)
        self.assertEqual(app.handlers, [])       # one-shot

    def test_loaded_assistant_is_left_alone(self):
        app, Pane = self._fakes(u'chat content')
        self.pane.hide_until_loaded(app)
        app.handlers[0](app, None)
        self.assertFalse(Pane.hidden)
        self.assertEqual(app.handlers, [])

    def test_register_hooks_both_paths(self):
        src = _function(_read(PANE), 'register')
        self.assertEqual(src.count('hide_until_loaded(revit_handle)'), 2)

    def test_never_raises_without_revit(self):
        self.assertFalse(self.pane.hide_until_loaded(None))


class _Event(object):
    """`app.Idling += h` / `-= h` for the fake UIApplication."""

    def __init__(self, app):
        self.app = app

    def __iadd__(self, h):
        self.app._add(h)
        return self

    def __isub__(self, h):
        self.app._remove(h)
        return self


if __name__ == '__main__':
    unittest.main()
