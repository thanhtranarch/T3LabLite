# -*- coding: utf-8 -*-
"""A button inside a row template runs its handler once per click.

Hyperlink.ClickEvent is ButtonBase.ClickEvent (WPF registers it with AddOwner),
so listening for "both" ran every row button twice: Model Auditor's Detail
window opened again after its X (2026-12-25). WPF_Base._wire_templated_clicks.

Run: python lite_guard/test_templated_clicks.py
"""
import os
import sys
import types
import unittest
from types import SimpleNamespace

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))

from GUI import WPF_Base  # noqa: E402  (imports cleanly without .NET)


class FakeVisual(object):
    def __init__(self, name='', parent=None):
        self.Name, self.parent = name, parent


def _fake_wpf(same_event):
    """Put a minimal System.Windows in sys.modules; returns the names to remove."""
    click = object()
    mods = {
        'System': types.ModuleType('System'),
        'System.Windows': types.ModuleType('System.Windows'),
        'System.Windows.Controls': types.ModuleType('System.Windows.Controls'),
        'System.Windows.Controls.Primitives': types.ModuleType('System.Windows.Controls.Primitives'),
        'System.Windows.Media': types.ModuleType('System.Windows.Media'),
        'System.Windows.Documents': types.ModuleType('System.Windows.Documents'),
    }
    mods['System.Windows'].RoutedEventHandler = lambda fn: fn
    mods['System.Windows'].LogicalTreeHelper = SimpleNamespace(GetParent=lambda n: None)
    mods['System.Windows.Controls.Primitives'].ButtonBase = SimpleNamespace(ClickEvent=click)
    mods['System.Windows.Media'].Visual = FakeVisual
    mods['System.Windows.Media'].VisualTreeHelper = SimpleNamespace(GetParent=lambda n: n.parent)
    mods['System.Windows.Documents'].Hyperlink = SimpleNamespace(
        ClickEvent=click if same_event else object())
    return mods


class FakeWindow(object):
    WIRE_TEMPLATED_CLICKS = True

    def __init__(self):
        self.listeners = []         # (event, handler)
        self.calls = []

    def AddHandler(self, event, handler, handled_too):
        self.listeners.append((event, handler))

    def on_detail(self, sender, args):
        self.calls.append(sender.Name)

    def click(self, source, event):
        """What WPF does: every listener of this routed event runs."""
        for registered, handler in self.listeners:
            if registered is event:
                handler(self, SimpleNamespace(OriginalSource=source))


class TemplatedClickTests(unittest.TestCase):

    def _wire(self, same_event=True):
        mods = _fake_wpf(same_event)
        saved = dict((name, sys.modules.get(name)) for name in mods)
        sys.modules.update(mods)
        try:
            win = FakeWindow()
            WPF_Base.T3WPFWindow._wire_templated_clicks(
                win, [('t3evt_1', 'Click', 'on_detail'), ('t3evt_2', 'Loaded', 'on_detail')])
        finally:
            for name, module in saved.items():
                if module is None:
                    sys.modules.pop(name, None)
                else:
                    sys.modules[name] = module
        return win, mods

    def test_one_click_runs_the_handler_once(self):
        win, mods = self._wire(same_event=True)
        click = mods['System.Windows.Controls.Primitives'].ButtonBase.ClickEvent
        self.assertEqual(len(win.listeners), 1, 'one routed event, one listener')
        button = FakeVisual('t3evt_1', parent=FakeVisual('row'))
        win.click(FakeVisual('', parent=button), click)      # the click lands on the label
        self.assertEqual(win.calls, ['t3evt_1'])

    def test_a_separate_hyperlink_event_still_gets_its_listener(self):
        win, mods = self._wire(same_event=False)
        self.assertEqual(len(win.listeners), 2)
        win.click(FakeVisual('t3evt_1'), mods['System.Windows.Documents'].Hyperlink.ClickEvent)
        self.assertEqual(win.calls, ['t3evt_1'])

    def test_only_click_bindings_are_routed(self):
        win, mods = self._wire()
        win.click(FakeVisual('t3evt_2'),
                  mods['System.Windows.Controls.Primitives'].ButtonBase.ClickEvent)
        self.assertEqual(win.calls, [])

    def test_off_by_default(self):
        win = FakeWindow()
        win.WIRE_TEMPLATED_CLICKS = False
        WPF_Base.T3WPFWindow._wire_templated_clicks(win, [('a', 'Click', 'on_detail')])
        self.assertEqual(win.listeners, [])


if __name__ == '__main__':
    unittest.main()
