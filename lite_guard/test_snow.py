# -*- coding: utf-8 -*-
"""Snow theme (GUI/Snow.py, docs/snow-theme.md): on by default, one question, one switch
shared with Agent Studio, overlay markup that WPF can parse. Fakes, no WPF.

Run:  python lite_guard/test_snow.py
"""
import json
import os
import re
import shutil
import sys
import tempfile
import types
import unittest
import xml.etree.ElementTree as ET

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

from GUI import Snow                    # noqa: E402
from core import agent_studio           # noqa: E402


class Event(list):
    def __iadd__(self, fn):
        self.append(fn)
        return self

    def __isub__(self, fn):
        self.remove(fn)
        return self


class Window(object):
    IsActive = True

    def __init__(self):
        self.ContentRendered, self.queued = Event(), []
        self.Dispatcher = types.SimpleNamespace(
            BeginInvoke=lambda priority, fn: self.queued.append((priority, fn)))


class SnowTests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir, True)
        saved = dict(os.environ)
        self.addCleanup(lambda: (os.environ.clear(), os.environ.update(saved)))
        os.environ['APPDATA'] = self.dir
        os.environ.pop(Snow.SINCE_ENV, None)

    def test_on_until_turned_off_and_shared_with_the_studio(self):
        self.assertTrue(Snow.is_on() and agent_studio.snow_on())
        self.assertEqual(Snow.snow_file(), agent_studio.snow_file())
        self.assertTrue(Snow.set_on(False))
        self.assertFalse(Snow.is_on() or agent_studio.snow_on())
        with open(Snow.snow_file(), 'w') as f:
            f.write('broken')
        self.assertTrue(Snow.is_on())

    def test_it_piles_up_slowly_for_the_whole_session(self):
        self.assertAlmostEqual(Snow.level(1000), Snow.FIRST)
        half = Snow.level(1000 + Snow.FULL_S / 2)
        self.assertTrue(Snow.FIRST < half < 1)
        self.assertEqual(Snow.level(1000 + 9 * Snow.FULL_S), 1.0)

    def ask(self, answer, window=None):
        """Run one window through the question; the number of questions shown."""
        asked = []
        dialog = types.ModuleType('GUI.T3Dialog')
        dialog.choose = lambda *a, **k: asked.append(a) or answer
        system = types.ModuleType('System')
        system.Action = lambda fn: fn
        threading = types.ModuleType('System.Windows.Threading')
        threading.DispatcherPriority = types.SimpleNamespace(ApplicationIdle='idle')
        fakes = {'System': system, 'System.Windows': types.ModuleType('System.Windows'),
                 'System.Windows.Threading': threading, 'GUI.T3Dialog': dialog}
        import GUI
        old = dict((k, sys.modules.get(k)) for k in fakes)
        old_attr = getattr(GUI, 'T3Dialog', None)
        sys.modules.update(fakes)
        GUI.T3Dialog = dialog
        try:
            window = window or Window()
            Snow._ask_once(window)
            for fn in list(window.ContentRendered):
                fn(None, None)
            for priority, fn in window.queued:
                self.assertEqual(priority, 'idle')      # never inside a pumped job
                fn()
        finally:
            for k, v in old.items():
                sys.modules.pop(k) if v is None else sys.modules.__setitem__(k, v)
            GUI.T3Dialog = old_attr
        return len(asked)

    def test_asks_once_and_turns_off(self):
        self.assertEqual(self.ask('Turn off'), 1)
        self.assertFalse(Snow.is_on())
        self.assertEqual(self.ask('Turn off'), 0)

    def test_closing_the_question_keeps_the_snow(self):
        self.assertEqual(self.ask(None), 1)
        self.assertTrue(Snow.is_on())
        self.assertEqual(self.ask('Turn off'), 0)

    def test_no_question_on_a_question_or_behind_another_window(self):
        self.assertEqual(self.ask('Turn off', type('T3Dialog', (Window,), {})()), 0)
        behind = Window()
        behind.IsActive = False
        self.assertEqual(self.ask('Turn off', behind), 0)
        self.assertEqual(self.ask('Keep snow'), 1)      # the next window asks

    def test_play_opens_the_garden_and_keeps_the_rest_of_the_look(self):
        path = os.path.join(os.path.dirname(Snow.snow_file()), 'studio', 'look.json')
        for before in (None, {'scene': 'Studio', 'light': 'Night'}):
            if before:
                with open(path, 'w') as f:
                    json.dump(before, f)
            Snow.show_garden()
            with open(path) as f:
                self.assertEqual(json.load(f), dict(before or {}, scene='Garden'))

    def test_overlay_markup(self):
        for layer in Snow.LAYERS + tuple(Snow.scatter(l) for l in Snow.LAYERS * 20):
            size, _seconds, opacity, flakes = layer
            node = ET.fromstring(Snow.fall_xaml('#FF000000', layer))
            self.assertEqual(node.get('IsHitTestVisible'), 'False')
            self.assertLess(opacity, 0.5)
            for x, y, r in flakes:                      # cut at the tile edge otherwise
                self.assertTrue(r <= x and x + 2 * r <= size and r <= y <= size - r, (x, y, r))
        for _edge, height, drift in Snow.PILES:
            node = ET.fromstring(Snow.pile_xaml('#FF000000', '#FF000000', height, drift))
            self.assertEqual(node.get('IsHitTestVisible'), 'False')
            self.assertLessEqual(height, 9)             # free space round a footer button

    def test_snow_comes_and_goes_by_chance(self):
        dry = 0
        for _ in range(50):
            points = Snow.weather()
            self.assertEqual(points[0][1], points[-1][1])       # repeats without a jump
            self.assertTrue(all(a[0] < b[0] for a, b in zip(points, points[1:])))
            self.assertTrue(all(0 <= s <= 1 for _at, s in points))
            dry += any(s == 0 for _at, s in points)
        self.assertGreater(dry, 25)
        self.assertNotEqual(Snow.weather(), Snow.weather())
        self.assertNotEqual(Snow.scatter(Snow.LAYERS[0]), Snow.scatter(Snow.LAYERS[0]))

    def test_no_wpf_never_stops_a_window(self):
        self.assertFalse(Snow.attach(Window()))
        self.assertFalse(Snow.attach(None))

    def test_studio_page_switch(self):
        studio = agent_studio.Studio(None, None, [], None, None, folder=self.dir)
        self.assertIs(studio.act('look', {'snow': False})['snow'], False)
        self.assertFalse(Snow.is_on())
        self.assertIs(studio.act('look', {'scene': 'Garden'})['snow'], False)    # left as it is
        with open(Snow.snow_file()) as f:
            self.assertTrue(json.load(f)['asked'])
        with open(os.path.join(LIB, 'core', 'agent_studio.html'), encoding='utf-8') as f:
            page = f.read()
        for tool in ('Draw', 'Roll', 'Snowman', 'Remove'):
            self.assertTrue(re.search(r"\b%s:'" % tool, page), tool)


if __name__ == '__main__':
    unittest.main()
