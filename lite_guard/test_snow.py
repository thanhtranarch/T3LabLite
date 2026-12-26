# -*- coding: utf-8 -*-
"""Seasonal background, snow then Tet (GUI/Snow.py, docs/snow-theme.md): on by default, a switch on every title bar, one file
shared with T3Lab Lite, overlay markup that WPF can parse. Fakes, no WPF.

Run:  python lite_guard/test_snow.py
"""
import os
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
        os.environ[Snow.SEASON_ENV] = 'snow'            # these tests run after 1 January too

    def test_on_until_turned_off(self):
        self.assertTrue(Snow.is_on())
        self.assertTrue(Snow.set_on(False))
        self.assertFalse(Snow.is_on())
        with open(Snow.snow_file(), 'w') as f:
            f.write('broken')
        self.assertTrue(Snow.is_on())

    def test_it_piles_up_slowly_for_the_whole_session(self):
        self.assertAlmostEqual(Snow.level(1000), Snow.FIRST)
        half = Snow.level(1000 + Snow.FULL_S / 2)
        self.assertTrue(Snow.FIRST < half < 1)
        self.assertEqual(Snow.level(1000 + 9 * Snow.FULL_S), 1.0)

    def switch(self, window):
        """Give `window` a fake title bar switch; the icons it was shown."""
        ui = types.ModuleType('GUI.t3_code_ui')
        ui.icon = lambda glyph, owner=None: [glyph]
        ui.set_icon_brush = lambda icon, brush: icon.append(brush)
        controls = types.ModuleType('System.Windows.Controls')      # no WPF here

        class Grid(object):
            def __init__(self):
                self.parts = []
                self.Children = types.SimpleNamespace(Add=self.parts.append)
        controls.Grid = Grid
        for name in ('System', 'System.Windows', 'System.Windows.Controls'):
            if name not in sys.modules:
                sys.modules[name] = controls if name.endswith('Controls') else types.ModuleType(name)
                self.addCleanup(sys.modules.pop, name, None)
        import GUI
        old, old_attr = sys.modules.get('GUI.t3_code_ui'), getattr(GUI, 't3_code_ui', None)
        sys.modules['GUI.t3_code_ui'] = GUI.t3_code_ui = ui

        def undo():
            sys.modules.pop('GUI.t3_code_ui') if old is None else sys.modules.__setitem__('GUI.t3_code_ui', old)
            GUI.t3_code_ui = old_attr
        self.addCleanup(undo)
        shown = []

        class Button(object):
            ToolTip = None
            Content = property(lambda self: shown[-1],
                               lambda self, icon: shown.append(getattr(icon, 'parts', icon)))
        window._t3_snow_switch = Button()
        window.FindResource = lambda key: key
        return shown

    def test_switch_saves_and_shows_the_state(self):
        window, told = Window(), []
        window.snow_switched = told.append
        shown = self.switch(window)
        self.assertFalse(Snow.toggle(window))
        self.assertFalse(Snow.is_on())
        self.assertEqual(window._t3_snow_switch.ToolTip, 'Snow off. Click to turn on')
        self.assertTrue(Snow.toggle(window))
        self.assertEqual((shown, told), ([[['snow'], ['slash', 'T3.TextDisabled']], ['snow']], [False, True]))

    def test_another_window_follows_when_it_comes_to_the_front(self):
        first, second = Window(), Window()
        shown = self.switch(second)
        self.switch(first)
        self.assertTrue(Snow.follow(second))            # first look: on
        Snow.toggle(first)
        self.assertTrue(Snow.follow(second))
        self.assertFalse(Snow.follow(second))           # nothing changed since
        self.assertEqual(shown[:2], [['snow'], [['snow'], ['slash', 'T3.TextDisabled']]])

    def test_a_switch_that_cannot_save_changes_nothing(self):
        window = Window()
        shown = self.switch(window)
        with open(os.path.join(self.dir, 'T3LabAI'), 'w') as f:      # the settings folder cannot exist
            f.write('x')
        self.assertTrue(Snow.toggle(window))
        self.assertEqual(shown, [])

    def test_no_window_asks_about_the_snow(self):
        self.assertFalse(hasattr(Snow, '_ask_once'))
        self.assertFalse(Snow.add_switch(type('T3Dialog', (Window,), {})()))
        self.assertFalse(Snow.add_switch(Window()))     # no WPF here: a tool still opens

    def test_every_tool_window_has_a_row_for_the_switch(self):
        """add_switch finds the X by name and puts the switch in its horizontal StackPanel."""
        tools = os.path.join(LIB, 'GUI', 'Tools')
        ns = '{http://schemas.microsoft.com/winfx/2006/xaml/presentation}'
        x_name = '{http://schemas.microsoft.com/winfx/2006/xaml}Name'
        seen = 0
        for name in sorted(os.listdir(tools)):
            if not name.endswith('.xaml'):
                continue
            root = ET.parse(os.path.join(tools, name)).getroot()
            for parent in root.iter():
                for child in parent:
                    if child.get('Style') != '{StaticResource T3.WinClose}':
                        continue
                    seen += 1
                    self.assertIn(child.get(x_name), Snow.CLOSE_NAMES, name)
                    self.assertEqual((parent.tag, parent.get('Orientation')),
                                     (ns + 'StackPanel', 'Horizontal'), name)
        self.assertGreater(seen, 50)

    def test_tet_releases_itself_on_1_january(self):
        import datetime
        day = datetime.date
        self.assertEqual(Snow.TET_FROM, day(2027, 1, 1))
        self.assertEqual(Snow.season(day(2026, 12, 31), {}), 'snow')
        self.assertEqual(Snow.season(day(2027, 1, 1), {}), 'tet')
        self.assertEqual(Snow.season(day(2026, 12, 26), {Snow.SEASON_ENV: 'Tet'}), 'tet')    # a look ahead
        self.assertEqual(Snow.season(day(2027, 2, 1), {Snow.SEASON_ENV: 'nonsense'}), 'tet')

    def test_each_season_has_its_own_switch(self):
        """Snow turned off in December does not hide Tet, and the other way round."""
        window = Window()
        shown = self.switch(window)
        self.assertFalse(Snow.toggle(window))
        os.environ[Snow.SEASON_ENV] = 'tet'
        self.assertTrue(Snow.is_on())
        self.assertFalse(Snow.toggle(window))
        self.assertEqual([icon[0] for icon in shown], [['snow'], ['lixi']])
        self.assertEqual(shown[1][1], ['slash', 'T3.TextDisabled'])
        self.assertIn('Tet', window._t3_snow_switch.ToolTip)
        self.assertTrue(Snow.toggle(window))
        os.environ[Snow.SEASON_ENV] = 'snow'
        self.assertFalse(Snow.is_on())

    def test_every_season_is_complete(self):
        sys.path.insert(0, os.path.join(REPO, 'lite_guard', 'icons'))
        import t3_glyphs
        glyphs = t3_glyphs.all_glyphs()
        # Lite has no stylesheet file: read the block synced into a tool window
        with open(os.path.join(REPO, 'lib', 'GUI', 'Tools', 'T3Dialog.xaml'), encoding='utf-8') as f:
            styles = f.read()
        for name, look in Snow.SEASONS.items():
            self.assertEqual(len(look['colours']), len(look['layers']), name)
            self.assertEqual(len(look['shape']), len(look['layers']), name)
            self.assertIn(look['glyph'], glyphs, name)
            self.assertIn(Snow.OFF_GLYPH, glyphs)
            for key in look['colours'] + look['pile']:
                self.assertIn('x:Key="{}"'.format(key), styles, name)

    def test_overlay_markup(self):
        for shape, layers in (('dot', Snow.LAYERS), ('petal', Snow.TET_LAYERS), ('lixi', Snow.TET_LAYERS)):
            self.overlay_markup(shape, layers)

    def overlay_markup(self, shape, layers):
        for layer in layers + tuple(Snow.scatter(l) for l in layers * 20):
            size, _seconds, opacity, flakes = layer
            node = ET.fromstring(Snow.fall_xaml('#FF000000', layer, shape))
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



if __name__ == '__main__':
    unittest.main()
