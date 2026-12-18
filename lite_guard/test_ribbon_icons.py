# -*- coding: utf-8 -*-
"""Ribbon icons pixel-exact at the display scale (lib/ribbon_icons.py).

Run: python lite_guard/test_ribbon_icons.py

lib/ribbon_icons.py comes from t3lab_dev unchanged; the strips in
lib/GUI/Resources/ribbon_icons are rendered from THIS repo's icons with
t3lab_dev's dev/build_icons.py (its strip step pointed at T3Lab.tab). After
adding or redrawing a ribbon icon, render them again or test_strips_cover fails.

Revit is not available here: the ribbon is faked with objects that have the
members the module touches. 1:1 pixels on screen must be checked in Revit at
125 % and 150 %.
"""
import io
import os
import re
import struct
import sys
import tokenize
import unittest
import zlib

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(ROOT, 'lib')
TAB = os.path.join(ROOT, 'T3Lab.tab')
STARTUP = os.path.join(ROOT, 'startup.py')
MODULE = os.path.join(LIB, 'ribbon_icons.py')
if LIB not in sys.path:
    sys.path.insert(0, LIB)
import ribbon_icons as ri  # noqa: E402

# Frozen icons (CLAUDE.md rule 9): never in the strips, pyRevit's bitmap stays.
FROZEN = ('Autodesk Forma.urlbutton', 'Autodesk Health.urlbutton',
          'Bluebeam Status.urlbutton', 'T3LabAssistant.pushbutton')
SUFFIX = re.compile(r'\.(pushbutton|pulldown|urlbutton|splitbutton|stack|smartbutton)$')


def t3clay_bundles():
    """{RibbonItem name: bundle folder} for every T3 Clay icon on the tab."""
    out = {}
    for root, _dirs, files in os.walk(TAB):
        base = os.path.basename(root)
        if not SUFFIX.search(base) or base in FROZEN or 'icon.svg' not in files:
            continue
        with io.open(os.path.join(root, 'icon.svg'), encoding='utf-8') as fh:
            if 'data-icon-style="t3clay"' in fh.read():
                out[SUFFIX.sub('', base)] = root
    return out


def png_size(path):
    with open(path, 'rb') as fh:
        return struct.unpack('>II', fh.read(24)[16:24])


def png_rgba(path):
    """(width, height, RGBA bytes) of an 8-bit RGBA PNG, no interlace."""
    with open(path, 'rb') as fh:
        data = fh.read()
    pos, idat, head = 8, [], None
    while pos + 8 <= len(data):
        length = struct.unpack('>I', data[pos:pos + 4])[0]
        kind, body = data[pos + 4:pos + 8], data[pos + 8:pos + 8 + length]
        pos += 12 + length
        if kind == b'IHDR':
            head = struct.unpack('>IIBBBBB', body)
        elif kind == b'IDAT':
            idat.append(body)
    width, height = head[0], head[1]
    raw, stride, out = zlib.decompress(b''.join(idat)), width * 4, bytearray()
    prev, i = bytearray(stride), 0
    for _ in range(height):
        kind, line = raw[i], bytearray(raw[i + 1:i + 1 + stride])
        i += 1 + stride
        for x in range(stride):
            a = line[x - 4] if x >= 4 else 0
            b, c = prev[x], (prev[x - 4] if x >= 4 else 0)
            if kind == 1:
                line[x] = (line[x] + a) & 255
            elif kind == 2:
                line[x] = (line[x] + b) & 255
            elif kind == 3:
                line[x] = (line[x] + ((a + b) >> 1)) & 255
            elif kind == 4:
                pa, pb, pc = abs(b - c), abs(a - c), abs(a + b - 2 * c)
                line[x] = (line[x] + (a if pa <= pb and pa <= pc else (b if pb <= pc else c))) & 255
        out += line
        prev = line
    return width, height, bytes(out)


class Item(object):
    def __init__(self, name, children=None):
        self.Name = name
        self.Image = 'pyrevit-small'
        self.LargeImage = 'pyrevit-large'
        if children is not None:
            self.GetItems = lambda: list(children)


class Panel(object):
    def __init__(self, items):
        self._items = items

    def GetItems(self):
        return list(self._items)


class App(object):
    def __init__(self, tabs):
        self._tabs = tabs

    def GetRibbonPanels(self, tab):
        if tab not in self._tabs:
            raise KeyError(tab)
        return self._tabs[tab]


_BUILD = ri.build_icons


def _fake_icons(index, scale, dark, names, folder=None):
    return _BUILD(index, scale, dark, names, folder,
                  reader=lambda path: os.path.basename(path),
                  cell=lambda strip, col, px, dpi: (strip, col, px, dpi))


class Strips(unittest.TestCase):
    def setUp(self):
        self.index = ri.load_index()
        self.bundles = t3clay_bundles()

    def test_index_loads(self):
        self.assertIsNotNone(self.index)
        self.assertEqual(self.index['logical'], [16, 32])

    def test_common_scales_are_exact(self):
        for scale, small, large in ((1.0, 16, 32), (1.25, 20, 40), (1.5, 24, 48), (2.0, 32, 64)):
            steps = ri.plan(self.index, scale, False)
            self.assertEqual((steps['small'][1], steps['large'][1]), (small, large), scale)
            self.assertAlmostEqual(steps['large'][1] * 96.0 / steps['large'][2], 32)

    def test_strips_cover_every_icon(self):
        self.assertEqual(sorted(self.index['names']), sorted(self.bundles))
        for name in FROZEN:
            self.assertNotIn(SUFFIX.sub('', name), self.index['names'])

    def test_strip_files(self):
        n = len(self.index['names'])
        for theme in ('light', 'dark'):
            for px in self.index['sizes']:
                path = os.path.join(ri.strip_dir(), '%s_%d.png' % (theme, px))
                self.assertEqual(png_size(path), (px * n, px), path)

    def test_columns_match_bundles(self):
        """The 64 px cell is pixel-identical to the bundle's icon.png / icon.dark.png."""
        names = self.index['names']
        for theme, png in (('light', 'icon.png'), ('dark', 'icon.dark.png')):
            width, _h, data = png_rgba(os.path.join(ri.strip_dir(), '%s_64.png' % theme))
            for col in range(len(names)):
                _w, _h2, icon = png_rgba(os.path.join(self.bundles[names[col]], png))
                cell = b''.join(data[(y * width + col * 64) * 4:(y * width + col * 64 + 64) * 4]
                                for y in range(64))
                self.assertEqual(cell, icon, '%s %s' % (theme, names[col]))


class Ribbon(unittest.TestCase):
    def setUp(self):
        self.index = {'logical': [16, 32], 'sizes': [16, 20, 32, 40],
                      'names': ['ManaSheets', 'BatchOut', 'MCPControl', 'Settings']}
        self.top, self.stacked, self.child = Item('ManaSheets'), Item('BatchOut'), Item('MCPControl')
        self.other = Item('SomeoneElse')
        self.app = App({'T3Lab': [Panel([self.top, self.stacked, Item('Settings', [self.child])]),
                                  Panel([self.other])]})

    def test_collect_includes_stack_and_pulldown_members(self):
        found = dict(ri.collect_items(self.app, self.index['names'], ['Missing', 'T3Lab']))
        self.assertEqual(set(found), {'ManaSheets', 'BatchOut', 'MCPControl', 'Settings'})

    def test_apply_and_detect_overwrite(self):
        items = ri.collect_items(self.app, self.index['names'], ['T3Lab'])
        icons = _fake_icons(self.index, 1.0, False, [n for n, _ in items])
        self.assertEqual(ri.apply_icons(items, icons), 4)
        self.assertTrue(ri.all_ours(items, icons))
        self.top.LargeImage = 'pyrevit-again'          # theme refresh / Reload
        self.assertFalse(ri.all_ours(items, icons))
        self.assertEqual(self.other.LargeImage, 'pyrevit-large')

    def test_watchdog_follows_scale(self):
        saved = (ri.screen_scale, ri.is_dark, ri.build_icons)
        scale = [1.25]
        try:
            ri.screen_scale = lambda: scale[0]
            ri.is_dark = lambda app: False
            ri.build_icons = _fake_icons
            dog = ri.Watchdog(self.app, self.index, ['T3Lab'], 'token')
            self.assertTrue(dog.tick())
            self.assertEqual(self.top.LargeImage[0], 'light_40.png')
            scale[0] = 1.0
            dog.tick()
            self.assertEqual(self.top.LargeImage[0], 'light_32.png')
        finally:
            ri.screen_scale, ri.is_dark, ri.build_icons = saved


class Wiring(unittest.TestCase):
    def test_opt_out(self):
        old = os.environ.get(ri.OPT_OUT_ENV)
        try:
            os.environ[ri.OPT_OUT_ENV] = '1'
            self.assertEqual(ri.install(None)[0], ri.SKIPPED)
        finally:
            if old is None:
                os.environ.pop(ri.OPT_OUT_ENV, None)
            else:
                os.environ[ri.OPT_OUT_ENV] = old

    def test_token_is_per_extension(self):
        """T3Lab and T3Lab Lite share the AppDomain: one watchdog each."""
        self.assertIn(os.path.normcase(LIB), ri.token_key())

    def test_startup_installs_it(self):
        with io.open(STARTUP, encoding='utf-8') as fh:
            self.assertIn('install_ribbon_icons()', fh.read().split('def main():', 1)[1])

    def test_ironpython_safe(self):
        """startup.py imports it under IronPython 2.7: no f-strings."""
        with io.open(MODULE, 'rb') as fh:
            for tok in tokenize.tokenize(fh.readline):
                self.assertFalse(tok.type == tokenize.STRING and tok.string[:1] in 'fF',
                                 'f-string at line %d' % tok.start[0])
                if hasattr(tokenize, 'FSTRING_START'):
                    self.assertNotEqual(tok.type, tokenize.FSTRING_START)


if __name__ == '__main__':
    sys.exit(0 if unittest.main(exit=False).result.wasSuccessful() else 1)
