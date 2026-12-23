# -*- coding: utf-8 -*-
"""No font that ships with a Store app in the UI.

Windows Terminal owns Cascadia Mono: its self-update moved the font file under
a running Revit, WPF threw FileNotFoundException and Revit crashed (2026-12-23).

Run: python lite_guard/test_store_fonts.py
"""
import re
import unittest
from pathlib import Path

LIB = Path(__file__).resolve().parents[1] / 'lib'
USED = re.compile(r'(?:Mono|FontFamily|font)[^\n]*Cascadia (?:Mono|Code)\s*["\',]')


class StoreFonts(unittest.TestCase):
    def test_no_store_app_font(self):
        files = [p for ext in ('*.py', '*.css', '*.xaml') for p in LIB.rglob(ext)]
        self.assertGreater(len(files), 100)
        self.assertEqual([str(p) for p in files if USED.search(
            p.read_text(encoding='utf-8', errors='replace'))], [])


if __name__ == '__main__':
    unittest.main()
