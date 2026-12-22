# -*- coding: utf-8 -*-
"""Snippets/rename_rules.rename_problems and GUI/RenameDialog.py with fake controls.
The rules themselves: lite_guard/test_group_manager.py.

Run: python3 lite_guard/test_rename_dialog.py
"""
import os
import re
import sys
import unittest
from types import SimpleNamespace as NS

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'lib')
sys.path.insert(0, LIB)
XAML = open(os.path.join(LIB, 'GUI', 'Tools', 'BatchRename.xaml'), encoding='utf-8').read()
NAMES = set(re.findall(r'x:Name="(\w+)"', XAML))
SAID = []


class Control(object):
    def __init__(self):
        self.Text, self.IsChecked, self.ItemsSource, self.SelectedIndex = '', False, [], -1
        self.Items = NS(rows=[], Add=lambda item: self.Items.rows.append(item))

    @property
    def SelectedItem(self):
        return self.Items.rows[self.SelectedIndex] if self.SelectedIndex >= 0 else None


class FakeWindow(object):
    def __init__(self, xaml):
        self.closed = False

    def __getattr__(self, name):
        if name not in NAMES:
            raise AttributeError(name)
        self.__dict__[name] = Control()
        return self.__dict__[name]

    def Close(self):
        self.closed = True


sys.modules['GUI.WPF_Base'] = NS(T3WPFWindow=FakeWindow, to_items_source=list)
sys.modules['GUI.T3Dialog'] = NS(
    show_warning=lambda message, title=None, details=None, owner=None: SAID.append((message, details)))
from GUI.RenameDialog import RenameDialog               # noqa: E402
from Snippets.rename_rules import rename_problems       # noqa: E402


class Problems(unittest.TestCase):
    def test_each_reason(self):
        self.assertEqual(
            rename_problems(['a', 'b', 'c', 'd', 'e', 'f'], ['', 'x:', 'Same', 'same', 'Taken', 'ok'],
                            taken=['taken']),
            ['Empty name', 'Illegal :', 'Same name twice', 'Same name twice', 'Name in use', ''])

    def test_unchanged_name_is_never_in_use(self):
        self.assertEqual(rename_problems(['a'], ['a'], taken=['A']), [''])

    def test_views_of_two_types_may_share_a_name(self):
        scopes = ['FloorPlan', 'CeilingPlan']
        self.assertEqual(rename_problems(['a', 'b'], ['L1', 'L1'], scopes), ['', ''])
        self.assertEqual(rename_problems(['a', 'b'], ['L1', 'L1'], scopes,
                                         taken=[('CeilingPlan', 'l1')]), ['', 'Name in use'])


class Window(unittest.TestCase):
    def setUp(self):
        del SAID[:]

    def window(self, names, **rules):
        win = RenameDialog(names, 'view')
        for name, value in rules.items():
            setattr(getattr(win, name), 'IsChecked' if value is True else 'Text', value)
        win.rule_changed(None, None)
        return win

    def test_previews_every_name(self):
        win = self.window(['Plan %d' % i for i in range(30)], prefix_box='A-')
        self.assertEqual(len(win.preview_grid.ItemsSource), 30)
        self.assertEqual(win.preview_grid.ItemsSource[29].new_name, 'A-Plan 29')
        self.assertEqual(win.status_text.Text, '30 of 30 views will change')
        win.apply_clicked(None, None)
        self.assertEqual(win.result[0], 'A-Plan 0')
        self.assertTrue(win.closed)

    def test_a_clash_blocks_and_names_the_row(self):
        win = self.window(['Plan 1', 'Plan 2'], find_box=' 1', replace_box=' 2')
        self.assertEqual([r.Severity for r in win.preview_grid.ItemsSource], ['Danger'] * 2)
        win.apply_clicked(None, None)
        self.assertIsNone(win.result)
        self.assertIn("'Plan 1' \u2192 'Plan 2' (Same name twice)", SAID[0][1])

    def test_nothing_changed_says_so(self):
        win = self.window(['Plan 1'])
        win.apply_clicked(None, None)
        self.assertIn('change no name', SAID[0][0])
        self.assertFalse(win.closed)

    def test_match_case(self):
        self.assertEqual(self.window(['PLAN'], find_box='plan', replace_box='x').new_names, ['x'])
        win = self.window(['PLAN'], find_box='plan', replace_box='x', chk_match_case=True)
        self.assertEqual(win.new_names, ['PLAN'])


if __name__ == '__main__':
    unittest.main()
