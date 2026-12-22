# -*- coding: utf-8 -*-
"""GUI/PresetBar.py with a fake window, and Snippets._compat.write_json.

Run: python3 lite_guard/test_preset_bar.py
"""
import json
import os
import sys
import tempfile
import unittest
from types import SimpleNamespace as NS

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                                'lib'))
ANSWER = {}
sys.modules['GUI.WPF_Base'] = NS(to_items_source=list)
sys.modules['GUI.T3Dialog'] = NS(ask_for_string=lambda *a, **k: ANSWER.get('name'),
                                 confirm=lambda *a, **k: ANSWER.get('yes', True))
from GUI.PresetBar import PresetBar                 # noqa: E402
from Snippets._compat import write_json             # noqa: E402


class Bar(unittest.TestCase):
    def setUp(self):
        ANSWER.clear()
        self.stored, self.last, self.error = {'Mine': 2}, 'Mine', None
        self.applied, self.said, self.form = [], [], (9, None)
        self.window = NS(cb_preset=NS(ItemsSource=None, SelectedIndex=-1),
                         btn_preset_delete=NS(IsEnabled=None),
                         _set_status=lambda text, level: self.said.append((level, text)))

        def save(presets, last):
            if self.error is None:
                self.stored, self.last = presets, last
            return self.error
        self.bar = PresetBar(self.window, [('Default', 0), ('Views', 1)],
                             lambda: (dict(self.stored), self.last, ['old file']), save,
                             lambda: self.form, self.applied.append, 'p.json', 'the form')
        self.bar.load()

    def pick(self, name):
        self.window.cb_preset.SelectedIndex = self.bar.names.index(name)
        self.bar.changed()

    def test_load_applies_the_last_preset(self):
        self.assertEqual(self.window.cb_preset.ItemsSource, ['Default', 'Views', 'Mine'])
        self.assertEqual((self.bar.current, self.applied), ('Mine', [2]))
        self.assertEqual(self.said, [('Warning', 'old file')])

    def test_a_default_whose_values_are_falsy_is_applied(self):
        self.pick('Default')
        self.assertEqual(self.applied[-1], 0)
        self.assertFalse(self.window.btn_preset_delete.IsEnabled)

    def test_save(self):
        ANSWER['name'] = ' New '
        self.bar.save_clicked()
        self.assertEqual((self.stored, self.last), ({'Mine': 2, 'New': 9}, 'New'))
        self.assertEqual(self.bar.current, 'New')

    def test_save_refuses_a_builtin_name_a_bad_form_and_a_no(self):
        ANSWER['name'] = 'Views'
        self.bar.save_clicked()
        ANSWER.update(name='Mine', yes=False)
        self.bar.save_clicked()
        self.form = (None, 'spacing is empty')
        self.bar.save_clicked()
        self.assertEqual(self.stored, {'Mine': 2})
        self.assertIn('spacing is empty', self.said[-1][1])

    def test_a_failed_write_changes_nothing_on_screen(self):
        self.error, ANSWER['name'] = 'disk full', 'New'
        self.bar.save_clicked()
        self.assertIsNone(self.bar.delete_clicked())
        self.assertEqual((self.bar.names, self.bar.current), (['Default', 'Views', 'Mine'], 'Mine'))
        self.assertIn('disk full', self.said[-1][1])

    def test_delete(self):
        self.assertEqual(self.bar.delete_clicked(), 'Mine')
        self.assertEqual((self.stored, self.applied[-1], self.bar.current), ({}, 0, 'Default'))
        self.assertIsNone(self.bar.delete_clicked())            # built in


class WriteJson(unittest.TestCase):
    def test_whole_or_nothing(self):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, 'sub', 'a.json')
            self.assertIsNone(write_json(path, {'T\u01b0\u1eddng': 1}))
            self.assertTrue(write_json(path, {'bad': object()}))
            with open(path, encoding='utf-8') as handle:
                self.assertEqual(json.load(handle), {'T\u01b0\u1eddng': 1})
            self.assertEqual(os.listdir(os.path.dirname(path)), ['a.json'])


if __name__ == '__main__':
    unittest.main()
