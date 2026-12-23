# -*- coding: utf-8 -*-
"""GUI/T3Dialog.py: choose() / confirm() answers, owner, and the dialog growing with its text.

Run: python3 lite_guard/test_t3dialog.py
"""
import ast
import os
import re
import sys
import types
import unittest
from types import SimpleNamespace as NS
from unittest import mock

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
GUI = os.path.join(LIB, 'GUI')


def read(*parts):
    with open(os.path.join(*parts), encoding='utf-8-sig') as f:
        return f.read()


class Click(list):
    def __iadd__(self, handler):
        self.append(handler)
        return self


class Control(object):
    def __init__(self, content=None):
        self.Content, self.Click, self.Children = content, Click(), self
        self.items, self.Text = [], ''

    def Insert(self, index, item):
        self.items.insert(index, item)

    def press(self):
        for handler in list(self.Click):
            handler(self, None)


class FakeWindow(object):
    """T3Dialog.xaml's named controls; ShowDialog() runs `script(dialog)`."""
    script = None
    last = None

    def __init__(self, xaml):
        for name in ('btn_ok', 'btn_cancel', 'btn_close_chrome', 'pnl_buttons', 'dlg_title',
                     'txt_message', 'txt_details', 'txt_input', 'pnl_options'):
            setattr(self, name, Control())
        self.Width, self.closed = 440, False
        FakeWindow.last = self

    def TryFindResource(self, key):
        return key

    def ShowDialog(self):
        type(self).script(self)

    def Close(self):
        self.closed = True


def load():
    names = {
        'System': NS(), 'System.Windows': NS(
            Visibility=NS(Visible='Visible', Collapsed='Collapsed'),
            WindowStartupLocation=NS(CenterOwner='CenterOwner'), Thickness=lambda *a: a),
        'System.Windows.Controls': NS(Button=Control, CheckBox=Control),
        'GUI': NS(), 'GUI.WPF_Base': NS(T3WPFWindow=FakeWindow)}
    patcher = mock.patch.dict(sys.modules, names)
    patcher.start()
    module = types.ModuleType('T3Dialog')
    module.__file__ = os.path.join(GUI, 'T3Dialog.py')
    exec(compile(read(GUI, 'T3Dialog.py'), module.__file__, 'exec'), module.__dict__)
    return module, patcher


class Answers(unittest.TestCase):
    def setUp(self):
        self.mod, patcher = load()
        self.addCleanup(patcher.stop)

    def run_with(self, script, call):
        self.mod.T3Dialog.script = staticmethod(script)
        return call()

    def test_choose_returns_the_label_of_each_button(self):
        labels = ['Safe', 'Full', 'Skip']
        for index, label in enumerate(labels):
            def script(dlg, index=index):
                buttons = [dlg.btn_ok] + dlg.pnl_buttons.items[::-1]
                self.assertEqual([b.Content for b in buttons], labels)
                buttons[index].press()
            self.assertEqual(self.run_with(script, lambda: self.mod.choose('?', labels)), label)

    def test_closing_choose_is_no_answer(self):
        self.assertIsNone(self.run_with(lambda dlg: dlg.btn_close_chrome.press(),
                                        lambda: self.mod.choose('?', ['A', 'B'])))

    def test_confirm_answers(self):
        ask = lambda: self.mod.confirm('Delete 3 views?', ok_text='Delete', danger=True)  # noqa: E731
        self.assertTrue(self.run_with(lambda dlg: dlg.btn_ok.press(), ask))
        self.assertFalse(self.run_with(lambda dlg: dlg.btn_cancel.press(), ask))
        self.assertFalse(self.run_with(lambda dlg: dlg.btn_close_chrome.press(), ask))

    def test_an_owned_dialog_opens_over_its_owner(self):
        self.run_with(lambda dlg: None, lambda: self.mod.show_info('x', owner='win'))
        self.assertEqual((FakeWindow.last.Owner, FakeWindow.last.WindowStartupLocation),
                         ('win', 'CenterOwner'))


class Layout(unittest.TestCase):
    """Until 2026-12-22 the window was 240 px high and long messages were cut."""

    def test_window_grows_with_the_message_then_scrolls(self):
        xaml = read(GUI, 'Tools', 'T3Dialog.xaml')
        window = xaml[:xaml.index('>')]
        self.assertIn('SizeToContent="Height"', window)
        self.assertIn('MaxHeight=', window)
        self.assertIsNone(re.search(r'\sHeight="', window))
        scroller = xaml[xaml.rindex('<ScrollViewer'):xaml.rindex('</ScrollViewer>')]
        self.assertIn('x:Name="txt_message"', scroller)
        self.assertIn('x:Name="txt_details"', scroller)

    def test_wpf_base_copies_size_to_content(self):
        self.assertIn("'SizeToContent'", read(GUI, 'WPF_Base.py'))


class BatchOutSafeMode(unittest.TestCase):
    """The third button was dropped, and closing the dialog meant full fidelity."""

    def ask(self, answer):
        tree = ast.parse(read(GUI, 'BatchOutDialog.py'))
        cls = next(n for n in tree.body if isinstance(n, ast.ClassDef)
                   and n.name == 'ExportManagerWindow')
        fn = next(n for n in cls.body if getattr(n, 'name', '') == '_ask_safe_mode')
        seen = []
        ns = {'choose': lambda message, choices, **k: seen.append(choices) or answer}
        exec(compile(ast.Module(body=[fn], type_ignores=[]), 'BatchOutDialog', 'exec'), ns)
        win = NS(_format_checkboxes=lambda: [('PDF', NS(IsChecked=True))],
                 _is_known_fatal=lambda *a: True, _safe_ladder_exhausted=lambda *a: False,
                 _next_safe_level=lambda *a: 0, SAFE_LADDER=['elements'],
                 export_pdf=NS(IsChecked=True), combine_pdf=NS(IsChecked=False))
        ns['_ask_safe_mode'](win, [NS(SheetNumber='A1')])
        self.assertEqual(len(seen[0]), 3)
        win._isolated = NS(formats=['PDF'])         # a crash there costs nothing here
        fresh = NS(**vars(win))
        ns['_ask_safe_mode'](fresh, [NS(SheetNumber='A1')])
        self.assertEqual(len(seen), 1)
        return win._safe_mode, win._skip_fatal

    def test_every_answer(self):
        self.assertEqual(self.ask('Use Safe Mode'), (True, False))
        self.assertEqual(self.ask('Full Fidelity'), (False, False))
        self.assertEqual(self.ask('Skip Them'), (False, True))
        self.assertEqual(self.ask(None), (True, False))      # closed


if __name__ == '__main__':
    unittest.main()
