"""BatchOut live export progress: the queue repaints during a run, safely.

Modeless BatchOut exports inside ExternalEvent.Execute, so its window only
repaints if Revit's UI thread pumps messages between two native exports. That
pump is only allowed while ThreadInputLock has disabled every window of the
thread (what ShowDialog does for the modal path), and Revit must get its input
back before any dialog asks the user something. Runs the shipped code with
Win32/WPF doubles.
"""
import ast
import os
import re
import time
from pathlib import Path
from types import MethodType, SimpleNamespace
import sys
import unittest
from unittest.mock import Mock
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1] / 'lib'
DIALOG = ROOT / 'GUI/BatchOutDialog.py'
XAML = ROOT / 'GUI/Tools/ExportManager.xaml'
sys.path.insert(0, str(ROOT))

from GUI.InputLock import ThreadInputLock  # noqa: E402
from t3dialog_stub import t3_dialogs  # noqa: E402

P = '{http://schemas.microsoft.com/winfx/2006/xaml/presentation}'

LIVE_METHODS = ('_begin_live_progress', '_end_live_progress', '_refresh_queue',
                '_flush_ui', '_update_progress', 'update_export_item_progress', '_queue_row')


def load_dialog(scope_extra=None, methods=LIVE_METHODS):
    """QUEUE_* constants, the label helpers and the named window methods."""
    tree = ast.parse(DIALOG.read_text(encoding='utf-8-sig'))
    body = []
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(
                isinstance(t, ast.Name) and t.id.startswith('QUEUE_') for t in node.targets):
            body.append(node)
        elif isinstance(node, ast.FunctionDef) and node.name in ('_clock', 'format_progress_summary'):
            body.append(node)
        elif isinstance(node, ast.ClassDef) and node.name == 'ExportManagerWindow':
            body.extend(n for n in node.body
                        if isinstance(n, ast.FunctionDef) and n.name in methods)
    scope = dict(time=time, logger=Mock(), ThreadInputLock=ThreadInputLock,
                 DispatcherPriority=SimpleNamespace(Render='render'), Action=lambda fn: fn, os=os)
    scope.update(scope_extra or {})
    exec(compile(ast.Module(body=body, type_ignores=[]), str(DIALOG), 'exec'), scope)
    return scope


class FakeUser32(object):
    """Windows of one thread: hwnd -> [visible, enabled]."""

    def __init__(self, windows, fail_on=None):
        self.windows = windows
        self.fail_on = fail_on
        self.calls = []

    def EnumThreadWindows(self, thread_id, callback, lparam):
        self.calls.append(('enum', thread_id))
        for hwnd in list(self.windows):
            if not callback(hwnd, lparam):
                break
        return True

    def IsWindow(self, hwnd):
        return hwnd in self.windows

    def IsWindowVisible(self, hwnd):
        return self.windows[hwnd][0]

    def IsWindowEnabled(self, hwnd):
        return self.windows[hwnd][1]

    def EnableWindow(self, hwnd, enable):
        if hwnd == self.fail_on and not enable:
            raise OSError('access denied')
        was_disabled = not self.windows[hwnd][1]
        self.windows[hwnd][1] = bool(enable)
        return was_disabled


def make_lock(windows, fail_on=None):
    user32 = FakeUser32(windows, fail_on)
    kernel32 = SimpleNamespace(GetCurrentThreadId=lambda: 77)
    return ThreadInputLock(api=(user32, kernel32, lambda fn: fn)), user32


class InputLockTests(unittest.TestCase):
    def test_disables_only_visible_enabled_windows_and_restores_exactly_those(self):
        windows = {1: [True, True], 2: [True, True], 3: [False, True], 4: [True, False]}
        lock, user32 = make_lock(windows)
        self.assertTrue(lock.acquire())
        self.assertTrue(lock.active)
        self.assertEqual(user32.calls, [('enum', 77)])
        self.assertEqual({h: w[1] for h, w in windows.items()},
                         {1: False, 2: False, 3: True, 4: False})
        lock.release()
        self.assertFalse(lock.active)
        # 4 was disabled by someone else (e.g. a Revit dialog) and stays so.
        self.assertEqual({h: w[1] for h, w in windows.items()},
                         {1: True, 2: True, 3: True, 4: False})

    def test_release_is_idempotent_and_acquire_is_not_repeated(self):
        windows = {1: [True, True]}
        lock, user32 = make_lock(windows)
        lock.acquire()
        lock.acquire()
        self.assertEqual(len(user32.calls), 1)
        lock.release()
        lock.release()
        self.assertTrue(windows[1][1])

    def test_closed_window_is_skipped_on_release(self):
        windows = {1: [True, True], 2: [True, True]}
        lock, _ = make_lock(windows)
        lock.acquire()
        del windows[2]
        lock.release()
        self.assertTrue(windows[1][1])

    def test_failure_midway_never_leaves_windows_disabled(self):
        windows = {1: [True, True], 2: [True, True], 3: [True, True]}
        lock, _ = make_lock(windows, fail_on=2)
        self.assertFalse(lock.acquire())
        self.assertFalse(lock.active)
        self.assertTrue(all(w[1] for w in windows.values()))

    def test_no_window_means_no_lock(self):
        lock, _ = make_lock({1: [False, True]})
        self.assertFalse(lock.acquire())

    def test_without_win32_acquire_reports_false(self):
        if sys.platform == 'win32':
            self.skipTest('real user32 available')
        lock = ThreadInputLock()
        self.assertFalse(lock.acquire())
        lock.release()


class SummaryLabelTests(unittest.TestCase):
    def setUp(self):
        self.fmt = load_dialog(methods=())['format_progress_summary']

    def test_running_label_has_count_percent_elapsed_and_estimate(self):
        self.assertEqual(self.fmt(3, 12, 25, elapsed=41, running=True),
                         u'3 / 12 · 25% · 00:41 · ~02:03 left')

    def test_no_estimate_before_first_item_or_after_the_run(self):
        self.assertEqual(self.fmt(0, 12, 0, elapsed=5, running=True), u'0 / 12 · 0% · 00:05')
        self.assertEqual(self.fmt(4, 6, 100, elapsed=3725, running=False),
                         u'4 / 6 · 100% · 1:02:05')

    def test_outside_a_run_only_the_percentage(self):
        self.assertEqual(self.fmt(0, 0, 0), '')
        self.assertEqual(self.fmt(0, 0, 40), '40%')


def make_row(number, fmt):
    return SimpleNamespace(SheetNumber=number, Format=fmt, Progress=0, Status='')


class FakeDispatcher(object):
    def __init__(self, window):
        self.window = window
        self.pumps = []

    def Invoke(self, priority, action):
        lock = getattr(self.window, '_input_lock', None)
        self.pumps.append(lock.active if lock is not None else None)
        action()


def make_window(scope, modeless=True, lock_windows=None):
    win = SimpleNamespace(modeless=modeless, _overall_counter=0, _overall_total=0)
    for name in LIVE_METHODS:
        setattr(win, name, MethodType(scope[name], win))
    win.Dispatcher = FakeDispatcher(win)
    win.Activate = Mock()
    win.FindResource = lambda key: key
    win.export_preview_list = SimpleNamespace(Items=SimpleNamespace(Refresh=Mock()),
                                              ScrollIntoView=Mock())
    win.overall_progress = SimpleNamespace(Value=0)
    win.progress_text = SimpleNamespace(Text='')
    win.progress_percent = SimpleNamespace(Text='', Foreground=None)
    if lock_windows is not None:
        win._input_lock, win.user32 = make_lock(lock_windows)
    return win


class LiveProgressTests(unittest.TestCase):
    def setUp(self):
        self.scope = load_dialog()
        self.windows = {10: [True, True], 11: [True, True]}
        self.win = make_window(self.scope, lock_windows=self.windows)
        self.win.export_items = [make_row('A1', 'PDF'), make_row('A1', 'DWG'), make_row('A2', 'PDF')]
        self.win._overall_total = 3

    def test_modeless_without_lock_never_pumps(self):
        self.win._input_lock = None
        self.win._flush_ui()
        self.win._input_lock, _ = make_lock({10: [False, True]})
        self.win._flush_ui()
        self.assertEqual(self.win.Dispatcher.pumps, [])

    def test_modal_always_pumps(self):
        win = make_window(self.scope, modeless=False)
        win._flush_ui()
        self.assertEqual(win.Dispatcher.pumps, [None])

    def test_run_marks_queue_pumps_only_while_locked_and_gives_input_back(self):
        win = self.win
        win._begin_live_progress()
        self.assertTrue(win._input_lock.active)
        self.assertFalse(any(w[1] for w in self.windows.values()))
        self.assertEqual([r.Status for r in win.export_items], ['Queued'] * 3)
        self.assertIn('0 / 3', win.progress_percent.Text)

        win.update_export_item_progress('A1', 'DWG', 50, 'Exporting...')
        win.export_preview_list.ScrollIntoView.assert_called_once_with(win.export_items[1])
        win.update_export_item_progress('A1', 'DWG', 100)
        win._overall_counter = 1
        win._update_progress(33, 'Exported A1 to DWG')
        win.update_export_item_progress('A2', 'PDF', 0, 'Failed')
        self.assertIn('~', win.progress_percent.Text)
        self.assertEqual(win.progress_percent.Foreground, 'T3.Progress.Fill')
        self.assertTrue(win.Dispatcher.pumps)
        self.assertTrue(all(win.Dispatcher.pumps))      # never pumped unlocked

        win._end_live_progress()
        self.assertEqual([r.Status for r in win.export_items],
                         ['Not exported', 'Exported', 'Failed'])
        self.assertFalse(win._input_lock.active)
        self.assertTrue(all(w[1] for w in self.windows.values()))
        win.Activate.assert_called_once_with()
        self.assertTrue(all(win.Dispatcher.pumps))      # final rows drawn before release

        pumps = len(win.Dispatcher.pumps)
        win._end_live_progress()                        # finally-path repeat is a no-op
        self.assertEqual(len(win.Dispatcher.pumps), pumps)
        win.Activate.assert_called_once_with()

        win._update_progress(100, 'Export complete')
        self.assertEqual(len(win.Dispatcher.pumps), pumps)   # modeless, unlocked: no pump
        self.assertEqual(win.progress_percent.Foreground, 'T3.Success.Text')
        self.assertNotIn('left', win.progress_percent.Text)

    def test_lock_failure_keeps_the_old_no_pump_behaviour(self):
        win = self.win
        win._input_lock, _ = make_lock({10: [True, True]}, fail_on=10)
        win._begin_live_progress()
        win.update_export_item_progress('A1', 'PDF', 50, 'Exporting...')
        win._end_live_progress()
        self.assertEqual(win.Dispatcher.pumps, [])
        self.assertEqual(win.export_items[0].Status, 'Not exported')
        self.scope['logger'].debug.assert_called()


class StartExportOrderingTests(unittest.TestCase):
    """The real start_export: Revit is unlocked before every dialog it shows."""

    def setUp(self):
        self.scope = load_dialog()
        tree = ast.parse(DIALOG.read_text(encoding='utf-8-sig'))
        cls = next(n for n in tree.body if isinstance(n, ast.ClassDef) and n.name == 'ExportManagerWindow')
        methods = [n for n in cls.body if isinstance(n, ast.FunctionDef)
                   and n.name in ('start_export', '_finish_export')]
        self.alerts = []
        import os
        scope = dict(os=os, logger=Mock(), GC=Mock(), **t3_dialogs(self._alert))
        exec(compile(ast.Module(body=methods, type_ignores=[]), str(DIALOG), 'exec'), scope)
        from tempfile import TemporaryDirectory
        self.temp = TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.windows = {10: [True, True], 11: [True, True]}
        win = make_window(self.scope, lock_windows=self.windows)
        rows = [make_row('A1', 'PDF'), make_row('A2', 'PDF')]
        win.start_export = MethodType(scope['start_export'], win)
        win._finish_export = MethodType(scope['_finish_export'], win)
        win._pdf_engine = lambda: 'Revit'
        win._plan_protected_export = lambda items, folder: 'session'
        win.selection_mode = 'sheets'
        win.all_sheets = [SimpleNamespace(IsSelected=True), SimpleNamespace(IsSelected=True)]
        win.reverse_order = SimpleNamespace(IsChecked=False)
        win.output_folder = SimpleNamespace(Text=self.temp.name)
        win.combine_pdf = SimpleNamespace(IsChecked=False)
        win.save_split_by_format = SimpleNamespace(IsChecked=False)
        win.next_button = SimpleNamespace()
        win.back_button = SimpleNamespace()
        win.status_text = SimpleNamespace(Text='')
        win.export_items = rows
        win.build_export_preview = Mock()
        win._ensure_titleblock_cache = Mock()
        win.save_latest_setup = Mock()
        win._ask_safe_mode = Mock(side_effect=lambda items: self.assertFalse(win._input_lock.active))
        win._order_risky_last = lambda items: items
        win._reset_run_state = Mock()
        win._failed_items = []
        win._crash_history_file = 'history.json'
        win._write_export_report = Mock(return_value='')
        for fmt in ('dwg', 'pdf', 'dwf', 'dgn', 'nwd', 'ifc', 'img'):
            setattr(win, 'export_' + fmt, SimpleNamespace(IsChecked=fmt == 'pdf'))
            setattr(win, 'export_to_' + ('images' if fmt == 'img' else fmt), Mock(return_value=0))
        self.win = win

    def _alert(self, message, **kwargs):
        self.alerts.append((message, self.win._input_lock.active,
                            all(w[1] for w in self.windows.values())))
        return False

    def test_summary_dialog_comes_after_revit_is_unlocked(self):
        def export(items, folder, page_order=None):
            self.assertTrue(self.win._input_lock.active)
            self.win.update_export_item_progress('A1', 'PDF', 50, 'Exporting...')
            self.win.update_export_item_progress('A1', 'PDF', 100)
            self.win._overall_counter += 1
            return 1
        self.win.export_to_pdf = Mock(side_effect=export)
        self.win.start_export()
        self.assertEqual(len(self.alerts), 1)
        _, locked, all_enabled = self.alerts[0]
        self.assertFalse(locked)
        self.assertTrue(all_enabled)
        self.assertEqual([r.Status for r in self.win.export_items], ['Exported', 'Not exported'])
        self.assertTrue(self.win.IsEnabled)
        self.assertFalse(self.win._export_running)

    def test_error_dialog_comes_after_revit_is_unlocked(self):
        self.win.export_to_pdf = Mock(side_effect=RuntimeError('pending transaction'))
        self.win.start_export()
        self.assertEqual(len(self.alerts), 1)
        message, locked, all_enabled = self.alerts[0]
        self.assertIn('Export stopped', message)
        self.assertFalse(locked)
        self.assertTrue(all_enabled)
        self.assertEqual({r.Status for r in self.win.export_items}, {'Not exported'})
        self.assertTrue(self.win.IsEnabled)


class QueueTemplateTests(unittest.TestCase):
    """Python states and the PROGRESS cell triggers must name the same text."""

    @classmethod
    def setUpClass(cls):
        cls.scope = load_dialog(methods=())
        cls.states = {v for k, v in cls.scope.items() if k.startswith('QUEUE_')}
        root = ET.fromstring(XAML.read_text(encoding='utf-8-sig'))
        column = next(c for c in root.iter(P + 'GridViewColumn') if c.get('Header') == 'PROGRESS')
        cls.column = column
        status = [tb for tb in column.iter(P + 'TextBlock') if tb.get('Text') == '{Binding Status}']
        assert len(status) == 1
        cls.triggered = {t.get('Value') for t in status[0].iter(P + 'Trigger')
                         if t.get('Property') == 'Text'}

    def test_every_final_or_active_state_has_a_colour(self):
        self.assertEqual(self.states - self.triggered, {'Queued'})   # Queued: muted default
        self.assertEqual(self.triggered - self.states, {''})          # '' collapses the label

    def test_status_literals_passed_to_rows_are_known_states(self):
        src = DIALOG.read_text(encoding='utf-8-sig')
        literals = set(re.findall(r'update_export_item_progress\([^)]*,\s*"([^"]+)"\)', src))
        self.assertTrue(literals)
        self.assertLessEqual(literals, self.states)

    def test_bar_reads_progress_through_the_string_bridge(self):
        bar = next(self.column.iter(P + 'ProgressBar'))
        match = re.match(r'^\{Binding Text, ElementName=(\w+)\}$', bar.get('Value') or '')
        self.assertIsNotNone(match, 'a PyObject never converts to the double Value needs')
        bridge = [tb for tb in self.column.iter(P + 'TextBlock')
                  if tb.get('{http://schemas.microsoft.com/winfx/2006/xaml}Name') == match.group(1)]
        self.assertEqual(len(bridge), 1)
        self.assertEqual((bridge[0].get('Text'), bridge[0].get('Visibility')),
                         ('{Binding Progress}', 'Collapsed'))

    def test_cell_is_vertically_centred(self):
        grid = next(self.column.iter(P + 'DataTemplate')).find(P + 'Grid')
        self.assertEqual(grid.get('VerticalAlignment'), 'Center')


if __name__ == '__main__':
    unittest.main()
