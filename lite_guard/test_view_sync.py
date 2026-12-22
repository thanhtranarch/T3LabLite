# -*- coding: utf-8 -*-
"""GUI/ViewSyncDialog.py driven with fake controls and a fake Revit: which views
each mode lists, one undo step per run, Stop, a failing view, the messages.
Every control the window touches must be an x:Name in ViewSync.xaml.

Run: python3 lite_guard/test_view_sync.py
"""
import os
import re
import sys
import types
import unittest
from types import SimpleNamespace as NS

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'lib')
sys.path.insert(0, LIB)
XAML = open(os.path.join(LIB, 'GUI', 'Tools', 'ViewSync.xaml'), encoding='utf-8').read()
NAMES = set(re.findall(r'x:Name="(\w+)"', XAML))

SAID, LOG, WRITTEN = [], [], []
ANSWER = [True]


class Items(list):
    Add = list.append

    def Clear(self):
        del self[:]


class Control(object):
    def __init__(self, on_select=None):
        self.Text, self.Content, self.IsEnabled, self.Visibility = '', None, True, None
        self.IsChecked, self.Items, self.ItemsSource = True, Items(), []
        self._index, self.on_select = -1, on_select

    @property
    def SelectedIndex(self):
        return self._index

    @SelectedIndex.setter
    def SelectedIndex(self, value):
        changed, self._index = value != self._index, value
        if changed and self.on_select:
            self.on_select(self, None)

    @property
    def SelectedItem(self):
        return self.Items[self._index] if 0 <= self._index < len(self.Items) else None


class FakeWindow(object):
    is_cancelled = False
    stop_after = None       # Stop is pressed once this many views are done

    def __init__(self, xaml):
        self.closed = False
        self.progress = []

    def __getattr__(self, name):
        if name not in NAMES:
            raise AttributeError('ViewSync.xaml has no x:Name "%s"' % name)
        handler = {'cmb_source_view': self.source_view_changed,
                   'cmb_type_filter': self.filter_changed}.get(name)
        self.__dict__[name] = Control(handler)
        return self.__dict__[name]

    def sync_header_checkbox(self, *args):
        pass

    def toggle_all_rows(self, grid, prop, value):
        for row in grid.ItemsSource:
            setattr(row, prop, value)

    def begin_progress(self, total, disable=()):
        self.is_cancelled = False
        self.progress = [total]

    def step_progress(self, index, text):
        self.progress.append(text)
        if self.stop_after is not None and index >= self.stop_after:
            self.is_cancelled = True
        return not self.is_cancelled

    def end_progress(self):
        self.is_cancelled = False
        self.progress.append('end')

    def Close(self):
        self.closed = True


class Tx(object):
    def __init__(self, doc, name):
        self.name, self.state = name, 'new'

    def Start(self):
        self.state = 'started'

    def Commit(self):
        self.state = 'committed'
        LOG.append(('commit', self.name))
        return 'Committed'

    def Assimilate(self):
        self.state = 'committed'
        LOG.append(('assimilate', self.name))

    def RollBack(self):
        self.state = 'rolled back'
        LOG.append(('rollback', self.name))

    def HasStarted(self):
        return self.state != 'new'

    def HasEnded(self):
        return self.state in ('committed', 'rolled back')

    def Dispose(self):
        if self.state == 'started':
            self.RollBack()


class View(object):
    IsTemplate = False

    def __init__(self, vid, name, kind, crop=True, sheet=None):
        self.Id, self.Name, self.ViewType, self.crop, self.sheet = vid, name, kind, crop, sheet

    def get_Parameter(self, key):
        return NS(AsString=lambda: self.sheet)


class Collector(object):
    def __init__(self, doc):
        self.doc = doc

    def OfClass(self, cls):
        return self

    def WhereElementIsNotElementType(self):
        return iter(self.doc.views)


def _say(name):
    def say(message, title=None, details=None, owner=None, **kwargs):
        SAID.append((name, message, details or ''))
        return ANSWER[0]
    return say


def _datums(kind):
    def write(doc, view, data, sync_extents=True, sync_bubbles=True, sync_leaders=True,
              problems=None):
        if view.Name == 'Broken':
            raise RuntimeError('datum is locked')
        WRITTEN.append((kind, view.Name, sync_bubbles, sync_leaders))
        if view.Name == 'Turned' and kind == 'levels':
            problems.append('level L1: extents not copied')
        return len(data)
    return write


def _crop(doc, view, data, **flags):
    WRITTEN.append(('crop', view.Name, flags))
    return True


KIND = {'FloorPlan': 'plan', 'CeilingPlan': 'plan', 'Section': 'vertical', 'Elevation': 'vertical'}
DB = NS(View=View, FilteredElementCollector=Collector, Transaction=Tx, TransactionGroup=Tx,
        TransactionStatus=NS(Committed='Committed'),
        BuiltInParameter=NS(VIEWPORT_SHEET_NUMBER=1))
windows = NS(Visibility=NS(Visible='Visible', Collapsed='Collapsed'),
             WindowState=NS(Minimized=1, Normal=0, Maximized=2))
revit_pkg = types.ModuleType('Autodesk.Revit')
revit_pkg.DB = DB
system = types.ModuleType('System')
system.Windows = windows
datum_sync = NS(
    datum_kind=lambda v: KIND.get(v.ViewType),
    is_elevation_or_section=lambda v: KIND.get(v.ViewType) == 'vertical',
    get_view_grids_data=lambda d, v: {'A': 1, 'B': 2},
    get_view_levels_data=lambda d, v: {'L1': 1},
    sync_grids_to_view=_datums('grids'), sync_levels_to_view=_datums('levels'))
crop_sync = NS(has_crop_region=lambda v: v.crop, sync_crop_to_view=_crop,
               get_view_crop_data=lambda v: NS(width=3048.0, height=1524.0, is_shaped=False))
unit = NS(show=lambda ft: '%g ft' % ft)

import Snippets                                              # noqa: E402
Snippets.datum_sync, Snippets.crop_sync = datum_sync, crop_sync
sys.modules.update({
    'pyrevit': NS(revit=NS(doc=None)), 'Autodesk': types.ModuleType('Autodesk'),
    'Autodesk.Revit': revit_pkg, 'Autodesk.Revit.DB': DB,
    'System': system, 'System.Windows': windows,
    'Snippets.datum_sync': datum_sync, 'Snippets.crop_sync': crop_sync,
    'Snippets._units': NS(MM_PER_FT=304.8, project_length_unit=lambda d: unit),
    'Snippets._compat': NS(
        committed=lambda t: t.Commit() == 'Committed', eid_value=lambda i: i,
        short_error=str, disposing=None),
    'GUI.WPF_Base': NS(T3WPFWindow=FakeWindow, to_items_source=list),
    'GUI.T3Dialog': NS(**{n: _say(n) for n in ('confirm', 'show_info', 'show_warning',
                                               'show_error')})})


class disposing(object):
    def __init__(self, thing):
        self.thing = thing

    def __enter__(self):
        return self.thing

    def __exit__(self, *exc):
        self.thing.Dispose()


sys.modules['Snippets._compat'].disposing = disposing
from GUI import ViewSyncDialog as vs                         # noqa: E402


class ViewSync(unittest.TestCase):
    def setUp(self):
        del SAID[:], LOG[:], WRITTEN[:]
        ANSWER[0] = True
        self.views = [View(1, 'Level 1', 'FloorPlan', sheet='A-101'), View(2, 'Level 2', 'FloorPlan'),
                      View(3, 'RCP 1', 'CeilingPlan'), View(4, 'Section 1', 'Section'),
                      View(5, 'Section 2', 'Section'), View(6, 'Notes', 'DraftingView', crop=False)]
        self.doc = NS(views=self.views, ActiveView=self.views[0])

    def window(self, mode='datums', active=0, tick=()):
        self.doc.ActiveView = self.views[active]
        win = vs.ViewSyncDialog(self.doc, mode)
        self.tick(win, tick)
        return win

    def tick(self, win, names):
        for item in win._items:
            item.is_selected = item.name in names

    def names(self, win):
        return [item.name for item in win.dg_views.ItemsSource]

    def test_datums_list_only_views_of_the_same_kind(self):
        win = self.window()
        self.assertEqual(self.names(win), ['RCP 1', 'Level 2'])
        self.assertEqual(win.lbl_source_data.Text, '2 grids · 0 levels')
        self.assertFalse(win.chk_sync_levels.IsEnabled)       # a plan shows no level lines
        win = self.window(active=3)
        self.assertEqual(self.names(win), ['Section 2'])
        self.assertTrue(win.chk_sync_levels.IsEnabled)

    def test_crop_lists_every_cropped_view_starting_on_the_source_type(self):
        win = self.window('crop')
        self.assertEqual(self.names(win), ['Level 2'])
        self.assertEqual(win.lbl_source_size.Text, '10 ft × 5 ft')
        win.cmb_type_filter.SelectedIndex = 0
        self.assertEqual(self.names(win), ['RCP 1', 'Level 2', 'Section 1', 'Section 2'])

    def test_switching_mode_keeps_source_and_ticks(self):
        win = self.window(active=1, tick=['Level 1'])
        win.chip_datums.IsChecked, win.chip_crop.IsChecked = False, True
        win.mode_checked(None, None)
        self.assertEqual((win._mode.key, win._source.Name), ('crop', 'Level 2'))
        self.assertEqual([v.Name for v in win._picked()], ['Level 1'])
        self.assertEqual((win.pnl_crop_options.Visibility, win.pnl_datum_options.Visibility),
                         ('Visible', 'Collapsed'))
        self.assertEqual(win.btn_sync.Content, 'Apply Crop')

    def test_active_view_that_does_not_fit_falls_back_and_says_why(self):
        win = self.window(active=5)
        self.assertEqual(win._source.Name, 'RCP 1')           # first by type, then name
        win.use_active_view_clicked(None, None)
        self.assertEqual(SAID[-1][:1], ('show_warning',))
        self.assertIn('is not a plan, elevation or section', SAID[-1][1])

    def test_sync_is_one_undo_step(self):
        win = self.window(active=3, tick=['Section 2'])
        win.chk_sync_bubbles.IsChecked = False
        win.sync_button_clicked(None, None)
        self.assertEqual(SAID[0][1], "Match the grids and levels of 1 view to 'Section 1'?")
        self.assertEqual(WRITTEN, [('grids', 'Section 2', False, True),
                                   ('levels', 'Section 2', False, True)])
        self.assertEqual(LOG, [('commit', 'Sync Datums'), ('assimilate', 'T3Lab: Sync Datums')])
        self.assertEqual(SAID[-1][:2], ('show_info', "Synced 1 of 1 view from 'Section 1'."))
        self.assertIn('2 grid updates, 1 level update', SAID[-1][2])
        self.assertTrue(win.closed)

    def test_failed_view_is_rolled_back_alone_and_reported(self):
        self.views[1].Name = 'Broken'
        win = self.window(tick=['Broken', 'RCP 1'])
        win.sync_button_clicked(None, None)
        self.assertEqual([row[1] for row in WRITTEN], ['RCP 1'])
        self.assertIn(('rollback', 'Sync Datums'), LOG)
        self.assertEqual(LOG[-1], ('assimilate', 'T3Lab: Sync Datums'))
        self.assertEqual(SAID[-1][0], 'show_warning')
        self.assertIn('- Broken: datum is locked', SAID[-1][2])
        self.assertFalse(win.closed)

    def test_extents_left_alone_are_reported(self):
        self.views[4].Name = 'Turned'
        win = self.window(active=3, tick=['Turned'])
        win.sync_button_clicked(None, None)
        self.assertEqual(SAID[-1][0], 'show_warning')
        self.assertIn('- Turned: level L1: extents not copied', SAID[-1][2])
        self.assertFalse(win.closed)

    def test_nothing_written_rolls_the_group_back(self):
        self.views[1].Name = 'Broken'
        win = self.window(tick=['Broken'])
        win.sync_button_clicked(None, None)
        self.assertEqual(LOG[-1], ('rollback', 'T3Lab: Sync Datums'))

    def test_stop_keeps_the_views_already_done(self):
        win = self.window('crop')
        win.cmb_type_filter.SelectedIndex = 0
        self.tick(win, ['RCP 1', 'Level 2', 'Section 1'])
        win.stop_after = 1
        win.sync_button_clicked(None, None)
        self.assertEqual([row[1] for row in WRITTEN], ['RCP 1'])
        self.assertEqual(LOG[-1], ('assimilate', 'T3Lab: Apply Crop'))
        self.assertTrue(SAID[-1][1].startswith('Stopped: synced 1 of 3 views'), SAID[-1])

    def test_no_target_no_option_and_cancel_write_nothing(self):
        win = self.window()
        win.sync_button_clicked(None, None)
        self.assertIn('No target view is ticked', SAID[-1][1])
        self.tick(win, ['Level 2'])
        win.chk_sync_grids.IsChecked = False
        win.sync_button_clicked(None, None)
        self.assertIn('Nothing to sync', SAID[-1][1])
        win.chk_sync_grids.IsChecked = True
        ANSWER[0] = False
        win.sync_button_clicked(None, None)
        self.assertEqual((WRITTEN, LOG), ([], []))

    def test_every_handler_in_the_xaml_exists(self):
        body = XAML.split('</Window.Resources>', 1)[1]
        handlers = set(re.findall(r'\b(?<!Is)(?:Click|Checked|TextChanged|SelectionChanged)="(\w+)"', body))
        missing = [h for h in handlers if not hasattr(vs.ViewSyncDialog, h)
                   and h != 'stop_clicked']                   # stop_clicked is T3WPFWindow's
        self.assertEqual(missing, [])


if __name__ == '__main__':
    unittest.main()
