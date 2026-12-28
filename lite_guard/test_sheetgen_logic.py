"""SheetGen control-flow regressions; no Revit/WPF installation required.

Executes the shipped dialog definitions and Snippets/sheetgen.py (the Revit
side, also behind the MCP tool generate_room_views) against a simulated API. This does not verify
Revit geometry, PythonNet binding, UI dispatch or native failure processing.
Run: python lite_guard/test_sheetgen_logic.py
"""
import ast
from contextlib import contextmanager
import math
from pathlib import Path
from types import SimpleNamespace as NS
import sys
import unittest
from unittest.mock import Mock


PATH = Path(__file__).resolve().parents[1] / 'lib/GUI/SheetGenDialog.py'
sys.path.insert(0, str(PATH.parents[1]))
from Snippets import _units as U  # noqa: E402  (pure Python)
from Snippets import sheetgen as SG  # noqa: E402  (Revit through SG.api())
from Services.workset_naming import natural_sort_key  # noqa: E402
from t3dialog_stub import t3_dialogs  # noqa: E402
STATUS = NS(Uninitialized='Uninitialized', Started='Started', Committed='Committed',
            RolledBack='RolledBack', Pending='Pending')


class FakeTransaction:
    def __init__(self, outcome='Committed', start_error=False):
        self.status = STATUS.Uninitialized
        self.outcome = outcome
        self.start_error = start_error
        self.rollbacks = 0
        self.disposed = False
        self.options = Mock()

    def Start(self):
        if self.start_error:
            raise RuntimeError('start failed')
        self.status = STATUS.Started
        return self.status

    def GetStatus(self):
        return self.status

    def Commit(self):
        if isinstance(self.outcome, Exception):
            raise self.outcome
        self.status = self.outcome
        return self.status

    Assimilate = Commit

    def RollBack(self):
        assert self.status == STATUS.Started
        self.rollbacks += 1
        self.status = STATUS.RolledBack

    def Dispose(self):
        self.disposed = True

    def GetFailureHandlingOptions(self):
        return self.options

    def SetFailureHandlingOptions(self, options):
        self.options = options


def one_undo(group):
    """core.mana_views.OneUndo from source, on a fake TransactionGroup."""
    path = PATH.parent.parent / 'core' / 'mana_views.py'
    body = [n for n in ast.parse(path.read_text(encoding='utf-8')).body
            if getattr(n, 'name', None) == 'OneUndo']
    scope = {'DB': NS(TransactionGroup=group, TransactionStatus=STATUS)}
    exec(compile(ast.Module(body=body, type_ignores=[]), str(path), 'exec'), scope)
    return scope['OneUndo']


class SheetGenTests(unittest.TestCase):
    def setUp(self):
        self.transactions = []
        self.outcomes = {}
        self.doc = Mock()
        self.dialog = Mock()
        self.viewport = Mock()
        self.sheet = Mock()
        collector = Mock()
        collector.OfClass.return_value = collector
        collector.WhereElementIsNotElementType.return_value = collector
        collector.ToElements.return_value = []
        self.db = NS(TransactionStatus=STATUS, SubTransaction=lambda doc: self.factory(doc, 'sub'),
                     ViewPlan=NS(Create=Mock(side_effect=lambda *args: NS(Id=42))),
                     BuiltInParameter=NS(SHEET_NUMBER=1),
                     Transaction=self.factory, TransactionGroup=self.factory,
                     FilteredElementCollector=Mock(return_value=collector),
                     View=object, ViewSheet=self.sheet, Viewport=self.viewport,
                     ViewType=NS(FloorPlan=1, CeilingPlan=2, DrawingSheet=3, Elevation=4),
                     XYZ=lambda *args: args, Line=Mock(),
                     ElevationMarker=NS(CreateElevationMarker=Mock(return_value=Mock())),
                     ElementTransformUtils=Mock())
        SG._API['DB'] = self.db
        self.addCleanup(SG._API.clear)
        self.groups = []

        def group(doc, name):
            self.groups.append(FakeTransaction(STATUS.Committed))
            return self.groups[-1]
        scope = dict(contextmanager=contextmanager, OneUndo=one_undo(group), DB=self.db, doc=self.doc, sg=SG,
                     T3WPFWindow=object, logger=Mock(), **t3_dialogs(self.dialog),
                     math=math, forms=Mock(), revit=Mock(),
                     project_length_unit=U.project_length_unit, paper_unit=U.paper_unit,
                     MILLIMETERS=U.MILLIMETERS, DEFAULT_OFFSET_MM=1000.0,
                     DEFAULT_STRIP_MM=70.0, short_error=str,
                     to_items_source=list, natural_sort_key=natural_sort_key)
        tree = ast.parse(PATH.read_text(encoding='utf-8'))
        tree.body = [n for n in tree.body if isinstance(n, (ast.ClassDef, ast.FunctionDef))]
        exec(compile(tree, str(PATH), 'exec'), scope)
        self.module = NS(**scope)
        self.window = object.__new__(self.module.CreateRoomPlanWindow)
        w = self.window
        self.room = NS(Name='Kitchen', Number='101', RoomType='', GenQty=1, Element=Mock())
        self.room.Element.get_BoundingBox.return_value = NS(Min=NS(X=0,Y=0), Max=NS(X=10,Y=10))
        w._get_selected_rooms = Mock(return_value=[self.room])
        for name, checked in [('chk_floor_plan', True), ('chk_ceiling_plan', False),
                              ('chk_elevations', False), ('chk_layout_on_sheet', False)]:
            setattr(w, name, NS(IsChecked=checked))
        w._floor_plan_type_id = 10
        w._ceiling_plan_type_id = 20
        w._elevation_type_id = 30
        w.cmb_titleblock = NS(SelectedItem='A1')
        w._titleblock_map = {'A1': 40}
        w.txt_offset = NS(Text='1')
        w.txt_strip_mm, w.cmb_strip_side = NS(Text='70'), NS(SelectedIndex=0)
        # A metres project: a bare '1' is the old 1 m crop offset.
        w._unit = U.LengthUnit('meters')
        w._paper = U.paper_unit(w._unit)
        for name in ('plan', 'rcp', 'elev'):
            setattr(w, 'cmb_' + name + '_template', NS(SelectedItem='<None>'))
            setattr(w, '_' + name + '_template_map', {})
        w.chk_cropbox_visible = NS(IsChecked=False)
        w.begin_progress = Mock()
        w.end_progress = Mock()
        w.step_progress = Mock(return_value=True)
        w.is_cancelled = False
        w.cmb_generated_sheets = Mock()
        w.btn_open_sheet = Mock()
        w.rdo_layout_combined = NS(IsChecked=True)
        w.status_text = NS(Text='')
        w.Close = Mock()
        # Overrides on the RoomSheetGen the dialog builds per click.
        self.gen_over = dict(
            _offset_bbox=Mock(return_value=object()),
            _find_plan_view_for_level=Mock(return_value=NS(Scale=50, Name='Host')),
            _resolve_elevation_type=Mock(return_value=(30, 'Interior', 4)),
            _log_marker_debug=Mock(), _finalize_elevation_name=Mock(),
            _create_interior_elevation_view=Mock(side_effect=lambda *a: NS(Id=99)))
        real = w._generator

        def make(options):
            gen = real(options)
            for key, value in self.gen_over.items():
                setattr(gen, key, value)
            return gen
        w._generator = make

    def engine(self):
        return SG.RoomSheetGen(self.doc, {}, Mock())

    def factory(self, doc, name):
        tx = FakeTransaction(self.outcomes.get(name, STATUS.Committed))
        self.transactions.append((name, tx))
        return tx

    def run_batch(self):
        self.window.create_plans_clicked(Mock(), None)

    def test_success_is_counted_after_commit(self):
        self.run_batch()
        self.assertEqual(self.window.status_text.Text, '1 view(s) created.')
        self.assertEqual(self.transactions[0][1].status, STATUS.Committed)
        self.room.Element.get_BoundingBox.assert_called_once_with(None)
        self.window.end_progress.assert_called_once()

    def test_rejected_commit_does_not_count_view(self):
        self.outcomes['T3Lab: Create Floor Plan'] = STATUS.RolledBack
        self.run_batch()
        self.assertIn('0 view(s) created.', self.window.status_text.Text)
        self.assertIn('1 error(s)', self.window.status_text.Text)

    def test_template_failure_rolls_back_view(self):
        class BadView:
            def __setattr__(self, key, value):
                if key == 'ViewTemplateId':
                    raise RuntimeError('incompatible template')
                object.__setattr__(self, key, value)
        self.db.ViewPlan.Create.side_effect = lambda *a: BadView()
        self.window.cmb_plan_template.SelectedItem = 'Template'
        self.window._plan_template_map = {'Template': 88}
        self.run_batch()
        self.assertEqual(self.transactions[0][1].rollbacks, 1)
        self.assertIn('0 view(s)', self.window.status_text.Text)

    def test_ceiling_template_is_in_creation_transaction(self):
        self.window.chk_floor_plan.IsChecked = False
        self.window.chk_ceiling_plan.IsChecked = True
        self.window.cmb_rcp_template.SelectedItem = 'Template'
        self.window._rcp_template_map = {'Template': 88}
        self.run_batch()
        self.assertEqual([name for name, tx in self.transactions], ['T3Lab: Create Ceiling Plan'])
        self.assertIn('1 view(s)', self.window.status_text.Text)

    def test_one_click_is_one_undo_step(self):
        self.window._get_selected_rooms.return_value = [self.room, self.room]
        self.run_batch()
        self.assertEqual(len(self.transactions), 2)
        self.assertEqual([g.status for g in self.groups], [STATUS.Committed])
        self.room.Element.get_BoundingBox.side_effect = [
            self.room.Element.get_BoundingBox.return_value, RuntimeError('deleted room')]
        self.run_batch()                    # the first room is kept when the second one fails
        self.assertEqual(self.groups[-1].status, STATUS.Committed)

    def test_nothing_created_leaves_no_undo_step(self):
        self.outcomes['T3Lab: Create Floor Plan'] = STATUS.RolledBack
        self.run_batch()
        self.assertEqual(self.groups[-1].status, STATUS.RolledBack)

    def test_a_pending_commit_leaves_the_group_alone(self):
        self.outcomes['T3Lab: Create Floor Plan'] = STATUS.Pending
        self.run_batch()
        self.assertEqual(self.groups[-1].status, STATUS.Started)

    def test_validation_prevents_any_transaction(self):
        for invalid in ('NaN', 'inf', '-1', 'abc'):
            with self.subTest(offset=invalid):
                self.window.txt_offset.Text = invalid
                self.run_batch()
                self.assertFalse(self.transactions)
        self.window.txt_offset.Text = '1'
        for invalid in ('abc', -1, 1.5):
            with self.subTest(quantity=invalid):
                self.room.GenQty = invalid
                self.run_batch()
                self.assertFalse(self.transactions)

    def test_unreadable_header_size_is_said_only_when_it_is_used(self):
        self.window.txt_strip_mm.Text = 'abc'
        self.run_batch()                                # no sheets: the header is not used
        self.assertEqual(len(self.transactions), 1)
        self.window.chk_layout_on_sheet.IsChecked = True
        self.run_batch()
        self.assertEqual(len(self.transactions), 1)
        self.assertIn('Header size', self.dialog.call_args.args[0])

    def test_characters_revit_refuses_never_reach_a_name(self):
        self.room.Name, self.room.Number = 'Bath: Kids [2]', '1;01'
        gen = self.engine()
        self.assertEqual(gen._unique_view_name(SG.build_view_name(self.room), 1),
                         'ENLARGED PLAN - Bath- Kids -2- - (#1-01)')
        self.assertEqual(gen._unique_sheet_number(SG.build_sheet_number(self.room)), 'EPL-1-01')

    def test_plans_are_counted_per_room_number(self):
        names = ['ENLARGED PLAN - A - (#1)', 'ENLARGED PLAN - A - (#1) - Copy 1',
                 'ENLARGED PLAN - B - (#11) (2)', 'Level 1']
        self.assertEqual(SG.plan_counts(names), {'1': 2, '11': 1})

    def test_rooms_without_a_name_or_area(self):
        """No name / type: "" (search used None.upper()); area 0: not listed, counted."""
        nothing = NS(AsString=lambda: None)

        def room(number, area):
            return NS(Location=1, Area=area, LevelId=1, LookupParameter=lambda name: nothing,
                      get_Parameter=lambda key: (NS(AsString=lambda: number) if key == 'num'
                                                 else nothing))
        self.db.BuiltInParameter.ROOM_NUMBER, self.db.BuiltInParameter.ROOM_NAME = 'num', 'name'
        rooms = NS(ToElements=lambda: [room('101', 5.0), room('102', 0.0)])
        plans = NS(WhereElementIsNotElementType=lambda: NS(ToElements=lambda: []))
        self.module.show_sheet_gen_dialog.__globals__.update(
            FilteredElementCollector=lambda doc: NS(OfCategory=lambda c: rooms,
                                                    OfClass=lambda c: plans),
            BuiltInCategory=NS(OST_Rooms=1), ViewPlan=object, ViewType=self.db.ViewType)
        self.window.room_datagrid = NS()
        self.window._load_rooms()
        self.assertEqual([(i.Number, i.Name, i.RoomType) for i in self.window._all_rooms],
                         [('101', '', '')])
        self.assertEqual(self.window._rooms_without_area, 1)

    def test_a_window_that_cannot_open_says_why(self):
        self.module.show_sheet_gen_dialog.__globals__['CreateRoomPlanWindow'] = Mock(
            side_effect=RuntimeError('bad XAML'))
        self.module.show_sheet_gen_dialog(self.doc)
        self.assertIn('bad XAML', self.dialog.call_args.args[0])

    def test_missing_titleblock_prevents_views(self):
        self.window.chk_layout_on_sheet.IsChecked = True
        self.window._titleblock_map = {}
        self.run_batch()
        self.assertFalse(self.transactions)
        self.assertIn('Title Block', self.dialog.call_args.args[0])

    def test_missing_requested_view_type_prevents_writes(self):
        self.window._floor_plan_type_id = None
        self.run_batch()
        self.assertFalse(self.transactions)
        self.assertIn('Floor Plan', self.dialog.call_args.args[0])

    def test_cancellation_skips_sheet_layout(self):
        self.window.chk_layout_on_sheet.IsChecked = True
        self.window._get_selected_rooms.return_value = [self.room, self.room]
        def step(index, message):
            self.window.is_cancelled = index == 1
            return not self.window.is_cancelled
        self.window.step_progress.side_effect = step
        self.window._layout_views_on_sheets = Mock()
        self.run_batch()
        self.window._layout_views_on_sheets.assert_not_called()
        self.assertIn('Cancelled', self.window.status_text.Text)
        self.assertEqual(len(self.transactions), 1)
        self.assertFalse(self.window.btn_open_sheet.IsEnabled)

    def test_unexpected_failure_restores_progress(self):
        self.room.Element.get_BoundingBox.side_effect = RuntimeError('deleted room')
        self.run_batch()
        self.window.end_progress.assert_called_once()
        self.assertFalse(self.window._sheetgen_running)
        self.assertIn('Creation interrupted', self.dialog.call_args.args[0])

    def test_reentrant_click_does_not_reset_outer_progress(self):
        self.window._sheetgen_running = True
        self.run_batch()
        self.window.end_progress.assert_not_called()
        self.assertFalse(self.transactions)

    def test_failed_elevation_direction_has_subtransaction_rollback(self):
        self.window.chk_floor_plan.IsChecked = False
        self.window.chk_elevations.IsChecked = True
        self.gen_over['_create_interior_elevation_view'].side_effect = [NS(Id=1), RuntimeError('crop failed'), NS(Id=3), NS(Id=4)]
        self.run_batch()
        self.assertIn('3 view(s) created.', self.window.status_text.Text)
        subs = [t for name,t in self.transactions if name == 'sub']
        self.assertEqual(len(subs), 4)
        self.assertEqual(subs[1].rollbacks, 1)

    def test_failed_elevation_parent_commit_discards_all_results(self):
        self.window.chk_floor_plan.IsChecked = False
        self.window.chk_elevations.IsChecked = True
        self.window.chk_layout_on_sheet.IsChecked = True
        self.outcomes['T3Lab: Create Interior Elevations'] = STATUS.RolledBack
        self.window._layout_views_on_sheets = Mock(return_value=[])
        self.run_batch()
        self.assertIn('0 view(s)', self.window.status_text.Text)
        result = self.window._layout_views_on_sheets.call_args.args[0]
        self.assertEqual(result['elevations'], [])

    def test_layout_failure_rolls_back_group(self):
        gen = self.engine()
        gen._layout_room_sheets = Mock(side_effect=RuntimeError('viewport failed'))
        with self.assertRaisesRegex(RuntimeError, 'viewport failed'):
            gen.layout({}, 40, True)
        self.assertEqual(self.transactions[0][1].rollbacks, 1)

    def test_failed_group_assimilation_returns_no_sheets(self):
        self.outcomes['T3Lab: Layout room sheets'] = STATUS.RolledBack
        gen = self.engine()
        gen._layout_room_sheets = Mock(return_value=[object()])
        with self.assertRaisesRegex(RuntimeError, 'not committed'):
            gen.layout({}, 40, True)

    def test_viewport_failure_propagates_and_rolls_back(self):
        self.viewport.Create.side_effect = RuntimeError('already placed')
        with self.assertRaisesRegex(RuntimeError, 'already placed'):
            self.engine()._place_viewport_centered(NS(Id=1), 2, 0, 0)
        self.assertEqual(self.transactions[0][1].rollbacks, 1)

    def test_null_viewport_is_failure(self):
        self.viewport.Create.return_value = None
        with self.assertRaisesRegex(RuntimeError, 'did not create'):
            self.engine()._place_viewport_centered(NS(Id=1), 2, 0, 0)
        self.assertEqual(self.transactions[0][1].rollbacks, 1)

    def test_unassigned_sheet_number_rolls_back(self):
        parameter = self.sheet.Create.return_value.get_Parameter.return_value
        parameter.IsReadOnly = False
        parameter.Set.return_value = False
        with self.assertRaisesRegex(RuntimeError, 'Could not assign'):
            self.engine()._create_sheet(self.room, 40)
        self.assertEqual(self.transactions[0][1].rollbacks, 1)
        parameter.Set.assert_called_once_with('EPL-101')

    def test_commit_exception_rolls_back_and_disposes(self):
        self.outcomes['T3Lab: Test'] = RuntimeError('commit failed')
        with self.assertRaisesRegex(RuntimeError, 'commit failed'):
            with SG.transaction(self.doc, 'Test'):
                pass
        tx = self.transactions[0][1]
        self.assertEqual(tx.rollbacks, 1)
        self.assertTrue(tx.disposed)
        tx.options.SetForcedModalHandling.assert_called_once_with(True)

    def test_start_exception_does_not_rollback(self):
        tx = FakeTransaction(start_error=True)
        self.db.Transaction = Mock(return_value=tx)
        with self.assertRaisesRegex(RuntimeError, 'start failed'):
            with SG.transaction(self.doc, 'Test'):
                self.fail('must not execute')
        self.assertEqual(tx.rollbacks, 0)
        self.assertTrue(tx.disposed)

    def test_pending_aborts_before_next_room(self):
        self.window._get_selected_rooms.return_value = [self.room, self.room]
        self.outcomes['T3Lab: Create Floor Plan'] = STATUS.Pending
        self.run_batch()
        self.assertEqual(len(self.transactions), 1)
        self.assertEqual(self.transactions[0][1].rollbacks, 0)
        self.assertFalse(self.transactions[0][1].disposed)
        self.assertIn('awaiting failure resolution', self.dialog.call_args.args[0])

    def test_pending_child_does_not_rollback_group(self):
        self.outcomes['T3Lab: Child'] = STATUS.Pending
        with self.assertRaises(SG.SheetGenPending):
            with SG.transaction(self.doc, 'Group', group=True):
                with SG.transaction(self.doc, 'Child'):
                    pass
        self.assertTrue(all(t.rollbacks == 0 and not t.disposed for _,t in self.transactions))

    def test_no_document_shows_alert_instead_of_raising(self):
        class NoDocument:
            @property
            def doc(self):
                raise AttributeError('no active document')
        self.module.show_sheet_gen_dialog.__globals__['revit'] = NoDocument()
        self.module.show_sheet_gen_dialog()
        self.dialog.assert_called_once()

    def test_missing_room_bounds_skips_only_that_room(self):
        missing = NS(Name='Unplaced', Number='102', GenQty=1, Element=Mock())
        missing.Element.get_BoundingBox.return_value = None
        self.window._get_selected_rooms.return_value = [missing, self.room]
        self.run_batch()
        self.assertEqual(len(self.transactions), 1)
        self.assertIn('1 view(s) created.', self.window.status_text.Text)
        self.assertIn('1 error(s)', self.window.status_text.Text)
        self.assertIn('Room 102', self.dialog.call_args.args[0])       # not only a count

    def test_zero_floor_quantity_still_creates_requested_ceiling(self):
        self.room.GenQty = 0
        self.window.chk_ceiling_plan.IsChecked = True
        self.run_batch()
        self.assertEqual([name for name, _ in self.transactions],
                         ['T3Lab: Create Ceiling Plan'])
        self.assertIn('1 view(s) created.', self.window.status_text.Text)

    def test_all_failed_elevation_directions_rollback_parent_marker(self):
        self.window.chk_floor_plan.IsChecked = False
        self.window.chk_elevations.IsChecked = True
        self.gen_over['_create_interior_elevation_view'].side_effect = RuntimeError('crop failed')
        self.run_batch()
        self.assertEqual(len(self.transactions), 5)
        self.assertTrue(all(tx.rollbacks == 1 and tx.disposed for _, tx in self.transactions))
        self.assertIn('0 view(s) created.', self.window.status_text.Text)

    def test_pending_elevation_subtransaction_aborts_parent_and_batch(self):
        self.window.chk_floor_plan.IsChecked = False
        self.window.chk_elevations.IsChecked = True
        self.window._get_selected_rooms.return_value = [self.room, self.room]
        self.outcomes['sub'] = STATUS.Pending
        self.run_batch()
        self.assertEqual(len(self.transactions), 2)
        self.assertTrue(all(tx.rollbacks == 0 and not tx.disposed for _, tx in self.transactions))
        self.assertIn('awaiting failure resolution', self.dialog.call_args.args[0])

    def test_later_layout_failure_preserves_prior_committed_sheet_results(self):
        self.window.chk_layout_on_sheet.IsChecked = True
        self.window._get_selected_rooms.return_value = [self.room, self.room]
        sheet = Mock()
        sheet.Name = 'Kitchen sheet'
        sheet.get_Parameter.return_value.AsString.return_value = 'EPL-101'
        self.gen_over['_layout_room_sheets'] = Mock(side_effect=[[sheet], RuntimeError('second room layout')])
        self.run_batch()
        self.assertEqual(self.window._generated_sheets, [sheet])
        groups = [tx for name, tx in self.transactions if name == 'T3Lab: Layout room sheets']
        self.assertEqual([tx.status for tx in groups], [STATUS.Committed, STATUS.RolledBack])
        self.assertIn('1 sheet(s) created.', self.window.status_text.Text)
        self.assertTrue(self.window.btn_open_sheet.IsEnabled)


if __name__ == '__main__':
    unittest.main()

