# -*- coding: utf-8 -*-
"""
Tests for View Template Transfer — the decisions it makes before touching Revit.

  * Snippets/view_template_transfer.plan_transfer: which template is copied,
    replaced or skipped, matched on view type + name.
  * Snippets/doc_transfer: links stay out of the sources until 'Include Revit
    links' is ticked; which source is preselected; one run per target project.
  * GUI/ViewTemplateTransferDialog row model and its XAML contract.

Revit and WPF are not needed: the dialog module is imported against small
stand-ins for System.Windows / T3WPFWindow / T3Dialog.

Run: python lite_guard/test_view_template_transfer.py
"""
import os
import re
import sys
import types
import unittest
from unittest import mock

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO, 'lib')
if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)
HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from Snippets import doc_transfer as dt              # noqa: E402
from Snippets import view_template_transfer as vt    # noqa: E402


def _install_ui_stubs():
    """Let GUI.ViewTemplateTransferDialog import outside Revit."""
    system = sys.modules.setdefault('System', types.ModuleType('System'))
    windows = types.ModuleType('System.Windows')
    windows.WindowState = types.SimpleNamespace(Minimized=1, Maximized=2, Normal=0)
    system.Windows = windows
    sys.modules['System.Windows'] = windows

    base = types.ModuleType('GUI.WPF_Base')
    base.T3WPFWindow = object
    base.to_items_source = list
    sys.modules['GUI.WPF_Base'] = base

    dialogs = types.ModuleType('GUI.T3Dialog')
    for name in ('show_info', 'show_warning', 'show_error', 'confirm'):
        setattr(dialogs, name, lambda *a, **k: True)
    sys.modules['GUI.T3Dialog'] = dialogs


_install_ui_stubs()
from GUI import ViewTemplateTransferDialog as dlg    # noqa: E402


def _template(name, view_type=u"Floor Plan", filters=0):
    return vt.TemplateInfo(name, view_type, "id-" + name, filters)


class _Doc(object):
    """Stand-in for a Revit Document whose Equals is reference-only."""

    def __init__(self, title, path=u""):
        self.Title = title
        self.PathName = path

    def Equals(self, other):
        return self is other


class PlanTransferTests(unittest.TestCase):

    def test_new_template_is_copied(self):
        [a] = vt.plan_transfer([_template("Arch Plan")], {}, vt.SKIP)
        self.assertEqual(a.kind, vt.COPY_KIND)
        self.assertIsNone(a.existing)

    def test_existing_template_is_skipped_in_skip_mode(self):
        index = {(u"Floor Plan", "Arch Plan"): "old-id"}
        [a] = vt.plan_transfer([_template("Arch Plan")], index, vt.SKIP)
        self.assertEqual(a.kind, vt.SKIP_KIND)
        self.assertIn("already", a.reason)

    def test_overwrite_replaces_the_target_template(self):
        index = {(u"Floor Plan", "Arch Plan"): "old-id"}
        [a] = vt.plan_transfer([_template("Arch Plan")], index, vt.OVERWRITE)
        self.assertEqual(a.kind, vt.OVERWRITE_KIND)
        self.assertEqual(a.existing, "old-id")

    def test_same_name_of_another_view_type_is_not_a_match(self):
        index = {(u"Section", "Arch"): "old-id"}
        [a] = vt.plan_transfer([_template("Arch", u"Floor Plan")], index, vt.OVERWRITE)
        self.assertEqual(a.kind, vt.COPY_KIND)

    def test_unknown_mode_is_rejected(self):
        with self.assertRaises(ValueError):
            vt.plan_transfer([], {}, "merge")

    def test_skip_kind_is_shared_with_doc_transfer(self):
        self.assertEqual(vt.SKIP_KIND, dt.SKIP_KIND)

    def test_summarize(self):
        results = [vt.Result("A", "ok", "copied"), vt.Result("B", "ok", "replaced"),
                   vt.Result("C", "skipped", "x"), vt.Result("D", "failed", "y")]
        self.assertEqual(vt.summarize(results), {"ok": 2, "skipped": 1, "failed": 1})

    def test_view_type_labels(self):
        self.assertEqual(vt.view_type_label("EngineeringPlan"), u"Structural Plan")
        self.assertEqual(vt.view_type_label("ThreeD"), u"3D View")
        self.assertEqual(vt.view_type_label("SomethingNew"), u"SomethingNew")

    def test_temp_name_keeps_the_original_name_readable(self):
        a, b = vt.temp_name(u"Arch Plan"), vt.temp_name(u"Arch Plan")
        self.assertTrue(a.startswith(u"Arch Plan (T3Lab old "))
        self.assertNotEqual(a, b)


class CommitTests(unittest.TestCase):
    def test_a_transfer_revit_rolls_back_is_never_reported_ok(self):
        class Txn(object):
            made = []

            def __init__(self, doc, name=''):
                self.state = None
                Txn.made.append(self)

            def Start(self):
                self.state = 'Started'

            def HasStarted(self):
                return self.state is not None

            def HasEnded(self):
                return self.state != 'Started'

            def Commit(self):
                self.state = 'RolledBack'
                return self.state

            def Assimilate(self):
                self.state = 'Assimilated'

            def RollBack(self):
                self.state = 'RolledBack'

        db = mock.Mock(TransactionGroup=Txn, Transaction=Txn, SubTransaction=Txn,
                       TransactionStatus=types.SimpleNamespace(Committed='Committed'))
        modules = {'Autodesk': mock.Mock(), 'Autodesk.Revit': mock.Mock(DB=db),
                   'Autodesk.Revit.DB': db}
        actions = vt.plan_transfer([_template("Arch Plan")], {}, vt.SKIP)
        with mock.patch.dict(sys.modules, modules), \
                mock.patch.object(vt, '_handler_classes', return_value=mock.Mock()), \
                mock.patch.object(vt, 'silence_warnings'), \
                mock.patch.object(vt, '_copy', return_value='copied'):
            with self.assertRaisesRegex(RuntimeError, 'rolled the transfer back'):
                vt.execute_plan(None, None, actions)
        self.assertEqual(Txn.made[0].state, 'RolledBack')      # the group


class IncludeLinksTests(unittest.TestCase):
    """Links are sources only once 'Include Revit links' is ticked."""

    def setUp(self):
        self.a = _Doc("Host A", r"C:\a.rvt")
        self.b = _Doc("Host B", r"C:\b.rvt")
        self.arch = _Doc("ARCH.rvt", r"C:\links\arch.rvt")
        self.mep = _Doc("MEP.rvt", r"C:\links\mep.rvt")
        links = {id(self.a): [self.arch], id(self.b): [self.mep]}
        self.links_of = lambda host: links.get(id(host), [])

    def test_links_stay_out_by_default(self):
        entries = dt.list_sources([self.a, self.b], dt.no_links)
        self.assertEqual([e.label for e in entries], ["Host A", "Host B"])

    def test_single_project_without_include_links_has_no_source(self):
        self.assertEqual(dt.usable_sources(dt.list_sources([self.a], dt.no_links), [self.a]), [])

    def test_single_project_with_include_links_offers_its_links(self):
        entries = dt.usable_sources(dt.list_sources([self.a], self.links_of), [self.a])
        self.assertEqual([e.doc for e in entries], [self.arch])
        self.assertIs(entries[0].host, self.a)

    def test_default_source_is_the_active_project(self):
        sources = dt.list_sources([self.a, self.b], self.links_of)
        self.assertIs(sources[dt.pick_source(sources, self.b)].doc, self.b)

    def test_ticking_include_links_selects_a_link_of_the_active_project(self):
        sources = dt.list_sources([self.a, self.b], self.links_of)
        self.assertIs(sources[dt.pick_source(sources, self.b, prefer_link=True)].doc, self.mep)

    def test_link_of_another_project_when_the_active_one_has_none(self):
        c = _Doc("Host C", r"C:\c.rvt")
        sources = dt.list_sources([self.a, c], self.links_of)
        self.assertIs(sources[dt.pick_source(sources, c, prefer_link=True)].doc, self.arch)

    def test_no_sources(self):
        self.assertEqual(dt.pick_source([], self.a), -1)


class ExecutePlansTests(unittest.TestCase):

    def setUp(self):
        self.a = _Doc("A", r"C:\a.rvt")
        self.b = _Doc("B", r"C:\b.rvt")
        picked = [_template("Arch Plan"), _template("Arch Section", u"Section")]
        self.plan_a = vt.plan_transfer(picked, {}, vt.SKIP)
        self.plan_b = vt.plan_transfer(picked, {(u"Section", "Arch Section"): "x"}, vt.SKIP)

    def _run(self, step=None, fail=None):
        def fake(src, dst, actions, step=None):
            if dst is fail:
                raise RuntimeError("Revit refused")
            out = [vt.Result(a.template.name, "skipped", a.reason)
                   for a in actions if a.kind == vt.SKIP_KIND]
            work = [a for a in actions if a.kind != vt.SKIP_KIND]
            for i, a in enumerate(work, 1):
                if step is not None and step(i, len(work), a.template.name) is False:
                    out.extend(vt.Result(x.template.name, "skipped", "stopped") for x in work[i - 1:])
                    break
                out.append(vt.Result(a.template.name, "ok", "copied"))
            return out
        original = vt.execute_plan
        vt.execute_plan = fake
        try:
            return vt.execute_plans("src", [(self.a, self.plan_a), (self.b, self.plan_b)], step=step)
        finally:
            vt.execute_plan = original

    def test_progress_runs_across_every_target(self):
        seen = []
        self._run(step=lambda i, total, label: seen.append((i, total, label)))
        self.assertEqual(seen, [(1, 3, "A · Arch Plan"), (2, 3, "A · Arch Section"),
                                (3, 3, "B · Arch Plan")])

    def test_stop_leaves_later_targets_untouched(self):
        out = self._run(step=lambda i, total, label: i < 2)
        self.assertEqual([r.status for r in out[0][1]], ["ok", "skipped"])
        self.assertEqual([(r.template, r.detail) for r in out[1][1]],
                         [("Arch Plan", "stopped"), ("Arch Section", "already in the target project")])

    def test_a_target_that_rolls_back_does_not_stop_the_others(self):
        out = self._run(fail=self.a)
        self.assertEqual((out[0][1], out[0][2]), ([], "Revit refused"))
        self.assertEqual(vt.summarize(out[1][1]), {"ok": 1, "skipped": 1, "failed": 0})


class RowModelTests(unittest.TestCase):

    def _row(self):
        return dlg.TemplateRow(_template("Arch Plan", filters=3))

    def test_row_starts_unticked(self):
        row = self._row()
        self.assertIs(row.is_selected, False)
        self.assertEqual(row.filters_label, "3")

    def test_bridge_strings_are_parsed(self):
        row = self._row()
        row.is_selected = "True"
        self.assertIs(row.is_selected, True)
        row.is_selected = "False"
        self.assertIs(row.is_selected, False)

    def test_target_status(self):
        row = self._row()
        row.set_targets([False])
        self.assertEqual(row.target_status, "New")
        row.set_targets([True])
        self.assertEqual(row.target_status, "Exists")
        row.set_targets([True, False, False])
        self.assertEqual(row.target_status, "In 1 of 3")
        self.assertTrue(row.exists_in_target and row.missing_in_target)
        row.set_targets([])
        self.assertEqual(row.target_status, u"—")
        self.assertFalse(row.exists_in_target or row.missing_in_target)

    def test_plan_parts(self):
        index = {(u"Floor Plan", "B"): "x", (u"Floor Plan", "C"): "y"}
        picked = [_template("A"), _template("B"), _template("C")]
        self.assertEqual(dlg._plan_parts(vt.plan_transfer(picked, index, vt.OVERWRITE)),
                         ["copy 1", "replace 2"])
        self.assertEqual(dlg._plan_parts(vt.plan_transfer(picked, index, vt.SKIP)),
                         ["copy 1", "skip 2"])


class XamlContractTests(unittest.TestCase):

    XAML = os.path.join(LIB_DIR, 'GUI', 'Tools', 'ViewTemplateTransfer.xaml')
    PY = [os.path.join(LIB_DIR, 'GUI', n) for n in ('ViewTemplateTransferDialog.py', 'TransferShell.py')]

    def _read(self, path):
        with open(path, encoding='utf-8') as fh:
            return fh.read()

    def _code(self):
        return ''.join(self._read(p) for p in self.PY)

    def test_every_control_the_dialog_reads_exists_in_the_xaml(self):
        names = set(re.findall(r'x:Name="([^"]+)"', self._read(self.XAML)))
        used = set(re.findall(r'self\.((?:cmb|dg|txt|chk|rb|btn|status|pb|pnl)_\w+)',
                              self._code()))
        self.assertEqual(sorted(used - names), [])

    def test_every_xaml_handler_exists_on_the_dialog(self):
        handlers = set(re.findall(r'\s(?:Click|Checked|Unchecked|SelectionChanged|TextChanged)="(\w+)"',
                                  self._read(self.XAML)))
        defined = set(re.findall(r'def (\w+)\(self', self._code()))
        inherited = {'stop_clicked'}            # T3WPFWindow
        self.assertEqual(sorted(handlers - defined - inherited), [])

    def test_include_links_starts_unticked(self):
        box = re.search(r'<CheckBox x:Name="chk_include_links"[^>]*>', self._read(self.XAML)).group(0)
        self.assertNotIn('IsChecked="True"', box)

    def test_ribbon_button_is_in_its_panel_layout(self):
        # Found by folder name, never by tab / panel path (test_extension_paths).
        from core import extension_paths
        button = extension_paths.find_bundle('ViewTemplateTransfer.pushbutton', REPO)
        self.assertTrue(button)
        panel = os.path.dirname(button)
        self.assertIn('- ViewTemplateTransfer', self._read(os.path.join(panel, 'bundle.yaml')))


if __name__ == '__main__':
    unittest.main()
