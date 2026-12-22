# -*- coding: utf-8 -*-
"""
Tests for Family Transfer — the decisions it makes before touching Revit.

  * Snippets/family_transfer.plan_transfer: which family is copied, topped up,
    overwritten or skipped, and with which types.
  * GUI/FamilyTransferDialog row models: the family tick and its type ticks
    must stay consistent, because the transfer reads exactly those flags.
  * Several target projects: IN TARGET across them, which projects stay
    ticked, and one plan run per project (Snippets/doc_transfer).

Revit and WPF are not needed: the dialog module is imported against small
stand-ins for System.Windows / T3WPFWindow / T3Dialog.

Run: python lite_guard/test_family_transfer.py
"""
import os
import sys
import types
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO, 'lib')
if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)

from Snippets import doc_transfer as dt         # noqa: E402
from Snippets import family_transfer as ft      # noqa: E402


def _install_ui_stubs():
    """Let GUI.FamilyTransferDialog import outside Revit."""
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
from GUI import FamilyTransferDialog as dlg      # noqa: E402


def _family(name, type_names, editable=True, category="Doors"):
    return ft.FamilyInfo(name, category, "id-" + name,
                         dict((t, "sym-" + t) for t in type_names), editable)


class PlanTransferTests(unittest.TestCase):

    def test_new_family_copies_only_the_selected_types(self):
        door = _family("Door", ["900", "1000", "1200"])
        [a] = ft.plan_transfer([(door, ["900", "1200"])], {}, ft.SKIP)
        self.assertEqual(a.kind, ft.COPY_KIND)
        self.assertEqual(a.types, ["900", "1200"])

    def test_existing_family_is_skipped_in_skip_mode(self):
        door = _family("Door", ["900"])
        [a] = ft.plan_transfer([(door, ["900"])], {"Door": {"900"}}, ft.SKIP)
        self.assertEqual(a.kind, ft.SKIP_KIND)
        self.assertIn("already", a.reason)

    def test_add_mode_copies_only_types_missing_from_target(self):
        door = _family("Door", ["900", "1000", "1200"])
        [a] = ft.plan_transfer([(door, ["900", "1000", "1200"])],
                               {"Door": {"900"}}, ft.ADD)
        self.assertEqual(a.kind, ft.COPY_KIND)
        self.assertEqual(a.types, ["1000", "1200"])

    def test_add_mode_skips_when_nothing_is_missing(self):
        door = _family("Door", ["900", "1000"])
        [a] = ft.plan_transfer([(door, ["900"])], {"Door": {"900", "1000"}}, ft.ADD)
        self.assertEqual(a.kind, ft.SKIP_KIND)

    def test_overwrite_keeps_target_types_and_selected_types(self):
        # Types already in the target may be placed; they must survive the
        # clean-up that removes unselected types after LoadFamily.
        door = _family("Door", ["900", "1000", "1200"])
        [a] = ft.plan_transfer([(door, ["1000"])], {"Door": {"900", "OLD"}}, ft.OVERWRITE)
        self.assertEqual(a.kind, ft.OVERWRITE_KIND)
        self.assertEqual(a.types, ["1000"])
        self.assertEqual(a.keep, {"900", "OLD", "1000"})

    def test_overwrite_of_a_new_family_is_a_plain_copy(self):
        door = _family("Door", ["900", "1000"])
        [a] = ft.plan_transfer([(door, ["900"])], {}, ft.OVERWRITE)
        self.assertEqual(a.kind, ft.COPY_KIND)

    def test_non_editable_family_cannot_be_overwritten(self):
        tag = _family("Tag", ["Standard"], editable=False)
        [a] = ft.plan_transfer([(tag, ["Standard"])], {"Tag": {"Standard"}}, ft.OVERWRITE)
        self.assertEqual(a.kind, ft.SKIP_KIND)
        self.assertIn("cannot be edited", a.reason)

    def test_family_without_selected_types_is_skipped(self):
        door = _family("Door", ["900"])
        [a] = ft.plan_transfer([(door, [])], {}, ft.SKIP)
        self.assertEqual(a.kind, ft.SKIP_KIND)
        self.assertEqual(a.reason, "no types selected")

    def test_unknown_type_names_are_ignored(self):
        door = _family("Door", ["900"])
        [a] = ft.plan_transfer([(door, ["900", "ghost"])], {}, ft.SKIP)
        self.assertEqual(a.types, ["900"])

    def test_unknown_mode_is_rejected(self):
        with self.assertRaises(ValueError):
            ft.plan_transfer([], {}, "merge")

    def test_summarize_counts_types_of_successful_families_only(self):
        results = [ft.Result("A", "ok", 3, ""), ft.Result("B", "ok", 1, ""),
                   ft.Result("C", "skipped", 0, "x"), ft.Result("D", "failed", 0, "y")]
        self.assertEqual(ft.summarize(results),
                         {"ok": 2, "skipped": 1, "failed": 1, "types": 4})


class RowModelTests(unittest.TestCase):

    def _row(self, names=("900", "1000", "1200")):
        return dlg.FamilyRow(_family("Door", list(names)))

    def test_rows_start_unticked_with_every_type_preselected(self):
        row = self._row()
        self.assertFalse(row.is_selected)
        self.assertEqual(row.selected_type_names, ["1000", "1200", "900"])
        self.assertEqual(row.types_label, "3")

    def test_ticking_a_family_whose_types_are_all_off_selects_them_all(self):
        row = self._row()
        for t in row.types:
            t.is_selected = False
        row.is_selected = True
        self.assertEqual(len(row.selected_type_names), 3)

    def test_ticking_a_family_keeps_a_partial_type_choice(self):
        row = self._row()
        row.types[0].is_selected = False
        row.is_selected = True
        self.assertEqual(row.types_label, "2 / 3")

    def test_bridge_strings_are_parsed(self):
        # The checkbox bridge may hand back "True"/"False".
        row = self._row()
        row.is_selected = "True"
        self.assertTrue(row.is_selected)
        row.types[0].is_selected = "False"
        self.assertFalse(row.types[0].is_selected)

    def test_selection_flag_is_a_real_bool(self):
        # sync_header_checkbox does bool(getattr(row, prop)); the string
        # "False" would read as ticked.
        row = self._row()
        self.assertIs(row.is_selected, False)
        self.assertIs(row.types[0].is_selected, True)

    def test_target_status(self):
        row = self._row()
        row.set_targets([None])
        self.assertEqual(row.target_status, "New")
        row.set_targets([{"900", "1000", "1200"}])
        self.assertEqual(row.target_status, "Exists")
        row.set_targets([{"900"}])
        self.assertEqual(row.target_status, "Exists · 2 new types")
        self.assertEqual([t.target_status for t in row.types], ["New", "New", "Exists"])

    def test_target_status_across_several_projects(self):
        row = self._row()
        row.set_targets([None, {"900"}])
        self.assertEqual(row.target_status, "In 1 of 2")
        self.assertTrue(row.exists_in_target)
        self.assertTrue(row.missing_in_target)
        self.assertEqual([t.target_status for t in row.types], ["New", "New", "In 1 of 2"])
        row.set_targets([{"900", "1000", "1200"}, {"900"}])
        self.assertEqual(row.target_status, "Exists · 2 new types")
        row.set_targets([{"900", "1000", "1200"}] * 3)
        self.assertEqual(row.target_status, "Exists")
        self.assertFalse(row.missing_in_target)
        row.set_targets([None, None])
        self.assertEqual(row.target_status, "New")
        self.assertFalse(row.exists_in_target)

    def test_no_ticked_target(self):
        row = self._row()
        row.set_targets([])
        self.assertEqual(row.target_status, "—")
        self.assertFalse(row.exists_in_target)
        self.assertFalse(row.missing_in_target)


class _Doc(object):
    """Stand-in for a Revit Document whose Equals is reference-only."""

    def __init__(self, title, path=u""):
        self.Title = title
        self.PathName = path

    def Equals(self, other):
        return self is other


class SameDocTests(unittest.TestCase):

    def test_two_wrappers_of_the_same_saved_model_match(self):
        self.assertTrue(ft.same_doc(_Doc("A", r"C:\a.rvt"), _Doc("A", r"C:\a.rvt")))

    def test_different_models_do_not_match(self):
        self.assertFalse(ft.same_doc(_Doc("A", r"C:\a.rvt"), _Doc("B", r"C:\b.rvt")))

    def test_unsaved_models_compare_by_title(self):
        self.assertFalse(ft.same_doc(_Doc("Project1"), _Doc("Project2")))
        self.assertTrue(ft.same_doc(_Doc("Project1"), _Doc("Project1")))

    def test_none_never_matches(self):
        self.assertFalse(ft.same_doc(None, _Doc("A")))
        self.assertFalse(ft.same_doc(_Doc("A"), None))


class LinkSourceTests(unittest.TestCase):
    """Sources = open projects + loaded links, read without opening the link file."""

    def setUp(self):
        self.a = _Doc("Host A", r"C:\a.rvt")
        self.b = _Doc("Host B", r"C:\b.rvt")
        self.arch = _Doc("ARCH.rvt", r"C:\links\arch.rvt")
        self.mep = _Doc("MEP.rvt", r"C:\links\mep.rvt")
        # Revit hands out a different wrapper per host for the same linked file.
        self.arch_in_b = _Doc("ARCH.rvt", r"C:\links\arch.rvt")
        links = {id(self.a): [self.arch, self.mep], id(self.b): [self.arch_in_b]}
        self.links_of = lambda host: links.get(id(host), [])

    def test_projects_first_then_each_link_once(self):
        entries = ft.list_sources([self.a, self.b], self.links_of)
        self.assertEqual([e.label for e in entries],
                         ["Host A", "Host B", "Link: ARCH.rvt  (in Host A)", "Link: MEP.rvt  (in Host A)"])
        self.assertEqual([e.is_link for e in entries], [False, False, True, True])
        self.assertIs(entries[2].host, self.a)

    def test_single_project_offers_only_its_links(self):
        entries = dt.usable_sources(ft.list_sources([self.a], self.links_of), [self.a])
        self.assertEqual([e.doc for e in entries], [self.arch, self.mep])

    def test_single_project_without_links_has_nothing(self):
        entries = dt.usable_sources(ft.list_sources([self.a], lambda h: []), [self.a])
        self.assertEqual(entries, [])

    def test_link_that_fails_to_read_is_skipped(self):
        def broken(host):
            raise RuntimeError("link not loaded")
        self.assertEqual([e.label for e in ft.list_sources([self.a], broken)], ["Host A"])


class TargetPickTests(unittest.TestCase):
    """doc_transfer.pick_targets: which TO PROJECTS boxes are ticked."""

    def setUp(self):
        self.a = _Doc("A", r"C:\a.rvt")
        self.b = _Doc("B", r"C:\b.rvt")
        self.c = _Doc("C", r"C:\c.rvt")

    def test_first_project_is_ticked_when_nothing_was(self):
        self.assertEqual(ft.pick_targets([self.a, self.b]), [self.a])

    def test_previous_ticks_survive_a_new_wrapper_of_the_same_model(self):
        again = _Doc("B", r"C:\b.rvt")
        self.assertEqual(ft.pick_targets([self.a, self.b, self.c], [again, self.c]),
                         [self.b, self.c])

    def test_link_host_is_ticked_on_top_of_the_current_ticks(self):
        self.assertEqual(ft.pick_targets([self.a, self.b, self.c], [self.c], prefer=self.a),
                         [self.a, self.c])

    def test_a_project_that_became_the_source_drops_out(self):
        # B is now the source, so it is not a candidate any more.
        self.assertEqual(ft.pick_targets([self.a, self.c], [self.b]), [self.a])

    def test_no_candidates(self):
        self.assertEqual(ft.pick_targets([], [self.a], prefer=self.a), [])


class ExecutePlansTests(unittest.TestCase):
    """family_transfer.execute_plans runs one plan per target, one undo step each."""

    def setUp(self):
        self.a = _Doc("A", r"C:\a.rvt")
        self.b = _Doc("B", r"C:\b.rvt")
        door = _family("Door", ["900"])
        win = _family("Window", ["W1"])
        self.plan_a = ft.plan_transfer([(door, ["900"]), (win, ["W1"])], {}, ft.SKIP)
        self.plan_b = ft.plan_transfer([(door, ["900"]), (win, ["W1"])],
                                       {"Window": {"W1"}}, ft.SKIP)

    def _fake_execute(self, fail=None):
        def run(src, dst, actions, overwrite_values=False, step=None):
            if dst is fail:
                raise RuntimeError("Revit refused\nsecond line")
            out = [ft.Result(a.family.name, "skipped", 0, a.reason)
                   for a in actions if a.kind == ft.SKIP_KIND]
            work = [a for a in actions if a.kind != ft.SKIP_KIND]
            for i, a in enumerate(work, 1):
                if step is not None and step(i, len(work), a.family.name) is False:
                    out.extend(ft.Result(x.family.name, "skipped", 0, "stopped")
                               for x in work[i - 1:])
                    break
                out.append(ft.Result(a.family.name, "ok", len(a.types), "copied"))
            return out
        return run

    def _run(self, step=None, fail=None):
        original = ft.execute_plan
        ft.execute_plan = self._fake_execute(fail)
        try:
            return ft.execute_plans("src", [(self.a, self.plan_a), (self.b, self.plan_b)],
                                    step=step)
        finally:
            ft.execute_plan = original

    def test_each_target_gets_its_own_results(self):
        out = self._run()
        self.assertEqual([(d.Title, err) for d, _, err in out], [("A", None), ("B", None)])
        self.assertEqual(ft.summarize(out[0][1])["ok"], 2)
        self.assertEqual(ft.summarize(out[1][1]), {"ok": 1, "skipped": 1, "failed": 0, "types": 1})

    def test_progress_runs_across_every_target(self):
        seen = []
        self._run(step=lambda i, total, label: seen.append((i, total, label)))
        self.assertEqual(seen, [(1, 3, "A · Door"), (2, 3, "A · Window"), (3, 3, "B · Door")])

    def test_stop_skips_the_remaining_targets_without_touching_them(self):
        out = self._run(step=lambda i, total, label: i < 2)
        self.assertEqual([r.status for r in out[0][1]], ["ok", "skipped"])
        self.assertEqual([(r.family, r.detail) for r in out[1][1]],
                         [("Door", "stopped"), ("Window", "already in the target project")])

    def test_a_target_that_rolls_back_does_not_stop_the_others(self):
        out = self._run(fail=self.a)
        self.assertEqual(out[0][1], [])
        self.assertEqual(out[0][2], "Revit refused")
        self.assertIsNone(out[1][2])
        self.assertEqual(ft.summarize(out[1][1])["ok"], 1)


class TypeTickSyncTests(unittest.TestCase):
    """FamilyTransferDialog._sync_focused_family, run against a fake window."""

    def _sync(self, row, ticked):
        grid = types.SimpleNamespace(Items=types.SimpleNamespace(Refresh=lambda: None))
        fake = types.SimpleNamespace(_focused=row, dg_items=grid, _refresh_summary=lambda: None)
        dlg.FamilyTransferDialog._sync_focused_family(fake, ticked)

    def _row(self):
        return dlg.FamilyRow(_family("Door", ["900", "1000", "1200"]))

    def test_ticking_a_type_selects_its_family(self):
        row = self._row()
        self._sync(row, True)
        self.assertTrue(row.is_selected)

    def test_unticking_one_of_several_types_leaves_an_unselected_family_alone(self):
        row = self._row()
        row.types[0].is_selected = False
        self._sync(row, False)
        self.assertFalse(row.is_selected)

    def test_unticking_the_last_type_deselects_the_family(self):
        row = self._row()
        row.is_selected = True
        for t in row.types:
            t.is_selected = False
        self._sync(row, False)
        self.assertFalse(row.is_selected)


class XamlContractTests(unittest.TestCase):

    def test_every_control_the_dialog_reads_exists_in_the_xaml(self):
        import re
        xaml = os.path.join(LIB_DIR, 'GUI', 'Tools', 'FamilyTransfer.xaml')
        py = [os.path.join(LIB_DIR, 'GUI', n) for n in ('FamilyTransferDialog.py', 'TransferShell.py')]
        with open(xaml, encoding='utf-8') as fh:
            names = set(re.findall(r'x:Name="([^"]+)"', fh.read()))
        used = set()
        for path in py:
            with open(path, encoding='utf-8') as fh:
                used |= set(re.findall(r'self\.((?:cmb|dg|txt|chk|rb|btn|status|pb|pnl)_\w+)', fh.read()))
        self.assertEqual(sorted(used - names), [])


if __name__ == '__main__':
    unittest.main()
