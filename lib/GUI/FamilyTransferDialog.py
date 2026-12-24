# -*- coding: utf-8 -*-
"""
FamilyTransferDialog
====================
Family Transfer: copy loadable families (and, per family, which of its types)
from an open project or a loaded Revit link into one or more open projects.

Window behaviour: GUI/TransferShell.py; this module adds the types grid and the
"Add missing types only" mode. Revit logic: Snippets/family_transfer.py.

Author: T3Lab
"""
import os

from GUI.TransferShell import (TransferRow, TransferWindow, as_bool, open_transfer, plural,
                               presence)
from GUI.WPF_Base import to_items_source
from Services.workset_naming import natural_sort_key
from Snippets import family_transfer as ft


def _families(n):
    return plural(n, "family", "families")


def _plan_parts(actions):
    """['copy 3 families (5 types)', 'overwrite 1 family', 'skip 2 families']."""
    copies = [a for a in actions if a.kind == ft.COPY_KIND]
    overwrites = [a for a in actions if a.kind == ft.OVERWRITE_KIND]
    skips = [a for a in actions if a.kind == ft.SKIP_KIND]
    parts = []
    if copies:
        parts.append(u"copy {} ({})".format(
            _families(len(copies)), plural(sum(len(a.types) for a in copies), "type")))
    if overwrites:
        parts.append(u"overwrite {}".format(_families(len(overwrites))))
    if skips:
        parts.append(u"skip {}".format(_families(len(skips))))
    return parts


class TypeRow(object):
    """One FamilySymbol of a family, shown in the types grid."""

    def __init__(self, name):
        self.name = name
        self.target_status = u"New"
        self._selected = True

    @property
    def is_selected(self):
        return self._selected

    @is_selected.setter
    def is_selected(self, value):
        self._selected = as_bool(value)


class FamilyRow(TransferRow):
    """One loadable family of the source, shown in the families grid."""

    def __init__(self, info):
        TransferRow.__init__(self, info)
        self.category = info.category
        self.types = [TypeRow(n) for n in info.type_names]

    # A property is overridden whole: the setter alone would drop the getter.
    @property
    def is_selected(self):
        return self._selected

    @is_selected.setter
    def is_selected(self, value):
        value = as_bool(value)
        # Ticking a family whose types were all unticked means "all of it".
        if value and not any(t._selected for t in self.types):
            for t in self.types:
                t._selected = True
        self._selected = value

    @property
    def selected_type_names(self):
        return [t.name for t in self.types if t._selected]

    @property
    def types_label(self):
        total = len(self.types)
        if not self._selected:
            return str(total)
        return u"{} / {}".format(len(self.selected_type_names), total)

    def set_targets(self, existing):
        """existing: one entry per ticked target project — the set of type names
        its copy of the family has, or None when the project lacks the family."""
        total = len(existing)
        found = [e for e in existing if e is not None]
        self.set_presence(len(found), total)
        missing = 0
        for t in self.types:
            have = sum(1 for e in found if t.name in e)
            t.target_status = presence(have, total)
            if have < total:
                missing += 1
        if found and len(found) == total and missing:
            self.target_status = u"Exists · {}".format(plural(missing, "new type"))


class FamilyTransferDialog(TransferWindow):
    TITLE = "Family Transfer"
    XAML_FILE = os.path.join(os.path.dirname(__file__), "Tools", "FamilyTransfer.xaml")
    ENGINE = ft
    ITEM = "family"
    ONE, MANY = u"family", u"families"
    KIND, ALL_KINDS, OTHER_KIND = "category", "All categories", u"category"
    NONE_IN_SOURCE = u"'{}' has no loadable families."
    REPLACE_NOTE = u"Overwrite replaces the family definition in the target project."

    _focused = None         # the FamilyRow whose types are listed

    def _collect_rows(self, doc):
        return [FamilyRow(info) for info in ft.collect_families(doc)]

    def _present(self, row, indexes):
        row.set_targets([index.get(row.name) for index in indexes])

    def _plan(self, rows, index):
        return ft.plan_transfer([(r.info, r.selected_type_names) for r in rows],
                                index, self._mode())

    def _mode(self):
        return ft.ADD if self.rb_add.IsChecked else TransferWindow._mode(self)

    def _plan_parts(self, actions):
        return _plan_parts(actions)

    def _amount(self, n, types=0):
        return u"{} ({})".format(_families(n), plural(types, "type"))

    def _picked_extra(self, rows):
        return u" · " + plural(sum(len(r.selected_type_names) for r in rows), "type")

    def _run_options(self):
        return {"overwrite_values": bool(self.chk_overwrite_values.IsChecked)
                and self._mode() == ft.OVERWRITE}

    # ── types of the family that is clicked ──────────────────────────────────
    def _source_loaded(self):
        self._show_types(None)

    def _show_types(self, row):
        self._focused = row
        if row is None:
            self.txt_types_family.Text = u"No family selected"
            self.dg_types.ItemsSource = to_items_source([])
        else:
            self.txt_types_family.Text = u"{} · {}".format(row.name, plural(len(row.types), "type"))
            self.dg_types.ItemsSource = to_items_source(
                sorted(row.types, key=lambda t: natural_sort_key(t.name)))
        self.sync_header_checkbox(self.chk_all_dg_types, self.dg_types, "is_selected")

    def _items_changed(self):
        self.dg_items.Items.Refresh()       # the TYPES column depends on the tick
        if self._focused is not None:
            self.dg_types.Items.Refresh()
            self.sync_header_checkbox(self.chk_all_dg_types, self.dg_types, "is_selected")

    def _sync_focused_family(self, ticked):
        """After a type tick: ticking a type selects its family, unticking the
        last one deselects it. Unticking one of several leaves the family as is."""
        row = self._focused
        if row is None:
            return
        if not row.selected_type_names:
            row._selected = False
        elif ticked:
            row._selected = True
        self.dg_items.Items.Refresh()
        self._refresh_summary()

    def family_row_selected(self, sender, args):
        item = self.dg_items.SelectedItem
        if item is None or item is self._focused:
            return
        self._show_types(item)

    def type_check_clicked(self, sender, args):
        self.sync_header_checkbox(self.chk_all_dg_types, self.dg_types, "is_selected")
        self._sync_focused_family(bool(sender.IsChecked))

    def select_all_dg_types_clicked(self, sender, args):
        self.toggle_all_rows(self.dg_types, "is_selected", sender.IsChecked)
        self._sync_focused_family(bool(sender.IsChecked))

    def conflict_mode_changed(self, sender, args):
        # Runs while the XAML loads, before every control exists.
        box = getattr(self, "chk_overwrite_values", None)
        rb = getattr(self, "rb_overwrite", None)
        if box is not None and rb is not None:
            box.IsEnabled = bool(rb.IsChecked)


def show_family_transfer(doc=None):
    open_transfer(FamilyTransferDialog, doc)
