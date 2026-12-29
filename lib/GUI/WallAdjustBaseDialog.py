# -*- coding: utf-8 -*-
"""Wall Adjust Base — Dialog and execution logic for Auto Adjust Base Offset."""

import os
import sys

import System

from GUI.T3Dialog import confirm, show_error, show_info, show_warning
from GUI.WPF_Base import T3WPFWindow, set_items_source
from Snippets._compat import eid_value
from Snippets._picking import pick_element_ids
from Snippets._units import project_length_unit, MILLIMETERS
# Revit side shared with the rehost_to_level tool (core/tools/model.py).
from Snippets.revit_handlers import silence_warnings
from Snippets._compat import committed
from Snippets.wall_tools import adjust_element

_XAML = os.path.join(os.path.dirname(__file__), 'Tools', 'WallAdjustBase.xaml')
_TITLE = "Wall Adjust Base"

try:
    import Autodesk.Revit.DB as DB
    from Autodesk.Revit.DB import (
        FilteredElementCollector,
        BuiltInCategory,
        BuiltInParameter,
        Transaction,
        ElementId,
        Wall,
        Floor,
        FamilyInstance,
        Level,
    )
    from Autodesk.Revit.UI.Selection import ISelectionFilter
except Exception:
    DB = None


import uuid
# The pushbutton script importlib.reload()s this module on every click; a
# fixed __namespace__ would define the same .NET type twice and raise
# "Duplicate type name within an assembly" (rule S15).
_NS_SUFFIX = uuid.uuid4().hex[:8]


class ElementSelectionFilter(ISelectionFilter if DB else object):
    __namespace__ = "T3Lab.WallAdjustBase_Filter_" + _NS_SUFFIX

    def AllowElement(self, elem):
        if isinstance(elem, (Wall, Floor)):
            return True
        if isinstance(elem, FamilyInstance) and elem.Category:
            cat_id = eid_value(elem.Category.Id)
            if cat_id in (BuiltInCategory.OST_StructuralColumns.value__,
                          BuiltInCategory.OST_Columns.value__,
                          BuiltInCategory.OST_StructuralFraming.value__):
                return True
        return False

    def AllowReference(self, reference, position):
        return False


class LevelItem(object):
    def __init__(self, level, unit=None):
        self.level = level
        self.name = level.Name
        # Elevation in the length unit the project displays.
        self.elevation = level.Elevation
        self.display = "{} ({})".format(
            self.name, (unit or MILLIMETERS).show(self.elevation))

    def __str__(self):
        return self.display


class WallAdjustBaseWindow(T3WPFWindow):
    def __init__(self, doc, uidoc):
        T3WPFWindow.__init__(self, _XAML)
        self._doc = doc
        self._uidoc = uidoc
        self._elements = []
        self._levels = []
        # Read per window: the module stays loaded across projects.
        self._unit = project_length_unit(doc)

        self._load_levels()
        self._check_initial_selection()

    def _load_levels(self):
        if not self._doc:
            return
        collector = FilteredElementCollector(self._doc).OfClass(Level)
        levels = list(collector)
        levels.sort(key=lambda x: x.Elevation)
        self._levels = [LevelItem(lvl, self._unit) for lvl in levels]

        if hasattr(self, 'cmb_levels') and self.cmb_levels:
            set_items_source(self.cmb_levels, [item.display for item in self._levels])
            if len(self._levels) > 0:
                self.cmb_levels.SelectedIndex = 0

    def _check_initial_selection(self):
        if not self._uidoc:
            return
        selection = self._uidoc.Selection.GetElementIds()
        elems = []
        filter_inst = ElementSelectionFilter()
        for eid in selection:
            el = self._doc.GetElement(eid)
            if el and filter_inst.AllowElement(el):
                elems.append(el)

        self._elements = elems
        self._update_selection_ui()

    def _update_selection_ui(self):
        count = len(self._elements)
        if hasattr(self, 'txt_selection_status') and self.txt_selection_status:
            if count == 0:
                self.txt_selection_status.Text = "No valid elements selected (Walls, Floors, Columns, Beams)"
            else:
                self.txt_selection_status.Text = "{} element(s) selected ready to adjust".format(count)

    def btn_pick_clicked(self, sender, e):
        if not self._uidoc:
            return
        self.request_pick(self._pick_elements)

    def _pick_elements(self):
        ids, error = pick_element_ids(
            self._uidoc, "Select elements (Walls, Floors, Columns, Beams), then click Finish",
            ElementSelectionFilter())
        if ids is not None:
            elems = [self._doc.GetElement(i) for i in ids]
            self._elements = [el for el in elems if el]
        self._update_selection_ui()
        if error:
            self.txt_selection_status.Text = "Pick failed: {}".format(error)

    def win_minimize_clicked(self, sender, e):
        self.WindowState = System.Windows.WindowState.Minimized

    def win_close_clicked(self, sender, e):
        self.Close()

    def btn_apply_clicked(self, sender, e):
        if not self._elements:
            show_warning("No elements to adjust. Pick walls, floors, columns or beams first.",
                         title=_TITLE, owner=self)
            return

        sel_idx = self.cmb_levels.SelectedIndex
        if sel_idx < 0 or sel_idx >= len(self._levels):
            show_warning("Choose a target level first.", title=_TITLE, owner=self)
            return

        target_level = self._levels[sel_idx].level
        adjust_base = True
        if hasattr(self, 'rb_top') and self.rb_top and self.rb_top.IsChecked:
            adjust_base = False

        count = "{} element{}".format(len(self._elements), "" if len(self._elements) == 1 else "s")
        if not confirm("Move the {} of {} to level '{}'?".format(
                           "base" if adjust_base else "top", count, target_level.Name),
                       title=_TITLE, ok_text="Adjust " + count,
                       details="Offsets are recalculated, so elements keep their 3D position. "
                               "One Ctrl+Z undoes the whole run.", owner=self):
            return

        adjusted = 0
        failed = 0

        t = Transaction(self._doc, "T3Lab: Auto Adjust Offset")
        t.Start()
        try:
            silence_warnings(t)      # after Start, as every other T3Lab transaction
            for elem in self._elements:
                success = self._adjust_element(elem, target_level, adjust_base)
                if success:
                    adjusted += 1
                else:
                    failed += 1
            if not committed(t):
                show_error("Nothing was changed: Revit rolled the run back.", title=_TITLE,
                           details="Elements inside groups, or pinned by constraints, can cause "
                                   "this. Try fewer elements to find the one.", owner=self)
                return
        except Exception as ex:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            show_error("Nothing was changed: Revit refused the new offsets.", title=_TITLE,
                       details=str(ex), owner=self)
            return

        msg = "Adjusted {} of {} to level '{}', 3D position kept.".format(
            adjusted, count, target_level.Name)
        details = None
        if failed > 0:
            details = ("{} could not be updated: the level or offset is read-only, the top "
                       "is unconnected, or it is a floor or beam (they have no top level).".format(failed))

        self.Close()
        (show_warning if failed else show_info)(msg, title=_TITLE, details=details)

    def _adjust_element(self, elem, new_level, adjust_base=True):
        return adjust_element(self._doc, elem, new_level, adjust_base)


def show_wall_adjust_base(doc, uidoc):
    if not doc or not uidoc:
        show_warning("No active Revit document found. Open a project first.", title=_TITLE)
        return
    win = WallAdjustBaseWindow(doc, uidoc)
    win.show_dialog_with_picks()
