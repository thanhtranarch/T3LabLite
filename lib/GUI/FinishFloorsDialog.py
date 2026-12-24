# -*- coding: utf-8 -*-
"""Finish Floors: floors under rooms (Rooms) and threshold floors under doors (Doors).

One window, two sources. A source lists its elements and calls its generator in
Snippets/finish_floors.py (shared with the room_to_floor / create_door_thresholds
AI tools); the window owns the list, the floor type, the offset, the confirm and
the progress. Test: dev/test_units_model_tools.py.
"""
import os

import clr
clr.AddReference('PresentationFramework')
from System.Windows import Visibility, WindowState
from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    ElementId,
    FilteredElementCollector,
)
from pyrevit import revit, script

from GUI.T3Dialog import confirm, show_error, show_info, show_warning
from GUI.WPF_Base import T3WPFWindow, to_items_source
from Services.workset_naming import natural_sort_key
import Snippets.finish_floors as finish_floors
from Snippets._compat import eid_value, net_list, short_error
from Snippets._units import project_length_unit

XAML_FILE = os.path.join(os.path.dirname(__file__), 'Tools', 'FinishFloors.xaml')
TITLE = 'Finish Floors'
logger = script.get_logger()
finish_floors._log = logger         # per-room / per-door errors to the pyRevit output


def plural(n, word):
    return "{} {}{}".format(n, word, "" if n == 1 else "s")


def _text(element, *params):
    """First non-empty text among parameters given by name or BuiltInParameter."""
    for param in params:
        p = (element.LookupParameter(param) if isinstance(param, str)
             else element.get_Parameter(param))
        value = p.AsString() if p else None
        if value:
            return value
    return ""


class FloorRow(object):
    """One room or door in the list."""

    def __init__(self, element, number, name, doc, is_selected=False):
        self.Element = element
        self.Number = number
        self.Name = name
        self.IsSelected = is_selected
        level = doc.GetElement(element.LevelId)
        self.Level = (level.Name if level else "") or ""
        # Rooms of an earlier phase overlap the new ones: show which is which.
        phase = element.get_Parameter(BuiltInParameter.ROOM_PHASE)
        if phase is None:
            phase = element.get_Parameter(BuiltInParameter.PHASE_CREATED)
        phase = doc.GetElement(phase.AsElementId()) if phase is not None else None
        self.Phase = (phase.Name if phase else "") or ""


class RoomSource(object):
    key = "rooms"
    one = "room"
    made = "floor"
    number_header = "NUMBER"
    settings = "FLOOR SETTINGS"
    hint = ("Creates a floor inside the boundary of each ticked room, for tiling, "
            "finishes or slabs.")
    empty = "No placed room in this model matches the search."

    def elements(self, doc):
        return [r for r in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Rooms)
                .WhereElementIsNotElementType().ToElements() if r.Location is not None]

    def row(self, element, doc, picked):
        return FloorRow(element, _text(element, "Number"), _text(element, "Name"), doc, picked)

    def details(self, win):
        return ", structural" if win.chk_structural.IsChecked else ""

    def create(self, win, elements, floor_type, offset_mm, progress, cancelled):
        """(new floors, [failure text])."""
        generator = finish_floors.FloorGenerator(win._doc)
        floors, _created, _errors = generator.generate_floors(
            elements, floor_type, offset_mm, bool(win.chk_structural.IsChecked),
            bool(win.chk_room_finish.IsChecked), progress_callback=progress,
            cancel_check=cancelled)
        return floors, ["Room {}: {}".format(_text(room, "Number") or eid_value(room.Id), reason)
                        for room, reason in generator.failures]


class DoorSource(object):
    key = "doors"
    one = "door"
    made = "threshold"
    number_header = "MARK"
    settings = "THRESHOLD SETTINGS"
    hint = ("Creates a floor under each ticked door, as wide as the door and as deep as "
            "its wall. Lists the doors of the active view, or of the whole model when the "
            "view shows none.")
    empty = "No door matches the search."

    def elements(self, doc):
        view = doc.ActiveView
        for scope in ([(doc, view.Id)] if view is not None else []) + [(doc,)]:
            try:
                doors = list(FilteredElementCollector(*scope).OfCategory(BuiltInCategory.OST_Doors)
                             .WhereElementIsNotElementType().ToElements())
            except Exception:
                doors = []          # a sheet or schedule cannot be collected from
            if doors:
                return doors
        return []

    def row(self, element, doc, picked):
        return FloorRow(element, _text(element, BuiltInParameter.ALL_MODEL_MARK, "Mark"),
                        element.Name or "", doc, picked)

    def details(self, win):
        return ""

    def create(self, win, elements, floor_type, offset_mm, progress, cancelled):
        generator = finish_floors.ThresholdGenerator(win._doc, win._unit)
        floors, _created, _errors, messages = generator.generate_thresholds(
            elements, floor_type, offset_mm, progress_callback=progress, cancel_check=cancelled)
        return floors, list(messages)


class FinishFloorsWindow(T3WPFWindow):
    # Row checkboxes live in a DataTemplate; without this their Click never fires.
    WIRE_TEMPLATED_CLICKS = True
    PP_STOP_MSG = u"Stopping… finishing the current one"

    _loading = True         # XAML loading already fires Checked

    def __init__(self, doc=None, uidoc=None, source="rooms"):
        T3WPFWindow.__init__(self, XAML_FILE)
        self._doc = doc or revit.doc
        self._uidoc = uidoc or revit.uidoc
        # Read per window: the module stays loaded while the user switches
        # between a metric and an imperial project.
        self._unit = project_length_unit(self._doc)
        self._picked_before = self._revit_selection()
        self._sources = {s.key: s for s in (RoomSource(), DoorSource())}
        self._rows_of = {}              # source key -> rows, read once
        self._floor_types = finish_floors.floor_types(self._doc)

        self.lbl_offset.Text = self._unit.label("Height Offset") + ":"
        self.txt_offset.Text = self._unit.text(0.0)
        for name in sorted(self._floor_types, key=natural_sort_key):
            self.cmb_floor_type.Items.Add(name)
        if self._floor_types:
            self.cmb_floor_type.SelectedIndex = 0

        self._source = self._sources[source]
        (self.chip_doors if source == "doors" else self.chip_rooms).IsChecked = True
        self._loading = False
        self._show_source()

    def _revit_selection(self):
        try:
            return set(eid_value(i) for i in self._uidoc.Selection.GetElementIds())
        except Exception:
            return set()

    @property
    def _rows(self):
        key = self._source.key
        if key not in self._rows_of:
            rows = [self._source.row(e, self._doc, eid_value(e.Id) in self._picked_before)
                    for e in self._source.elements(self._doc)]
            self._rows_of[key] = sorted(rows, key=lambda r: (
                natural_sort_key(r.Level), natural_sort_key(r.Number)))
        return self._rows_of[key]

    def _show_source(self):
        source = self._source
        self.lbl_settings.Text = source.settings
        self.lbl_hint.Text = source.hint
        self.txt_empty.Text = source.empty
        self.dg_items.Columns[1].Header = source.number_header
        self.pnl_room_options.Visibility = (
            Visibility.Visible if source.key == "rooms" else Visibility.Collapsed)
        self.btn_create.Content = "Create {}s".format(source.made.capitalize())
        self._apply_filter()

    def _apply_filter(self):
        text = (self.txt_search.Text or "").strip().lower()
        self.dg_items.ItemsSource = to_items_source([
            r for r in self._rows
            if text in r.Name.lower() or text in r.Number.lower() or text in r.Level.lower()])
        self._update_status()

    def _picked(self):
        return [r.Element for r in self._rows if r.IsSelected]

    def _update_status(self):
        self.sync_header_checkbox(self.chk_all_dg_items, self.dg_items, "IsSelected")
        self.status_text.Text = "Selected {} of {}".format(
            len(self._picked()), plural(len(self._rows), self._source.one))

    # ── handlers ─────────────────────────────────────────────────────────────
    def source_checked(self, sender, e):
        if self._loading:
            return
        source = self._sources["doors" if self.chip_doors.IsChecked else "rooms"]
        if source is not self._source:
            self._source = source
            self._show_source()

    def search_changed(self, sender, e):
        if not self._loading:
            self._apply_filter()

    def select_all_dg_items_clicked(self, sender, e):
        self.toggle_all_rows(self.dg_items, "IsSelected", sender.IsChecked)
        self._update_status()

    def row_checkbox_clicked(self, sender, e):
        self._update_status()       # the checkbox bridge already wrote the tick

    def create_clicked(self, sender, e):
        source = self._source
        elements = self._picked()
        if not elements:
            show_warning("No {0} is ticked. Tick at least one {0} in the list.".format(source.one),
                         title=TITLE, owner=self)
            return
        type_name = self.cmb_floor_type.SelectedItem
        floor_type = self._floor_types.get(type_name)
        if floor_type is None:
            show_warning("Choose a floor type first." if self._floor_types else
                         "This model has no floor type. Load or create one, then reopen this tool.",
                         title=TITLE, owner=self)
            return
        # Bare number = project unit; "150 mm", "6\"" or "0'-6\"" work anywhere.
        # The generators take millimetres.
        try:
            offset_mm = self._unit.parse_mm(self.txt_offset.Text)
        except ValueError as ex:
            message = "Height Offset: {}".format(ex)
            self.status_text.Text = message
            show_warning(message, title=TITLE, owner=self)
            return

        count = plural(len(elements), source.made)
        if not confirm("Create {} from the ticked {}s?".format(count, source.one), title=TITLE,
                       ok_text="Create " + count,
                       details="Type: {}{}. One Ctrl+Z undoes the whole run.".format(
                           type_name, source.details(self)),
                       owner=self):
            return

        self.begin_progress(len(elements), disable=[
            self.btn_create, self.dg_items, self.chip_rooms, self.chip_doors])

        def progress(index, total):
            self.step_progress(index, "Creating {} {} / {}".format(source.made, index + 1, total))

        try:
            floors, failures = source.create(self, elements, floor_type, offset_mm, progress,
                                             lambda: self.is_cancelled)
            stopped = self.is_cancelled
        except Exception as ex:
            show_error("Nothing was created: the run stopped on an error.", title=TITLE,
                       details=short_error(ex), owner=self)
            return
        finally:
            self.end_progress()

        self._select_in_revit(floors)
        message = "{} {} of {}.".format("Stopped: created" if stopped else "Created",
                                        len(floors), count)
        if failures:
            lines = ["- " + f for f in failures[:10]]
            if len(failures) > 10:
                lines.append("... and {} more".format(len(failures) - 10))
            show_warning(message + " {} failed.".format(len(failures)), title=TITLE,
                         details="\n".join(lines), owner=self)
        else:
            show_info(message, title=TITLE, owner=self)
        self.Close()

    def _select_in_revit(self, floors):
        ids = [f.Id for f in floors if f.IsValidObject]
        if ids and self._uidoc:
            try:
                self._uidoc.Selection.SetElementIds(net_list(ElementId, ids))
            except Exception as ex:
                logger.debug("Failed to select created floors: {}".format(ex))

    # ── window chrome ────────────────────────────────────────────────────────
    def minimize_button_clicked(self, sender, e):
        self.WindowState = WindowState.Minimized

    def maximize_button_clicked(self, sender, e):
        self.WindowState = (WindowState.Normal if self.WindowState == WindowState.Maximized
                            else WindowState.Maximized)

    def close_button_clicked(self, sender, e):
        self.Close()


_last_source = ["rooms"]        # the window opens where it was left, for this Revit session


def show_finish_floors(doc=None, uidoc=None):
    from Snippets._host import resolve_doc
    doc, error = resolve_doc(doc)
    if doc is None:
        show_warning(error, title=TITLE)
        return
    win = FinishFloorsWindow(doc, uidoc, _last_source[0])
    win.ShowDialog()
    _last_source[0] = win._source.key
