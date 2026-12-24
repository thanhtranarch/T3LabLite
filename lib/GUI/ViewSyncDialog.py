# -*- coding: utf-8 -*-
"""View Sync: copy one view's grids and levels (Datums) or its crop region (Crop)
to other views.

One window, two modes. A mode says which views fit, what the source view holds
and how one target is written; the window owns the view list, the confirm, the
progress and the undo step. The sync_views AI tool (core/tools/view_sync.py)
shares the same Snippets. Test: lite_guard/test_view_sync.py.
"""
import os

from pyrevit import revit
from Autodesk.Revit import DB
import System.Windows

from GUI.T3Dialog import confirm, show_error, show_info, show_warning
from GUI.WPF_Base import T3WPFWindow, to_items_source
from Services.workset_naming import natural_sort_key
from Snippets import crop_sync, datum_sync
from Snippets._compat import committed, disposing, eid_value, short_error
from Snippets._units import MM_PER_FT, project_length_unit

XAML_FILE = os.path.join(os.path.dirname(__file__), "Tools", "ViewSync.xaml")
TITLE = "View Sync"
ALL_TYPES = "All View Types"


def plural(n, word):
    return "{} {}{}".format(n, word, "" if n == 1 else "s")


class ViewItem(object):
    """A row of the target list."""

    def __init__(self, view, is_selected=False):
        self.view = view
        self.key = eid_value(view.Id)
        self.name = view.Name
        self.view_type = str(view.ViewType)
        number = view.get_Parameter(DB.BuiltInParameter.VIEWPORT_SHEET_NUMBER)
        self.sheet_info = (number.AsString() if number else None) or "-"
        self._is_selected = bool(is_selected)

    @property
    def is_selected(self):
        # A real bool: the bridge TextBlock renders "True"/"False", and
        # sync_header_checkbox() reads bool(row.is_selected).
        return self._is_selected

    @is_selected.setter
    def is_selected(self, value):
        self._is_selected = (value.lower() == "true") if isinstance(value, str) else bool(value)


class DatumMode(object):
    """Grids and levels: 2D extents, bubbles, leaders."""

    key = "datums"
    action = "Sync Datums"
    replaces = "The extents now set in those views are replaced."
    not_a_source = "is not a plan, elevation or section"
    same_type_first = False
    notes = ()                      # [text]: what the last run left as it was

    def accepts(self, view):
        return datum_sync.datum_kind(view) is not None

    def fits(self, source, target):
        return datum_sync.datum_kind(source) == datum_sync.datum_kind(target)

    def read(self, doc, source):
        levels = {}
        if datum_sync.is_elevation_or_section(source):
            levels = datum_sync.get_view_levels_data(doc, source)
        return {"grids": datum_sync.get_view_grids_data(doc, source), "levels": levels,
                "vertical": datum_sync.is_elevation_or_section(source)}

    def describe(self, data, unit):
        return "{} · {}".format(plural(len(data["grids"]), "grid"),
                                plural(len(data["levels"]), "level")), ""

    def options(self, win, data):
        return {"grids": bool(win.chk_sync_grids.IsChecked),
                "levels": data["vertical"] and bool(win.chk_sync_levels.IsChecked),
                "bubbles": bool(win.chk_sync_bubbles.IsChecked),
                "leaders": bool(win.chk_sync_leaders.IsChecked)}

    def problem(self, data, opts):
        if not opts["grids"] and not opts["levels"]:
            return "Nothing to sync. Tick Grids, Levels or both."
        if not any(data[kind] for kind in ("grids", "levels") if opts[kind]):
            return "The source view shows no {} to copy. Choose another source view.".format(
                self.what(opts))
        return None

    def what(self, opts):
        return " and ".join(kind for kind in ("grids", "levels") if opts[kind])

    def apply(self, doc, target, data, opts):
        """{'grid updates': n, 'level updates': n} of one target view."""
        problems = []
        flags = dict(sync_extents=True, sync_bubbles=opts["bubbles"], sync_leaders=opts["leaders"],
                     problems=problems)
        grids = levels = 0
        if opts["grids"] and data["grids"]:
            grids = datum_sync.sync_grids_to_view(doc, target, data["grids"], **flags)
        if opts["levels"] and data["levels"]:
            levels = datum_sync.sync_levels_to_view(doc, target, data["levels"], **flags)
        self.notes += ["{}: {}".format(target.Name, p) for p in problems]
        return {"grid update": grids, "level update": levels}


class CropMode(object):
    """Crop region: shape, on/off, visibility, annotation crop."""

    key = "crop"
    action = "Apply Crop"
    replaces = "The crop regions now set in those views are replaced."
    not_a_source = "has no crop region"
    same_type_first = True          # any view type fits: start on the source's own
    notes = ()

    def accepts(self, view):
        return crop_sync.has_crop_region(view)

    def fits(self, source, target):
        return True

    def read(self, doc, source):
        return crop_sync.get_view_crop_data(source)

    def describe(self, data, unit):
        if data is None:
            return "No crop region", ""
        size = "Size unknown"
        if data.width > 0:
            size = "{} × {}".format(unit.show(data.width / MM_PER_FT),
                                    unit.show(data.height / MM_PER_FT))
        return ("Custom shape" if data.is_shaped else "Rectangular"), size

    def options(self, win, data):
        return {"shape": bool(win.chk_apply_shape.IsChecked),
                "active": bool(win.chk_set_active.IsChecked),
                "visible": bool(win.chk_set_visible.IsChecked),
                "annotation": bool(win.chk_sync_annotation.IsChecked)}

    def problem(self, data, opts):
        if data is None:
            return "The source view has no crop region to copy. Choose another source view."
        if not any(opts.values()):
            return "Nothing to sync. Tick at least one crop option."
        return None

    def what(self, opts):
        return "crop region"

    def apply(self, doc, target, data, opts):
        done = crop_sync.sync_crop_to_view(
            doc, target, data, apply_shape=opts["shape"], set_active=opts["active"],
            set_visible=opts["visible"], sync_annotation_crop=opts["annotation"])
        return {"crop update": 1 if done else 0}


def all_views(doc):
    views = [v for v in DB.FilteredElementCollector(doc).OfClass(DB.View)
             .WhereElementIsNotElementType() if not v.IsTemplate]
    return sorted(views, key=lambda v: (str(v.ViewType), natural_sort_key(v.Name)))


def run_sync(doc, mode, targets, data, opts, step=None):
    """Write every target in one undo step.

    Returns (views done, {what: count}, [failure text]). step(index, view) may
    return False to stop: the views already written stay. A view that fails is
    rolled back alone.
    """
    done, counts, failures = 0, {}, []
    with disposing(DB.TransactionGroup(doc, "T3Lab: " + mode.action)) as group:
        group.Start()
        for index, view in enumerate(targets):
            if step is not None and step(index, view) is False:
                break
            try:
                with disposing(DB.Transaction(doc, mode.action)) as t:
                    t.Start()
                    result = mode.apply(doc, view, data, opts)
                    if not committed(t):
                        raise RuntimeError("Revit rolled the change back")
            except Exception as ex:
                failures.append("{}: {}".format(view.Name, short_error(ex)))
                continue
            for what, n in result.items():
                counts[what] = counts.get(what, 0) + n
            if any(result.values()):
                done += 1
            else:
                failures.append("{}: nothing to change in this view".format(view.Name))
        if done:
            group.Assimilate()
        else:
            group.RollBack()
    return done, counts, failures


class ViewSyncDialog(T3WPFWindow):
    # The row checkbox's Click= lives in a DataTemplate; without this flag it
    # is never wired and the status line ignores row clicks.
    WIRE_TEMPLATED_CLICKS = True
    PP_STOP_MSG = "Stopping… finishing the current view"

    _loading = True         # XAML loading already fires Checked / SelectionChanged

    def __init__(self, doc=None, mode="datums"):
        T3WPFWindow.__init__(self, XAML_FILE)
        self._doc = doc or revit.doc
        self._unit = project_length_unit(self._doc)
        self._views = all_views(self._doc)
        self._modes = {m.key: m for m in (DatumMode(), CropMode())}
        self._mode = self._modes[mode]
        self._source = self._doc.ActiveView
        self._data = None
        self._sources = []
        self._items = []
        self._shown = []
        (self.chip_crop if mode == "crop" else self.chip_datums).IsChecked = True
        self._loading = False
        self._load_mode()

    # ── data ─────────────────────────────────────────────────────────────────
    def _load_mode(self):
        """Fill the window for the current mode; the source view stays if it fits."""
        mode = self._mode
        datums = mode.key == "datums"
        show, hide = System.Windows.Visibility.Visible, System.Windows.Visibility.Collapsed
        self.pnl_datum_options.Visibility = show if datums else hide
        self.pnl_crop_options.Visibility = hide if datums else show
        self.btn_sync.Content = mode.action

        self._sources = [v for v in self._views if mode.accepts(v)]
        index = self._index_of(self._source)
        if index < 0 and self._sources:
            index = 0
        self._loading = True
        try:
            self.cmb_source_view.Items.Clear()
            for v in self._sources:
                self.cmb_source_view.Items.Add("[{}] {}".format(v.ViewType, v.Name))
            self.cmb_source_view.SelectedIndex = index
        finally:
            self._loading = False
        self._load_source(self._sources[index] if index >= 0 else None)

    def _index_of(self, view):
        key = eid_value(view.Id) if view is not None else None
        return next((i for i, v in enumerate(self._sources) if eid_value(v.Id) == key), -1)

    def _load_source(self, view):
        """Read what the source holds and list the views it can go to."""
        if view is not None:
            self._source = view
        self._data = self._mode.read(self._doc, view) if view is not None else None
        line1, line2 = "", ""
        if view is not None:
            line1, line2 = self._mode.describe(self._data, self._unit)
        self.lbl_source_view_type.Text = str(view.ViewType) if view is not None else "-"
        self.lbl_source_data.Text = line1 or "No view can be used as a source"
        self.lbl_source_size.Text = line2
        vertical = bool(self._mode.key == "datums" and self._data and self._data["vertical"])
        self.chk_sync_levels.IsEnabled = vertical
        self.chk_sync_levels.IsChecked = vertical

        ticked = set(item.key for item in self._items if item.is_selected)
        self._items = []
        if view is not None:
            own = eid_value(view.Id)
            self._items = [ViewItem(v, eid_value(v.Id) in ticked) for v in self._sources
                           if eid_value(v.Id) != own and self._mode.fits(view, v)]
        types = sorted(set(item.view_type for item in self._items))
        self._loading = True
        try:
            self.cmb_type_filter.Items.Clear()
            for name in [ALL_TYPES] + types:
                self.cmb_type_filter.Items.Add(name)
            wanted = str(view.ViewType) if view is not None else ""
            self.cmb_type_filter.SelectedIndex = (
                types.index(wanted) + 1 if self._mode.same_type_first and wanted in types else 0)
        finally:
            self._loading = False
        self._apply_filters()

    def _apply_filters(self):
        text = (self.txt_search.Text or "").strip().lower()
        kind = str(self.cmb_type_filter.SelectedItem or ALL_TYPES)
        self._shown = [item for item in self._items
                       if text in item.name.lower() and kind in (ALL_TYPES, item.view_type)]
        self.dg_views.ItemsSource = to_items_source(self._shown)
        self._update_status()

    def _picked(self):
        return [item.view for item in self._items if item.is_selected]

    def _update_status(self):
        self.sync_header_checkbox(self.chk_all_dg_views, self.dg_views, "is_selected")
        picked = len(self._picked())
        hidden = picked - sum(1 for item in self._shown if item.is_selected)
        text = "Selected {} of {}".format(picked, plural(len(self._items), "view"))
        if hidden:
            text += " · {} hidden by the filter".format(hidden)
        self.status_text.Text = text

    # ── handlers ─────────────────────────────────────────────────────────────
    def mode_checked(self, sender, args):
        if self._loading:
            return
        mode = self._modes["crop" if self.chip_crop.IsChecked else "datums"]
        if mode is not self._mode:
            self._mode = mode
            self._load_mode()

    def source_view_changed(self, sender, args):
        index = self.cmb_source_view.SelectedIndex
        if not self._loading and 0 <= index < len(self._sources):
            self._load_source(self._sources[index])

    def use_active_view_clicked(self, sender, args):
        view = self._doc.ActiveView
        index = self._index_of(view)
        if index < 0:
            show_warning("The active view '{}' {}. Choose the source view from the list.".format(
                view.Name, self._mode.not_a_source), title=TITLE, owner=self)
            return
        self.cmb_source_view.SelectedIndex = index

    def filter_changed(self, sender, args):
        if not self._loading:
            self._apply_filters()

    def select_all_dg_views_clicked(self, sender, args):
        self.toggle_all_rows(self.dg_views, "is_selected", sender.IsChecked)
        self._update_status()

    def row_checkbox_clicked(self, sender, args):
        # The checkbox bridge has already written the tick into the row:
        # toggling here again would undo the click.
        self._update_status()

    def sync_button_clicked(self, sender, args):
        mode, source, data = self._mode, self._source, self._data
        targets = self._picked()
        if not targets:
            show_warning("No target view is ticked. Tick at least one view in the list.",
                         title=TITLE, owner=self)
            return
        opts = mode.options(self, data)
        problem = mode.problem(data, opts)
        if problem:
            show_warning(problem, title=TITLE, owner=self)
            return
        views = plural(len(targets), "view")
        if not confirm("Match the {} of {} to '{}'?".format(mode.what(opts), views, source.Name),
                       title=TITLE, ok_text="Sync " + views,
                       details=mode.replaces + " One Ctrl+Z undoes the whole run.", owner=self):
            return

        self.begin_progress(len(targets), disable=[
            self.btn_sync, self.dg_views, self.cmb_source_view, self.chip_datums, self.chip_crop])

        def step(index, view):
            return self.step_progress(index, "Syncing {} / {} · {}".format(
                index + 1, len(targets), view.Name))

        try:
            mode.notes = []
            done, counts, failures = run_sync(self._doc, mode, targets, data, opts, step)
            stopped = self.is_cancelled
        except Exception as ex:
            # Disposing the open group rolled every view back.
            show_error("Nothing was changed: the sync stopped on an error.", title=TITLE,
                       details=short_error(ex), owner=self)
            return
        finally:
            self.end_progress()

        message = "{} {} of {} from '{}'.".format(
            "Stopped: synced" if stopped else "Synced", done, views, source.Name)
        details = [", ".join(plural(n, what) for what, n in sorted(counts.items()) if n)]
        if failures:
            details += ["Not synced:"] + ["- " + f for f in failures[:20]]
            if len(failures) > 20:
                details.append("... and {} more".format(len(failures) - 20))
        if mode.notes:
            details += ["Left as they were:"] + ["- " + n for n in mode.notes[:20]]
            if len(mode.notes) > 20:
                details.append("... and {} more".format(len(mode.notes) - 20))
        show = show_warning if failures or stopped or mode.notes else show_info
        show(message, title=TITLE, details="\n".join(d for d in details if d), owner=self)
        if done and not failures and not stopped and not mode.notes:
            self.Close()
        else:
            self._update_status()

    # ── window chrome ────────────────────────────────────────────────────────
    def minimize_button_clicked(self, sender, args):
        self.WindowState = System.Windows.WindowState.Minimized

    def maximize_button_clicked(self, sender, args):
        maximized = System.Windows.WindowState.Maximized
        self.WindowState = (System.Windows.WindowState.Normal
                            if self.WindowState == maximized else maximized)

    def close_button_clicked(self, sender, args):
        self.Close()


_last_mode = ["datums"]         # the window opens where it was left, for this Revit session


def show_view_sync(doc=None):
    from Snippets._host import resolve_doc
    doc, error = resolve_doc(doc)
    if doc is None:
        show_warning(error, title=TITLE)
        return
    win = ViewSyncDialog(doc, _last_mode[0])
    win.ShowDialog()
    _last_mode[0] = win._mode.key
