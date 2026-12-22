# -*- coding: utf-8 -*-
"""
View Manager Dialog
Combines Advanced View Manager and View Template Manager into one manager with staged changes.
"""

import os
import sys
import clr
clr.AddReference('System')
clr.AddReference('PresentationCore')
clr.AddReference('PresentationFramework')
clr.AddReference('WindowsBase')

import System
from System.Windows import (Thickness, GridLength, GridUnitType,
                             WindowState)
from System.Windows.Controls import (RowDefinition, ColumnDefinition, Border,
                                      StackPanel, TextBlock, TextBox, Button,
                                      ComboBox, ComboBoxItem, DataGrid, Orientation,
                                      DataGridTextColumn, ScrollViewer, ContextMenu, MenuItem)
from System.Windows.Media import SolidColorBrush
from System.Collections.ObjectModel import ObservableCollection
from System import Object
from System.ComponentModel import INotifyPropertyChanged, PropertyChangedEventArgs

# CRITICAL: Import WPF Grid BEFORE Revit wildcard import
from System.Windows.Controls import Grid as WPFGrid

from pyrevit import revit, DB, forms
from GUI.WPF_Base import T3WPFWindow, to_items_source
from Autodesk.Revit.DB import (
    FilteredElementCollector, View, ViewType, ElementId,
    BuiltInParameter, ViewDetailLevel, StorageType, Transaction
)

# Import Core/Execution functions
from core.advanced_view_manager import (
    _eid_int,
    EnhancedViewItem,
    build_viewport_map,
    write_xlsx,
    read_xlsx
)

from core.view_template import calculate_viewtemplate_usage
from core.mana_views import (OneUndo, PendingCommit, delete_impact, delete_views,
                             duplicate_views, excel_table, excel_updates, name_swaps,
                             rename_template, rename_together, templates_by_name, write_field)
duplicate_templates = duplicate_views
delete_templates = delete_views

from GUI.RenameDialog import ask_rename

# `revit.doc` / `revit.uidoc` RAISE AttributeError (not return None) when no
# UIDocument is active. At module scope that kills the import outright, so the
# tool dies before it can explain itself. Resolve defensively and let the entry
# point report the real problem.
try:
    doc = revit.doc
except Exception:
    doc = None

# XAML Path
GUI_DIR = os.path.dirname(__file__)
XAML_FILE = os.path.join(GUI_DIR, 'Tools', 'ManaViews.xaml')


from GUI.ProgressPauseMixin import ProgressPauseMixin
from GUI.DataGridColumnFilter import ColumnFilterController
from GUI import GridPendingEdits as _pend
from GUI.T3Dialog import choose, confirm, show_error, show_info, show_warning

# Row fields the grids let the user edit. Each one also needs a `dirty_<field>`
# flag on the row (init_pending creates them) and a CellStyle in the XAML that
# reads it through the cell string bridge (GridPendingEdits.CELL_BRIDGE_PROPERTY),
# or the amber "pending" highlight never appears.
VIEW_EDIT_FIELDS = ("name", "view_template", "scale", "detail_level", "title_on_sheet")
TMPL_EDIT_FIELDS = ("name",)


# =====================================================
# VIEW TEMPLATE ITEM WRAPPER
# =====================================================

try:
    _Reactive = getattr(forms, 'Reactive', object)
except Exception:
    _Reactive = object


class ViewTemplateItem(_Reactive):
    """Wrapper class for View Template with WPF binding support"""
    def __init__(self, view_template):
        self._property_changed_handlers = []
        self._view_template = view_template
        self._is_selected = False
        self._name = view_template.Name
        self._id = _eid_int(view_template.Id)
        
        try:
            self._view_type = str(view_template.ViewType)
        except:
            self._view_type = "Unknown"
            
        try:
            scale_param = view_template.get_Parameter(BuiltInParameter.VIEW_SCALE_PULLDOWN_METRIC)
            if scale_param and scale_param.HasValue:
                self._scale = scale_param.AsValueString()
            else:
                self._scale = "N/A"
        except:
            self._scale = "N/A"
            
        self._usage_count = 0
        self._usage_percentage = 0.0

    @property
    def element(self):
        return self._view_template

    @property
    def view_template(self):
        return self._view_template

    @property
    def id(self):
        return self._id

    @property
    def name(self):
        return self._name
    @name.setter
    def name(self, value):
        if self._name != value:
            self._name = value
            self.OnPropertyChanged("name")

    @property
    def view_type(self):
        return self._view_type

    @property
    def scale(self):
        return self._scale

    @property
    def usage_count(self):
        return self._usage_count
    @usage_count.setter
    def usage_count(self, value):
        if self._usage_count != value:
            self._usage_count = value
            self.OnPropertyChanged("usage_count")

    @property
    def usage_percentage(self):
        return "{:.1f}%".format(self._usage_percentage)
    @usage_percentage.setter
    def usage_percentage(self, value):
        if self._usage_percentage != value:
            self._usage_percentage = value
            self.OnPropertyChanged("usage_percentage")

    @property
    def is_selected(self):
        return self._is_selected
    @is_selected.setter
    def is_selected(self, value):
        if self._is_selected != value:
            self._is_selected = value
            self.OnPropertyChanged("is_selected")

    def add_PropertyChanged(self, handler):
        self._property_changed_handlers.append(handler)

    def remove_PropertyChanged(self, handler):
        self._property_changed_handlers.remove(handler)

    def OnPropertyChanged(self, property_name):
        args = PropertyChangedEventArgs(property_name)
        for handler in self._property_changed_handlers:
            handler(self, args)


# =====================================================
# VIEW MANAGER DIALOG CLASS
# =====================================================

class ViewManagerWindow(T3WPFWindow):

    # ProgressPauseMixin — ManaViews.xaml status-bar progress panel
    PP_PANEL      = "mv_progress_panel"
    PP_BAR        = "mv_pb"
    PP_PAUSE      = "mv_btn_pause"
    PP_STOP       = "mv_btn_stop"
    PP_PAUSE_ICON = "mv_btn_pause_icon"
    PP_PAUSE_TEXT = "mv_btn_pause_label"
    PP_STATUS     = "txt_status_bar"
    PP_STOP_MSG   = u"Stopping… finishing current view"

    def __init__(self):
        T3WPFWindow.__init__(self, XAML_FILE)
        self.doc = revit.doc
        self.uidoc = revit.uidoc

        
        # Data collections
        self.all_views = []
        self.filtered_views = ObservableCollection[Object]()
        self.all_templates_data = []
        self.filtered_templates = ObservableCollection[Object]()
        
        # Chrome controls
        self.btn_minimize.Click += self._minimize
        self.btn_maximize.Click += self._maximize
        self.btn_close.Click += self._close_chrome
        self.Closing += self._on_closing
        
        # Radio Tab navigation
        self.nav_views.Checked += self._on_tab_changed
        self.nav_templates.Checked += self._on_tab_changed
        
        # Bind events: VIEWS Tab
        self.views_search_box.TextChanged += self._on_views_search_changed
        self.views_type_combo.SelectionChanged += self._on_views_filter_changed
        self.views_template_combo.SelectionChanged += self._on_views_filter_changed
        self.views_sheets_combo.SelectionChanged += self._on_views_filter_changed

        # Progress Pause/Stop (ProgressPauseMixin)
        if getattr(self, "mv_btn_pause", None) is not None:
            self.mv_btn_pause.Click += self.pause_resume_clicked
        if getattr(self, "mv_btn_stop", None) is not None:
            self.mv_btn_stop.Click += self.stop_clicked
        
        self.views_excel_btn.Click += self._on_views_excel
        self.views_refresh_btn.Click += self._on_views_refresh
        self.views_rename_btn.Click += self._on_views_batch_rename
        self.views_dup_btn.Click += self._on_views_duplicate
        self.views_del_btn.Click += self._on_views_delete
        
        self.views_apply_btn.Click += self._on_views_apply
        self.views_grid.SelectionChanged += self._on_views_selection_changed
        self.views_grid.CellEditEnding += self._on_views_cell_edit
        self.views_grid.ItemsSource = self.filtered_views
        
        # Bind events: TEMPLATES Tab
        self.tmpl_search_box.TextChanged += self._on_tmpl_search_changed
        self.tmpl_usage_combo.SelectionChanged += self._on_tmpl_filter_changed
        self.tmpl_type_combo.SelectionChanged += self._on_tmpl_filter_changed
        self.tmpl_select_unused_btn.Click += self._on_tmpl_select_unused
        
        self.tmpl_refresh_btn.Click += self._on_tmpl_refresh
        self.tmpl_rename_btn.Click += self._on_tmpl_rename
        self.tmpl_batch_btn.Click += self._on_tmpl_batch_rename
        self.tmpl_dup_btn.Click += self._on_tmpl_duplicate
        self.tmpl_del_btn.Click += self._on_tmpl_delete
        
        self.tmpl_apply_btn.Click += self._on_tmpl_apply
        self.tmpl_grid.SelectionChanged += self._on_tmpl_selection_changed
        self.tmpl_grid.CellEditEnding += self._on_tmpl_cell_edit
        self.tmpl_grid.ItemsSource = self.filtered_templates
        
        # Column filters (nút phễu trên header — GUI/DataGridColumnFilter.py)
        self.views_col_filter = ColumnFilterController(
            self, self.views_grid,
            columns=[("VIEW NAME", "name"),
                     ("TYPE", "view_type"),
                     ("LEVEL", "level_name"),
                     ("VIEW TEMPLATE", "view_template"),
                     ("SCALE 1:", "scale"),
                     ("DETAIL LEVEL", "detail_level"),
                     ("TITLE ON SHEET", "title_on_sheet"),
                     ("SHEET NO.", "sheet_number")],
            source=lambda: self.all_views,
            on_changed=self._apply_views_filters,
            status_setter=self._set_status)

        self.tmpl_col_filter = ColumnFilterController(
            self, self.tmpl_grid,
            columns=[("TEMPLATE NAME", "name"),
                     ("VIEW TYPE", "view_type"),
                     ("SCALE 1:", "scale"),
                     ("USAGE", "usage_count"),
                     ("USAGE %", "usage_percentage")],
            source=lambda: self.all_templates_data,
            on_changed=self._apply_tmpl_filters,
            status_setter=self._set_status)

        # Load combobox data
        self.template_items = self._get_all_templates_names()
        self.col_template.ItemsSource = to_items_source(self.template_items)
        self.col_detail.ItemsSource = to_items_source(["Coarse", "Medium", "Fine"])
        
        # Load initial data
        self._load_views_data()
        self._load_templates_data()
        self._apply_views_filters()
        self._apply_tmpl_filters()

        # Force initial tab content to render: nav_views.IsChecked was already
        # True when the XAML was parsed, so its Checked event fired before this
        # handler was wired above and tab_control.SelectedIndex was never set.
        self.tab_control.SelectedIndex = 0

    def _flush_edits(self):
        from System.Windows.Controls import DataGridEditingUnit
        for name in ['views_grid', 'tmpl_grid']:
            grid = getattr(self, name, None)
            if grid is not None:
                if not grid.CommitEdit(DataGridEditingUnit.Cell, True):
                    return False
                if not grid.CommitEdit(DataGridEditingUnit.Row, True):
                    return False
        return True

    def _on_closing(self, sender, args):
        if getattr(self, "_mana_busy", False):
            args.Cancel = True
            self._set_status("Use Stop to finish the current operation before closing.")
            return
        if not self._flush_edits():
            args.Cancel = True
            return
        count = sum(_pend.pending_count(getattr(self, name, [])) for name in ['all_views', 'all_templates_data'])
        if count:
            args.Cancel = not confirm("Discard {} unapplied changes and close?".format(count),
                                  title="Unapplied changes", ok_text="Discard", cancel_text="Keep Editing", danger=True, owner=self)

    def begin_progress(self, maximum=100, disable=None):
        self._mana_busy = True
        controls = [self.tab_control, self.btn_close]
        controls.extend(disable or [])
        super(ViewManagerWindow, self).begin_progress(maximum, disable=controls)

    def end_progress(self):
        try:
            super(ViewManagerWindow, self).end_progress()
        finally:
            self._mana_busy = False

    def _row_state(self, rows):
        return {str(getattr(row.id, "Value", row.id)):
                (row.is_selected, _pend.pending_of(row)) for row in rows}

    def _restore_state(self, rows, state):
        for row in rows:
            selected, pending = state.get(str(getattr(row.id, "Value", row.id)), (False, {}))
            row.is_selected = selected
            for field, value in pending.items():
                if not _pend.same_text(value, row._mana_original.get(field)):
                    setattr(row, field, value)
                    _pend.stage(row, field, value)

    def _set_status(self, text):
        """Ghi một câu trạng thái ra footer (dùng chung cho cả 2 tab)."""
        try:
            self.txt_status_bar.Text = text
        except Exception:
            pass

    # ── Chrome Event Handlers ────────────────────────────────────
    def _minimize(self, sender, e):
        self.WindowState = WindowState.Minimized

    def _maximize(self, sender, e):
        if self.WindowState == WindowState.Maximized:
            self.WindowState = WindowState.Normal
            self.btn_maximize.ToolTip = "Maximize"
        else:
            self.WindowState = WindowState.Maximized
            self.btn_maximize.ToolTip = "Restore"

    def _close_chrome(self, sender, e):
        self.Close()
        
    def _on_tab_changed(self, sender, e):
        """Toggle active Tab based on RadioButton selection"""
        if not hasattr(self, 'tab_control'):
            return
        if self.nav_views.IsChecked:
            self.tab_control.SelectedIndex = 0
        elif self.nav_templates.IsChecked:
            self.tab_control.SelectedIndex = 1

    # ── VIEWS Tab Logics ──────────────────────────────────────────
    def _load_views_data(self):
        state = self._row_state(self.all_views)
        self.all_views = []
        viewport_map = build_viewport_map(self.doc)
        collector = FilteredElementCollector(self.doc).OfClass(View).WhereElementIsNotElementType()
        for view in collector:
            if view.ViewType in [ViewType.ProjectBrowser, ViewType.SystemBrowser,
                                 ViewType.Undefined, ViewType.Internal, ViewType.DrawingSheet]:
                continue
            if view.IsTemplate:
                continue
            try:
                item = EnhancedViewItem(view, self.doc, viewport_map)
                parameter = view.get_Parameter(BuiltInParameter.VIEW_DESCRIPTION)
                item.title_on_sheet = (parameter.AsString() or "") if parameter else ""
                _pend.init_pending(item, VIEW_EDIT_FIELDS)
                item._mana_original = {field: getattr(item, field) for field in VIEW_EDIT_FIELDS}
                self.all_views.append(item)
            except:
                pass

        self._restore_state(self.all_views, state)
        selected_type = self._get_combo_value(self.views_type_combo, "All Views")
        types = ["All Views"] + sorted({item.view_type for item in self.all_views})
        self.views_type_combo.Items.Clear()
        for value in types:
            self.views_type_combo.Items.Add(value)
        self.views_type_combo.SelectedItem = selected_type if selected_type in types else "All Views"

    def _get_all_templates_names(self):
        templates = ["None"]
        collector = FilteredElementCollector(self.doc).OfClass(View).WhereElementIsNotElementType()
        for view in collector:
            if view.ViewType in [ViewType.ProjectBrowser, ViewType.SystemBrowser,
                                 ViewType.Undefined, ViewType.Internal]:
                continue
            try:
                if view.IsTemplate:
                    templates.append(view.Name)
            except:
                pass
        return templates

    def _get_combo_value(self, combo, default=""):
        if combo and combo.SelectedItem:
            item = combo.SelectedItem
            if hasattr(item, 'Content'):
                return str(item.Content)
            return str(item)
        return default

    def _apply_views_filters(self):
        self.filtered_views.Clear()
        
        type_filter = self._get_combo_value(self.views_type_combo, "All Views")
        template_filter = self._get_combo_value(self.views_template_combo, "All Views")
        sheets_filter = self._get_combo_value(self.views_sheets_combo, "All Views")
        search_text = self.views_search_box.Text.lower() if self.views_search_box.Text else ""

        for view in self._views_sorted():
            if search_text and search_text not in view.name.lower():
                continue
            if type_filter != "All Views" and view.view_type != type_filter:
                continue
            if template_filter == "With Template" and view.view_template == "None":
                continue
            elif template_filter == "Without Template" and view.view_template != "None":
                continue
            if sheets_filter == "On Sheets" and view.on_sheets == 0:
                continue
            elif sheets_filter == "Not On Sheets" and view.on_sheets > 0:
                continue
            # Bộ lọc theo cột (nút phễu trên header)
            if not self.views_col_filter.passes(view):
                continue

            self.filtered_views.Add(view)

        self._update_views_summary()
        self.views_col_filter.refresh_glyphs()

    def _views_sorted(self):
        """Thứ tự mặc định của bảng views: TYPE trước, VIEW NAME sau.

        Bảng luôn dựng theo thứ tự này sau mỗi lần lọc. Muốn sắp khác thì dùng
        hai nút Sort trong popup lọc của cột (click header = mở bộ lọc).
        """
        def key(item):
            return ((item.view_type or u"").lower(), (item.name or u"").lower())
        try:
            return sorted(self.all_views, key=key)
        except Exception:
            return list(self.all_views)

    def _update_views_summary(self):
        self.views_total_text.Text = str(len(self.all_views))
        
        types = set(v.view_type for v in self.all_views)
        self.views_types_text.Text = str(len(types))
        
        filters_active = (self._get_combo_value(self.views_type_combo, "All Views") != "All Views" or
                          self._get_combo_value(self.views_template_combo, "All Views") != "All Views" or
                          self._get_combo_value(self.views_sheets_combo, "All Views") != "All Views" or
                          (self.views_search_box.Text != "") or
                          self.views_col_filter.is_active())
        self.views_filters_text.Text = "Yes" if filters_active else "No"
        
        self.views_selected_text.Text = str(len([v for v in self.filtered_views if v.is_selected]))
        self._update_views_pending()

    def _update_views_pending(self):
        """Footer caption + Apply button state for the staged edits."""
        cells = _pend.pending_count(self.all_views)
        rows = len(_pend.pending_rows(self.all_views))
        try:
            self.views_apply_btn.IsEnabled = cells > 0
            self.views_apply_btn.Content = (
                "Apply Changes" if not cells
                else "Apply {} Change{}".format(cells, "" if cells == 1 else "s"))
        except Exception:
            pass
        if cells:
            self._set_status(
                "{} edited cell{} on {} view{} waiting for Apply — "
                "nothing is written to the model yet.".format(
                    cells, "" if cells == 1 else "s",
                    rows, "" if rows == 1 else "s"))

    def _on_views_search_changed(self, sender, args):
        self._apply_views_filters()

    def _on_views_filter_changed(self, sender, args):
        self._apply_views_filters()

    def _on_views_selection_changed(self, sender, args):
        self.views_selected_text.Text = str(len([v for v in self.filtered_views if v.is_selected]))

    def _on_views_cell_edit(self, sender, args):
        """Stage the edit and paint the cell amber. Apply Changes writes it."""
        self._stage_cell_edit(args, VIEW_EDIT_FIELDS, self.views_grid,
                              self._update_views_summary)

    def _on_tmpl_cell_edit(self, sender, args):
        """Same staging for the TEMPLATE NAME cell on the Templates tab."""
        self._stage_cell_edit(args, TMPL_EDIT_FIELDS, self.tmpl_grid,
                              self._update_tmpl_summary)

    def _stage_cell_edit(self, args, fields, grid, on_changed):
        """Record what was typed without touching the model.

        Dispatch is on the column's BINDING PATH. This used to compare
        `column.Header` against "View Name" while the XAML said "VIEW NAME", so
        no branch ever ran and every inline edit was silently thrown away.
        """
        from System.Windows.Controls import DataGridEditAction
        if args.EditAction == DataGridEditAction.Cancel:
            return
        try:
            item = args.Row.Item
            field = _pend.column_key(args.Column)
            if not field or field not in fields:
                return

            typed = _pend.editor_text(args.EditingElement)
            current = getattr(item, field, None)

            original = item._mana_original.get(field, current)
            if _pend.same_text(typed, original):
                _pend.unstage(item, field)      # typed it back to how it was
            elif field == "name" and not (typed or "").strip():
                # An empty name is the one edit that cannot ever be applied, so
                # it is refused here rather than at Apply time.
                _pend.revert_editor(args.EditingElement, current)
                self._set_status("A name cannot be empty — the cell was left unchanged.")
                return
            else:
                _pend.stage(item, field, typed)

            self._refresh_grid_later(grid)
            on_changed()
        except Exception as e:
            self._set_status("Could not read that edit: {0}".format(str(e)))

    def _refresh_grid_later(self, grid):
        """Redraw the grid once the edit has finished committing.

        The rows carry no INotifyPropertyChanged, so the amber cell style only
        re-reads `dirty_<field>` on a refresh — and calling Refresh() while the
        cell is still committing throws "not allowed during an EditItem
        transaction". Hence the trip through the dispatcher.
        """
        try:
            from System.Windows.Threading import DispatcherPriority
            from System import Action
            self.Dispatcher.BeginInvoke(
                DispatcherPriority.Background, Action(lambda: grid.Items.Refresh()))
        except Exception:
            try:
                grid.Items.Refresh()
            except Exception:
                pass

    def _on_views_excel(self, sender, args):
        if not self._flush_edits():
            return
        from System.Windows.Forms import SaveFileDialog, OpenFileDialog, DialogResult
        
        result = choose("Export the listed views to Excel, or import changes from an Excel file?",
                        ["Export", "Import"], title="Excel", owner=self)
        
        if result == "Export":
            # EXPORT
            sfd = SaveFileDialog()
            sfd.Filter = "Excel Files (*.xlsx)|*.xlsx"
            sfd.FileName = "T3Lab_ViewManager_Export.xlsx"
            if sfd.ShowDialog() == DialogResult.OK:
                try:
                    views_list = list(self.filtered_views)
                    headers, table = excel_table(views_list, _eid_int)
                    write_xlsx(sfd.FileName, headers, table)
                    show_info("Exported {} views to:\n{}\n\nEdit the file and import it here; "
                              "keep the Element ID column.".format(len(table), sfd.FileName),
                              title="Export Successful", owner=self)
                except Exception as ex:
                    show_error("The views were not exported: {}\n\nClose the file if it is open in Excel, "
                               "then try again.".format(ex), owner=self)
                    
        elif result == "Import":
            # IMPORT
            ofd = OpenFileDialog()
            ofd.Filter = "Excel Files (*.xlsx)|*.xlsx"
            if ofd.ShowDialog() == DialogResult.OK:
                try:
                    updates = excel_updates(*read_xlsx(ofd.FileName))
                    if not updates:
                        show_warning("No valid updates found in Excel file.",
                                     title="Import Excel", owner=self)
                        return
                    
                    by_id = {_eid_int(item.id): item for item in self.all_views}
                    staged = missing = 0
                    for view_id, data in updates.items():
                        item = by_id.get(int(view_id))
                        if item is None:
                            missing += 1
                            continue
                        for field in VIEW_EDIT_FIELDS:
                            if field not in data:
                                continue
                            value = data[field]
                            if not _pend.same_text(value, item._mana_original[field]):
                                setattr(item, field, value)
                                _pend.stage(item, field, value)
                                staged += 1
                            else:
                                setattr(item, field, value)
                                _pend.unstage(item, field)
                    self._apply_views_filters()
                    self.views_grid.Items.Refresh()
                    self._set_status("Imported {} edited cells; {} unmatched rows. Review and Apply Changes.".format(staged, missing))
                except Exception as ex:
                    self.end_progress()
                    show_error("Error importing Excel: {}".format(str(ex)), owner=self)

    # ── APPLY: the only place a grid edit reaches the model ──────────────
    # One writer per field, so Apply stays a table lookup rather than a ladder
    # of ifs that has to be kept in step with the columns.
    def _view_writers(self):
        templates = templates_by_name(self.doc)
        return {field: (lambda doc, item, value, field=field:
                        write_field(doc, item, field, value, templates))
                for field in VIEW_EDIT_FIELDS}

    def _apply_name_swaps(self, rows, undo):
        """Write the staged names that wait for each other (A <-> B, A-1 -> A-2 -> ...)
        together; returns how many. If Revit refuses, they stay staged and the one by
        one pass names the culprit."""
        edits = [(item, _pend.pending_of(item)["name"]) for item in rows
                 if "name" in _pend.pending_of(item)]
        picked = [edits[i] for i in name_swaps([(item.element, name) for item, name in edits])]
        if not picked:
            return 0
        try:
            rename_together(self.doc, [(item.element, name) for item, name in picked])
        except PendingCommit:
            undo.pending = True
            raise
        except Exception:
            return 0
        undo.written = True
        for item, name in picked:
            item._mana_original["name"] = name
            _pend.unstage(item, "name")
        return len(picked)

    def _on_views_apply(self, sender, args):
        if not self._flush_edits():
            return
        """Write every staged cell on the Views tab, then clear the amber."""
        rows = _pend.pending_rows(self.all_views)
        if not rows:
            self._set_status("Nothing to apply — no cell has been edited.")
            return

        cells = _pend.pending_count(self.all_views)
        result = confirm("Apply {} edited cell{} to {} view{}?".format(
                cells, "" if cells == 1 else "s",
                len(rows), "" if len(rows) == 1 else "s"),
                         title="Apply Changes", ok_text="Apply", owner=self)
        if not result:
            return

        applied = 0
        stopped = False
        failed = []
        self.begin_progress(len(rows), disable=[sender])
        try:
            with OneUndo(self.doc, "Apply view changes") as undo:
                writers = self._view_writers()
                applied += self._apply_name_swaps(rows, undo)
                for index, item in enumerate(rows):
                    if self.is_cancelled:
                        break
                    if not self.step_progress(index, "Applying {}/{}...".format(index + 1, len(rows))):
                        break
                    for field, value in _pend.pending_of(item).items():
                        writer = writers.get(field)
                        if writer is None:
                            _pend.unstage(item, field)
                            continue
                        try:
                            # Each writer opens its own transaction, so one rejected
                            # cell cannot roll back the cells that already worked.
                            writer(self.doc, item, value)
                            undo.written = True
                            item._mana_original[field] = value
                            _pend.unstage(item, field)
                            applied += 1
                        except Exception as ex:
                            failed.append(u"{} · {}: {}".format(
                                getattr(item, "name", "?"), field,
                                str(ex).split("\n")[0][:60]))
                            if isinstance(ex, PendingCommit):
                                stopped = undo.pending = True
                                break
                    if stopped:
                        break
        except Exception as ex:
            failed.append(u"{}".format(str(ex).split("\n")[0]))
        finally:
            cancelled = self.is_cancelled
            self.end_progress()

        # Re-read the model; refused edits stay staged on top of it.
        self._load_views_data()
        self._load_templates_data()
        self._apply_views_filters()
        self._apply_tmpl_filters()

        summary = "Applied {} cell{}".format(applied, "" if applied == 1 else "s")
        if failed:
            summary += ", {} refused".format(len(failed))
            show_warning("Revit refused these edits. They are not in the model; the cells stay "
                "amber, so correct them or press Apply again to retry:\n\n"
                + "\n".join(failed[:12])
                + ("\n..." if len(failed) > 12 else ""),
                         title="Some edits were refused", owner=self)
        if cancelled:
            summary = "Cancelled — " + summary
        self._set_status(summary + ".")

    def _on_tmpl_apply(self, sender, args):
        if not self._flush_edits():
            return
        """Write every staged TEMPLATE NAME, then clear the amber."""
        rows = _pend.pending_rows(self.all_templates_data)
        if not rows:
            self._set_status("Nothing to apply — no template name has been edited.")
            return

        result = confirm("Rename {} view template{}?".format(
                len(rows), "" if len(rows) == 1 else "s"),
                         title="Apply Changes", ok_text="Rename", owner=self)
        if not result:
            return

        applied = 0
        failed = []
        try:
            with OneUndo(self.doc, "Rename view templates") as undo:
                applied += self._apply_name_swaps(rows, undo)
                for item in rows:
                    new_name = _pend.pending_of(item).get("name")
                    if new_name is None:
                        continue
                    try:
                        rename_template(self.doc, item.element, new_name)
                        undo.written = True
                        item.name = new_name
                        _pend.unstage(item, "name")
                        applied += 1
                    except Exception as ex:
                        failed.append(u"{}: {}".format(item.name, str(ex).split("\n")[0][:60]))
                        if isinstance(ex, PendingCommit):
                            undo.pending = True
                            break
        except Exception as ex:
            failed.append(u"{}".format(str(ex).split("\n")[0]))

        self._load_templates_data()
        self._load_views_data()
        self._apply_tmpl_filters()
        self._apply_views_filters()

        summary = "Renamed {} template{}".format(applied, "" if applied == 1 else "s")
        if failed:
            summary += ", {} refused".format(len(failed))
            show_warning("Revit refused these renames. The cells stay amber, so correct them "
                         "or press Apply again to retry:\n\n" + "\n".join(failed[:12]),
                         title="Some renames were refused", owner=self)
        self._set_status(summary + ".")

    def _selected_rows(self, rows, grid):
        rows = list(rows)
        checked = [item for item in rows if item.is_selected]
        return checked or [item for item in grid.SelectedItems if item in rows]

    def _on_views_refresh(self, sender, args):
        if not self._flush_edits():
            return
        self._load_views_data()
        self._load_templates_data()
        self._apply_views_filters()
        self._apply_tmpl_filters()

    def _on_views_batch_rename(self, sender, args):
        if not self._flush_edits():
            return
        selected = self._selected_rows(self.filtered_views, self.views_grid)
        if not selected:
            show_warning("Please select at least one View to rename.",
                         title="Nothing Selected", owner=self)
            return
            
        if self._stage_batch_rename(selected, self.all_views, "view"):
            self._on_views_refresh(None, None)

    def _stage_batch_rename(self, selected, everything, what):
        """Ask for the new names and stage them like typed edits; True when staged.
        Revit wants a name unique among views of one type."""
        picked = set(id(item) for item in selected)
        names = ask_rename(
            [item.name for item in selected], what, scopes=[item.view_type for item in selected],
            taken=[(item.view_type, item.name) for item in everything if id(item) not in picked],
            owner=self)
        if names is None:
            return False
        for item, name in zip(selected, names):
            item.name = name
            if _pend.same_text(name, item._mana_original["name"]):
                _pend.unstage(item, "name")
            else:
                _pend.stage(item, "name", name)
        return True

    def _on_views_duplicate(self, sender, args):
        if not self._flush_edits():
            return
        selected = self._selected_rows(self.filtered_views, self.views_grid)
        if not selected:
            show_warning("Please select or check at least one View to duplicate.",
                         title="Nothing Selected", owner=self)
            return
            
        result = confirm("Duplicate {} selected view(s)?".format(len(selected)),
                         title="Confirm Duplicate", ok_text="Duplicate", owner=self)
        if result:
            try:
                success_count, error_count = duplicate_views(self.doc, [item.element for item in selected])
                msg = "Duplicated: {}".format(success_count)
                if error_count > 0:
                    msg += "\nFailed: {}".format(error_count)
                show_info(msg, title="Result", owner=self)
                self._on_views_refresh(None, None)
            except Exception as ex:
                show_error("Error: {}".format(str(ex)), owner=self)

    def _on_views_delete(self, sender, args):
        if not self._flush_edits():
            return
        selected = self._selected_rows(self.filtered_views, self.views_grid)
        if not selected:
            show_warning("Please select or check at least one View to delete.",
                         title="Nothing Selected", owner=self)
            return
            
        elements = [item.element for item in selected]
        dependents, placements = delete_impact(self.doc, elements)
        text = "Delete {} selected view(s)?".format(len(selected))
        if dependents:
            text += "\n\n{} dependent view(s) will be deleted too:\n{}".format(
                len(dependents), self._short_list(dependents))
        if placements:
            text += "\n\n{} placement(s) will disappear from sheets:\n{}".format(
                len(placements), self._short_list(placements))
        result = confirm(text, title="Confirm Delete", ok_text="Delete", danger=True, owner=self)
        if result:
            try:
                self._show_deleted(*delete_views(self.doc, elements))
                self._on_views_refresh(None, None)
            except Exception as ex:
                show_error("Error: {}".format(str(ex)), owner=self)

    @staticmethod
    def _short_list(lines, limit=8):
        more = len(lines) - limit
        return "\n".join(lines[:limit]) + ("\n... and {} more".format(more) if more > 0 else "")

    def _show_deleted(self, count, failed):
        text = "Deleted: {}".format(count)
        if failed:
            text += "\n\nNot deleted ({}):\n{}".format(len(failed), self._short_list(failed, 12))
        (show_warning if failed else show_info)(text, title="Result", owner=self)

    # ── TEMPLATES Tab Logics ──────────────────────────────────────
    def _load_templates_data(self):
        state = self._row_state(self.all_templates_data)
        self.all_templates_data = []
        self.tmpl_types = set()
        
        collector = FilteredElementCollector(self.doc).OfClass(View).WhereElementIsNotElementType()
        for vt in collector:
            try:
                if vt.IsTemplate:
                    item = ViewTemplateItem(vt)
                    _pend.init_pending(item, TMPL_EDIT_FIELDS)
                    item._mana_original = {field: getattr(item, field) for field in TMPL_EDIT_FIELDS}
                    self.all_templates_data.append(item)
                    if item.view_type:
                        self.tmpl_types.add(item.view_type)
            except:
                pass
        
        # Calculate template usage (updates items in-place)
        calculate_viewtemplate_usage(self.doc, self.all_templates_data)
        
        self._restore_state(self.all_templates_data, state)
        selected_type = self._get_combo_value(self.tmpl_type_combo, "All View Types")
        types = ["All View Types"] + sorted(self.tmpl_types)
        self.tmpl_type_combo.Items.Clear()
        for value in types:
            self.tmpl_type_combo.Items.Add(value)
        self.tmpl_type_combo.SelectedItem = selected_type if selected_type in types else "All View Types"
        self.template_items = self._get_all_templates_names()
        self.col_template.ItemsSource = to_items_source(self.template_items)

    def _apply_tmpl_filters(self):
        self.filtered_templates.Clear()
        
        usage_filter = self._get_combo_value(self.tmpl_usage_combo, "All Templates")
        type_filter = self._get_combo_value(self.tmpl_type_combo, "All View Types")
        search_text = self.tmpl_search_box.Text.lower() if self.tmpl_search_box.Text else ""

        for item in self._templates_sorted():
            if search_text and search_text not in item.name.lower():
                continue
            if type_filter != "All View Types" and item.view_type != type_filter:
                continue
            if usage_filter == "In Use Only" and item.usage_count == 0:
                continue
            elif usage_filter == "Unused Only" and item.usage_count > 0:
                continue
            # Bộ lọc theo cột (nút phễu trên header)
            if not self.tmpl_col_filter.passes(item):
                continue

            self.filtered_templates.Add(item)

        self._update_tmpl_summary()
        self.tmpl_col_filter.refresh_glyphs()

    def _templates_sorted(self):
        """Thứ tự mặc định của bảng template: VIEW TYPE trước, TEMPLATE NAME sau.

        Bảng luôn dựng theo thứ tự này sau mỗi lần lọc. Muốn sắp khác thì dùng
        hai nút Sort trong popup lọc của cột (click header = mở bộ lọc).
        """
        def key(item):
            return ((item.view_type or u"").lower(), (item.name or u"").lower())
        try:
            return sorted(self.all_templates_data, key=key)
        except Exception:
            return list(self.all_templates_data)

    def _update_tmpl_summary(self):
        self.tmpl_total_text.Text = str(len(self.all_templates_data))
        self.tmpl_selected_text.Text = str(len([t for t in self.filtered_templates if t.is_selected]))

        used = sum(1 for item in self.all_templates_data if item.usage_count > 0)
        unused = len(self.all_templates_data) - used
        self.tmpl_used_text.Text = str(used)
        self.tmpl_unused_text.Text = str(unused)
        self._update_tmpl_pending()

    def _update_tmpl_pending(self):
        cells = _pend.pending_count(self.all_templates_data)
        try:
            self.tmpl_apply_btn.IsEnabled = cells > 0
            self.tmpl_apply_btn.Content = (
                "Apply Changes" if not cells
                else "Apply {} Change{}".format(cells, "" if cells == 1 else "s"))
        except Exception:
            pass
        if cells:
            self._set_status(
                "{} renamed template{} waiting for Apply — nothing is written "
                "to the model yet.".format(cells, "" if cells == 1 else "s"))

    def _on_tmpl_search_changed(self, sender, args):
        self._apply_tmpl_filters()

    def _on_tmpl_filter_changed(self, sender, args):
        self._apply_tmpl_filters()

    def _on_tmpl_select_unused(self, sender, args):
        for item in self.filtered_templates:
            item.is_selected = (item.usage_count == 0)
        self.tmpl_grid.Items.Refresh()
        self.tmpl_selected_text.Text = str(len([t for t in self.filtered_templates if t.is_selected]))

    def _on_tmpl_selection_changed(self, sender, args):
        self.tmpl_selected_text.Text = str(len([t for t in self.filtered_templates if t.is_selected]))

    def _on_tmpl_refresh(self, sender, args):
        if not self._flush_edits():
            return
        self._load_templates_data()
        self._load_views_data()
        self._apply_tmpl_filters()
        self._apply_views_filters()

    def _on_tmpl_rename(self, sender, args):
        if not self._flush_edits():
            return
        selected = self._selected_rows(self.filtered_templates, self.tmpl_grid)
        if len(selected) != 1:
            show_warning("Please select exactly one template to rename.",
                         title="Nothing Selected", owner=self)
            return
            
        item = selected[0]
        new_name = forms.ask_for_string(
            default=item.name,
            prompt="Enter a new name for the View Template:",
            title="Rename View Template"
        )
        if new_name and new_name != item.name:
            try:
                item.name = new_name
                if _pend.same_text(new_name, item._mana_original["name"]):
                    _pend.unstage(item, "name")
                else:
                    _pend.stage(item, "name", new_name)
                self._on_tmpl_refresh(None, None)
            except Exception as e:
                show_error("Error renaming: {}".format(str(e)), owner=self)

    def _on_tmpl_batch_rename(self, sender, args):
        if not self._flush_edits():
            return
        selected = self._selected_rows(self.filtered_templates, self.tmpl_grid)
        if not selected:
            show_warning("Please select at least one template to rename.",
                         title="Nothing Selected", owner=self)
            return
            
        if self._stage_batch_rename(selected, self.all_templates_data, "template"):
            self._on_tmpl_refresh(None, None)

    def _on_tmpl_duplicate(self, sender, args):
        if not self._flush_edits():
            return
        selected = self._selected_rows(self.filtered_templates, self.tmpl_grid)
        if not selected:
            show_warning("Please select or check at least one template to duplicate.",
                         title="Nothing Selected", owner=self)
            return
            
        result = confirm("Duplicate {} selected template(s)?".format(len(selected)),
                         title="Confirm Duplicate", ok_text="Duplicate", owner=self)
        if result:
            try:
                success_count, error_count = duplicate_templates(self.doc, [item.view_template for item in selected])
                msg = "Duplicated: {}".format(success_count)
                if error_count > 0:
                    msg += "\nFailed: {}".format(error_count)
                show_info(msg, title="Result", owner=self)
                self._on_tmpl_refresh(None, None)
            except Exception as ex:
                show_error("Error: {}".format(str(ex)), owner=self)

    def _on_tmpl_delete(self, sender, args):
        if not self._flush_edits():
            return
        selected = self._selected_rows(self.filtered_templates, self.tmpl_grid)
        if not selected:
            show_warning("Please select or check at least one template to delete.",
                         title="Nothing Selected", owner=self)
            return
            
        in_use = [item for item in selected if item.usage_count > 0]
        can_delete = [item for item in selected if item.usage_count == 0]
        
        if in_use:
            msg = "WARNING: {} template(s) are IN USE and CANNOT be deleted:\n\n".format(len(in_use))
            for item in in_use[:5]:
                msg += "  - '{}': used by {} view(s) or view type(s)\n".format(item.name, item.usage_count)
            if len(in_use) > 5:
                msg += "  ... and {} more\n".format(len(in_use) - 5)
            show_warning(msg, title="Templates In Use", owner=self)
            
        if not can_delete:
            show_warning("No deletable templates selected.\nOnly UNUSED templates can be deleted.",
                         title="Nothing Selected", owner=self)
            return
            
        result = confirm("Delete {} unused template(s)?".format(len(can_delete)),
                         title="Confirm Delete", ok_text="Delete", danger=True, owner=self)
        
        if result:
            try:
                templates_to_delete = [item.view_template for item in can_delete]
                self._show_deleted(*delete_templates(self.doc, templates_to_delete))
                self._on_tmpl_refresh(None, None)
            except Exception as ex:
                show_error("Error: {}".format(str(ex)), owner=self)

    # ── Select-all o header cot checkbox ────────────────────────────────
    # toggle_all_rows() nam trong T3WPFWindow: no chay tren grid.Items nen chi
    # dong dang hien thi (sau filter/sort) bi doi, dung nhu nguoi dung thay.

    def select_all_views_grid_clicked(self, sender, e):
        """Header checkbox: chon/bo chon moi dong dang hien thi cua views_grid."""
        self.toggle_all_rows(self.views_grid, "is_selected", sender.IsChecked)
        self._update_views_summary()

    def select_all_tmpl_grid_clicked(self, sender, e):
        """Header checkbox: chon/bo chon moi dong dang hien thi cua tmpl_grid."""
        self.toggle_all_rows(self.tmpl_grid, "is_selected", sender.IsChecked)
        self._update_tmpl_summary()


# =====================================================
# LAUNCHER FUNCTION
# =====================================================

def show_view_manager():
    """Launch the unified View Manager Dialog"""
    try:
        window = ViewManagerWindow()
        window.ShowDialog()
    except Exception as e:
        print("\nFATAL ERROR: {}".format(str(e)))
        import traceback
        try:                     # ScriptIO has no write() under CPython
            traceback.print_exc()
        except Exception:
            pass
        show_error("Error starting View Manager:\n\n{}".format(str(e)))
