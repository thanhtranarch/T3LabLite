# -*- coding: utf-8 -*-
"""
Sheet Manager Dialog
Unified Sheet Manager including sheet lists and re-numbering with staged changes.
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
                                      DataGridTextColumn, ScrollViewer)
from System.Windows.Media import SolidColorBrush
from System.Collections.ObjectModel import ObservableCollection
from System import Object
from System.ComponentModel import INotifyPropertyChanged, PropertyChangedEventArgs

# CRITICAL: Import WPF Grid BEFORE Revit wildcard import
from System.Windows.Controls import Grid as WPFGrid

from pyrevit import revit, DB, forms
from GUI.WPF_Base import T3WPFWindow
from Autodesk.Revit.DB import FilteredElementCollector, ViewSheet, Transaction

from Snippets._compat import eid_value
from Snippets.schedule_data import write_xlsx
from Snippets.xlsx_table import Workbook

# Add Services/SheetManager directory to sys.path so we can import modules
GUI_DIR = os.path.dirname(__file__)
EXT_DIR = os.path.dirname(os.path.dirname(GUI_DIR))
SERVICES_DIR = os.path.join(EXT_DIR, 'lib', 'Services', 'SheetManager')
if SERVICES_DIR not in sys.path:
    sys.path.append(SERVICES_DIR)

# Import Sheet Manager services
try:
    from Services.SheetManager.sheet_core.revit_service import RevitService
    from Services.SheetManager.sheet_core.data_models import ChangeTracker, SheetModel
    from Services.SheetManager.viewsheet_sets_service import ViewSheetSetsService
    from Services.SheetManager.place_views_service import PlaceViewsService
    from Services.SheetManager.custom_parameters_service import CustomParametersService
except Exception as e:
    # Print error in case imports fail
    print("Error importing services: {}".format(e))


# `revit.doc` / `revit.uidoc` RAISE AttributeError (not return None) when no
# UIDocument is active. At module scope that kills the import outright, so the
# tool dies before it can explain itself. Resolve defensively and let the entry
# point report the real problem.
try:
    doc = revit.doc
except Exception:
    doc = None
XAML_FILE = os.path.join(GUI_DIR, 'Tools', 'ManaSheets.xaml')

from GUI.ProgressPauseMixin import ProgressPauseMixin
from GUI.DataGridColumnFilter import ColumnFilterController
from GUI import GridPendingEdits as _pend
from GUI.T3Dialog import choose, confirm, show_error, show_info, show_warning
from core import mana_sheets as _sheets

# Row fields the grid lets the user edit. Each needs a matching `dirty_<field>`
# flag on the row and a CellStyle in ManaSheets.xaml that reads it through the
# cell string bridge (GridPendingEdits.CELL_BRIDGE_PROPERTY), otherwise the amber
# "waiting for Apply" highlight never shows.
SHEET_EDIT_FIELDS = ("sheet_number", "sheet_name", "designed_by",
                     "checked_by", "approved_by", "drawn_by")


# =====================================================
# RENUMBER WRAPPER MODEL
# =====================================================

try:
    _Reactive = getattr(forms, 'Reactive', object)
except Exception:
    _Reactive = object


class RenumberItem(_Reactive):
    """Wrapper class for Sheet Renumber preview grid"""
    def __init__(self, sheet_model):
        self._property_changed_handlers = []
        self.sheet_model = sheet_model
        self.orig_number = sheet_model.element.SheetNumber
        self.name = sheet_model.sheet_name
        self._preview_number = self.orig_number
        self._is_selected = False

    @property
    def preview_number(self):
        return self._preview_number
    @preview_number.setter
    def preview_number(self, value):
        if self._preview_number != value:
            self._preview_number = value
            self.OnPropertyChanged("preview_number")

    @property
    def IsSelected(self):
        return self._is_selected
    @IsSelected.setter
    def IsSelected(self, value):
        if self._is_selected != value:
            self._is_selected = value
            self.OnPropertyChanged("IsSelected")

    def add_PropertyChanged(self, handler):
        if handler not in self._property_changed_handlers:
            self._property_changed_handlers.append(handler)

    def remove_PropertyChanged(self, handler):
        if handler in self._property_changed_handlers:
            self._property_changed_handlers.remove(handler)

    def OnPropertyChanged(self, property_name):
        try:
            if PropertyChangedEventArgs is not None:
                args = PropertyChangedEventArgs(property_name)
                for handler in list(self._property_changed_handlers):
                    try:
                        handler(self, args)
                    except Exception:
                        pass
        except Exception:
            pass


# =====================================================
# MAIN WINDOW CONTROLLER
# =====================================================

class SheetManagerWindow(T3WPFWindow):
    # Checkbox từng dòng nằm trong DataTemplate: không bật cờ này thì
    # sheets_row_checkbox_changed không chạy và bộ đếm SELECTED đứng yên.
    WIRE_TEMPLATED_CLICKS = True

    # ProgressPauseMixin — ManaSheets.xaml status-bar progress panel
    PP_PANEL      = "ms_progress_panel"
    PP_BAR        = "ms_pb"
    PP_PAUSE      = "ms_btn_pause"
    PP_STOP       = "ms_btn_stop"
    PP_PAUSE_ICON = "ms_btn_pause_icon"
    PP_PAUSE_TEXT = "ms_btn_pause_label"
    PP_STATUS     = "txt_status_bar"
    PP_STOP_MSG   = u"Stopping… finishing current sheet"

    def __init__(self):
        T3WPFWindow.__init__(self, XAML_FILE)
        self.doc = revit.doc

        
        # Initialize Core Services
        self.revit_service = RevitService(self.doc)
        self.change_tracker = ChangeTracker()
        
        try:
            self.sheet_sets_service = ViewSheetSetsService(self.doc)
        except:
            self.sheet_sets_service = None
            
        try:
            self.place_views_service = PlaceViewsService(self.doc)
        except:
            self.place_views_service = None
            
        try:
            self.params_service = CustomParametersService(self.doc, __revit__.Application)
        except:
            self.params_service = None

        # Data collection
        self.all_sheets = []
        self.filtered_sheets = ObservableCollection[Object]()
        self.renumber_items = ObservableCollection[Object]()
        
        # Chrome controls
        self.btn_minimize.Click += self._minimize
        self.btn_maximize.Click += self._maximize
        self.btn_close.Click += self._close_chrome
        self.Closing += self._on_closing
        
        # Radio Tab navigation
        self.nav_sheets.Checked += self._on_tab_changed
        self.nav_renumber.Checked += self._on_tab_changed
        
        # Bind events: SHEETS Tab
        self.sheets_search_box.TextChanged += self._on_sheets_search_changed
        self.sheets_filter_combo.SelectionChanged += self._on_sheets_filter_changed

        # Progress Pause/Stop (ProgressPauseMixin)
        if getattr(self, "ms_btn_pause", None) is not None:
            self.ms_btn_pause.Click += self.pause_resume_clicked
        if getattr(self, "ms_btn_stop", None) is not None:
            self.ms_btn_stop.Click += self.stop_clicked

        self.sheets_sets_btn.Click += self._on_sheets_sets
        self.sheets_place_views_btn.Click += self._on_sheets_place_views
        self.sheets_custom_params_btn.Click += self._on_sheets_custom_params
        
        self.sheets_excel_btn.Click += self._on_sheets_excel
        self.sheets_refresh_btn.Click += self._on_sheets_refresh
        self.sheets_apply_btn.Click += self._on_sheets_apply
        
        self.sheets_grid.SelectionChanged += self._on_sheets_selection_changed
        self.sheets_grid.CellEditEnding += self._on_sheets_cell_edit
        self.sheets_grid.ItemsSource = self.filtered_sheets
        
        # Bind events: RENUMBER Tab
        self.renum_refresh_btn.Click += self._on_renum_refresh
        self.renum_preview_btn.Click += self._on_renum_preview
        self.renum_run_btn.Click += self._on_renum_run
        self.renum_grid.ItemsSource = self.renumber_items
        for box in (self.renum_prefix_box, self.renum_start_box,
                    self.renum_step_box, self.renum_suffix_box):
            box.TextChanged += self._on_renum_config_changed

        # Column filters (nút phễu trên header — GUI/DataGridColumnFilter.py).
        # Chỉ gắn cho bảng SHEETS: bảng Renumber là preview của chính danh sách
        # đã lọc ở tab SHEETS, lọc thêm ở đó sẽ làm lệch dải số sinh ra.
        self.sheets_col_filter = ColumnFilterController(
            self, self.sheets_grid,
            columns=[("NUMBER", "sheet_number"),
                     ("SHEET NAME", "sheet_name"),
                     ("DESIGNED BY", "designed_by"),
                     ("CHECKED BY", "checked_by"),
                     ("APPROVED BY", "approved_by"),
                     ("DRAWN BY", "drawn_by")],
            source=lambda: self.all_sheets,
            on_changed=self._apply_sheets_filters,
            status_setter=self._set_status)

        # Load initial data
        self._load_sheets_data()
        self._apply_sheets_filters()
        self._load_renumber_preview_data()

        # Force initial tab content to render: nav_sheets.IsChecked was already
        # True when the XAML was parsed, so its Checked event fired before this
        # handler was wired above and tab_control.SelectedIndex was never set.
        self.tab_control.SelectedIndex = 0

    def _flush_edits(self):
        from System.Windows.Controls import DataGridEditingUnit
        for name in ['sheets_grid']:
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
        count = sum(_pend.pending_count(getattr(self, name, [])) for name in ['all_sheets'])
        if count:
            args.Cancel = not confirm("Discard {} unapplied changes and close?".format(count),
                                  title="Unapplied changes", ok_text="Discard", cancel_text="Keep Editing", danger=True, owner=self)

    def begin_progress(self, maximum=100, disable=None):
        self._mana_busy = True
        controls = [self.tab_control, self.btn_close]
        controls.extend(disable or [])
        super(SheetManagerWindow, self).begin_progress(maximum, disable=controls)

    def end_progress(self):
        try:
            super(SheetManagerWindow, self).end_progress()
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
                setattr(row, field, value)
                _pend.stage(row, field, value)
            if pending:
                self.change_tracker.track_modification(row)

    def _set_status(self, text):
        """Ghi một câu trạng thái ra footer."""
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
        if not hasattr(self, 'tab_control'):
            return
        if self.nav_sheets.IsChecked:
            self.tab_control.SelectedIndex = 0
        elif self.nav_renumber.IsChecked:
            self.tab_control.SelectedIndex = 1
            # Refresh renumber tab data whenever switching to it
            self._load_renumber_preview_data()

    # ── SHEETS Tab Logics ─────────────────────────────────────────
    def _load_sheets_data(self):
        state = self._row_state(self.all_sheets)
        rows = sorted(self.revit_service.get_all_sheets(),
                      key=lambda row: _sheets.natural_key(row.element.SheetNumber))
        for item in rows:
            values = _sheets.sheet_values(item.element)
            for field, value in values.items():
                setattr(item, field, value)
            item.commit_changes()
            _pend.init_pending(item, SHEET_EDIT_FIELDS)
            item._mana_original = values
        self.all_sheets = rows
        self.change_tracker.clear_all()
        self._restore_state(rows, state)
        self._update_sheets_summary()

    def _apply_sheets_filters(self):
        self.filtered_sheets.Clear()
        
        search_text = self.sheets_search_box.Text.lower() if self.sheets_search_box.Text else ""
        filter_index = self.sheets_filter_combo.SelectedIndex
        
        for item in self.all_sheets:
            # Search
            if search_text:
                if search_text not in item.sheet_number.lower() and \
                   search_text not in item.sheet_name.lower():
                    continue
            # Placeholder Filter
            if filter_index == 1: # Placeholder Only
                # Check direct property on element
                if not item.element.IsPlaceholder:
                    continue
            elif filter_index == 2: # Non-Placeholder Only
                if item.element.IsPlaceholder:
                    continue
            # Bộ lọc theo cột (nút phễu trên header)
            if not self.sheets_col_filter.passes(item):
                continue

            self.filtered_sheets.Add(item)

        self._update_sheets_summary()
        self.sheets_col_filter.refresh_glyphs()

    def _update_sheets_summary(self):
        self.sheets_total_text.Text = str(len(self.all_sheets))
        self.sheets_selected_text.Text = str(len([s for s in self.filtered_sheets if s.is_selected]))
        
        categories = set()
        for s in self.all_sheets:
            # Categorization based designed_by or drawn_by if any
            if s.designed_by and s.designed_by != "-":
                categories.add(s.designed_by)
        self.sheets_categories_text.Text = str(len(categories)) if categories else "1"
        
        # Count the amber cells, not the tracked rows: two edits on one sheet is
        # two pending changes to the person looking at the grid.
        pending_cells = _pend.pending_count(self.all_sheets)
        self.sheets_changes_text.Text = str(pending_cells)
        try:
            self.sheets_apply_btn.IsEnabled = pending_cells > 0
        except Exception:
            pass

    def _on_sheets_search_changed(self, sender, args):
        self._apply_sheets_filters()

    def _on_sheets_filter_changed(self, sender, args):
        self._apply_sheets_filters()

    def _on_sheets_selection_changed(self, sender, args):
        self._update_sheets_summary()

    def sheets_row_checkbox_changed(self, sender, args):
        """Click của checkbox từng dòng (template column nên CellEditEnding không
        chạy) — giữ bộ đếm SELECTED cập nhật ngay. Nối qua WIRE_TEMPLATED_CLICKS."""
        self._update_sheets_summary()

    def renum_row_checkbox_changed(self, sender, args):
        """Như trên, cho bảng Renumber. Nối qua WIRE_TEMPLATED_CLICKS."""
        self._update_renum_summary()

    def _on_sheets_cell_edit(self, sender, args):
        """Stage the edit and paint the cell amber. Apply Changes writes it.

        Dispatch is on the column's BINDING PATH. This used to compare
        `column.Header` against "Sheet Number" while the XAML said "NUMBER", so
        no branch ever matched: nothing was tracked, the amber never appeared,
        and Apply kept reporting "No pending changes to apply" however much the
        user had typed.
        """
        from System.Windows.Controls import DataGridEditAction
        if args.EditAction == DataGridEditAction.Cancel:
            return

        try:
            item = args.Row.Item
            field = _pend.column_key(args.Column)
            if not field or field not in SHEET_EDIT_FIELDS:
                return

            typed = _pend.editor_text(args.EditingElement)
            current = getattr(item, field, None)

            original = item._mana_original.get(field, current)
            if _pend.same_text(typed, original):
                _pend.unstage(item, field)      # typed it back to how it was
            elif field in ("sheet_number", "sheet_name") and not (typed or "").strip():
                # Revit refuses both outright, so the cell is bounced here
                # rather than at Apply time when it is buried among the rest.
                _pend.revert_editor(args.EditingElement, current)
                self._set_status(
                    "A sheet number and a sheet name cannot be empty — "
                    "the cell was left unchanged.")
                return
            else:
                _pend.stage(item, field, typed)
                # The binding writes `typed` into the row right after this
                # returns, so the row already carries the new value; the tracker
                # just needs to know the row is dirty for Apply to pick it up.
                self.change_tracker.track_modification(item)

            if not _pend.has_pending(item):
                self._untrack(item)

            self._refresh_sheets_grid_later()
            self._update_sheets_summary()
        except Exception as e:
            self._set_status("Could not read that edit: {}".format(str(e)))

    def _untrack(self, item):
        """Drop a row from the tracker once its last amber cell is gone."""
        try:
            item.check_if_modified()
        except Exception:
            pass
        try:
            self.change_tracker.modified_items.remove(item)
        except Exception:
            pass

    def _refresh_sheets_grid_later(self):
        """Redraw once the edit has finished committing.

        SheetModel carries no INotifyPropertyChanged, so the amber cell style
        only re-reads `dirty_<field>` on a refresh — and calling Refresh() while
        the cell is still committing throws "not allowed during an EditItem
        transaction". Hence the trip through the dispatcher.
        """
        try:
            from System.Windows.Threading import DispatcherPriority
            from System import Action
            self.Dispatcher.BeginInvoke(
                DispatcherPriority.Background,
                Action(lambda: self.sheets_grid.Items.Refresh()))
        except Exception:
            try:
                self.sheets_grid.Items.Refresh()
            except Exception:
                pass

    def _on_sheets_sets(self, sender, args):
        if not self._flush_edits():
            return
        if self.sheet_sets_service:
            try:
                from Services.SheetManager.viewsheet_sets_dialog import ViewSheetSetsDialog
                dialog = ViewSheetSetsDialog(self.doc, self.sheet_sets_service)
                dialog.ShowDialog()
                self._load_sheets_data()
                self._apply_sheets_filters()
            except Exception as e:
                show_error("Error showing ViewSheet Sets dialog:\n{}".format(str(e)), owner=self)

    def _selected_sheet_elements(self):
        """Prefer visible checked rows, falling back to current grid selection."""
        rows = [row for row in self.filtered_sheets if row.is_selected]
        if not rows:
            rows = list(self.sheets_grid.SelectedItems)
        return [row.element for row in rows]

    def _on_sheets_place_views(self, sender, args):
        if not self._flush_edits():
            return
        selected = self._selected_sheet_elements()
        if not selected:
            show_warning("Please select sheets to place views on.",
                         title="No Selection", owner=self)
            return
        if self.place_views_service:
            try:
                from Services.SheetManager.place_views_dialog import PlaceViewsDialog
                dialog = PlaceViewsDialog(self.place_views_service, self.doc, selected)
                dialog.ShowDialog()
                self._load_sheets_data()
                self._apply_sheets_filters()
            except Exception as e:
                show_error("Error showing Place Views dialog:\n{}".format(str(e)), owner=self)

    def _on_sheets_custom_params(self, sender, args):
        if not self._flush_edits():
            return
        selected = self._selected_sheet_elements()
        if not selected:
            show_warning("Please select sheets to edit parameters.",
                         title="No Selection", owner=self)
            return
        if self.params_service:
            try:
                from Services.SheetManager.custom_parameters_dialog import CustomParametersDialog
                dialog = CustomParametersDialog(self.params_service, self.doc, selected)
                dialog.ShowDialog()
                self._load_sheets_data()
                self._apply_sheets_filters()
            except Exception as e:
                show_error("Error showing Custom Parameters dialog:\n{}".format(str(e)), owner=self)

    def _on_sheets_excel(self, sender, args):
        if not self._flush_edits():
            return
        from System.Windows.Forms import SaveFileDialog, OpenFileDialog, DialogResult
        result = choose("Export the listed sheets to Excel, or import changes from an Excel file?",
                        ["Export", "Import"], title="Excel", owner=self)
        if result == "Export":
            sfd = SaveFileDialog()
            sfd.Filter = "Excel Files (*.xlsx)|*.xlsx"
            sfd.FileName = "T3Lab_SheetManager_Export.xlsx"
            if sfd.ShowDialog() == DialogResult.OK:
                self._export_excel(sfd.FileName)
        elif result == "Import":
            ofd = OpenFileDialog()
            ofd.Filter = "Excel Files (*.xlsx)|*.xlsx"
            if ofd.ShowDialog() == DialogResult.OK:
                self._import_excel(ofd.FileName)

    def _export_excel(self, path):
        items = list(self.filtered_sheets)
        try:
            write_xlsx(path, [_sheets.excel_sheet(items, eid_value)])
        except Exception as ex:
            show_error("The sheets were not exported: {}\n\nClose the file if it is open in "
                       "Excel, then try again.".format(ex), owner=self)
            return
        show_info("Exported {} sheet{} to:\n{}\n\nEdit the file and import it here; keep the "
                  "ID column.".format(len(items), "" if len(items) == 1 else "s", path),
                  title="Export Successful", owner=self)

    def _import_excel(self, path):
        """Stage the edited cells like typed ones; Apply Changes writes them."""
        try:
            with Workbook(path) as book:
                updates = _sheets.excel_updates(book.text_rows())
        except Exception as ex:
            show_error("The Excel file could not be read: {}".format(ex), owner=self)
            return
        by_id = {eid_value(s.id): s for s in self.all_sheets}
        by_number = {s._mana_original["sheet_number"]: s for s in self.all_sheets}
        staged = unmatched = 0
        for data in updates:
            # ID first, so the number can be edited; the number for files made by hand.
            item = by_id.get(data.get("id")) or by_number.get(data.get("sheet_number"))
            if item is None:
                unmatched += 1
                continue
            for field in SHEET_EDIT_FIELDS:
                if field not in data:
                    continue
                setattr(item, field, data[field])
                if _pend.same_text(data[field], item._mana_original[field]):
                    _pend.unstage(item, field)
                else:
                    _pend.stage(item, field, data[field])
                    staged += 1
            if _pend.has_pending(item):
                self.change_tracker.track_modification(item)
            else:
                self._untrack(item)
        self._apply_sheets_filters()
        self.sheets_grid.Items.Refresh()
        text = "{} edited cell{} waiting for Apply Changes.".format(staged, "" if staged == 1 else "s")
        if unmatched:
            text += " {} row{} matched no sheet.".format(unmatched, "" if unmatched == 1 else "s")
        (show_info if staged else show_warning)(text, title="Excel Import", owner=self)

    def _on_sheets_refresh(self, sender, args):
        if not self._flush_edits():
            return
        self._load_sheets_data()
        self._apply_sheets_filters()

    def _on_sheets_apply(self, sender, args):
        if not self._flush_edits():
            return
        # Drive off the staged cells, not the tracker alone: the tracker is a
        # row-level flag, while what the user sees waiting on screen is the
        # amber cells. Keeping the two in step is what makes the counter honest.
        staged = _pend.pending_rows(self.all_sheets)
        for item in staged:
            self.change_tracker.track_modification(item)
        if not staged:
            show_info("No pending changes to apply.", title="Apply Changes", owner=self)
            return

        modified = len(staged)
        cells = _pend.pending_count(self.all_sheets)
        msg = "Apply {} edited cell{} on {} sheet{}?".format(
            cells, "" if cells == 1 else "s",
            modified, "" if modified == 1 else "s")

        result = confirm(msg, title="Confirm Changes", ok_text="Apply", owner=self)
        if not result:
            return
        self.begin_progress(len(staged), disable=[sender])
        try:
            success = 0
            errors = []
            results = _sheets.apply_edits(
                self.doc, [(item.element, _pend.pending_of(item)) for item in staged],
                progress=lambda index, total: self.step_progress(
                    index, "Applying sheet {}/{}...".format(index + 1, total)))
            # The core returns only after Revit confirms what was committed.
            for item, (written, reason) in zip(staged, results):
                if reason:
                    errors.append("{}: {}".format(item.sheet_number, reason))
                item._mana_original.update(written)
                for field in written:
                    _pend.unstage(item, field)
                if written and not _pend.has_pending(item):
                    item.commit_changes()
                    self._untrack(item)
                    success += 1
            cancelled = self.is_cancelled
            self._load_sheets_data()
            self._apply_sheets_filters()
            msg = "{}: {}. Pending sheets: {}.".format(
                "Stopped; updated" if cancelled else "Updated", success,
                len(_pend.pending_rows(self.all_sheets)))
            if errors:
                msg += "\nFailed (edits retained):\n" + "\n".join(errors)
            show_info(msg, title="Apply Complete", owner=self)
        except Exception as ex:
            show_error("Error applying changes: {}".format(ex), owner=self)
        finally:
            self.end_progress()

    # ── RENUMBER Tab Logics ───────────────────────────────────────
    def _load_renumber_preview_data(self):
        self.renumber_items.Clear()
        for s in self.filtered_sheets:
            self.renumber_items.Add(RenumberItem(s))
        self._update_renum_summary()

    def _update_renum_summary(self):
        """Metrics strip of the Renumber tab — same frame as the Sheets tab."""
        items = list(self.renumber_items)
        selected = [item for item in items if item.IsSelected]
        self.renum_total_text.Text = str(len(items))
        self.renum_selected_text.Text = str(len(selected))
        self.renum_changes_text.Text = str(sum(
            1 for item in selected if item.preview_number != item.orig_number))
        self.renum_first_text.Text = self._renum_first_number()

    def _renum_first_number(self):
        """Number the first selected sheet will get, or '-' while START AT is invalid."""
        try:
            start = _sheets.number_text(self.renum_start_box.Text, 0)
        except (TypeError, ValueError):
            return "-"
        return u"{}{}{}".format(self.renum_prefix_box.Text or "", start,
                                self.renum_suffix_box.Text or "")

    def _renum_selected(self):
        """Ticked rows in the order the grid shows them (the user can sort it)."""
        return [item for item in self.renum_grid.Items if getattr(item, 'IsSelected', False)]

    def _on_renum_config_changed(self, sender, args):
        self._update_renum_summary()

    def _on_renum_refresh(self, sender, args):
        if not self._flush_edits():
            return
        self._load_sheets_data()
        self._apply_sheets_filters()
        self._load_renumber_preview_data()

    def _on_renum_preview(self, sender, args):
        if not self._flush_edits():
            return False
        selected = self._renum_selected()
        if not selected:
            show_warning("Please select sheets in the preview grid first.",
                         title="Nothing Selected", owner=self)
            return False
        try:
            step = int(self.renum_step_box.Text)
            prefix = self.renum_prefix_box.Text or ""
            suffix = self.renum_suffix_box.Text or ""
            pairs = _sheets.validate_renumber(self.doc, [
                (item.sheet_model.element, "{}{}{}".format(
                    prefix, _sheets.number_text(self.renum_start_box.Text, index * step), suffix))
                for index, item in enumerate(selected)])
        except (ValueError, TypeError) as ex:
            show_error("Invalid renumber preview: {}".format(ex), owner=self)
            return False
        # Publish only a completely validated plan; Run never uses stale values.
        for item, (_, number) in zip(selected, pairs):
            item.preview_number = number
        self.renum_grid.Items.Refresh()
        self._update_renum_summary()
        return True

    def _on_renum_run(self, sender, args):
        if not self._on_renum_preview(None, None):
            return
        selected = self._renum_selected()
        pairs = [(item.sheet_model.element, item.preview_number) for item in selected]
        result = confirm("Renumber {} selected sheet(s), in the order shown?\n\n"
                         "First: {} -> {}\nLast: {} -> {}".format(
                             len(selected), selected[0].orig_number, selected[0].preview_number,
                             selected[-1].orig_number, selected[-1].preview_number),
                         title="Confirm Renumber", ok_text="Renumber", owner=self)
        if not result:
            return
        self.begin_progress(len(pairs) * 2, disable=[sender])
        try:
            def progress(index, total):
                return self.step_progress(index, "Renumbering {}/{}...".format(index, total))
            count = _sheets.renumber_sheets(self.doc, pairs, progress=progress)
        except Exception as ex:
            show_error("Renumber did not complete: {}".format(ex), owner=self)
        else:
            # Reload committed values, retaining all independent staged edits.
            self._on_renum_refresh(None, None)
            show_info("Renumbered successfully: {}".format(count),
                      title="Renumber Complete", owner=self)
        finally:
            self.end_progress()

    # ── Select-all o header cot checkbox ────────────────────────────────
    # toggle_all_rows() nam trong T3WPFWindow: no chay tren grid.Items nen chi
    # dong dang hien thi (sau filter/sort) bi doi, dung nhu nguoi dung thay.

    def select_all_sheets_grid_clicked(self, sender, e):
        """Header checkbox: chon/bo chon moi dong dang hien thi cua sheets_grid."""
        self.toggle_all_rows(self.sheets_grid, "is_selected", sender.IsChecked)
        self._update_sheets_summary()

    def select_all_renum_grid_clicked(self, sender, e):
        """Header checkbox: chon/bo chon moi dong dang hien thi cua renum_grid."""
        self.toggle_all_rows(self.renum_grid, "IsSelected", sender.IsChecked)
        self._update_renum_summary()


# =====================================================
# LAUNCHER FUNCTION
# =====================================================

def show_sheet_manager():
    """Launch the unified Sheet Manager Dialog"""
    try:
        window = SheetManagerWindow()
        window.ShowDialog()
    except Exception as e:
        print("\nFATAL ERROR: {}".format(str(e)))
        import traceback
        try:                     # ScriptIO has no write() under CPython
            traceback.print_exc()
        except Exception:
            pass
        show_error("Error starting Sheet Manager:\n\n{}".format(str(e)))
