# -*- coding: utf-8 -*-
import os
import clr
clr.AddReference('System')
clr.AddReference('PresentationCore')
clr.AddReference('PresentationFramework')
clr.AddReference('WindowsBase')
clr.AddReference('System.Windows.Forms')

from System.Collections.ObjectModel import ObservableCollection
from System import Object
from System.Windows import WindowState, Visibility
from System.Windows.Controls import DataGridEditAction, DataGridEditingUnit
from System.Windows.Media import VisualTreeHelper
from System.Windows.Forms import OpenFileDialog, DialogResult

from pyrevit import DB
from GUI.WPF_Base import T3WPFWindow
from GUI.T3Dialog import show_info, show_warning
from Services.workset_naming import natural_sort_key
from Snippets._compat import committed, disposing, eid_value
from Snippets._host import resolve_doc, get_revit_version


RESOLUTION_MAP = {0: 150, 1: 300, 2: 600}

_XAML = os.path.join(os.path.dirname(__file__), 'Tools', 'PDFImport.xaml')

_MODE_SEQUENTIAL = 0   # page N → view N
_MODE_ALL_IN_ONE = 1   # all pages → single view, placed in a horizontal strip

_GAP_FT = 0.15         # gap between images in all-in-one mode (feet, ~46 mm)
_FALLBACK_W_FT = 1.5   # fallback image width when Width property unavailable

_MAX_PAGES = 300       # hard cap for the all-in-one page loop

# Revit version gates for the image/PDF API used here:
#   2020 — ImageTypeOptions(path, useRelativePath, ImageTypeSource),
#          ImageType.Create(doc, options), ImageTypeOptions.PageNumber
#   2021 — ImageTypeOptions.Resolution, ImageType.Width / WidthInPixels
# Verified identical from Revit 2023 through Revit 2026 (RevitAPI.xml).
_MIN_VERSION_PDF   = 2020
_MIN_VERSION_DPI   = 2021

# Mapping of supported 2D view types to display labels
_VIEW_TYPE_MAP = {}
for _attr, _label in [
    ('FloorPlan', "Floor Plan"),
    ('CeilingPlan', "Ceiling Plan"),
    ('EngineeringPlan', "Structural Plan"),
    ('AreaPlan', "Area Plan"),
    ('DraftingView', "Drafting"),
    ('Elevation', "Elevation"),
    ('Section', "Section"),
    ('Detail', "Detail"),
    ('Legend', "Legend"),
]:
    _vt = getattr(DB.ViewType, _attr, None)
    if _vt is not None:
        _VIEW_TYPE_MAP[_vt] = _label


def make_image_type_options(pdf_path, resolution, page_num, version):
    """Build ImageTypeOptions, setting only the properties this Revit exposes."""
    if version and version < _MIN_VERSION_PDF:
        raise RuntimeError(
            u"PDF import needs Revit {} or newer (this is Revit {}).".format(
                _MIN_VERSION_PDF, version))

    options = DB.ImageTypeOptions(pdf_path, False, DB.ImageTypeSource.Import)

    # Resolution only exists from Revit 2021; on older builds the PDF is
    # rasterised at Revit's default dpi instead of failing the whole import.
    if (not version or version >= _MIN_VERSION_DPI) and hasattr(options, 'Resolution'):
        options.Resolution = resolution
    options.PageNumber = page_num
    return options


def image_width_ft(img_type, resolution):
    """Horizontal size of an ImageType in feet, with a pixel-based fallback.

    ImageType.Width (Revit 2021+) is in internal units (feet). When it is
    missing or non-positive, derive it from WidthInPixels / dpi so all-in-one
    placement still spaces pages correctly instead of stacking them.
    """
    try:
        w = float(getattr(img_type, 'Width', 0) or 0)
        if w > 0:
            return w
    except Exception:
        pass
    try:
        px  = float(getattr(img_type, 'WidthInPixels', 0) or 0)
        dpi = float(resolution or 0) or 300.0
        if px > 0:
            return px / dpi / 12.0      # pixels → inches → feet
    except Exception:
        pass
    return _FALLBACK_W_FT


class ViewItem(object):
    """One row in the view grid.

    A Python row cannot notify WPF, so the dialog refreshes the grid after a
    toggle. Selection changes go through the IsSelected *setter* (on_toggle),
    which only fires on a user toggle, never when a virtualized row is realized
    while scrolling.
    """

    def __init__(self, name, type_label, view_id, on_toggle=None):
        self.Name        = name
        self.Type        = type_label
        self.view_id     = view_id
        self.PageNumber  = 0      # PDF page number assigned to this view (0 = none)
        self.is_manual   = False  # True when user has hand-set the page number
        self._is_selected  = False
        self._page_display = u"–"  # string shown in the PAGE column (user-editable)
        self._on_toggle    = on_toggle

    @property
    def IsSelected(self):
        return self._is_selected

    @IsSelected.setter
    def IsSelected(self, value):
        value = bool(value)
        if value == self._is_selected:
            return
        self._is_selected = value
        if self._on_toggle is not None:
            self._on_toggle(self)

    @property
    def PageDisplay(self):
        return self._page_display

    @PageDisplay.setter
    def PageDisplay(self, value):
        if value == self._page_display:
            return
        self._page_display = value

    def set_page(self, n):
        self.PageNumber  = n if n else 0
        self.PageDisplay = str(n) if n else u"–"


class PDFImportDialog(T3WPFWindow):

    PP_STATUS = "txt_status"

    def __init__(self):
        self._pdf_path  = None
        self._all_items = []
        self._items     = []
        self._loading   = False
        self._oc        = None   # ObservableCollection bound once, updated in-place
        self._mode      = _MODE_SEQUENTIAL

        # Resolve the target document and the Revit release ONCE, here — every
        # later step reuses them.
        self._doc, self._doc_err = resolve_doc()
        self._version           = get_revit_version(self._doc)

        T3WPFWindow.__init__(self, _XAML)

        # Bind the persistent ObservableCollection and populate the grid
        # SYNCHRONOUSLY here — inside __init__, before ShowDialog(), while the
        # window has not yet rendered. This mirrors the proven pattern used by
        # every other working DataGrid dialog (ManaViews / ManaContains /
        # ManaSheets): load data in __init__, mutate one bound OC in place.
        self._oc = ObservableCollection[Object]()
        self.grid_views.ItemsSource = self._oc
        self.grid_views.PreparingCellForEdit += self.page_edit_started
        try:
            self._load_views()
        except Exception as ex:
            try:
                self.pnl_loading.Visibility = Visibility.Collapsed
                self.txt_status.Text = u"Could not load views: {}".format(ex)
            except Exception:
                pass

    # ── Data ──────────────────────────────────────────────────────────────────

    def _load_views(self):
        items = []
        load_error = None
        doc = self._doc
        if doc is None:
            # No document — bail out before the collector, which would throw
            # 'The input argument "document" ... is null' instead of telling
            # the user what to actually do about it.
            self.pnl_loading.Visibility = Visibility.Collapsed
            self._all_items = []
            self._refresh_list()
            self.txt_status.Text = self._doc_err or u"No active Revit document."
            return

        seen_ids = set()
        try:
            # 1. Sheets (ViewSheet)
            try:
                sheet_col = DB.FilteredElementCollector(doc).OfClass(DB.ViewSheet).WhereElementIsNotElementType()
                for s in sheet_col:
                    try:
                        if getattr(s, 'IsTemplate', False):
                            continue
                        sheet_num = getattr(s, 'SheetNumber', None)
                        if not sheet_num:
                            p = s.get_Parameter(DB.BuiltInParameter.SHEET_NUMBER)
                            sheet_num = p.AsString() if p else ""
                        sheet_name = getattr(s, 'Name', None) or ""
                        if sheet_num and sheet_name:
                            display_name = u"{} - {}".format(sheet_num, sheet_name)
                        else:
                            display_name = sheet_num or sheet_name or u"Unnamed Sheet"

                        items.append(ViewItem(display_name, "Sheet", s.Id, self._on_item_toggle))
                        seen_ids.add(s.Id)
                    except Exception:
                        pass
            except Exception as ex_sheet:
                load_error = str(ex_sheet)

            # 2. 2D Views (Floor, Ceiling, Structural, Area, Drafting, Elevation, Section, Detail, Legend)
            try:
                view_col = DB.FilteredElementCollector(doc).OfClass(DB.View).WhereElementIsNotElementType()
                for v in view_col:
                    try:
                        if v.Id in seen_ids:
                            continue
                        if getattr(v, 'IsTemplate', False):
                            continue
                        if isinstance(v, DB.ViewSheet):
                            continue
                        vt = getattr(v, 'ViewType', None)
                        type_label = _VIEW_TYPE_MAP.get(vt)
                        if not type_label:
                            continue
                        items.append(ViewItem(v.Name or u"Unnamed", type_label, v.Id, self._on_item_toggle))
                        seen_ids.add(v.Id)
                    except Exception:
                        pass
            except Exception as ex_view:
                if not load_error:
                    load_error = str(ex_view)

        except Exception as ex:
            load_error = str(ex)
        finally:
            self.pnl_loading.Visibility = Visibility.Collapsed

        items.sort(key=lambda x: natural_sort_key(x.Name))
        try:                        # start with the open view, not the whole model
            active = eid_value(doc.ActiveView.Id)
            for item in items:
                item._is_selected = (eid_value(item.view_id) == active)
        except Exception:
            pass
        self._all_items = items
        self._refresh_list()
        if load_error and not items:
            self.txt_status.Text = u"Could not read views/sheets (Revit {}): {}".format(
                self._version or u"?", load_error)

    def _refresh_list(self):
        q = self.txt_search.Text.strip().lower() if self.txt_search.Text else ""
        filter_idx = self.cmb_filter.SelectedIndex if hasattr(self, 'cmb_filter') and self.cmb_filter else 0

        result = []
        for i in self._all_items:
            # Search query matching Name or Type
            if q and (q not in i.Name.lower() and q not in i.Type.lower()):
                continue

            # Category filter (dropdown)
            if filter_idx == 1:       # Sheets only
                if i.Type != "Sheet":
                    continue
            elif filter_idx == 2:     # Views only
                if i.Type == "Sheet":
                    continue
            elif filter_idx == 3:     # Drafting views only
                if i.Type != "Drafting":
                    continue
            elif filter_idx == 4:     # Floor & Ceiling plans only
                if i.Type not in ("Floor Plan", "Ceiling Plan"):
                    continue

            result.append(i)

        if self.cmb_sort.SelectedIndex == 1:
            result.sort(key=lambda i: (i.Type, natural_sort_key(i.Name)))
        else:
            result.sort(key=lambda i: natural_sort_key(i.Name))

        self._items = result
        self._assign_pages()

        # _loading suppresses per-item toggle callbacks during the bulk rebuild
        # (defensive — adding items doesn't call the IsSelected setter, but
        # keep the guard for parity with the other bulk operations).
        self._loading = True
        self._oc.Clear()
        for item in self._items:
            self._oc.Add(item)
        self._loading = False

        if hasattr(self, 'txt_empty') and self.txt_empty:
            self.txt_empty.Visibility = Visibility.Visible if not result else Visibility.Collapsed

        self._update_status()

    def _on_item_toggle(self, item):
        """Called from ViewItem.IsSelected setter on a genuine user toggle.

        Virtualization-safe: the setter only runs on the binding's
        source-write direction (user click), never when a recycled row is
        realized during scroll — so recomputing here can't be triggered by
        scrolling. Bulk operations set self._loading to route their single
        recompute through _update_status/_assign_pages directly instead.
        """
        if self._loading:
            return
        if self._mode == _MODE_ALL_IN_ONE:
            # Single-select: checking one clears the others.
            if item.IsSelected:
                self._loading = True
                try:
                    for other in self._all_items:
                        if other is not item:
                            other.IsSelected = False
                finally:
                    self._loading = False
            self._update_status()
        else:
            self._assign_pages()
            self._update_status()
        self._repaint()

    def _repaint(self):
        """Redraw ticks and page numbers. An open cell editor blocks Refresh()."""
        try:
            self.grid_views.CommitEdit(DataGridEditingUnit.Row, True)
            self.grid_views.Items.Refresh()
        except Exception:
            pass

    def _assign_pages(self):
        """Assign sequential page numbers to selected views.

        Views the user has hand-edited (is_manual=True) keep their value.
        Unselected views always show '–' regardless of manual state.
        """
        auto_page = 1
        for item in self._items:
            if item.IsSelected:
                item.set_page(item.PageNumber if item.is_manual else auto_page)
                auto_page += 1
            else:
                # Deselected: always clear display; keep PageNumber for restore
                item.PageDisplay = u"–"

    def _update_status(self):
        total    = len(self._items)
        selected = [i for i in self._items if i.IsSelected]
        n_sel    = len(selected)

        self.txt_view_count.Text     = u"{} views / sheets".format(total)
        self.txt_selected_count.Text = u"{} selected".format(n_sel)
        self.btn_import.IsEnabled    = bool(self._doc and self._pdf_path and n_sel > 0)

        if self._doc is None:
            # Keep the actionable "no document" message on screen — a search or
            # sort must not overwrite it with a generic prompt.
            self.txt_status.Text = self._doc_err or u"No active Revit document."
        elif not self._pdf_path:
            self.txt_status.Text = u"Select a PDF file and choose target views or sheets"
        elif n_sel == 0:
            self.txt_status.Text = u"Select at least one target view or sheet"
        elif self._mode == _MODE_ALL_IN_ONE:
            self.txt_status.Text = u"All PDF pages → '{}'".format(selected[0].Name)
        else:
            self.txt_status.Text = u"Ready — {} page(s) will be imported".format(n_sel)

    def _set_ui_busy(self, busy):
        enabled = not busy
        self.rb_sequential.IsEnabled     = enabled
        self.rb_all_in_one.IsEnabled     = enabled
        self.btn_browse.IsEnabled        = enabled
        self.cmb_resolution.IsEnabled    = enabled
        if hasattr(self, 'cmb_filter') and self.cmb_filter:
            self.cmb_filter.IsEnabled    = enabled
        self.cmb_sort.IsEnabled          = enabled
        self.txt_search.IsEnabled        = enabled
        self.chk_all_grid_views.IsEnabled = enabled and self._mode == _MODE_SEQUENTIAL
        if enabled:
            self.btn_import.IsEnabled = bool(
                self._pdf_path and any(i.IsSelected for i in self._items))
        else:
            self.btn_import.IsEnabled = False

    # ── Events ────────────────────────────────────────────────────────────────

    def mode_changed(self, sender, args):
        # Guard: rb_sequential has IsChecked="True" in XAML, so this handler
        # fires during T3WPFWindow.__init__(XAML parse) — before _oc is
        # created a few lines later. Bail out until the grid is populated.
        if self._oc is None:
            return

        self._mode = (_MODE_SEQUENTIAL
                      if self.rb_sequential.IsChecked
                      else _MODE_ALL_IN_ONE)

        # Show PAGE column only in sequential mode
        page_col = self.grid_views.Columns[1]
        page_col.Visibility = (Visibility.Visible
                               if self._mode == _MODE_SEQUENTIAL
                               else Visibility.Collapsed)

        # One page takes one view, so there is nothing to select all of.
        self.chk_all_grid_views.IsEnabled = (self._mode == _MODE_SEQUENTIAL)

        if self._mode == _MODE_ALL_IN_ONE:
            # Enforce single-select: keep only the first currently-selected view.
            first = next((i for i in self._items if i.IsSelected), None)
            self._loading = True
            for item in self._all_items:
                item.IsSelected = (item is first)
            self._loading = False
        else:
            self._assign_pages()

        self._update_status()
        self._repaint()

    def browse_pdf_clicked(self, sender, args):
        dlg = OpenFileDialog()
        dlg.Title       = "Select PDF File"
        dlg.Filter      = "PDF files (*.pdf)|*.pdf"
        dlg.Multiselect = False
        if dlg.ShowDialog() != DialogResult.OK:
            return
        self._pdf_path = dlg.FileName
        fname    = os.path.basename(self._pdf_path)
        size_kb  = os.path.getsize(self._pdf_path) / 1024.0
        size_str = (u"{:.0f} KB".format(size_kb) if size_kb < 1024
                    else u"{:.1f} MB".format(size_kb / 1024.0))
        self.txt_pdf_path.Text        = fname
        self.txt_filename.Text        = fname
        self.txt_file_size.Text       = u"PDF · {}".format(size_str)
        self.pnl_file_info.Visibility = Visibility.Visible
        self._update_status()

    def filter_changed(self, sender, args):
        if self._oc is None or not self._all_items:
            return
        self._refresh_list()

    def sort_changed(self, sender, args):
        if self._all_items:
            self._refresh_list()

    def search_changed(self, sender, args):
        if self._all_items:
            self._refresh_list()

    # Selection changes are handled by _on_item_toggle (routed from the
    # ViewItem.IsSelected setter), not a XAML CheckBox event — see ViewItem.

    @staticmethod
    def _page_box(element):
        """The TextBox of the PAGE cell: a template column hands back its presenter."""
        try:
            element.ApplyTemplate()
            return VisualTreeHelper.GetChild(element, 0)
        except Exception:
            return None

    def page_edit_started(self, sender, args):
        box = self._page_box(args.EditingElement)
        if box is not None:
            try:
                box.Focus()
                box.SelectAll()
            except Exception:
                pass

    def cell_edit_ending(self, sender, args):
        """Validate a manual page-number edit in the PAGE column (index 1)."""
        # Identify which column was edited
        try:
            col_idx = list(self.grid_views.Columns).index(args.Column)
        except ValueError:
            return
        if col_idx != 1:
            return
        if args.EditAction != DataGridEditAction.Commit:
            return

        item = args.Row.Item
        if not isinstance(item, ViewItem):
            return
        tb = self._page_box(args.EditingElement)
        if tb is None:
            return

        raw = u"{}".format(tb.Text or u"").strip()
        if raw == item.PageDisplay:
            return
        try:
            val = int(raw)
        except ValueError:
            val = 0
        if val < 1:
            # nothing is written back (Explicit binding): the cell shows the old page
            self.txt_status.Text = u"Page must be a whole number, 1 or more."
            return
        item.PageNumber = val
        item.is_manual  = True
        if item.IsSelected:
            item.set_page(val)
        self._update_status()

    def import_clicked(self, sender, args):
        selected = [i for i in self._items if i.IsSelected]
        if not selected:
            show_warning(u"No views or sheets selected.", title="PDF Import", owner=self)
            return

        # Re-resolve in case the user switched project tabs while the dialog
        # was open; fall back to the document the views were listed from.
        doc, doc_err = resolve_doc()
        if doc is None:
            doc = self._doc
        if doc is None:
            show_warning(doc_err or self._doc_err or u"No active Revit document.",
                         title="PDF Import", owner=self)
            return

        if self._version and self._version < _MIN_VERSION_PDF:
            show_warning(u"PDF import requires Revit {} or newer.\n"
                u"This session is running Revit {}.".format(
                    _MIN_VERSION_PDF, self._version),
                         title="PDF Import", owner=self)
            return

        resolution = RESOLUTION_MAP.get(self.cmb_resolution.SelectedIndex, 300)
        self._page_count = None     # read from the PDF only when an import fails

        self._set_ui_busy(True)
        # The page count of an "all pages" import is unknown until it ends.
        self.begin_progress(len(selected) if self._mode == _MODE_SEQUENTIAL else 1)

        # One group: one Undo removes the whole import, whatever the page count.
        with disposing(DB.TransactionGroup(doc, "T3Lab - PDF Import")) as group:
            group.Start()
            if self._mode == _MODE_ALL_IN_ONE:
                imported, errors = self._do_import_all_in_one(
                    selected[0], resolution, doc)
                total = imported + len(errors)
            else:
                imported, errors, total = self._do_import_sequential(
                    selected, resolution, doc)
            if imported:
                group.Assimilate()

        stopped = self.is_cancelled
        self.end_progress()
        self._set_ui_busy(False)

        if stopped:
            show_warning(u"Stopped. {} page(s) imported; they stay in the model.".format(imported),
                         title=u"PDF Import", details=u"\n".join(errors) or None, owner=self)
        elif errors:
            show_warning(u"Imported {} of {} page(s).\n\nErrors:\n{}".format(
                    imported, total, u"\n".join(errors)),
                         title=u"PDF Import — Partial", owner=self)
        else:
            show_info(u"Done! {} page(s) imported successfully.".format(imported),
                      title="PDF Import", owner=self)
        self.Close()

    def _do_import_sequential(self, selected, resolution, doc):
        """Sequential mode: each selected view receives the PDF page in item.PageNumber."""
        imported = 0
        errors   = []
        total    = len(selected)
        for index, item in enumerate(selected):
            page_num = item.PageNumber if item.PageNumber > 0 else 1
            if not self.step_progress(index, u"Page {} → {}".format(page_num, item.Name)):
                break
            try:
                with disposing(DB.Transaction(doc, "PDF Import")) as t:
                    t.Start()
                    view      = doc.GetElement(item.view_id)
                    options   = make_image_type_options(
                        self._pdf_path, resolution, page_num, self._version)
                    img_type  = DB.ImageType.Create(doc, options)
                    placement = DB.ImagePlacementOptions()
                    placement.Location = DB.XYZ.Zero
                    DB.ImageInstance.Create(doc, view, img_type.Id, placement)
                    if not committed(t):
                        raise RuntimeError(u"Revit rolled this page back.")
                imported += 1
            except Exception as ex:
                errors.append(
                    u"Page {} → '{}': {}".format(page_num, item.Name, str(ex)))

        return imported, errors, total

    def _past_last_page(self, page_num):
        if self._page_count is None:
            from Intelligence.knowledge.pdf_text import page_count
            self._page_count = page_count(self._pdf_path)
        return 0 < self._page_count < page_num

    def _do_import_all_in_one(self, target_item, resolution, doc):
        """All-in-one mode: import every PDF page into one view, left-to-right strip.

        Uses ImageType.Width (internal feet) to calculate placement offsets so
        pages sit side-by-side without overlapping.
        """
        imported = 0
        errors   = []
        x_offset = 0.0
        page_num = 1

        view = doc.GetElement(target_item.view_id)

        while page_num <= _MAX_PAGES:
            past_end = False
            if not self.step_progress(0, u"Importing page {}".format(page_num)):
                break
            try:
                with disposing(DB.Transaction(
                        doc, u"PDF Import — page {}".format(page_num))) as t:
                    t.Start()
                    options  = make_image_type_options(
                        self._pdf_path, resolution, page_num, self._version)
                    img_type = DB.ImageType.Create(doc, options)

                    # End-of-PDF detection that needs neither an English error
                    # message nor a specific Revit release: ImageType.PageNumber
                    # reports the page Revit actually used. When a build clamps
                    # to the last page instead of raising, this catches it —
                    # otherwise that page would be re-imported forever.
                    actual = getattr(img_type, 'PageNumber', page_num)
                    if actual and int(actual) != page_num:
                        past_end = True     # leaving the block rolls the type back
                    else:
                        img_w     = image_width_ft(img_type, resolution)
                        placement = DB.ImagePlacementOptions()
                        placement.Location = DB.XYZ(x_offset, 0, 0)
                        DB.ImageInstance.Create(doc, view, img_type.Id, placement)
                        if not committed(t):
                            raise RuntimeError(u"Revit rolled this page back.")

                        x_offset += img_w + _GAP_FT
                        imported += 1
                        page_num += 1

                if past_end:
                    break

            except Exception as ex:
                msg = str(ex)
                # Asking for a page after the last one is the normal end. The
                # message is only a fallback: it is translated on localized Revit.
                if self._past_last_page(page_num) or \
                        "PageNumber" in msg or "does not contain" in msg:
                    break
                errors.append(u"Page {}: {}".format(page_num, msg[:120]))
                break  # unexpected error — stop

        if page_num > _MAX_PAGES:
            errors.append(
                u"Stopped at the {}-page safety limit.".format(_MAX_PAGES))

        return imported, errors

    # ── Chrome ────────────────────────────────────────────────────────────────

    def minimize_button_clicked(self, sender, args):
        self.WindowState = WindowState.Minimized

    def maximize_button_clicked(self, sender, args):
        self.WindowState = (WindowState.Normal if self.WindowState == WindowState.Maximized
                            else WindowState.Maximized)

    def close_button_clicked(self, sender, args):
        self.Close()

    # ── Select-all o header cot checkbox ────────────────────────────────
    # toggle_all_rows() nam trong T3WPFWindow: no chay tren grid.Items nen chi
    # dong dang hien thi (sau filter/sort) bi doi, dung nhu nguoi dung thay.

    def select_all_grid_views_clicked(self, sender, e):
        """Header checkbox: chon/bo chon moi dong dang hien thi cua grid_views."""
        self._loading = True            # one recount at the end, not one per row
        try:
            self.toggle_all_rows(self.grid_views, "IsSelected", sender.IsChecked)
        finally:
            self._loading = False
        self._assign_pages()
        self._update_status()
        self._repaint()


def show_pdf_import():
    PDFImportDialog().ShowDialog()
