# -*- coding: utf-8 -*-
"""Text to Element Dialog — transfers text note content to element parameters
via bounding-box spatial intersection in the active view.

Author: Tran Tien Thanh
"""

import os
import sys
import clr
clr.AddReference('PresentationFramework')
clr.AddReference('PresentationCore')
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')

from GUI.T3Dialog import confirm, show_info, show_warning
from GUI.WPF_Base import T3WPFWindow, to_items_source
from Services.workset_naming import natural_sort_key
from Snippets import param_values
from Snippets._compat import committed, eid_value
from Snippets._picking import pick_element_ids
from Snippets._units import project_length_unit

from Autodesk.Revit.DB import (
    FilteredElementCollector, BuiltInCategory, BuiltInParameter,
    TextNote, Transaction, ElementId, XYZ
)
from Autodesk.Revit.UI.Selection import ISelectionFilter

import System
import System.Windows


# =============================================================================
# CONFIGURATION
# =============================================================================

TARGET_CATEGORIES = [
    ("Walls", BuiltInCategory.OST_Walls),
    ("Floors", BuiltInCategory.OST_Floors),
    ("Ceilings", BuiltInCategory.OST_Ceilings),
    ("Roofs", BuiltInCategory.OST_Roofs),
    ("Rooms", BuiltInCategory.OST_Rooms),
    ("Areas", BuiltInCategory.OST_Areas),
    ("Doors", BuiltInCategory.OST_Doors),
    ("Windows", BuiltInCategory.OST_Windows),
    ("Furniture", BuiltInCategory.OST_Furniture),
    ("Generic Models", BuiltInCategory.OST_GenericModel),
    ("Columns", BuiltInCategory.OST_Columns),
    ("Structural Columns", BuiltInCategory.OST_StructuralColumns),
    ("Structural Framing", BuiltInCategory.OST_StructuralFraming),
    ("Mechanical Equipment", BuiltInCategory.OST_MechanicalEquipment),
    ("Plumbing Fixtures", BuiltInCategory.OST_PlumbingFixtures),
    ("Casework", BuiltInCategory.OST_Casework),
    ("Detail Items", BuiltInCategory.OST_DetailComponents),
]


# =============================================================================
# DATA MODELS
# =============================================================================

class PreviewRow(object):
    """Data row for DataGrid binding."""
    def __init__(self, text_content, element_name, element_id):
        self.TextContent = text_content
        self.ElementName = element_name
        self.ElementId = str(element_id)


class _CategoryItem(object):
    """Wrapper to display category names in ComboBox."""
    def __init__(self, name, bic):
        self.Name = name
        self.Bic = bic

    def __str__(self):
        return self.Name


# =============================================================================
# SELECTION FILTER
# =============================================================================

from Snippets._compat import clr_namespace   # per-load .NET type name (CLAUDE.md rule 5)
class TextNoteSelectionFilter(ISelectionFilter):
    __namespace__ = clr_namespace('TextToElement')
    """ISelectionFilter that only allows TextNote elements."""
    def AllowElement(self, element):
        return isinstance(element, TextNote)

    def AllowReference(self, reference, position):
        return False


# =============================================================================
# DIALOG CLASS
# =============================================================================

class TextToElementDialog(T3WPFWindow):
    """WPF dialog controller for Text to Element."""
    AI_TOOL = "TextToElement"


    def __init__(self, revit_obj):
        self._app = revit_obj
        self._doc = revit_obj.ActiveUIDocument.Document
        self._uidoc = revit_obj.ActiveUIDocument
        self._text_notes = []
        self._transfer_list = []  # list of (text_content, element, param_name)
        # Read per window: the module stays loaded across projects.
        self._unit = project_length_unit(self._doc)

        xaml_path = os.path.join(
            os.path.dirname(__file__), 'Tools', 'TextToElement.xaml'
        )
        T3WPFWindow.__init__(self, xaml_path)

        # Wire up window chrome handlers
        self.btn_minimize.Click += self._on_minimize
        self.btn_maximize.Click += self._on_maximize
        self.btn_close_chrome.Click += self._on_close

        # Wire up control handlers
        self.btn_preview.Click += self._on_find_intersections
        self.btn_run.Click += self._on_run
        self.cmb_category.SelectionChanged += self._on_category_changed
        self.cmb_parameter.SelectionChanged += self._clear_preview
        self.txt_tolerance.TextChanged += self._clear_preview
        self.rb_from_view.Checked += self._on_source_mode_changed
        self.rb_pick_items.Checked += self._on_source_mode_changed

        if hasattr(self, "btn_ai_detect_target"):
            self.btn_ai_detect_target.Click += self._on_ai_detect_target

        self._apply_units()
        self._populate_categories()
        self._update_source_info()
        self._init_ai_mode()

    # -------------------------------------------------------------------------
    # Window chrome
    # -------------------------------------------------------------------------

    def _on_minimize(self, sender, args):
        self.WindowState = System.Windows.WindowState.Minimized  # noqa

    def _on_maximize(self, sender, args):
        if self.WindowState == System.Windows.WindowState.Maximized:
            self.WindowState = System.Windows.WindowState.Normal
        else:
            self.WindowState = System.Windows.WindowState.Maximized

    def _on_close(self, sender, args):
        self.Close()

    # -------------------------------------------------------------------------
    # Initialisation helpers
    # -------------------------------------------------------------------------

    def _apply_units(self):
        """Tolerance unit and default (150 mm) in the project's length unit.
        It is a model distance: bounding boxes are compared in model space."""
        self.lbl_tolerance_unit.Text = self._unit.tag
        self.txt_tolerance.Text = self._unit.default_text(150)

    def _populate_categories(self):
        """Populate the category ComboBox from TARGET_CATEGORIES."""
        self.cmb_category.Items.Clear()
        for name, bic in TARGET_CATEGORIES:
            item = _CategoryItem(name, bic)
            self.cmb_category.Items.Add(item)

    def _update_source_info(self):
        """Refresh the source info label based on current radio selection."""
        if self.rb_from_view.IsChecked:
            try:
                view = self._doc.ActiveView
                collector = FilteredElementCollector(self._doc, view.Id)\
                    .OfClass(TextNote)\
                    .ToElements()
                count = len(list(collector))
                self.txt_source_info.Text = "{} text note(s) found in active view".format(count)
            except Exception as ex:
                self.txt_source_info.Text = "Could not count text notes: {}".format(str(ex))
        else:
            self.txt_source_info.Text = "Click 'Find Intersections' to pick text notes"

    def _init_ai_mode(self):
        self.init_ai_badge()

    def _on_ai_detect_target(self, sender, args):
        """Analyze sample text notes from the active view and recommend target category and parameter."""
        if not self.ai_require():
            return

        try:
            view = self._doc.ActiveView
            collector = FilteredElementCollector(self._doc, view.Id).OfClass(TextNote).ToElements()
            samples = []
            for tn in list(collector)[:20]:
                txt = tn.Text.strip()
                if txt and len(txt) > 1 and txt not in samples:
                    samples.append(txt)
        except Exception as ex:
            samples = []

        if not samples:
            show_info("No text notes in the active view to analyze. Open a view that shows them.",
                      title="Text to Element", owner=self)
            return

        self.txt_status.Text = "AI analyzing {} sample text notes in view...".format(len(samples))
        btn = getattr(self, "btn_ai_detect_target", None)

        def _restore_btn():
            self.ai_busy(btn, False)

        self.ai_busy(btn, True)

        system_prompt = (
            "You are an expert Autodesk Revit BIM specialist. "
            "Given sample text note annotations from an architectural or engineering drawing view, "
            "recommend the most likely Revit target category from: "
            "['Walls', 'Floors', 'Doors', 'Windows', 'Rooms', 'Structural Framing', 'Structural Columns', "
            "'Mechanical Equipment', 'Plumbing Fixtures', 'Generic Models', 'Detail Items'] "
            "and the target parameter name (e.g. 'Comments', 'Description', 'Mark', 'Type Mark'). "
            "Return JSON: {\"category\": \"<CategoryName>\", \"parameter\": \"<ParamName>\", \"confidence\": 0.0-1.0, \"reasoning\": \"<1-sentence explanation>\"}."
        )
        prompt = (
            "Sample text annotations in active view:\n{}\n\n"
            "Identify the target Revit category and parameter for these text annotations."
        ).format("\n".join("- " + s for s in samples[:15]))

        def _worker():
            return self.ai_bridge.ask_json(prompt, system_prompt=system_prompt)

        def _on_success(result):
            try:
                if not result or not isinstance(result, dict) or "category" not in result:
                    self.txt_status.Text = "AI analysis completed: No confident target match."
                    return

                cat_name = result.get("category", "")
                param_name = result.get("parameter", "")
                confidence = result.get("confidence", 0.0)
                reasoning = result.get("reasoning", "")

                matched_cat = False
                for item in self.cmb_category.Items:
                    if str(item).lower() == str(cat_name).lower():
                        self.cmb_category.SelectedItem = item
                        matched_cat = True
                        break

                if matched_cat and param_name:
                    for p in self.cmb_parameter.Items:
                        if str(p).lower() == str(param_name).lower():
                            self.cmb_parameter.SelectedItem = p
                            break

                try:
                    conf_pct = float(confidence) * 100
                except:
                    conf_pct = 90.0
                self.txt_status.Text = "AI suggested: {} -> {} ({:.0f}% - {})".format(
                    cat_name, param_name, conf_pct, reasoning
                )
            finally:
                _restore_btn()

        def _on_error(err):
            _restore_btn()
            self.txt_status.Text = "AI detection error: {}".format(err)

        self.run_ai_async(_worker, on_success=_on_success, on_error=_on_error)

    # -------------------------------------------------------------------------
    # Event handlers
    # -------------------------------------------------------------------------

    def _on_source_mode_changed(self, sender, args):
        self._clear_preview()
        self._update_source_info()

    def _clear_preview(self, sender=None, args=None):
        """The pairs found belong to the inputs they were found with."""
        if not self._transfer_list:
            return
        self._transfer_list = []
        self.dg_preview.ItemsSource = to_items_source([])
        self.btn_run.IsEnabled = False
        self.txt_content_status.Text = "Inputs changed. Click Find Intersections again."

    def _on_category_changed(self, sender, args):
        """When category changes, load parameters from sampled elements."""
        self._clear_preview()
        item = self.cmb_category.SelectedItem
        if item is None:
            self.cmb_parameter.IsEnabled = False
            self.cmb_parameter.Items.Clear()
            self.txt_param_hint.Text = "Select a category first"
            return

        self.txt_status.Text = "Loading parameters for {}...".format(item.Name)
        try:
            view = self._doc.ActiveView
            elements = self._get_elements_for_category(item.Bic, view)
            if not elements:
                self.cmb_parameter.IsEnabled = False
                self.cmb_parameter.Items.Clear()
                self.txt_param_hint.Text = "No {} found in active view".format(item.Name)
                self.txt_status.Text = "No elements found for selected category"
                return

            params = param_values.names(elements, writable=True, text_only=True)
            self.cmb_parameter.Items.Clear()
            for p in params:
                self.cmb_parameter.Items.Add(p)

            if params:
                self.cmb_parameter.IsEnabled = True
                self.txt_param_hint.Text = "{} writable text parameter(s) found".format(len(params))
                self.txt_status.Text = "Category loaded — {} element(s) found".format(len(elements))
            else:
                self.cmb_parameter.IsEnabled = False
                self.txt_param_hint.Text = "No writable text parameters found for this category"
                self.txt_status.Text = "No writable text parameters found"
        except Exception as ex:
            self.txt_param_hint.Text = "Error loading parameters"
            self.txt_status.Text = "Error: {}".format(str(ex))

    def _on_find_intersections(self, sender, args):
        """Collect text notes, find intersecting elements, populate preview grid."""
        # Validate category and parameter selection
        cat_item = self.cmb_category.SelectedItem
        if cat_item is None:
            self._set_status("Select a target category first")
            return

        param_name = self.cmb_parameter.SelectedItem
        if param_name is None:
            self._set_status("Select a target parameter first")
            return

        # Get tolerance — a bad value stops here, before any picking
        try:
            tolerance_feet = self._get_tolerance_feet()
        except ValueError as ex:
            msg = "Tolerance: {}".format(ex)
            self._set_status(msg)
            self.txt_content_status.Text = msg
            return

        # Collect text notes
        if self.rb_pick_items.IsChecked:
            self.request_pick(
                lambda: self._pick_and_find(cat_item, param_name, tolerance_feet))
            return
        text_notes = self._get_text_notes_from_view()
        if not text_notes:
            self._set_status("No text notes found")
            self.txt_content_status.Text = "No text notes found in the active view"
            return
        self._find_intersections(text_notes, cat_item, param_name, tolerance_feet)

    def _pick_and_find(self, cat_item, param_name, tolerance_feet):
        ids, error = pick_element_ids(
            self._uidoc, "Select text notes, then press Finish (Esc to cancel)",
            TextNoteSelectionFilter())
        if error:
            self._set_status("Pick in model failed: {}".format(error))
        elif not ids:
            self._set_status("No text notes picked, the preview is unchanged")
        else:
            notes = [self._doc.GetElement(i) for i in ids]
            self._find_intersections([n for n in notes if n is not None], cat_item,
                                     param_name, tolerance_feet)

    def _find_intersections(self, text_notes, cat_item, param_name, tolerance_feet):
        """Pair the notes with the category's elements and fill the preview grid."""

        # Get target elements
        try:
            view = self._doc.ActiveView
            elements = self._get_elements_for_category(cat_item.Bic, view)
        except Exception as ex:
            self._set_status("Error collecting elements: {}".format(str(ex)))
            return

        if not elements:
            self._set_status("No {} in active view".format(cat_item.Name))
            self.txt_content_status.Text = "No {} found in the active view".format(cat_item.Name)
            return

        # Find intersections
        rows = []
        self._transfer_list = []
        nearest, contested = {}, set()      # element id -> (distance, text, element)
        try:
            view = self._doc.ActiveView
            boxes = [(elem, self._paper_box(elem.get_BoundingBox(view), view))
                     for elem in elements]
            for tn in text_notes:
                text_content = self._get_text_content(tn)
                if not text_content:
                    continue
                marks = self._note_marks(tn, view)
                for elem, box in boxes:
                    if box is not None and any(self._touches(m, box, tolerance_feet)
                                               for m in marks):
                        key = self._get_element_id_str(elem)
                        found = min(self._distance(m, box) for m in marks)
                        if key in nearest:
                            contested.add(key)
                        if key not in nearest or found < nearest[key][0]:
                            nearest[key] = (found, text_content, elem)
            for key, (_found, text_content, elem) in nearest.items():
                rows.append(PreviewRow(text_content, self._get_element_name(elem), key))
                self._transfer_list.append((text_content, elem, str(param_name)))
        except Exception as ex:
            self._set_status("Error finding intersections: {}".format(str(ex)))
            return

        # Populate DataGrid
        rows.sort(key=lambda r: (natural_sort_key(r.TextContent),
                                 natural_sort_key(r.ElementName)))
        self.dg_preview.ItemsSource = to_items_source(rows)

        if rows:
            self.btn_run.IsEnabled = True
            self._set_status("{} intersection(s) found".format(len(rows)))
            self.txt_content_status.Text = "{} intersection(s) ready to transfer{}".format(
                len(rows), ". {} touched by several notes: the nearest note is used".format(
                    len(contested)) if contested else "")
        else:
            self.btn_run.IsEnabled = False
            self._set_status("No intersections found — try a larger tolerance")
            self.txt_content_status.Text = "No intersections found. Try increasing the tolerance value."

    def _on_run(self, sender, args):
        """Execute the parameter transfer inside a transaction."""
        if not self._transfer_list:
            self._set_status("Nothing to transfer — run Find Intersections first")
            return

        replaced = 0
        for text_content, elem, param_name in self._transfer_list:
            param = param_values.lookup(elem, param_name)
            current = param.AsString() if param is not None else None
            replaced += 1 if current and current != text_content else 0
        if replaced and not confirm(
                "Replace the text already in {} of {} element(s)?".format(
                    replaced, len(self._transfer_list)),
                title="Text to Element", ok_text="Replace",
                details="Parameter: {}. One Ctrl+Z undoes the transfer.".format(
                    self._transfer_list[0][2]), owner=self):
            return

        tally = param_values.Tally()

        try:
            t = Transaction(self._doc, "T3Lab: Transfer Text to Elements")
            t.Start()
            try:
                for text_content, elem, param_name in self._transfer_list:
                    tally.add(param_values.set_named(elem, param_name, text_content))
                if not committed(t):
                    msg = "Nothing was changed: Revit rolled the transfer back"
                    self._set_status(msg)
                    self.txt_content_status.Text = msg
                    show_warning(msg + ".", title="Text to Element", owner=self)
                    return
            except Exception as ex:
                t.RollBack()
                self._set_status("Transaction failed: {}".format(str(ex)))
                self.txt_content_status.Text = "Transfer failed — transaction rolled back"
                return
        except Exception as ex:
            self._set_status("Error: {}".format(str(ex)))
            return

        self._set_status(tally.message)
        self.txt_content_status.Text = tally.message
        if tally.failed:
            show_warning(tally.message, title="Text to Element", details=tally.details, owner=self)

    # -------------------------------------------------------------------------
    # Revit API helpers
    # -------------------------------------------------------------------------

    def _get_text_notes_from_view(self):
        """Return all TextNote instances visible in the active view."""
        try:
            view = self._doc.ActiveView
            collector = FilteredElementCollector(self._doc, view.Id)\
                .OfClass(TextNote)\
                .ToElements()
            return list(collector)
        except Exception:
            return []

    def _get_elements_for_category(self, bic, view):
        """Collect non-type elements of a BuiltInCategory in the given view."""
        try:
            collector = FilteredElementCollector(self._doc, view.Id)\
                .OfCategory(bic)\
                .WhereElementIsNotElementType()\
                .ToElements()
            return list(collector)
        except Exception:
            return []

    def _on_paper(self, points, view):
        """(right, up) of model points in the view: plan, section and elevation alike."""
        right, up = view.RightDirection, view.UpDirection
        return [(p.DotProduct(right), p.DotProduct(up)) for p in points]

    def _paper_box(self, bb, view):
        """(min right, min up, max right, max up) of a bounding box in the view."""
        if bb is None:
            return None
        lo, hi, tr = bb.Min, bb.Max, bb.Transform
        pts = self._on_paper([tr.OfPoint(XYZ(x, y, z)) for x in (lo.X, hi.X)
                              for y in (lo.Y, hi.Y) for z in (lo.Z, hi.Z)], view)
        us, vs = [p[0] for p in pts], [p[1] for p in pts]
        return min(us), min(vs), max(us), max(vs)

    def _note_marks(self, tn, view):
        """[box] a note stands for in the view: its text, insertion point, leader ends."""
        marks = [self._paper_box(tn.get_BoundingBox(view), view)]
        points = [getattr(tn, "Coord", None)]
        try:
            points += [leader.End for leader in tn.GetLeaders()]
        except Exception:
            pass
        marks += [p + p for p in self._on_paper([p for p in points if p is not None], view)]
        return [m for m in marks if m is not None]

    @staticmethod
    def _distance(mark, box):
        """Between the centres, squared: ranks the notes that touch one element."""
        return sum(((mark[i] + mark[i + 2]) - (box[i] + box[i + 2])) ** 2 for i in (0, 1))

    @staticmethod
    def _touches(mark, box, tolerance_feet):
        return (mark[0] - tolerance_feet <= box[2] and mark[2] + tolerance_feet >= box[0] and
                mark[1] - tolerance_feet <= box[3] and mark[3] + tolerance_feet >= box[1])

    def _get_text_content(self, text_note):
        """Return stripped text content of a TextNote."""
        try:
            return text_note.Text.strip()
        except Exception:
            return ""

    def _get_element_name(self, element):
        """Return a human-readable name for an element."""
        try:
            if element.Name:
                return element.Name
        except Exception:
            pass
        try:
            elem_type = self._doc.GetElement(element.GetTypeId())
            if elem_type is not None:
                param = elem_type.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
                if param is not None:
                    return param.AsString()
        except Exception:
            pass
        return "Element {}".format(self._get_element_id_str(element))

    def _get_element_id_str(self, element):
        """Element id as text."""
        return str(eid_value(element.Id))

    def _get_tolerance_feet(self):
        """Tolerance typed in txt_tolerance → internal feet. A bare number is
        in the project unit; "150 mm" or "6\"" work in any project. Raises
        ValueError with a message that says what is accepted."""
        return self._unit.parse(self.txt_tolerance.Text)

    def _set_status(self, message):
        """Update the status bar label."""
        self.txt_status.Text = message


# =============================================================================
# PUBLIC API
# =============================================================================

def show_text_to_element(revit_obj):
    """Create and show the TextToElement dialog."""
    dlg = TextToElementDialog(revit_obj)
    dlg.show_dialog_with_picks()


# Allow direct execution for quick testing (will fail without Revit context)
if __name__ == '__main__':
    pass
