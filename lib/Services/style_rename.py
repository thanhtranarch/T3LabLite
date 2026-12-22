# -*- coding: utf-8 -*-
"""Style Manager (ManaStyles) rename operations — the ONE Revit code path.

Both the inline rename (double-click / F2 / Enter on the NAME cell) and the
footer "Rename" button of the Line Styles, Line Patterns and Fill Patterns
tabs call these functions. Each one runs exactly ONE Transaction, so Ctrl+Z
reverts the rename in one step, and a failure rolls everything back
(`disposing()` rolls back a transaction left open by an exception).

Names must already be validated with `Services.style_naming`.
The dialog is modal (ShowDialog), so these run inside the Revit API context.
"""

from Autodesk.Revit.DB import (
    Transaction,
    FilteredElementCollector,
    CurveElement,
    GraphicsStyleType,
    BuiltInCategory,
    FillPatternElement,
    LinePatternElement,
    View,
)

from Snippets._compat import committed, disposing


def _eid_int(element_id):
    """ElementId -> int on Revit 2022–2027 (`Value` from 2024, `IntegerValue` before)."""
    if element_id is None:
        return -1
    try:
        return element_id.Value
    except AttributeError:
        return element_id.IntegerValue


def _commit(transaction):
    if not committed(transaction):
        raise RuntimeError("Revit rolled the change back.")


def duplicate_pattern(doc, element, new_name):
    """Copy a line or fill pattern. The caller holds the transaction."""
    if isinstance(element, LinePatternElement):
        pattern = element.GetLinePattern()
        pattern.Name = new_name
        return LinePatternElement.Create(doc, pattern)
    pattern = element.GetFillPattern()
    pattern.Name = new_name
    return FillPatternElement.Create(doc, pattern)


def rename_line_pattern(doc, element, new_name):
    """Rename a LinePatternElement in place. Returns the new name."""
    with disposing(Transaction(doc, "Rename Line Pattern")) as t:
        t.Start()
        element.Name = new_name
        _commit(t)
    return new_name


def rename_fill_pattern(doc, element, new_name):
    """Rename a FillPatternElement in place. Returns the new name.

    `Element.Name` is the documented setter; if this Revit build refuses it
    for fill patterns, fall back to writing a renamed copy of the FillPattern
    back with `SetFillPattern` — still inside the same transaction.
    """
    with disposing(Transaction(doc, "Rename Fill Pattern")) as t:
        t.Start()
        try:
            element.Name = new_name
        except Exception:
            pattern = element.GetFillPattern()
            pattern.Name = new_name
            element.SetFillPattern(pattern)
        _commit(t)
    return new_name


def _curves_using(doc, subcategory):
    """Every CurveElement whose line style belongs to `subcategory`."""
    target = _eid_int(subcategory.Id)
    found = []
    with disposing(FilteredElementCollector(doc)) as col:
        for curve in col.OfClass(CurveElement):
            try:
                style = curve.LineStyle
                cat = style.GraphicsStyleCategory if style is not None else None
            except Exception:
                continue
            if cat is not None and _eid_int(cat.Id) == target:
                found.append(curve)
    return found


def _has_overrides(ogs):
    return (ogs.ProjectionLineColor.IsValid or ogs.ProjectionLineWeight > 0
            or _eid_int(ogs.ProjectionLinePatternId) != -1 or ogs.Halftone)


def _view_settings(doc, category_id):
    """[(view, overrides or None, hidden)] of the views and view templates that
    draw the category in their own way."""
    found = []
    with disposing(FilteredElementCollector(doc)) as col:
        for view in col.OfClass(View):
            try:
                ogs = view.GetCategoryOverrides(category_id)
                if not _has_overrides(ogs):
                    ogs = None
                hidden = bool(view.GetCategoryHidden(category_id))
            except Exception:
                continue                       # schedules, sheets: no such settings
            if ogs is not None or hidden:
                found.append((view, ogs, hidden))
    return found


def _copy_view_settings(settings, category_id):
    for view, ogs, hidden in settings:
        try:
            if ogs is not None:
                view.SetCategoryOverrides(category_id, ogs)
            if hidden:
                view.SetCategoryHidden(category_id, True)
        except Exception:
            if _eid_int(view.ViewTemplateId) != -1:
                continue                       # the template decides, and has its own turn
            raise RuntimeError(
                "The line style is overridden or hidden in view '{}' and that could not "
                "be moved to the new style. Nothing was renamed.".format(view.Name))


def rename_line_style(doc, subcategory, new_name):
    """Rename a line style (a subcategory of OST_Lines).

    Revit has no API to rename a category, so — like the tool always did —
    this creates a subcategory with the new name and the same colour, weight
    and pattern, moves every line onto it, copies what views and view templates
    set for it (overrides, hidden) and deletes the old one. All in ONE
    transaction: if any line cannot be moved the whole rename is rolled back,
    because deleting the old style would otherwise take those lines' style
    with it.

    Returns (new_subcategory, moved_line_count).
    """
    lines_category = doc.Settings.Categories.get_Item(BuiltInCategory.OST_Lines)
    curves = _curves_using(doc, subcategory)

    with disposing(Transaction(doc, "Rename Line Style")) as t:
        t.Start()
        new_sub = doc.Settings.Categories.NewSubcategory(lines_category, new_name)
        try:
            color = subcategory.LineColor
            if color is not None:
                new_sub.LineColor = color
        except Exception:
            pass
        weight = subcategory.GetLineWeight(GraphicsStyleType.Projection)
        if weight:
            new_sub.SetLineWeight(weight, GraphicsStyleType.Projection)
        pat_id = subcategory.GetLinePatternId(GraphicsStyleType.Projection)
        if pat_id is not None and _eid_int(pat_id) > 0:
            new_sub.SetLinePatternId(pat_id, GraphicsStyleType.Projection)

        moved = 0
        if curves:
            new_style = new_sub.GetGraphicsStyle(GraphicsStyleType.Projection)
            failed = 0
            for curve in curves:
                try:
                    curve.LineStyle = new_style
                    moved += 1
                except Exception:
                    failed += 1
            if failed:
                raise RuntimeError(
                    "{} of {} line(s) could not be moved to the new style "
                    "(for example lines inside a group). "
                    "Nothing was renamed.".format(failed, len(curves)))

        doc.Regenerate()                       # views do not know the category before
        _copy_view_settings(_view_settings(doc, subcategory.Id), new_sub.Id)
        doc.Delete(subcategory.Id)
        _commit(t)
    return new_sub, moved
