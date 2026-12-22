# -*- coding: utf-8 -*-
"""What a type, style, pattern or view template is used by.

One answer for every tool that calls something "unused" and may delete it: Smart
Purge (window and AI tool), Mana Views, Mana Styles, the view template transfer.
Revit deletes a material or pattern that is still in use without a word (the
material turns to By Category, the lines turn solid), so a place missing here is
lost work.
Test: dev/test_usage.py. IronPython 2.7 safe.
"""
from Snippets._compat import eid_value

LINE_PROPS = ('ProjectionLinePatternId', 'CutLinePatternId')
FILL_PROPS = ('SurfaceForegroundPatternId', 'SurfaceBackgroundPatternId',
              'CutForegroundPatternId', 'CutBackgroundPatternId')
MATERIAL_PROPS = FILL_PROPS                 # Material names its four patterns the same way
REGION_PROPS = ('ForegroundPatternId', 'BackgroundPatternId')
# Types that hold a pattern in a parameter: grid segments, level lines, centre
# lines, the coarse scale fill of layered types.
LINE_TYPE_CLASSES = ('GridType', 'LevelType', 'DimensionType')
FILL_TYPE_CLASSES = ('WallType', 'FloorType', 'RoofType', 'CeilingType')
NOT_CHECKED = 'Not checked: overrides on single elements and phase filters'


def _collect(doc, cls):
    from Autodesk.Revit.DB import FilteredElementCollector
    return FilteredElementCollector(doc).OfClass(cls)


def type_counts(doc, cls):
    """{type id: number of placed instances of class `cls`}."""
    counts = {}
    for element in _collect(doc, cls).WhereElementIsNotElementType():
        key = eid_value(element.GetTypeId())
        if key > 0:
            counts[key] = counts.get(key, 0) + 1
    return counts


def template_views(doc):
    """{view template id: [views that use it]}."""
    from Autodesk.Revit.DB import View
    out = {}
    for view in _collect(doc, View):
        try:
            if view.IsTemplate:
                continue
            key = eid_value(view.ViewTemplateId)
        except Exception:
            continue                        # some system views have no template
        if key > 0:
            out.setdefault(key, []).append(view)
    return out


def line_style_counts(doc):
    """{line style category id: number of lines}, model, detail and sketch lines."""
    from Autodesk.Revit.DB import CurveElement
    counts, category_of = {}, {}
    for curve in _collect(doc, CurveElement):
        try:
            style = curve.LineStyle
            key = eid_value(style.Id)
            if key not in category_of:
                category_of[key] = eid_value(style.GraphicsStyleCategory.Id)
        except Exception:
            continue                        # a curve without a line style
        key = category_of[key]
        counts[key] = counts.get(key, 0) + 1
    return counts


def materials_in_use(doc, tick=None):
    """Ids of the materials named by types, object styles, geometry or paint.

    tick(index, total) reports the slow part: every element with material quantities.
    """
    from Autodesk.Revit import DB
    used = set()
    for category in _categories(doc):
        try:
            _add(used, category.Material.Id)
        except Exception:
            pass                            # no material on this object style
    for element_type in _collect(doc, DB.ElementType):
        _add_id_params(element_type, used)
        try:
            layers = element_type.GetCompoundStructure().GetLayers()
        except Exception:
            continue                        # not a layered type
        for layer in layers:
            _add(used, layer.MaterialId)
    elements = list(DB.FilteredElementCollector(doc).WhereElementIsNotElementType())
    for index, element in enumerate(elements):
        if tick is not None and index % 500 == 0:
            tick(index, len(elements))
        try:
            if not element.Category.HasMaterialQuantities:
                continue
        except Exception:
            continue                        # no category
        for paint in (False, True):
            try:
                for material_id in element.GetMaterialIds(paint):
                    _add(used, material_id)
            except Exception:
                pass
    return used


def line_patterns_in_use(doc):
    """Ids of the line patterns named by object styles, types or view overrides."""
    from Autodesk.Revit.DB import GraphicsStyleType
    used = set()
    for category in _categories(doc):
        for style in (GraphicsStyleType.Projection, GraphicsStyleType.Cut):
            try:
                _add(used, category.GetLinePatternId(style))
            except Exception:
                pass                        # this category has no cut style
    _add_type_params(doc, LINE_TYPE_CLASSES, used)
    _add_overrides(doc, LINE_PROPS, used)
    return used


def fill_patterns_in_use(doc):
    """Ids of the fill patterns named by materials, types or view overrides."""
    from Autodesk.Revit.DB import FilledRegionType, Material
    used = set()
    for material in _collect(doc, Material):
        _add_props(material, MATERIAL_PROPS, used)
    for region_type in _collect(doc, FilledRegionType):
        _add_props(region_type, REGION_PROPS, used)
    _add_type_params(doc, FILL_TYPE_CLASSES, used)
    _add_overrides(doc, FILL_PROPS, used)
    return used


# ── helpers ──────────────────────────────────────────────────────────────────
def _add(used, element_id):
    key = eid_value(element_id) if element_id is not None else -1
    if key > 0:
        used.add(key)


def _add_props(thing, names, used):
    for name in names:
        try:
            _add(used, getattr(thing, name))
        except Exception:
            pass                            # not on this kind of element


def _categories(doc):
    for category in doc.Settings.Categories:
        yield category
        for sub in category.SubCategories or ():
            yield sub


def _add_id_params(element, used):
    from Autodesk.Revit.DB import StorageType
    for param in element.Parameters:
        if param.StorageType == StorageType.ElementId:
            _add(used, param.AsElementId())


def _add_type_params(doc, class_names, used):
    """Every element-id parameter of these types: more ids than patterns, never fewer."""
    from Autodesk.Revit import DB
    for name in class_names:
        cls = getattr(DB, name, None)
        if cls is None:
            continue
        for element_type in _collect(doc, cls):
            _add_id_params(element_type, used)


def _add_overrides(doc, names, used):
    """Filter and category overrides of every view that owns its own graphics."""
    from Autodesk.Revit.DB import View
    top = list(doc.Settings.Categories)
    for view in _collect(doc, View):
        try:
            if not view.IsTemplate and eid_value(view.ViewTemplateId) > 0:
                own = False                 # the template's settings are read instead
            else:
                own = True
            if not view.AreGraphicsOverridesAllowed():
                continue
            for filter_id in view.GetFilters():
                _add_props(view.GetFilterOverrides(filter_id), names, used)
        except Exception:
            continue                        # sheets and schedules
        if not own:
            continue
        for category in top:
            for item in [category] + list(category.SubCategories or ()):
                try:
                    _add_props(view.GetCategoryOverrides(item.Id), names, used)
                except Exception:
                    pass                    # not overridable in this view
