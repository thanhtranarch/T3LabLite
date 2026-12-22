# -*- coding: utf-8 -*-
"""Snippets/usage.py and the purge scanners on it: whatever Revit would delete
without asking must be found in every place that names it.

Run: python3 lite_guard/test_usage.py
"""
import os
import sys
import types
import unittest
from types import SimpleNamespace as NS

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'lib')
sys.path.insert(0, LIB)


class Element(object):
    """Any Revit element: attributes as given, everything else is missing."""
    Category = None
    IsValidObject = True

    def __init__(self, eid, name='x', type_id=-1, params=(), **kw):
        self.Id, self.Name, self.type_id = eid, name, type_id
        self.Parameters = [NS(StorageType='ElementId', AsElementId=lambda v=v: v) for v in params] \
            + [NS(StorageType='String')]
        self.__dict__.update(kw)

    def GetTypeId(self):
        return self.type_id

    def GetType(self):
        return NS(Name=type(self).__name__)


CLASSES = ('View CurveElement Material FilledRegionType LinePatternElement FillPatternElement '
           'TextNoteType TextNote DimensionType Dimension GroupType Group GridType LevelType WallType '
           'FloorType RoofType CeilingType ElementType').split()
db = types.ModuleType('Autodesk.Revit.DB')
for name in CLASSES:
    setattr(db, name, type(name, (Element,), {}))
for name in ('GridType', 'LevelType', 'WallType', 'TextNoteType', 'DimensionType'):
    setattr(db, name, type(name, (db.ElementType,), {}))
db.StorageType = NS(ElementId='ElementId', String='String')
db.GraphicsStyleType = NS(Projection='P', Cut='C')
db.FillPatternTarget = NS(Drafting='Drafting', Model='Model')
db.BuiltInCategory = NS(OST_Lines='lines')


class Collector(object):
    def __init__(self, doc):
        self.items = list(doc.elements)

    def OfClass(self, cls):
        self.items = [e for e in self.items if isinstance(e, cls)]
        return self

    def WhereElementIsNotElementType(self):
        self.items = [e for e in self.items if not isinstance(e, db.ElementType)]
        return self

    def ToElements(self):
        return self.items

    def __iter__(self):
        return iter(self.items)


db.FilteredElementCollector = Collector
revit_pkg = types.ModuleType('Autodesk.Revit')
revit_pkg.DB = db
sys.modules.update({'Autodesk': types.ModuleType('Autodesk'), 'Autodesk.Revit': revit_pkg,
                    'Autodesk.Revit.DB': db})

from Snippets import usage                                           # noqa: E402
from Services.ModelAuditor.smart_purge import purge_scanner as ps    # noqa: E402


class Category(object):
    def __init__(self, cid, patterns=(), subs=(), material=None, quantities=True, name='Cat'):
        self.Id, self.patterns, self.SubCategories, self.Name = cid, dict(patterns), subs, name
        self.HasMaterialQuantities = quantities
        self.Material = NS(Id=material) if material else None

    def GetLinePatternId(self, style):
        return self.patterns[style]             # KeyError = category without a cut style


class Categories(list):
    def get_Item(self, key):
        return self[0]


def view(eid, template=-1, is_template=False, filters=None, cats=None, allowed=True):
    def category_overrides(cid):
        return NS(**(cats or {}).get(cid, {}))
    return db.View(eid, IsTemplate=is_template, ViewTemplateId=template, ViewType='FloorPlan',
                   AreGraphicsOverridesAllowed=lambda: allowed,
                   GetFilters=lambda: list(filters or ()),
                   GetFilterOverrides=lambda f: NS(**filters[f]),
                   GetCategoryOverrides=category_overrides)


def doc(elements=(), categories=()):
    items = list(elements)
    by_id = dict((e.Id, e) for e in items)
    return NS(elements=items, Settings=NS(Categories=Categories(categories)),
              GetElement=by_id.get)


class Usage(unittest.TestCase):
    def test_type_counts_ignore_elements_without_a_type(self):
        d = doc([db.TextNote(1, type_id=50), db.TextNote(2, type_id=50), db.TextNote(3)])
        self.assertEqual(usage.type_counts(d, db.TextNote), {50: 2})

    def test_template_views(self):
        d = doc([view(1, template=90), view(2, template=90), view(3), view(90, is_template=True)])
        self.assertEqual([v.Id for v in usage.template_views(d)[90]], [1, 2])

    def test_line_patterns_from_every_category_type_filter_and_override(self):
        wall = Category(5, {'P': 101, 'C': 102}, subs=[Category(6, {'P': 103})])
        lines = Category(7, {'P': 104})
        d = doc([db.GridType(20, params=[105, -1]),
                 view(1, filters={9: {'CutLinePatternId': 106}}),
                 view(90, is_template=True, cats={5: {'ProjectionLinePatternId': 107}}),
                 view(2, cats={6: {'ProjectionLinePatternId': 108}}),
                 view(3, template=90, cats={5: {'ProjectionLinePatternId': 999}}),
                 view(4, allowed=False, cats={5: {'ProjectionLinePatternId': 998}})],
                [lines, wall])
        self.assertEqual(usage.line_patterns_in_use(d), set(range(101, 109)))

    def test_fill_patterns_include_backgrounds_unplaced_region_types_and_coarse_fills(self):
        d = doc([db.Material(1, SurfaceForegroundPatternId=201, CutBackgroundPatternId=202),
                 db.FilledRegionType(2, ForegroundPatternId=203, BackgroundPatternId=204),
                 db.WallType(3, params=[205]),
                 view(4, filters={9: {'SurfaceBackgroundPatternId': 206}})])
        self.assertEqual(usage.fill_patterns_in_use(d), set(range(201, 207)))

    def test_materials_include_layers_type_params_instances_and_paint(self):
        layered = db.WallType(1, GetCompoundStructure=lambda: NS(
            GetLayers=lambda: [NS(MaterialId=301), NS(MaterialId=-1)]))
        cat = Category(5)
        placed = Element(3, Category=cat, GetMaterialIds=lambda paint: [304] if paint else [303])
        skipped = Element(4, Category=Category(6, quantities=False), GetMaterialIds=lambda p: [999])
        d = doc([layered, db.ElementType(2, params=[302]), placed, skipped],
                [Category(5, material=305)])
        ticks = []
        self.assertEqual(usage.materials_in_use(d, lambda i, n: ticks.append((i, n))),
                         set(range(301, 306)))
        self.assertEqual(ticks, [(0, 2)])

    def test_line_styles_count_by_category(self):
        style = NS(Id=70, GraphicsStyleCategory=NS(Id=7))
        d = doc([db.CurveElement(1, LineStyle=style), db.CurveElement(2, LineStyle=style),
                 db.CurveElement(3)])
        self.assertEqual(usage.line_style_counts(d), {7: 2})


class Scanners(unittest.TestCase):
    def names(self, scanner):
        return [item['name'] for item in scanner.scan()]

    def test_pattern_used_by_a_wall_category_is_not_offered(self):
        cat = Category(1, name='Patterns')
        d = doc([db.LinePatternElement(501, 'Used by walls', Category=cat),
                 db.LinePatternElement(502, 'Free', Category=cat)],
                [Category(5, {'P': 501})])
        items = ps.LinePatternScanner(d).scan()
        self.assertEqual([i['name'] for i in items], ['Free'])
        self.assertTrue(items[0]['can_delete'])
        self.assertEqual(items[0]['warning'], usage.NOT_CHECKED)

    def test_painted_material_is_not_offered(self):
        cat = Category(1)
        d = doc([db.Material(601, 'Paint'), db.Material(602, 'Free'),
                 Element(3, Category=cat, GetMaterialIds=lambda paint: [601] if paint else [])])
        self.assertEqual(self.names(ps.MaterialScanner(d)), ['Free'])

    def test_text_and_dimension_types_and_templates(self):
        d = doc([db.TextNoteType(701, 'Used'), db.TextNoteType(702, 'Free'),
                 db.TextNote(1, type_id=701), db.DimensionType(703, 'Dim free'),
                 view(901, is_template=True), view(2, template=901)])
        self.assertEqual(self.names(ps.TextTypeScanner(d)), ['Free'])
        self.assertEqual(self.names(ps.DimensionTypeScanner(d)), ['Dim free'])
        self.assertEqual(self.names(ps.ViewTemplateScanner(d)), [])

    def test_line_style_is_looked_up_by_its_category(self):
        def sub(cid, sid, name):
            c = Category(cid, name=name)
            c.GetGraphicsStyle = lambda kind: Element(sid, name, GraphicsStyleCategory=c, Category=c)
            return c
        used, free = sub(801, 811, 'Used'), sub(802, 812, 'Free')
        d = doc([db.CurveElement(1, LineStyle=used.GetGraphicsStyle('P'))],
                [Category(7, subs=[used, free])])
        self.assertEqual(self.names(ps.LineStyleScanner(d)), ['Free'])

    def test_a_failed_scan_raises_instead_of_reporting_nothing(self):
        with self.assertRaises(Exception):
            ps.LinePatternScanner(NS(elements=[], Settings=None)).scan()

    def test_cancel_returns_nothing(self):
        d = doc([db.TextNoteType(702, 'Free')])
        scanner = ps.TextTypeScanner(d)
        scanner.cancel_callback = lambda: True
        self.assertEqual(scanner.scan(), [])


if __name__ == '__main__':
    unittest.main()
