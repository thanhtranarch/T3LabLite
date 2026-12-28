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
           'FloorType RoofType CeilingType ElementType ViewFamilyType Family FamilySymbol FamilyInstance '
           'IndependentTag RailingType ViewSheet ViewSchedule Viewport ScheduleSheetInstance '
           'ImportInstance CADLinkType DesignOption ModelCurve').split()
db = types.ModuleType('Autodesk.Revit.DB')
for name in CLASSES:
    setattr(db, name, type(name, (Element,), {}))
for name in ('GridType', 'LevelType', 'WallType', 'TextNoteType', 'DimensionType', 'FamilySymbol',
             'RailingType', 'ViewFamilyType', 'CADLinkType', 'GroupType'):
    setattr(db, name, type(name, (db.ElementType,), {}))
db.StorageType = NS(ElementId='ElementId', String='String')
db.GraphicsStyleType = NS(Projection='P', Cut='C')
db.FillPatternTarget = NS(Drafting='Drafting', Model='Model')
for name in ('ViewSheet', 'ViewSchedule'):
    setattr(db, name, type(name, (db.View,), {}))
db.WallSweepType = NS(Sweep='sweep', Reveal='reveal')
db.ViewType = NS(Legend='Legend', DrawingSheet='DrawingSheet', FloorPlan='FloorPlan')
BIC = ('OST_GenericAnnotation OST_Tags OST_Callouts OST_DoorTags OST_WindowTags OST_RoomTags '
       'OST_WallTags OST_AreaTags OST_MEPSpaceTags OST_DetailComponents OST_ProfileFamilies '
       'OST_TitleBlocks OST_Viewers OST_Sheets OST_Revisions OST_RoomSeparationLines '
       'OST_MEPSpaceSeparationLines OST_IOSAttachedDetailGroups OST_Rooms OST_Areas OST_Doors OST_TextNotes').split()
db.BuiltInCategory = NS(OST_Lines='lines', **dict((n, -2000 - i) for i, n in enumerate(BIC)))


class Collector(object):
    def __init__(self, doc):
        self.items = list(doc.elements)

    def OfClass(self, cls):
        self.items = [e for e in self.items if isinstance(e, cls)]
        return self

    def OfCategory(self, bic):
        self.items = [e for e in self.items if e.Category is not None and e.Category.Id == bic]
        return self

    def OwnedByView(self, view_id):
        self.items = [e for e in self.items if getattr(e, 'OwnerViewId', -1) == view_id]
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
arch = types.ModuleType('Autodesk.Revit.DB.Architecture')
arch.Room = type('Room', (Element,), {})
for name in ('SpatialElement', 'Area', 'ElementId', 'Transaction', 'TransactionGroup',
             'TransactionStatus'):
    setattr(db, name, type(name, (object,), {}))
generic = types.ModuleType('System.Collections.Generic')
generic.List = list
sys.modules.update({'Autodesk.Revit.DB.Architecture': arch, 'System': types.ModuleType('System'),
                    'System.Collections': types.ModuleType('System.Collections'),
                    'System.Collections.Generic': generic, 'Autodesk': types.ModuleType('Autodesk'), 'Autodesk.Revit': revit_pkg,
                    'Autodesk.Revit.DB': db})

from Snippets import usage                                           # noqa: E402
from Services.ModelAuditor.smart_purge import purge_scanner as ps    # noqa: E402
from Services.ModelAuditor.smart_purge.purge_categories_v2 import create_purge_categories  # noqa: E402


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


BC = db.BuiltInCategory


def bic(name):
    return Category(getattr(BC, name), name=name)


def family(fid, category, *type_ids):
    fam = db.Family(fid, 'Family %d' % fid, FamilyCategory=bic(category),
                    GetFamilySymbolIds=lambda: list(type_ids))
    return [fam] + [db.FamilySymbol(t, 'Type %d' % t, Family=fam, Category=fam.FamilyCategory)
                    for t in type_ids]


def sheet(eid, number, placeholder=False):
    return db.ViewSheet(eid, 'Sheet', IsTemplate=False, IsPlaceholder=placeholder,
                        SheetNumber=number, ViewTemplateId=-1, ViewType='DrawingSheet')


def schedule(eid, name, key=False):
    return db.ViewSchedule(eid, name, IsTemplate=False, IsTitleblockRevisionSchedule=False,
                           ViewTemplateId=-1, ViewType='Schedule',
                           Definition=NS(IsKeySchedule=key, CategoryId=5))


def on_sheet(eid, sheet_id, schedule_id, titleblock=False):
    return db.ScheduleSheetInstance(eid, OwnerViewId=sheet_id, ScheduleId=schedule_id,
                                    IsTitleblockRevisionSchedule=titleblock,
                                    Category=bic('OST_Doors'))


class Usage(unittest.TestCase):
    def test_a_view_type_default_counts_as_template_use(self):
        d = doc([view(90, is_template=True), db.ViewFamilyType(7, DefaultTemplateId=90),
                 db.ViewFamilyType(8, DefaultTemplateId=-1)])
        self.assertEqual([u.Id for u in usage.template_views(d)[90]], [7])

    def test_types_named_by_wall_sweeps_and_railings_are_in_use(self):
        structure = NS(GetLayers=lambda: [], GetWallSweepsInfo=lambda kind: [
            NS(ProfileId={'sweep': 11, 'reveal': 12}[kind])])
        wall = db.WallType(1, GetCompoundStructure=lambda: structure)
        rails = NS(GetNonContinuousRailCount=lambda: 1,
                   GetNonContinuousRail=lambda i: NS(ProfileId=13))
        post = NS(BalusterFamilyId=15)
        placement = NS(BalusterPattern=NS(GetBalusterCount=lambda: 1,
                                          GetBaluster=lambda i: NS(BalusterFamilyId=14)),
                       PostPattern=NS(StartPost=post, CornerPost=post, EndPost=NS(BalusterFamilyId=16)),
                       BalusterPerTreadFamilyId=-1)
        railing = db.RailingType(2, RailStructure=rails, BalusterPlacement=placement)
        mullion = db.ElementType(3, params=[17, 3])
        self.assertEqual(usage.types_in_use(doc([wall, railing, mullion])), set(range(11, 18)))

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

    def test_text_types_of_a_schedule_are_in_use(self):
        d = doc([db.TextNoteType(i, 'T%d' % i) for i in (701, 702, 703, 704)]
                + [db.ViewSchedule(1, TitleTextTypeId=701, HeaderTextTypeId=702, BodyTextTypeId=703),
                   db.ViewSchedule(2)])
        self.assertEqual(self.names(ps.TextTypeScanner(d)), ['T704'])

    def test_a_placed_room_that_is_not_enclosed_is_never_deleted(self):
        def room(eid, **kw):
            return Element(eid, 'Room', Category=bic('OST_Rooms'), Number='1', UnboundedHeight=3, **kw)
        d = doc([room(311, Location=None, Area=0), room(312, Location='xy', Area=0),
                 room(313, Location='xy', Area=9)])
        items = dict((i['id'], i) for i in self.scan('OrphanedRoomsScanner', d))
        self.assertEqual(sorted(items), [311, 312])
        self.assertTrue(items[311]['can_delete'])
        self.assertFalse(items[312]['can_delete'])
        self.assertIn('unloaded', items[312]['warning'])

    def test_line_style_is_looked_up_by_its_category(self):
        def sub(cid, sid, name):
            c = Category(cid, name=name)
            c.GetGraphicsStyle = lambda kind: Element(sid, name, GraphicsStyleCategory=c, Category=c)
            return c
        used, free = sub(801, 811, 'Used'), sub(802, 812, 'Free')
        d = doc([db.CurveElement(1, LineStyle=used.GetGraphicsStyle('P'))],
                [Category(7, subs=[used, free])])
        self.assertEqual(self.names(ps.LineStyleScanner(d)), ['Free'])

    def scan(self, name, d):
        return ps.create_scanner(name, d).scan()

    def scan_ids(self, name, d):
        return [i['id'] for i in self.scan(name, d)]

    def test_a_schedule_on_a_sheet_is_not_offered(self):
        d = doc([sheet(500, 'A1'), schedule(601, 'Doors'), schedule(602, 'Loose'),
                 schedule(603, 'Keys', key=True), on_sheet(700, 500, 601)])
        self.assertEqual(self.scan_ids('UnusedSchedulesScanner', d), [602])

    def test_only_a_bare_sheet_is_empty(self):
        d = doc([sheet(501, 'viewport'), sheet(502, 'schedule'), sheet(503, 'note'),
                 sheet(504, 'placeholder', placeholder=True), sheet(505, 'bare'),
                 db.Viewport(801, SheetId=501, ViewId=1), on_sheet(802, 502, 601),
                 db.TextNote(803, OwnerViewId=503, Category=bic('OST_TextNotes')),
                 db.FamilyInstance(804, OwnerViewId=505, Category=bic('OST_TitleBlocks')),
                 on_sheet(805, 505, 602, titleblock=True), Element(806, OwnerViewId=505)])
        self.assertEqual(self.scan_ids('EmptySheetsScanner', d), [505])

    def test_a_separation_line_with_a_curve_is_not_offered(self):
        room = bic('OST_RoomSeparationLines')

        class Unreadable(db.ModelCurve):
            @property
            def GeometryCurve(self):
                raise RuntimeError('not now')

        d = doc([db.ModelCurve(901, Category=room, GeometryCurve='line',
                               get_Geometry=lambda options: iter(())),
                 db.ModelCurve(902, Category=room, GeometryCurve=None),
                 Unreadable(903, Category=room)])
        self.assertEqual(self.scan_ids('UnplacedSeparatorsScanner', d), [902])

    def test_cad_links_are_left_out_and_imports_are_not_a_default(self):
        d = doc([db.ImportInstance(911, 'link', IsLinked=True, OwnerViewId=-1),
                 db.ImportInstance(912, 'import', IsLinked=False, OwnerViewId=-1)])
        items = self.scan('ImportSymbolsScanner', d)
        self.assertEqual([i['id'] for i in items], [912])
        self.assertIn('may be in use', items[0]['warning'])
        category = [c for c in create_purge_categories() if c.id == 'import_symbols'][0]
        self.assertFalse(category.default_checked)

    def test_placed_tags_and_named_profiles_keep_their_families(self):
        d = doc(family(1000, 'OST_DoorTags', 1001, 1002) + family(1010, 'OST_WindowTags', 1011)
                + family(1020, 'OST_ProfileFamilies', 1021) + family(1030, 'OST_ProfileFamilies', 1031)
                + family(1040, 'OST_Doors', 1041)
                + [db.IndependentTag(1, type_id=1001), db.ElementType(2, params=[1021])])
        self.assertEqual(self.scan_ids('AnnotationFamiliesScanner', d), [1010])
        self.assertEqual(self.scan_ids('ProfileFamiliesScanner', d), [1030])
        self.assertEqual(self.scan_ids('UnusedFamiliesScanner', d), [1030, 1040])
        self.assertEqual(self.scan_ids('UnusedFamilyTypesScanner', d), [1002, 1011, 1031, 1041])

    def test_temporary_views_need_a_whole_word_and_no_sheet(self):
        names = ('Threshold Plan', 'Old Wing', 'temp_L1', 'Level 1 Copy 1', 'Placed test', 'Bold')
        views = []
        for i, name in enumerate(names):
            v = view(i + 101)
            v.Name, v.GetDependentViewIds = name, lambda: []
            views.append(v)
        views[2].GetDependentViewIds = lambda: [77]
        d = doc(views + [db.Viewport(50, SheetId=1, ViewId=105), db.Viewport(51, SheetId=1, ViewId=77)])
        self.assertEqual(self.scan_ids('TempWorkingViewsScanner', d), [102, 104])

    def test_attached_detail_groups_are_not_offered(self):
        d = doc([db.GroupType(301, 'Attached', Category=bic('OST_IOSAttachedDetailGroups')),
                 db.GroupType(302, 'Kit', Category=bic('OST_Doors'))])
        self.assertEqual(self.scan_ids('UnusedGroupsScanner', d), [302])

    def test_every_scanner_raises_when_it_cannot_read_the_model(self):
        class Broken(object):
            def __getattr__(self, name):
                raise RuntimeError('unreadable')
        for category in create_purge_categories():
            with self.assertRaises(Exception, msg=category.id):
                self.scan(category.scanner_class, Broken())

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
