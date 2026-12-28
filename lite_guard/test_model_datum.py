# -*- coding: utf-8 -*-
"""Model & Datum tools: crop / datum copy between views (Snippets/crop_sync.py,
datum_sync.py), Text to Element matching, Property Line placement, Tile Layout holes.
The shipped code runs on fake Revit geometry.

Run: python3 lite_guard/test_model_datum.py
"""
import ast
import io
import os
import sys
import types
import unittest
from types import SimpleNamespace as NS

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path[:0] = [LIB, os.path.join(REPO, 'lite_guard')]


class XYZ(object):
    def __init__(self, x=0.0, y=0.0, z=0.0):
        self.X, self.Y, self.Z = float(x), float(y), float(z)

    def t(self):
        return tuple(round(v, 6) + 0.0 for v in (self.X, self.Y, self.Z))

    def __add__(self, o):
        return XYZ(self.X + o.X, self.Y + o.Y, self.Z + o.Z)

    def __sub__(self, o):
        return XYZ(self.X - o.X, self.Y - o.Y, self.Z - o.Z)

    def __mul__(self, k):
        return XYZ(self.X * k, self.Y * k, self.Z * k)

    def DotProduct(self, o):
        return self.X * o.X + self.Y * o.Y + self.Z * o.Z

    def GetLength(self):
        return self.DotProduct(self) ** 0.5

    def DistanceTo(self, o):
        return (self - o).GetLength()


XYZ.BasisZ = XYZ(0, 0, 1)


class Line(object):
    def __init__(self, a, b):
        self.ends = (a, b)

    CreateBound = classmethod(lambda cls, a, b: cls(a, b))

    def GetEndPoint(self, i):
        return self.ends[i]


class CurveLoop(list):
    @staticmethod
    def CreateViaTransform(loop, move):
        return CurveLoop(Line(c.ends[0] + move, c.ends[1] + move) for c in loop)


class Collector(object):
    def __init__(self, doc, *view):
        self.doc, self.items = doc, []

    def OfClass(self, cls):
        self.items = self.doc.elements.get(cls, [])
        return self

    OfCategory = OfClass

    def WhereElementIsNotElementType(self):
        return self

    def ToElements(self):
        return list(self.items)

    def __iter__(self):
        return iter(self.items)


class Txn(object):
    outcome = 'Committed'

    def __init__(self, doc, name):
        self.state = 'new'

    def Start(self):
        self.state = 'started'

    def Commit(self):
        self.state = 'done'
        return self.outcome

    def RollBack(self):
        self.state = 'done'

    def HasStarted(self):
        return self.state != 'new'

    def HasEnded(self):
        return self.state == 'done'

    def Dispose(self):
        pass


class Names(object):
    def __getattr__(self, name):
        if name.startswith('__'):
            raise AttributeError(name)
        return name


DB = types.ModuleType('Autodesk.Revit.DB')
for key, value in dict(
        XYZ=XYZ, Line=Line, Arc=type('Arc', (), {}), CurveLoop=CurveLoop, Grid='Grid', Level='Level',
        FilteredElementCollector=Collector, Transaction=Txn,
        TransactionStatus=NS(Committed='Committed'), ViewType=Names(), BuiltInCategory=Names(),
        BuiltInParameter=Names(), DatumEnds=Names(), DatumExtentType=Names(),
        Transform=NS(CreateTranslation=lambda v: v), SketchPlane=NS(Create=lambda d, p: p),
        Plane=NS(CreateByNormalAndOrigin=lambda n, o: o)).items():
    setattr(DB, key, value)
revit_pkg = types.ModuleType('Autodesk.Revit')
revit_pkg.DB = DB
sys.modules.update({'Autodesk': types.ModuleType('Autodesk'), 'Autodesk.Revit': revit_pkg,
                    'Autodesk.Revit.DB': DB})

from Snippets import crop_sync as CS                    # noqa: E402
from Snippets import datum_sync as DS                   # noqa: E402
from Snippets._compat import committed, disposing       # noqa: E402
from GUI import TileLayoutCore as TC                    # noqa: E402


def lift(file_name, names, **scope):
    """The named top-level functions / constants (or methods of a class) of a dialog."""
    path = os.path.join(LIB, 'GUI', file_name)
    with open(path, encoding='utf-8') as f:
        tree = ast.parse(f.read())
    nodes = []
    for node in ast.walk(tree):
        if isinstance(node, ast.FunctionDef) and node.name in names:
            nodes.append(node)
        elif isinstance(node, ast.Assign) and getattr(node.targets[0], 'id', None) in names:
            nodes.append(node)
    exec(compile(ast.Module(body=nodes, type_ignores=[]), path, 'exec'), scope)
    return scope


def rectangle(z=0.0):
    p = [XYZ(0, 0, z), XYZ(10, 0, z), XYZ(10, 6, z), XYZ(0, 6, z)]
    return CurveLoop(Line(a, b) for a, b in zip(p, p[1:] + p[:1]))


class Crop(unittest.TestCase):
    def view(self, z, direction=None):
        """Accepts only a loop on its own plane, as Revit does."""
        view = NS(shape='old', CropBoxActive=False, CropBoxVisible=False, Origin=XYZ(0, 0, z),
                  ViewDirection=direction or XYZ(0, 0, 1), get_Parameter=lambda p: None)
        view.GetCropRegionShapeManager = lambda: NS(
            CanHaveShape=True, SetCropShape=lambda s: setattr(view, 'shape', s),
            IsCropRegionShapeValid=lambda s: all(
                abs(c.GetEndPoint(0).Z - z) < 1e-9 for c in s))
        return view

    def test_shape_follows_the_target_plane(self):
        view = self.view(12.0)
        self.assertTrue(CS.sync_crop_to_view(None, view, CS.ViewCropData(
            is_active=True, is_visible=True, curve_loops=[rectangle()])))
        self.assertEqual({c.GetEndPoint(0).Z for c in view.shape}, {12.0})
        self.assertTrue(view.CropBoxActive)

    def test_a_shape_that_does_not_fit_raises_and_keeps_the_old_one(self):
        view = self.view(12.0, direction=XYZ(0, -1, 0))        # a section
        with self.assertRaisesRegex(ValueError, 'does not fit'):
            CS.sync_crop_to_view(None, view, CS.ViewCropData(
                is_active=True, is_visible=True, curve_loops=[rectangle()]))
        self.assertEqual(view.shape, 'old')


class Datums(unittest.TestCase):
    def sync(self, source, right, target):
        """Level line `source` copied into a section whose own line is `target`."""
        out = []
        level = NS(Name='L1', GetCurvesInView=lambda kind, v: [Line(*target)],
                   IsCurveValidInView=lambda kind, v, c: True,
                   SetDatumExtentType=lambda *a: None,
                   SetCurveInView=lambda kind, v, c: out.append(c),
                   GetLeader=lambda *a: None)
        view = NS(Id=1, ViewType='Section', RightDirection=right)
        problems = []
        n = DS.sync_levels_to_view(NS(elements={'Level': [level]}), view,
                                   {'L1': DS.LevelViewData('L1', curves=[Line(*source)])},
                                   problems=problems)
        return n, [c.GetEndPoint(i).t() for c in out for i in (0, 1)], problems

    def test_parallel_section_takes_the_ends_on_its_own_plane(self):
        n, ends, problems = self.sync((XYZ(-5, 0, 10), XYZ(25, 0, 10)), XYZ(1, 0, 0),
                                      (XYZ(0, 40, 10), XYZ(20, 40, 10)))
        self.assertEqual((n, ends, problems), (1, [(-5, 40, 10), (25, 40, 10)], []))

    def test_section_at_45_degrees(self):
        k = 0.5 ** 0.5
        n, ends, _ = self.sync((XYZ(-3, -3, 10), XYZ(9, 9, 10)), XYZ(k, k, 0),
                               (XYZ(0, 2, 10), XYZ(5, 7, 10)))
        self.assertEqual((n, ends), (1, [(-4, -2, 10), (8, 10, 10)]))

    def test_a_section_facing_another_way_is_reported(self):
        n, ends, problems = self.sync((XYZ(-5, 0, 10), XYZ(25, 0, 10)), XYZ(0, 1, 0),
                                      (XYZ(3, 0, 10), XYZ(3, 20, 10)))
        self.assertEqual((n, ends), (0, []))
        self.assertIn('level L1: extents not copied', problems[0])

    def test_a_failing_datum_is_reported_not_swallowed(self):
        def fail(*a):
            raise RuntimeError('pinned by scope box')
        grid = NS(Name='A', GetCurvesInView=fail)
        problems = []
        self.assertEqual(DS.sync_grids_to_view(
            NS(elements={'Grid': [grid]}), NS(Id=1, ViewType='FloorPlan'),
            {'A': DS.GridViewData('A', curves=['c'])}, problems=problems), 0)
        self.assertEqual(problems, ['grid A: pinned by scope box'])


class TextMatching(unittest.TestCase):
    def setUp(self):
        scope = lift('TextToElementDialog.py', {'_on_paper', '_paper_box', '_note_marks',
                                                '_touches', '_distance'}, XYZ=XYZ)
        methods = {k: scope[k] for k in ('_on_paper', '_paper_box', '_note_marks', '_touches',
                                         '_distance')}
        self.dialog = type('D', (), methods)()

    def box(self, a, b):
        return NS(Min=XYZ(*a), Max=XYZ(*b), Transform=NS(OfPoint=lambda p: p))

    def touches(self, view, note, element, tolerance=0.1):
        box = self.dialog._paper_box(element, view)
        text = NS(get_BoundingBox=lambda v: note, Coord=None, GetLeaders=lambda: [])
        return any(self.dialog._touches(m, box, tolerance)
                   for m in self.dialog._note_marks(text, view))

    def test_section_matches_what_is_drawn_together(self):
        # Looking along Y: the note lies on the view plane, the wall 30 ft behind it.
        section = NS(RightDirection=XYZ(1, 0, 0), UpDirection=XYZ(0, 0, 1))
        note = self.box((4, 0, 4), (6, 0, 5))
        self.assertTrue(self.touches(section, note, self.box((0, 30, 0), (10, 31, 10))))
        self.assertFalse(self.touches(section, note, self.box((0, 0, 20), (10, 1, 30))))

    def test_plan_still_ignores_height(self):
        plan = NS(RightDirection=XYZ(1, 0, 0), UpDirection=XYZ(0, 1, 0))
        note = self.box((4, 4, 0), (6, 5, 0))
        self.assertTrue(self.touches(plan, note, self.box((0, 0, 20), (10, 10, 30))))
        self.assertFalse(self.touches(plan, note, self.box((8, 8, 0), (10, 10, 30))))


class PropertyLine(unittest.TestCase):
    def draw(self, turn=0.0, base=(100, 50, 7), category='Model Lines', view='FloorPlan'):
        import math
        made = []

        def shared(p):
            c, s = math.cos(turn), math.sin(turn)
            return NS(EastWest=p.X * c - p.Y * s, NorthSouth=p.X * s + p.Y * c)

        doc = NS(elements={'OST_ProjectBasePoint': [NS(Position=XYZ(*base))]},
                 ActiveProjectLocation=NS(GetProjectPosition=shared),
                 ActiveView=NS(ViewType=view, Origin=XYZ(0, 0, 3)),
                 Create=NS(NewModelCurve=lambda c, plane: made.append(('model', c, plane)),
                           NewDetailCurve=lambda v, c: made.append(('detail', c, None))))
        scope = lift('PropertyLineDialog.py', {
            'create_property_lines_in_revit', 'get_project_base_point', 'get_survey_point',
            'true_north_axes', '_create_model_lines', '_create_model_lines_from_pts',
            '_create_detail_lines', 'LINE_CAT_PROPERTY'},
            DB=DB, disposing=disposing, committed=committed, logger=NS(error=lambda *a: None))
        # 20 m east, 10 m north.
        corners = [{'x': x, 'y': y} for x, y in ((0, 0), (0, 20), (10, 20), (10, 0))]
        count, kind = scope['create_property_lines_in_revit'](
            doc, [(0, 0)] * 4, 2.0, category, vn2000_points=corners)
        return count, kind, made

    def test_drawn_round_the_base_point_on_a_plane_through_the_lines(self):
        count, _, made = self.draw()
        self.assertEqual(count, 4)
        a, b = made[0][1].ends
        self.assertAlmostEqual(b.X - a.X, 20 / 0.3048, 4)
        self.assertAlmostEqual((a.X + b.X) / 2, 100, 4)
        self.assertEqual((a.Z, made[0][2].Z), (9.0, 9.0))      # base point 7 + elevation 2

    def test_true_north_turns_the_boundary(self):
        import math
        _, _, made = self.draw(turn=math.radians(90))
        # Internal X points north here, so the 20 m east side runs along -Y.
        a, b = made[0][1].ends
        self.assertAlmostEqual(b.X - a.X, 0, 4)
        self.assertAlmostEqual(b.Y - a.Y, -20 / 0.3048, 4)

    def test_detail_lines_say_what_was_really_drawn(self):
        _, kind, made = self.draw(category='Detail Lines')
        self.assertEqual((kind, made[0][0], made[0][1].ends[0].Z), ('detail lines', 'detail', 3.0))
        _, kind, made = self.draw(category='Detail Lines', view='Section')
        self.assertEqual(made[0][0], 'model')
        self.assertTrue(kind.startswith('model lines ('), kind)


class TilePreview(unittest.TestCase):
    """The preview tiles are real Generic Models: the user is told before they are drawn."""

    def test_asks_with_the_count_and_cancel_draws_nothing(self):
        path = os.path.join(LIB, 'GUI', 'TileLayoutDialog.py')
        with io.open(path, encoding='utf-8-sig') as f:
            window = [n for n in ast.parse(f.read()).body
                      if getattr(n, 'name', None) == 'TileLayoutWindow'][0]
        fn = [n for n in window.body if getattr(n, 'name', None) == '_apply_selection']
        asked = []
        ns = {'PREVIEW_DS_NAME': 'T3Lab TileLayout Preview',
              'confirm': lambda text, **k: asked.append((text, k['details']))}
        exec(compile(ast.Module(body=fn, type_ignores=[]), path, 'exec'), ns)
        piece = lambda kind, n: types.SimpleNamespace(piece_type=kind, fragments=[0] * n)
        option = types.SimpleNamespace(option_id=1, pieces=[piece('full', 1), piece('cut', 2),
                                                            piece('waste', 1)])
        floor = types.SimpleNamespace(chosen_option_id=1, options=[option])
        ns['_apply_selection'](types.SimpleNamespace(_floors=[floor]))      # Cancel: no progress
        self.assertIn('3 tile part(s) for 1 floor(s) as Generic Models', asked[0][0])
        self.assertIn('Comments = "T3Lab TileLayout Preview"', asked[0][1])


class TileHoles(unittest.TestCase):
    SQUARE = [TC.V2(0, 0), TC.V2(10, 0), TC.V2(10, 10), TC.V2(0, 10)]

    def area(self, holes, tile=1.0):
        grid = TC.TileGrid(tile, tile, 0.0, 'straight', 0.0, 0.0, 0.0)
        engine = TC.NestingEngine(tile, tile, False, self.SQUARE, holes)
        # A 'waste' piece redraws the whole tile for reference.
        pieces = [p for p in engine.process(grid.generate(self.SQUARE))
                  if p.piece_type != 'waste']
        return sum(TC.poly_area(f) for p in pieces for f in p.fragments), len(pieces)

    def test_nothing_is_laid_in_a_shaft(self):
        shaft = [TC.V2(3, 3), TC.V2(6, 3), TC.V2(6, 6), TC.V2(3, 6)]
        area, count = self.area([shaft])
        self.assertAlmostEqual(area, 100 - 9, 6)
        self.assertEqual(count, 100 - 9)
        self.assertAlmostEqual(self.area([])[0], 100, 6)

    def test_holes_inside_one_tile_and_across_tiles(self):
        small = [TC.V2(1.2, 1.2), TC.V2(1.6, 1.3), TC.V2(1.4, 1.7)]
        ell = [TC.V2(4.5, 4.5), TC.V2(7.5, 4.5), TC.V2(7.5, 5.5), TC.V2(5.5, 5.5),
               TC.V2(5.5, 7.5), TC.V2(4.5, 7.5)]
        area, _ = self.area([small, ell])
        self.assertAlmostEqual(area, 100 - TC.poly_area(small) - TC.poly_area(ell), 6)


if __name__ == '__main__':
    unittest.main()
