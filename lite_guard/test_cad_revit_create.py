# -*- coding: utf-8 -*-
"""CAD / point cloud to Revit elements with a fake Revit API: level heights,
wall types for a detected thickness, elbow search, openings and their wall,
and FamiGen's CAD blocks (which are the same, where each copy goes).
Run: python3 lite_guard/test_cad_revit_create.py
"""
import ast
import io
import math
import os
import sys
import time
import types
import unittest
from types import SimpleNamespace as NS

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))
MM = 1 / 304.8


def module(name, **names):
    mod = sys.modules.setdefault(name, types.ModuleType(name))
    mod.__dict__.update(names)
    return mod


class XYZ(object):
    reads = 0

    def __init__(self, x, y, z):
        self.X, self.Y, self.Z = x, y, z

    def DistanceTo(self, o):
        XYZ.reads += 1
        return ((self.X - o.X) ** 2 + (self.Y - o.Y) ** 2 + (self.Z - o.Z) ** 2) ** 0.5

    def __sub__(self, o):
        return XYZ(self.X - o.X, self.Y - o.Y, self.Z - o.Z)

    def Normalize(self):
        n = self.DistanceTo(XYZ(0, 0, 0))
        return XYZ(self.X / n, self.Y / n, self.Z / n)

    def Negate(self):
        return XYZ(-self.X, -self.Y, -self.Z)

    def DotProduct(self, o):
        return self.X * o.X + self.Y * o.Y + self.Z * o.Z


class Collector(object):
    def __init__(self, doc):
        self.doc = doc

    def OfClass(self, kind):
        return self.doc.types


class Tx(object):
    def __init__(self, doc, name):
        pass

    def Start(self):
        pass

    def Assimilate(self):
        pass

    def Dispose(self):
        pass

    def HasStarted(self):
        return False


DB = module('Autodesk.Revit.DB', XYZ=XYZ, WallType='WallType', FilteredElementCollector=Collector,
            MaterialFunctionAssignment=NS(Structure='S'), ConnectorType=NS(End='End'))
DB.__getattr__ = lambda name: type(name, (object,), {})      # names only imported here
module('Autodesk', Revit=module('Autodesk.Revit', DB=DB))
module('System', Collections=module('System.Collections', Generic=module(
    'System.Collections.Generic', List=list)))

from Services import point_cloud_build as PCB    # noqa: E402
from Snippets import _cad_revit as CR            # noqa: E402
from Snippets._compat import level_z             # noqa: E402
from Utils import DWGFamilyHelpers as DWG        # noqa: E402


class Layers(object):
    def __init__(self, widths):
        self.rows = [NS(Function='S' if i == 1 else 'F', Width=w * MM)
                     for i, w in enumerate(widths)]
        self.Count = len(widths)

    def __getitem__(self, i):
        return self.rows[i]


class WallType(object):
    def __init__(self, doc, name, widths, refuse=False):
        self.doc, self.Name, self.widths, self.refuse = doc, name, widths, refuse
        self.Id = name

    def GetCompoundStructure(self):
        layers = Layers(self.widths)
        return NS(GetLayers=lambda: layers,
                  SetLayerWidth=lambda i, w: setattr(layers.rows[i], 'Width', w), layers=layers)

    def SetCompoundStructure(self, cs):
        if self.refuse:
            raise Exception('The compound structure is not valid.')
        self.widths = [r.Width / MM for r in cs.layers.rows]

    def Duplicate(self, name):
        new = WallType(self.doc, name, self.widths, self.refuse)
        self.doc.types.append(new)
        return new


class Doc(object):
    def __init__(self):
        self.types = []

    def Delete(self, wanted):
        self.types = [t for t in self.types if t.Id != wanted]


class WallTypes(unittest.TestCase):

    def make(self, widths, thickness, refuse=False):
        doc, result = Doc(), CR.RunResult('walls')
        base = WallType(doc, 'Ext', widths, refuse)
        doc.types.append(base)
        return doc, base, CR._wall_type_for(doc, base, thickness, {}, result), result

    def test_core_takes_the_rest(self):
        _doc, _base, wt, _result = self.make([20, 200, 20], 150)
        self.assertEqual(wt.Name, 'Ext - 150mm')
        self.assertAlmostEqual(sum(wt.widths), 150)

    def test_finishes_thicker_than_the_wall(self):
        doc, base, wt, result = self.make([60, 200, 60], 100)
        self.assertIs(wt, base)
        self.assertEqual(len(doc.types), 1)        # no "Ext - 100mm" that is 121 mm
        self.assertIn('finish layers', result.notes[0])

    def test_refused_structure_leaves_no_type(self):
        doc, base, wt, result = self.make([20, 200, 20], 150, refuse=True)
        self.assertIs(wt, base)
        self.assertEqual(len(doc.types), 1)
        self.assertTrue(result.notes)


class Elbows(unittest.TestCase):

    def test_corner_is_found(self):
        made = []

        def run(p, q):
            return NS(ConnectorManager=NS(Connectors=[
                NS(ConnectorType='End', IsConnected=False, Origin=p),
                NS(ConnectorType='End', IsConnected=False, Origin=q)])), p, q

        # The two ends sit either side of a cell border, 0.02 ft apart.
        runs = [run(XYZ(0, 0, 9), XYZ(5.99, 0, 9)), run(XYZ(6.01, 0, 9), XYZ(6.01, 7, 9))]
        doc = NS(Create=NS(NewElbowFitting=lambda a, b: made.append((a, b))))
        self.assertEqual(CR.connect_with_elbows(doc, runs), (1, 0))
        self.assertEqual(len(made), 1)

    def test_thousands_of_runs(self):
        runs = [(None, XYZ(i * 3.0, 0, 9), XYZ(i * 3.0 + 1, 0, 9)) for i in range(3000)]
        XYZ.reads, start = 0, time.time()
        self.assertEqual(CR.connect_with_elbows(None, runs), (0, 0))
        self.assertLess(XYZ.reads, 10 * len(runs))         # was every pair of ends
        self.assertLess(time.time() - start, 10)


class Levels(unittest.TestCase):

    def test_survey_based_level(self):
        self.assertEqual(level_z(NS(Elevation=120.0, ProjectElevation=10.0)), 10.0)
        self.assertEqual(level_z(NS(Elevation=10.0)), 10.0)

    def builder(self):
        b = object.__new__(PCB.ElementBuilder)
        b.doc, b.notes = None, []
        b._levels = dict((n, NS(Name=n, Elevation=z + 500, ProjectElevation=z))
                         for n, z in (('L1', 0.0), ('Slab', 1.0), ('L2', 11.0), ('L3', 22.0)))
        return b

    def test_wall_stops_at_the_next_storey(self):
        b = self.builder()
        self.assertEqual(b.storey_height('L1', 19.0), 11.0)
        self.assertEqual(b.storey_height('L1', 9.0), 9.0)
        self.assertEqual(b.storey_height('L3', 12.0), 12.0)

    def test_opening_sill_counts_from_the_level(self):
        b = self.builder()
        b.doc = NS(Regenerate=lambda: None)
        sill = NS(IsReadOnly=False, v=17.0)
        sill.AsDouble, sill.Set = (lambda: sill.v), (lambda v: setattr(sill, 'v', v))
        PCB.DB.BuiltInParameter = NS(INSTANCE_SILL_HEIGHT_PARAM='sill')
        b._set_sill(NS(get_Parameter=lambda bip: sill), 3.0)
        self.assertEqual((sill.v, b.notes), (3.0, []))
        b._set_sill(NS(get_Parameter=lambda bip: None), 3.0)
        self.assertEqual(len(b.notes), 1)

    def test_opening_of_an_unticked_wall_is_not_moved_to_another(self):
        PCB.TransactionGroup = Tx
        b = self.builder()
        hosts = []
        b.build_wall = lambda e, h=None: 'wall ' + e.LevelName
        b.build_opening = lambda e, host: hosts.append(host) or 'door'
        walls = [NS(Type='Wall', Include=on, LevelName=lv, _data={'n': lv})
                 for on, lv in ((True, 'L1'), (False, 'L2'))]
        doors = [NS(Type='Door', Include=True, LevelName='L1', _data={'host_wall_data': w._data})
                 for w in walls]
        out = b.build_all(walls + doors, 10.0)
        self.assertEqual(hosts, ['wall L1'])
        self.assertEqual((out['counts']['Door'], out['skipped']['NoHost'], out['errors']), (1, 1, 0))


class T(object):
    """2D rigid transform: turn (degrees), optional mirror in local Y, then move."""

    def __init__(self, x, y, turn=0.0, mirror=False):
        a, m = math.radians(turn), -1.0 if mirror else 1.0
        self.m = (math.cos(a), -math.sin(a) * m, math.sin(a), math.cos(a) * m)
        self.Origin, self.Determinant = XYZ(x, y, 0), m
        self.BasisX = XYZ(self.m[0], self.m[2], 0)

    def OfPoint(self, p):
        a, b, c, d = self.m
        return XYZ(a * p.X + b * p.Y + self.Origin.X, c * p.X + d * p.Y + self.Origin.Y, 0)

    @property
    def Inverse(self):
        a, b, c, d = self.m                     # orthogonal: the inverse is the transpose

        def back(p):
            x, y = p.X - self.Origin.X, p.Y - self.Origin.Y
            return XYZ(a * x + c * y, b * x + d * y, 0)
        return NS(OfPoint=back)


def line(t, p, q):
    ends = [t.OfPoint(XYZ(*(p + (0,)))), t.OfPoint(XYZ(*(q + (0,))))]
    return NS(IsBound=True, Length=ends[0].DistanceTo(ends[1]), GetEndPoint=lambda i: ends[i])


def ell(t):
    return [line(t, (0, 0), (4, 0)), line(t, (4, 0), (4, 1))]


def centre(curves):
    x0, x1, y0, y1 = DWG.get_xy_bounds(curves)
    return XYZ((x0 + x1) / 2.0, (y0 + y1) / 2.0, 0)


class CadBlocks(unittest.TestCase):

    def test_same_block_only(self):
        def key(t, curves=ell, name='chair'):
            return DWG.block_key(name, curves(t), t)
        first = key(T(0, 0))
        self.assertEqual(first, key(T(50, 20, 30)))
        self.assertNotEqual(first, key(T(50, 20, 30, mirror=True)))
        self.assertNotEqual(first, key(T(0, 0), name='desk'))
        other = lambda t: [line(t, (0, 0), (4, 0)), line(t, (0, 0), (0, 1))]   # noqa: E731
        self.assertNotEqual(first, key(T(0, 0), other))

    def test_copy_lands_on_its_cad_block(self):
        """The family is drawn from the first insertion, already turned by 90."""
        first, copy = T(10, 5, 90), T(-3, 8, 135)
        c0 = centre(ell(first))
        c1, turn = DWG.block_placement(first, c0, copy)
        self.assertAlmostEqual(math.degrees(turn), 45)
        for a, b in zip(ell(first), ell(copy)):
            for i in (0, 1):
                p, want = a.GetEndPoint(i), b.GetEndPoint(i)
                x, y = p.X - c0.X, p.Y - c0.Y
                self.assertAlmostEqual(c1.X + x * math.cos(turn) - y * math.sin(turn), want.X)
                self.assertAlmostEqual(c1.Y + x * math.sin(turn) + y * math.cos(turn), want.Y)

    def test_whole_circle_has_bounds(self):
        circle = NS(IsBound=False, Center=XYZ(5, 5, 0), Radius=2)
        self.assertEqual(DWG.get_xy_bounds([circle]), (3, 7, 3, 7))

    def test_family_is_loaded_and_placed(self):
        """pythonnet has no clr.Reference: the old load raised, was swallowed, placed 0."""
        path = os.path.join(REPO, 'lib', 'GUI', 'FamiGenDialog.py')
        with io.open(path, encoding='utf-8') as fh:
            tree = ast.parse(fh.read())
        func = next(n for n in ast.walk(tree)
                    if getattr(n, 'name', '') == '_place_family_instances')
        module('Autodesk.Revit.DB.Structure', StructuralType=NS(NonStructural=0))
        made, loaded = [], []
        family = NS(Name='Chair', GetFamilySymbolIds=lambda: [1])
        doc = NS(GetElement=lambda i: NS(IsActive=True), types=loaded,
                 Create=NS(NewFamilyInstance=lambda *a: made.append(a)))
        scope = {'load_family': lambda d, p: loaded.append(family), 'os': os, 'XYZ': XYZ,
                 'FilteredElementCollector': Collector, 'level_z': level_z}
        exec(compile(ast.Module(body=[func], type_ignores=[]), 'dialog', 'exec'), scope)
        item = NS(_placements=[(XYZ(1, 2, 0), 0.0), (XYZ(3, 4, 0), 0.0)], BlockName='Chair')
        n = scope['_place_family_instances'](NS(_doc=doc), 'C:/x/Chair.rfa', item,
                                             NS(Elevation=9.0, ProjectElevation=3.0))
        self.assertEqual((n, len(made), made[0][0].Z), (2, 2, 3.0))


if __name__ == '__main__':
    unittest.main()
