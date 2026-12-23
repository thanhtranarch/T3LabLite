# -*- coding: utf-8 -*-
"""Snippets/_auto_dimension.py on a building at an angle to the model axes, with
Revit doubles (2026-12-23: grids at 45° were all skipped, 0 dimensions).

Run: python lite_guard/test_auto_dimension_frame.py
"""
import math
import os
import sys
import types
import unittest
from unittest.mock import MagicMock

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'lib')
sys.path.insert(0, LIB)


class XYZ(object):
    def __init__(self, x=0.0, y=0.0, z=0.0):
        self.X, self.Y, self.Z = x, y, z


class Line(object):
    def __init__(self, a, b):
        self.a, self.b = a, b
        size = math.hypot(b.X - a.X, b.Y - a.Y)
        self.Direction = XYZ((b.X - a.X) / size, (b.Y - a.Y) / size)

    CreateBound = classmethod(lambda cls, a, b: cls(a, b))

    def GetEndPoint(self, i):
        return self.b if i else self.a


class Arc(object):
    pass


class Reference(object):
    def __init__(self, elem):
        self.elem = elem


class GeometryInstance(object):
    pass


DB = MagicMock()
for cls in (XYZ, Line, Reference, GeometryInstance):
    setattr(DB, cls.__name__, cls)
for name in ('Autodesk', 'Autodesk.Revit'):
    sys.modules[name] = types.ModuleType(name)
sys.modules['Autodesk.Revit.DB'] = DB
for name in ('Snippets._compat', 'Snippets.revit_handlers'):
    sys.modules[name] = MagicMock()

from Snippets import _auto_dimension as ad                          # noqa: E402


class Id(object):
    def __init__(self, value):
        self.Value = value


class Grid(object):
    """A straight grid whose curves carry no Reference, as Revit 2026 gave them."""

    def __init__(self, curve):
        self.Curve = curve

    def GetCurvesInView(self, _extent, _view):
        return [types.SimpleNamespace(Reference=None)]

    def get_Geometry(self, _options):
        return None


def turned(u, v, deg):
    a = math.radians(deg)
    return XYZ(u * math.cos(a) - v * math.sin(a), u * math.sin(a) + v * math.cos(a))


def grid_net(deg, us=(30, 0, 10), vs=(0, 20)):
    """Grids at u = us and v = vs of a building turned by deg."""
    return ([Grid(Line(turned(u, -5, deg), turned(u, 50, deg))) for u in us]
            + [Grid(Line(turned(-5, v, deg), turned(50, v, deg))) for v in vs])


def view(deg=0):
    return types.SimpleNamespace(RightDirection=turned(1, 0, deg), Name='V')


class FrameTests(unittest.TestCase):
    def test_world_building_keeps_world_axes(self):
        for v in (view(0), view(90)):
            self.assertTrue(ad._plan_frame(grid_net(0), v).is_world)
        self.assertTrue(ad._plan_frame([], view()).is_world)

    def test_turned_building_keeps_every_grid_in_order(self):
        for deg in (45, -45, 30, 12.5):
            fr = ad._plan_frame(grid_net(deg), view(deg))
            v, h = ad._separate_grids(fr, grid_net(deg))
            self.assertEqual((len(v), len(h)), (3, 2), deg)
            for got, want in zip([ad._grid_pos(fr, g, 'X') for g in v], (0, 10, 30)):
                self.assertAlmostEqual(got, want)

    def test_majority_wins_and_the_odd_grid_is_dropped(self):
        grids = grid_net(45) + [Grid(Line(XYZ(0, 0), XYZ(0, 9)))]
        fr = ad._plan_frame(grids, view(45))
        self.assertEqual(sum(len(x) for x in ad._separate_grids(fr, grids)), 5)

    def test_point_is_the_inverse_of_coord(self):
        fr = ad._plan_frame(grid_net(30), view(30))
        p = fr.point(3.0, 4.0, 7.0)
        self.assertAlmostEqual(fr.coord(p, 'X'), 3.0)
        self.assertAlmostEqual(fr.coord(p, 'Y'), 4.0)
        self.assertEqual(p.Z, 7.0)

    def test_box_is_measured_on_the_solids(self):
        corners = [turned(u, v, 45) for u in (0, 10) for v in (0, 0.5)]
        edge = types.SimpleNamespace(Tessellate=lambda: corners)
        wall = types.SimpleNamespace(
            Id=Id(1), get_Geometry=lambda _o: [types.SimpleNamespace(Edges=[edge])])
        box = ad._plan_frame(grid_net(45), view(45)).box(wall, None)
        self.assertAlmostEqual(box.Max.X - box.Min.X, 10.0)
        self.assertAlmostEqual(box.Max.Y - box.Min.Y, 0.5)

    def test_grid_without_curve_reference_uses_the_element(self):
        grid = grid_net(45)[0]
        ref = ad._get_grid_reference(grid, view())
        self.assertIsInstance(ref, Reference)
        self.assertIs(ref.elem, grid)


if __name__ == '__main__':
    unittest.main()
