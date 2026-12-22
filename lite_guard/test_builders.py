#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Snippets/_builders.py: the one place that creates floors, ceilings and footprint roofs."""
import re
import sys
import types
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

LIB = Path(__file__).resolve().parents[1]  / 'lib'
sys.path.insert(0, str(LIB))

from Snippets import _builders as B  # noqa: E402


class NetList(list):
    Add = list.append
    Count = property(len)

    @classmethod
    def __class_getitem__(cls, _item):
        return cls


class CurveLoop(object):
    """Closed when the first start equals the last end; a curve is (start, end)."""

    def __init__(self):
        self.curves = []

    def Append(self, curve):
        self.curves.append(curve)

    def IsOpen(self):
        return not self.curves or self.curves[0][0] != self.curves[-1][1]


class Element(object):
    def __init__(self, *args):
        self.args, self.values = args, {}

    def get_Parameter(self, name):
        return SimpleNamespace(IsReadOnly=False,
                               Set=lambda value: self.values.__setitem__(name, value))


def stub_modules(clr=None):
    db = types.ModuleType('Autodesk.Revit.DB')
    db.CurveLoop = CurveLoop
    db.ModelCurveArray = type('ModelCurveArray', (), {})
    db.BuiltInParameter = SimpleNamespace(
        FLOOR_HEIGHTABOVELEVEL_PARAM='floor offset', FLOOR_PARAM_IS_STRUCTURAL='structural',
        CEILING_HEIGHTABOVELEVEL_PARAM='ceiling offset')
    db.Floor = SimpleNamespace(Create=Element)
    db.Ceiling = SimpleNamespace(Create=Element)
    generic = types.ModuleType('System.Collections.Generic')
    generic.List = NetList
    return {'clr': clr or types.ModuleType('clr'),
            'Autodesk': types.ModuleType('Autodesk'),
            'Autodesk.Revit': types.ModuleType('Autodesk.Revit'), 'Autodesk.Revit.DB': db,
            'System': types.ModuleType('System'),
            'System.Collections': types.ModuleType('System.Collections'),
            'System.Collections.Generic': generic}


SQUARE = [(1, 2), (2, 3), (3, 1)]


class BuilderTests(unittest.TestCase):
    def setUp(self):
        self.patch = patch.dict(sys.modules, stub_modules())
        self.patch.start()
        self.addCleanup(self.patch.stop)

    def test_loops_keep_openings_and_drop_open_boundaries(self):
        loops = B.make_loops([SQUARE, [(5, 6), (6, 7)], [], [(8, 9), None, (9, 8)]])
        self.assertEqual([loop.curves for loop in loops], [SQUARE, [(8, 9), (9, 8)]])

    def test_floor(self):
        floor = B.create_floor('doc', 'loops', 'type', 'level', 1.5, True)
        self.assertEqual(floor.args, ('doc', 'loops', 'type', 'level'))
        self.assertEqual(floor.values, {'floor offset': 1.5, 'structural': 1})
        self.assertEqual(B.create_floor('doc', 'loops', 'type', 'level').values, {})

    def test_ceiling_writes_the_offset_it_is_given_zero_included(self):
        # Ceiling.Create puts a new ceiling at Revit's own default height.
        self.assertEqual(B.create_ceiling('doc', 'l', 't', 'v', 0.0).values, {'ceiling offset': 0.0})
        self.assertEqual(B.create_ceiling('doc', 'l', 't', 'v').values, {})

    def test_roof_out_argument_on_both_engines(self):
        roof = object()
        create = SimpleNamespace(NewFootPrintRoof=lambda *args: (roof, args[3]))
        self.assertIs(B.create_footprint_roof(SimpleNamespace(Create=create), [], 1, 2), roof)

        class Box(object):
            def __class_getitem__(cls, _item):
                return cls
        clr = types.ModuleType('clr')
        clr.Reference = Box
        seen = []
        create = SimpleNamespace(NewFootPrintRoof=lambda *args: seen.append(args[3]) or roof)
        with patch.dict(sys.modules, {'clr': clr}):
            self.assertIs(B.create_footprint_roof(SimpleNamespace(Create=create), [], 1, 2), roof)
        self.assertIsInstance(seen[0], Box)

    def test_no_other_module_creates_them(self):
        call = re.compile(r'\b(?:Floor|Ceiling)\.Create\(|\.NewFootPrintRoof\(|\.NewFloor\(')
        found = [str(p.relative_to(LIB)) for p in LIB.rglob('*.py')
                 if p.name != '_builders.py' and call.search(p.read_text(encoding='utf-8'))]
        self.assertEqual(found, [])


if __name__ == '__main__':
    unittest.main()
