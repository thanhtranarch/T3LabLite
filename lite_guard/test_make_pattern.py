# -*- coding: utf-8 -*-
"""Make Pattern: the compiled fill grids must draw exactly the tiling the preview shows.

Every case samples the true tiling and asks the grids for ink there (nothing
missing), then samples the grids' dashes and asks the tiling (nothing extra).
Run: python3 lite_guard/test_make_pattern.py
"""
import math
import os
import sys
import unittest
from types import SimpleNamespace as NS

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))

from Pattern import patmaker  # noqa: E402
from Pattern.patmaker import PatternCompiler  # noqa: E402

TOL = 0.05


def rect(w, h):
    return [((0, 0), (w, 0)), ((w, 0), (w, h)), ((w, h), (0, h)), ((0, h), (0, 0))]


def origin(w, h, shift, columns, col, row):
    if columns:
        return col * w, (row + col * shift) * h
    return (col + row * shift) * w, row * h


def inked(grids, x, y):
    for g in grids:
        ux, uy = math.cos(g.angle), math.sin(g.angle)
        rx, ry = x - g.origin.u, y - g.origin.v
        along, across = rx * ux + ry * uy, ry * ux - rx * uy
        k = round(across / g.offset)
        if abs(across - k * g.offset) > TOL:
            continue
        if not g.segments:
            return True
        at = (along - k * g.shift) % sum(g.segments)
        if at <= g.segments[0] + TOL or at >= sum(g.segments) - TOL:
            return True
    return False


def on_tiling(lines, w, h, shift, columns, x, y):
    reach = 9
    for row in range(-reach, reach + 1):
        for col in range(-reach, reach + 1):
            ox, oy = origin(w, h, shift, columns, col, row)
            for (x1, y1), (x2, y2) in lines:
                dx, dy = x2 - x1, y2 - y1
                n = math.hypot(dx, dy)
                px, py = x - ox - x1, y - oy - y1
                along = (px * dx + py * dy) / n
                if abs(py * dx - px * dy) / n <= TOL and -TOL <= along <= n + TOL:
                    return True
    return False


class TilingTests(unittest.TestCase):

    def check(self, w, h, shift, lines, columns=False):
        comp = PatternCompiler('T', w, h, shift_ratio=shift, shift_columns=columns)
        grids = comp.compile_lines(lines)
        self.assertEqual(len(grids), len(lines))
        for row in range(-3, 4):
            for col in range(-3, 4):
                ox, oy = origin(w, h, shift, columns, col, row)
                for (x1, y1), (x2, y2) in lines:
                    for t in (.13, .37, .5, .71, .93):
                        x, y = ox + x1 + t * (x2 - x1), oy + y1 + t * (y2 - y1)
                        self.assertTrue(inked(grids, x, y), 'missing at %.0f, %.0f' % (x, y))
        for g in grids:
            ux, uy = math.cos(g.angle), math.sin(g.angle)
            down = g.segments[0] if g.segments else w
            for k in (-2, -1, 0, 1, 2):
                for t in (.07, .5, .93):
                    a = k * g.shift + t * down
                    if abs(a) > 5 * max(w, h):
                        continue
                    x = g.origin.u + a * ux - k * g.offset * uy
                    y = g.origin.v + a * uy + k * g.offset * ux
                    self.assertTrue(on_tiling(lines, w, h, shift, columns, x, y),
                                    'extra ink at %.0f, %.0f' % (x, y))

    def test_stack_bond_module_wider_than_tall(self):
        self.check(600, 300, 0, rect(600, 300))
        self.check(600, 600, 0, rect(600, 600))
        self.check(200, 400, 0, rect(200, 400))

    def test_running_bonds(self):
        for w, h in ((600, 300), (200, 400), (150, 600)):
            for shift in (0.5, 1.0 / 3.0, 0.333333, 0.25):
                self.check(w, h, shift, rect(w, h))

    def test_vertical_stagger_moves_columns(self):
        self.check(600, 300, 0.5, rect(600, 300), columns=True)

    def test_diagonals(self):
        self.check(600, 300, 0, [((0, 0), (600, 300)), ((0, 300), (600, 0))])
        self.check(600, 300, 0.5, [((0, 0), (600, 300))])
        self.check(600, 300, 0, [((100, 100), (200, 200)), ((100, 50), (400, 100))])
        self.check(600, 300, 0.5, [((0, 300), (600, 0))], columns=True)

    def test_a_line_as_long_as_its_repeat_is_solid(self):
        grids = PatternCompiler('T', 600, 300).compile_lines(rect(600, 300))
        self.assertEqual([g.segments for g in grids], [[], [], [], []])

    def test_revit_gets_positive_spaces_and_a_pat_file_negative_ones(self):
        made = []

        class Grid(object):
            def SetSegments(self, values):
                self.values = list(values)
                made.append(self)

        class Net(list):
            Add = list.append

            def __class_getitem__(cls, _):
                return cls

        class Stop(Exception):
            pass

        def stop(*_):
            raise Stop()

        comp = PatternCompiler('T', 600, 300, shift_ratio=0.5)
        comp.compile_lines(rect(600, 300))
        fakes = dict(HAS_REVIT=True, ClrList=Net, net_list=stop, DB=NS(
            FillGrid=Grid, UV=lambda u, v: (u, v), FillPattern=lambda *a: NS(SetFillGrids=None),
            FillPatternTarget=NS(Model=0, Drafting=1), FillPatternHostOrientation=NS(ToHost=0)))
        saved = dict((k, getattr(patmaker, k)) for k in fakes)
        try:
            for k, v in fakes.items():
                setattr(patmaker, k, v)
            self.assertRaises(Stop, comp.create_revit_pattern, doc=object())
        finally:
            for k, v in saved.items():
                setattr(patmaker, k, v)
        self.assertTrue(made)
        for grid in made:
            self.assertTrue(all(v > 0 for v in grid.values), grid.values)
        self.assertIn('-', comp.to_pat_string())


if __name__ == '__main__':
    unittest.main()
