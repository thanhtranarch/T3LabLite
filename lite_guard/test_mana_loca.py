# -*- coding: utf-8 -*-
"""ManaLoca's Revit handler: rows of another project are refused, moves start from
where the element is now, a rollback is not a success, Clear keeps the user's
overrides. The classes are lifted out of the shipped source and run on fakes.

Run: python3 lite_guard/test_mana_loca.py
"""
import ast
import io
import os
import sys
import unittest
from types import SimpleNamespace as NS

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'lib')
sys.path.insert(0, LIB)
from Snippets import _units as U                    # noqa: E402
from Snippets._compat import disposing, short_error  # noqa: E402

NAMES = ('ODD_TOL_MM', 'EDIT_TOL_MM', 'METRIC_STEPS_MM', 'IMPERIAL_STEPS_MM', 'ODD_RED',
         'unit_steps', 'step_text', 'format_coord', 'parse_coord', 'is_odd', 'ElementData',
         'LocationManagerHandler')


class XYZ(object):
    def __init__(self, x, y, z):
        self.X, self.Y, self.Z = x, y, z

    def Subtract(self, o):
        return XYZ(self.X - o.X, self.Y - o.Y, self.Z - o.Z)

    def GetLength(self):
        return (self.X ** 2 + self.Y ** 2 + self.Z ** 2) ** 0.5

    def DistanceTo(self, o):
        return self.Subtract(o).GetLength()


XYZ.Zero = XYZ(0, 0, 0)


class Color(object):
    def __init__(self, r, g, b, valid=True):
        self.Red, self.Green, self.Blue, self.IsValid = r, g, b, valid


Color.InvalidColorValue = Color(0, 0, 0, False)


class Overrides(object):
    def __init__(self, color=None, halftone=False):
        self.SurfaceForegroundPatternColor = self.CutForegroundPatternColor = \
            color or Color.InvalidColorValue
        self.Halftone, self.pattern = halftone, -1

    def SetCutForegroundPatternColor(self, c):
        self.CutForegroundPatternColor = c

    def SetSurfaceForegroundPatternColor(self, c):
        self.SurfaceForegroundPatternColor = c

    def SetCutForegroundPatternId(self, i):
        self.pattern = i

    SetSurfaceForegroundPatternId = SetCutForegroundPatternId


class View(object):
    def __init__(self):
        self.overrides = {}

    def GetElementOverrides(self, eid):
        return self.overrides.setdefault(eid, Overrides())

    def SetElementOverrides(self, eid, ogs):
        self.overrides[eid] = ogs


class Element(object):
    LevelId = -1
    Category = None

    def __init__(self, eid, x, host=None):
        self.Id, self.Name, self.Host = eid, 'E%d' % eid, host
        self.Location = NS(Point=XYZ(x, 0.0, 0.0))

    def get_Parameter(self, _bip):
        return None


class Doc(object):
    IsValidObject = True

    def __init__(self, title, *elements):
        self.Title, self.elements = title, dict((e.Id, e) for e in elements)

    def GetElement(self, eid):
        return self.elements.get(eid)

    def Equals(self, other):
        return self is other

    def Regenerate(self):
        pass

    def move(self, eid, step):
        for e in self.elements.values():            # a hosted element follows its host
            if e.Id == eid or (e.Host is not None and e.Host.Id == eid):
                p = e.Location.Point
                e.Location = NS(Point=XYZ(p.X + step.X, p.Y + step.Y, p.Z + step.Z))


class Txn(object):
    commits = True

    def __init__(self, doc, name):
        self.before = dict((i, e.Location) for i, e in doc.elements.items())
        self.doc = doc

    def Start(self):
        pass

    def Dispose(self):
        pass

    def commit(self):
        if not Txn.commits:
            for i, loc in self.before.items():
                self.doc.elements[i].Location = loc
        return Txn.commits


def load():
    path = os.path.join(LIB, 'GUI', 'ManaLocaDialog.py')
    with io.open(path, encoding='utf-8') as fh:
        tree = ast.parse(fh.read())
    tree.body = [n for n in tree.body
                 if getattr(n, 'name', None) in NAMES
                 or (isinstance(n, ast.Assign) and getattr(n.targets[0], 'id', '') in NAMES)]
    types = NS(XYZ=XYZ, ElementData=None, Tx=Txn, Color=Color, OGS=Overrides, eid_value=lambda i: i,
               EId=NS(InvalidElementId=-1), BIP=NS(FAMILY_LEVEL_PARAM=1, SCHEDULE_LEVEL_PARAM=2),
               ETU=NS(MoveElement=lambda doc, eid, step: doc.move(eid, step)))
    scope = dict(MILLIMETERS=U.MILLIMETERS, paper_unit=U.paper_unit, _T=types, revit=NS(),
                 IExternalEventHandler=object, clr_namespace=lambda n: n, disposing=disposing,
                 short_error=short_error, committed=lambda t: t.commit(), Action=lambda f: f,
                 project_length_unit=lambda d: U.LengthUnit('millimeters'),
                 logger=NS(debug=print, error=print))
    exec(compile(tree, path, 'exec'), scope)
    types.ElementData = scope['ElementData']
    return scope


S = load()
FT = 304.8


class HandlerTests(unittest.TestCase):
    def setUp(self):
        Txn.commits = True
        self.status = []
        self.wall = Element(1, 0.0)
        self.door = Element(2, 5.0, host=self.wall)
        self.doc = Doc('A', self.wall, self.door)
        self.view = View()
        self.window = NS(all_elements=[], _modal=False, _unit=U.LengthUnit('millimeters'),
                         _set_status=self.status.append, _on_applied=self.status.append,
                         Dispatcher=NS(Invoke=lambda f: f()))
        self.window._set_data = lambda rows, unit: setattr(self.window, 'all_elements', rows)
        self.h = S['LocationManagerHandler'](self.window)
        self.h._send_data([S['ElementData'](e, self.doc, S['_T']) for e in (self.door, self.wall)],
                          self.doc)

    def run_on(self, doc, action):
        S['revit'].doc, S['revit'].uidoc = doc, NS(ActiveView=self.view)
        self.h.queue.append(action)
        self.h.Execute(None)
        return self.status[-1]

    def row(self, eid):
        return [r for r in self.window.all_elements if r.id_val == eid][0]

    def x(self, eid):
        return self.doc.elements[eid].Location.Point.X

    def test_rows_of_another_project_move_nothing(self):
        copy = Doc('Copy of A', Element(1, 0.0), Element(2, 5.0))
        self.row(1).X = 1 * FT
        for action in S['LocationManagerHandler'].ROW_ACTIONS:
            self.assertIn('"Copy of A" is active now', self.run_on(copy, action))
        self.assertEqual(copy.elements[1].Location.Point.X, 0.0)
        self.assertEqual(self.view.overrides, {})

    def test_a_closed_source_project_is_refused(self):
        class Closed(Doc):
            @property
            def IsValidObject(self):
                raise RuntimeError('closed')
        self.h._rows_doc = Closed('A')
        self.assertIn('Nothing was changed', self.run_on(self.doc, 'ApplyChanges'))

    def test_a_door_that_followed_its_wall_is_not_moved_twice(self):
        self.row(1).X, self.row(2).X = 1 * FT, 6 * FT
        self.assertEqual(self.run_on(self.doc, 'ApplyChanges'), 'Moved 2 element(s).')
        self.assertAlmostEqual(self.x(1), 1.0)
        self.assertAlmostEqual(self.x(2), 6.0)

    def test_rows_that_moved_along_are_read_again(self):
        self.row(1).X = 1 * FT
        self.run_on(self.doc, 'ApplyChanges')
        self.assertAlmostEqual(self.row(2).X, 6 * FT)
        self.assertFalse(self.row(2).is_edited())

    def test_an_untouched_axis_keeps_what_the_model_has_now(self):
        self.row(1).X = 1 * FT
        self.wall.Location = NS(Point=XYZ(0.0, 9.0, 0.0))       # moved in Revit meanwhile
        self.run_on(self.doc, 'ApplyChanges')
        self.assertAlmostEqual(self.wall.Location.Point.Y, 9.0)

    def test_an_element_without_a_position_is_left_out(self):
        lost = Element(3, 0.0)
        lost.Location = object()
        lost.get_BoundingBox = lambda view: None
        rows = self.h._build_data([lost, self.wall], (), self.doc)
        self.assertEqual([r.id_val for r in rows], [1])

    def test_a_rollback_is_not_reported_as_moved(self):
        Txn.commits = False
        self.row(1).X = 1 * FT
        self.assertIn('Not moved', self.run_on(self.doc, 'ApplyChanges'))
        self.assertTrue(self.row(1).is_edited(), 'the edit must stay pending')

    def test_failures_are_counted_and_stay_yellow(self):
        self.row(1).X, self.row(2).X = 1 * FT, 9 * FT
        move = S['_T'].ETU.MoveElement

        def pinned(doc, eid, step):
            if eid == 2:
                raise RuntimeError('pinned')
            move(doc, eid, step)
        S['_T'].ETU.MoveElement = pinned
        try:
            msg = self.run_on(self.doc, 'ApplyChanges')
        finally:
            S['_T'].ETU.MoveElement = move
        self.assertIn('Moved 1 element(s). 1 failed (2: pinned)', msg)
        self.assertTrue(self.row(2).is_edited())
        self.assertAlmostEqual(self.row(2).X, 9 * FT)

    def test_pinned_and_grouped_rows_are_skipped_and_counted(self):
        self.wall.Pinned, self.door.GroupId = True, 77
        self.row(1).X, self.row(2).X = 1 * FT, 9 * FT
        self.assertIn('Moved 0 element(s). 2 skipped: pinned or in a group.',
                      self.run_on(self.doc, 'ApplyChanges'))
        self.assertEqual((self.x(1), self.x(2)), (0.0, 5.0))
        self.assertTrue(self.row(1).is_edited())

    def line(self, *ends):
        element = Element(9, 0.0)
        points = [XYZ(x / FT, 0.0, 0.0) for x in ends]
        element.Location = NS(Curve=NS(
            GetEndPoint=lambda i: points[i],
            Evaluate=lambda at, normalized: XYZ(sum(ends) / 2.0 / FT, 0.0, 0.0)))
        return S['ElementData'](element, self.doc, S['_T'])

    def test_a_line_is_odd_by_its_ends_not_by_its_middle(self):
        self.assertFalse(self.line(0.0, 3001.0).is_odd())      # middle 1500.5
        row = self.line(0.4, 3000.6)                            # middle 1500.5 -> both ends off
        self.assertTrue(row.is_odd())
        self.assertFalse(row.has_point)
        self.assertTrue(self.row(1).has_point)

    def test_clear_takes_only_the_red_away(self):
        mine = Overrides(color=Color(0, 0, 255), halftone=True)
        self.view.overrides = {1: Overrides(halftone=True), 2: mine}
        self.h._paint(self.view.overrides[1], Color(255, 0, 0), 7)
        self.assertIn('from 1 elements', self.run_on(self.doc, 'ClearOverrides'))
        self.assertFalse(self.view.overrides[1].SurfaceForegroundPatternColor.IsValid)
        self.assertTrue(self.view.overrides[1].Halftone)
        self.assertEqual(self.view.overrides[2].SurfaceForegroundPatternColor.Blue, 255)

    def test_actions_raised_together_all_run(self):
        seen = []
        self.h._run = lambda app: seen.append(self.h.action)
        self.h.queue = ['SelectRows', 'ApplyChanges']
        self.h.Execute(None)
        self.assertEqual(seen, ['SelectRows', 'ApplyChanges'])


if __name__ == '__main__':
    unittest.main()
