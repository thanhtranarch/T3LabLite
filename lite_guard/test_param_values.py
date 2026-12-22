# -*- coding: utf-8 -*-
"""Snippets/param_values.py against stand-ins for Revit parameters, and Contains
Manager's aggregation, which used to add up feet.

Run: python3 lite_guard/test_param_values.py
"""
import ast
import os
import sys
import types
import unittest
from types import SimpleNamespace as NS

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'lib')
sys.path.insert(0, LIB)

KIND = NS(String='String', Integer='Integer', Double='Double', ElementId='ElementId')
FEET = {'mm': 304.8, 'm2': 0.09290304, 'general': 1.0}     # shown = internal * factor
UNIT = {'length': 'mm', 'area': 'm2', 'number': 'general'}


def shown(value, spec):
    text = '%g' % round(value * FEET[UNIT[spec]], 2)
    return text + (u' m²' if spec == 'area' else '')


autodesk, revit, db = types.ModuleType('Autodesk'), types.ModuleType('Autodesk.Revit'), \
    types.ModuleType('Autodesk.Revit.DB')
db.StorageType = KIND
db.UnitUtils = NS(ConvertFromInternalUnits=lambda v, unit: v * FEET[unit],
                  ConvertToInternalUnits=lambda v, unit: v / FEET[unit])
db.UnitFormatUtils = NS(Format=lambda units, spec, v, edit: shown(v, spec.TypeId))
revit.DB, autodesk.Revit = db, revit
sys.modules.update({'Autodesk': autodesk, 'Autodesk.Revit': revit, 'Autodesk.Revit.DB': db})

from Snippets import param_values as pv      # noqa: E402


class Param(object):
    """`value` is in internal units for a Double; None = no value yet."""

    def __init__(self, kind, value=None, spec='number', read_only=False, yes_no=False, name='P'):
        self.StorageType, self.value, self.IsReadOnly = kind, value, read_only
        self.spec, self.yes_no, self.refuse = spec, yes_no, False
        self.Definition = NS(Name=name, GetDataType=lambda: NS(TypeId=spec))

    HasValue = property(lambda self: self.value is not None)

    def GetUnitTypeId(self):
        return UNIT[self.spec]

    def AsString(self):
        return self.value

    AsInteger = AsDouble = AsElementId = AsString

    def AsValueString(self):
        if self.StorageType == KIND.Double:
            return shown(self.value, self.spec)
        if self.yes_no:
            return 'Yes' if self.value else 'No'
        return str(self.value)

    def Set(self, value):
        want = {KIND.String: str, KIND.Integer: int, KIND.Double: float}.get(self.StorageType, object)
        if not isinstance(value, want):
            raise TypeError('No method matches given arguments')
        if self.refuse:
            return False
        self.value = value
        return True

    def SetValueString(self, text):
        if self.yes_no and text in ('Yes', 'No'):
            self.value = int(text == 'Yes')
            return True
        try:
            self.value = float(text.split()[0]) / FEET[UNIT[self.spec]]
        except ValueError:
            return False
        return self.StorageType == KIND.Double


def mm(value, **kw):
    return Param(KIND.Double, value / 304.8, 'length', **kw)


class Read(unittest.TestCase):
    def test_text_is_what_revit_shows(self):
        self.assertEqual(pv.read_text(mm(1200)), '1200')
        self.assertEqual(pv.read_text(Param(KIND.Integer, 1, yes_no=True)), 'Yes')
        self.assertEqual(pv.read_text(Param(KIND.String, None)), '')
        self.assertEqual(pv.read_text(Param(KIND.Double)), '')
        self.assertEqual(pv.read_text(None), '')

    def test_names(self):
        elem = NS(Parameters=[Param(KIND.String, name='Mark'), mm(1, name='Length', read_only=True),
                              Param(KIND.Integer, name='Count')])
        self.assertEqual(pv.names([elem]), ['Count', 'Length', 'Mark'])
        self.assertEqual(pv.names([elem], writable=True), ['Count', 'Mark'])
        self.assertEqual(pv.names([elem], writable=True, text_only=True), ['Mark'])


class Write(unittest.TestCase):
    def test_number_text_is_read_in_project_units(self):
        target = mm(0)
        self.assertEqual(pv.write_text(target, '1200'), '')
        self.assertAlmostEqual(target.value, 1200 / 304.8)

    def test_reasons(self):
        number = Param(KIND.Integer, 7)
        self.assertEqual(pv.write_text(None, 'x'), pv.NOT_FOUND)
        self.assertEqual(pv.write_text(Param(KIND.String, 'a', read_only=True), 'x'), pv.READ_ONLY)
        self.assertEqual(pv.write_text(mm(1), 'abc'), "'abc' is not a valid value")
        self.assertEqual(pv.write_text(number, '12.5'), "'12.5' is not a whole number")
        self.assertEqual(pv.write_text(number, ''), 'no value for a number')
        self.assertIn('element references', pv.write_text(Param(KIND.ElementId, 5), '6'))
        self.assertEqual(number.value, 7)
        refused = Param(KIND.String, 'a')
        refused.refuse = True
        self.assertEqual(pv.write_text(refused, 'x'), "Revit refused 'x'")

    def test_whole_numbers_and_yes_no(self):
        number, flag = Param(KIND.Integer, 0), Param(KIND.Integer, 0, yes_no=True)
        self.assertEqual((pv.write_text(number, '3.0'), number.value), ('', 3))
        self.assertEqual((pv.write_text(flag, 'Yes'), flag.value), ('', 1))

    def test_an_emptied_excel_cell_is_zero_only_when_asked(self):
        target = mm(1200)
        self.assertEqual((pv.write_text(target, '', blank_is_zero=True), target.value), ('', 0.0))


class Copy(unittest.TestCase):
    def copy(self, source, target):
        return pv.copy_value(source, target), target.value

    def test_same_type_keeps_full_precision(self):
        source = mm(1200.123456)
        self.assertEqual(self.copy(source, mm(0)), ('', source.value))
        self.assertEqual(self.copy(Param(KIND.String, 'A'), Param(KIND.String)), ('', 'A'))

    def test_a_length_copied_into_a_number_is_the_number_on_screen(self):
        problem, value = self.copy(mm(1200), Param(KIND.Double, 0.0))
        self.assertEqual((problem, round(value, 6)), ('', 1200.0))      # was 3.937 (feet)
        self.assertEqual(self.copy(mm(1200), Param(KIND.Integer, 0)), ('', 1200))
        self.assertIn('whole number', self.copy(mm(1200.5), Param(KIND.Integer, 0))[0])

    def test_into_text_and_back(self):
        self.assertEqual(self.copy(mm(1200), Param(KIND.String)), ('', '1200'))
        problem, value = self.copy(Param(KIND.String, '900'), mm(0))
        self.assertEqual((problem, round(value * 304.8, 6)), ('', 900.0))

    def test_an_empty_source_never_clears_the_target(self):
        self.assertEqual(self.copy(Param(KIND.String), Param(KIND.String, 'keep')),
                         (pv.NO_VALUE, 'keep'))


class Summary(unittest.TestCase):
    def test_tally_groups_the_reasons(self):
        tally = pv.Tally()
        for problem in ('', pv.READ_ONLY, '', pv.READ_ONLY, pv.NOT_FOUND):
            tally.add(problem)
        self.assertEqual(tally.message, 'Updated 2 elements. 3 not updated.')
        self.assertEqual(tally.details, u'2 × read-only\n1 × parameter not found')


class ContainsManager(unittest.TestCase):
    def aggregate(self, params, kind):
        path = os.path.join(LIB, 'GUI', 'ManaContainsDialog.py')
        with open(path, encoding='utf-8-sig') as fh:
            tree = ast.parse(fh.read())
        wanted = ('get_param_value', 'get_param_value_numeric', 'aggregate_values')
        body = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in wanted
                or isinstance(n, ast.Assign) and getattr(n.targets[0], 'id', '').startswith('AGG_')]
        ns = {'param_values': pv, 'StorageType': KIND, 'doc': NS(GetUnits=lambda: None)}
        exec(compile(ast.Module(body=body, type_ignores=[]), path, 'exec'), ns)
        elems = [NS(LookupParameter=lambda name, p=p: p) for p in params]
        return ns['aggregate_values'](elems, 'P', ns['AGG_' + kind])

    def test_totals_are_in_project_units(self):
        areas = [Param(KIND.Double, v / 0.09290304, 'area') for v in (10.0, 20.0)]
        self.assertEqual(self.aggregate(areas, 'SUM'), u'30 m²')
        self.assertEqual(self.aggregate(areas, 'AVERAGE'), u'15 m²')
        self.assertEqual(self.aggregate(areas, 'MAX'), u'20 m²')

    def test_counts_of_integers_stay_plain(self):
        self.assertEqual(self.aggregate([Param(KIND.Integer, 2), Param(KIND.Integer, 3)], 'SUM'), '5')
        self.assertEqual(self.aggregate([Param(KIND.Integer, 2), Param(KIND.Integer, 3)], 'AVERAGE'),
                         '2.5')


if __name__ == '__main__':
    unittest.main()
