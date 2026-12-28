# -*- coding: utf-8 -*-
"""core/safe_edits.py (the AI edit tools' rules), its use in core/server.py, and
param_transfer._reinsert: a wrong argument or a rollback is an error, never a success.

Run: python3 lite_guard/test_safe_edits.py
"""
import ast
import io
import os
import re
import sys
import types
import unittest
from types import SimpleNamespace as NS
from unittest.mock import patch

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'lib')
sys.path.insert(0, LIB)


class Type(object):
    def __init__(self, eid, name, family=''):
        self.Id, self.Name, self.FamilyName = eid, name, family


class Symbol(Type):
    pass


class InstanceBinding(object):
    def __init__(self, *cats):
        self.Categories = Cats(cats)


class TypeBinding(InstanceBinding):
    pass


class Cats(list):
    Contains = list.__contains__
    Insert = list.append


class Collector(object):
    def __init__(self, doc):
        self.doc = doc

    def OfClass(self, cls):
        return Found(e for e in self.doc.items.values() if isinstance(e, cls))


class Found(list):
    def ToElements(self):
        return self


Level = type('Level', (), {'__init__': lambda s, n, z: s.__dict__.update(Name=n, Elevation=z, Id=n)})
View = type('View', (), {'__init__': lambda s, i, **k: s.__dict__.update(Id=i, **k)})
DB = types.ModuleType('Autodesk.Revit.DB')
DB.__dict__.update(FilteredElementCollector=Collector, Level=Level, ElementType=Type, View=View,
                   FamilySymbol=Symbol, InstanceBinding=InstanceBinding,
                   StorageType=NS(String='s', Double='d', Integer='i', ElementId='e'),
                   TransactionStatus=NS(Committed='ok'))
sys.modules.update({'Autodesk': types.ModuleType('Autodesk'),
                    'Autodesk.Revit': types.ModuleType('Autodesk.Revit'), 'Autodesk.Revit.DB': DB})

from core import safe_edits as se            # noqa: E402
from Snippets import param_transfer as pt    # noqa: E402

for _name in ('eid_value', 'make_eid'):
    setattr(se, _name, lambda v: v)


class Doc(object):
    def __init__(self, *items, **kw):
        self.items = dict((e.Id, e) for e in items)
        self.cascade = {}
        self.__dict__.update(kw)

    def GetElement(self, eid):
        return self.items.get(eid)

    def Delete(self, eid):
        if eid == 'locked':
            raise RuntimeError('cannot be deleted')
        for gone in [eid] + self.cascade.get(eid, []):
            self.items.pop(gone, None)


class Txn(object):
    def __init__(self, saved=True):
        self.saved, self.ended, self.undone = saved, False, 0

    def HasStarted(self):
        return True

    def HasEnded(self):
        return self.ended

    def Commit(self):
        self.ended = True
        return 'ok' if self.saved else 'RolledBack'

    def RollBack(self):
        assert not self.ended, 'RollBack after the transaction ended'
        self.undone += 1


class Transactions(unittest.TestCase):
    def test_a_commit_revit_rolled_back_raises_and_abort_stays_quiet(self):
        t = Txn(saved=False)
        with self.assertRaisesRegex(RuntimeError, 'rolled the change back'):
            se.commit(t)
        se.abort(t)
        self.assertEqual(t.undone, 0)
        se.commit(Txn())

    def test_abort_rolls_an_open_transaction_back(self):
        t = Txn()
        se.abort(t)
        self.assertEqual(t.undone, 1)


class Param(object):
    def __init__(self, kind, reads=True, accepts=None):
        self.StorageType, self.reads, self.accepts = kind, reads, accepts
        self.Definition, self.value = NS(Name='Height'), None

    def AsValueString(self):
        return '2400'

    def SetValueString(self, text):
        self.value = text if self.reads else self.value
        return self.reads

    def Set(self, value):
        self.value = value
        return self.accepts


class Values(unittest.TestCase):
    def put(self, kind, value, **kw):
        p = Param(kind, **kw)
        se.set_value(p, value)
        return p.value

    def test_a_length_revit_cannot_read_is_never_written_as_feet(self):
        self.assertEqual(self.put('d', 3000), '3000')
        p = Param('d', reads=False)
        with self.assertRaisesRegex(ValueError, 'now 2400'):
            se.set_value(p, 3000)
        self.assertIsNone(p.value)

    def test_yes_no_integers_and_text(self):
        for value, want in ((True, 1), (False, 0), ('No', 0), ('yes', 1), ('3', 3), (2.0, 2)):
            self.assertEqual(self.put('i', value), want)
        self.assertEqual(self.put('s', 5), '5')
        self.assertEqual(self.put('s', None), '')

    def test_a_refusal_is_an_error(self):
        with self.assertRaises(ValueError):
            self.put('s', 'x', accepts=False)


class Levels(unittest.TestCase):
    doc = Doc(Level('Level 2', 10), Level('Level 1', 0), Level('Roof', 20), ActiveView=None)

    def name(self, wanted=None, doc=None):
        level, error = se.pick_level(doc or self.doc, wanted)
        return level.Name if level else error

    def test_a_wrong_name_is_an_error_that_lists_the_levels(self):
        out = self.name('Level 9')
        self.assertIn('Nothing was created', out['error'])
        self.assertEqual(out['levels'], ['Level 1', 'Level 2', 'Roof'])
        self.assertIn('More than one', self.name('level')['error'])

    def test_exact_then_unique_part_of_a_name(self):
        self.assertEqual(self.name('level 1'), 'Level 1')
        self.assertEqual(self.name('roo'), 'Roof')

    def test_no_name_means_the_active_view_then_the_lowest(self):
        self.assertEqual(self.name(), 'Level 1')
        d = Doc(*self.doc.items.values(), ActiveView=NS(GenLevel=self.doc.items['Roof']))
        self.assertEqual(self.name(doc=d), 'Roof')


class Types(unittest.TestCase):
    a, b, c = Symbol(1, '600x600', 'Column'), Symbol(2, '600x600', 'Footing'), Symbol(3, '300x300', 'Column')

    def pick(self, now, name, family='', valid=(1, 2, 3)):
        element = NS(GetTypeId=lambda: now, GetValidTypes=lambda: valid)
        return se.pick_type(Doc(self.a, self.b, self.c), element, name, family).Id

    def test_the_elements_own_family_comes_first(self):
        self.assertEqual(self.pick(3, '600x600'), 1)
        self.assertEqual(self.pick(3, '600x600', 'Footing'), 2)

    def test_an_element_is_only_given_a_type_it_can_take(self):
        with self.assertRaisesRegex(ValueError, 'cannot take'):
            self.pick(3, '600x600', valid=(3,))

    def test_several_families_need_a_family_name(self):
        other = Symbol(4, 'x', 'Beam')
        element = NS(GetTypeId=lambda: 4, GetValidTypes=lambda: (1, 2))
        with self.assertRaisesRegex(ValueError, 'Column, Footing'):
            se.pick_type(Doc(self.a, self.b, other), element, '600x600')


class Rotation(unittest.TestCase):
    @staticmethod
    def box(x0, y0, x1, y1, **kw):
        return NS(get_BoundingBox=lambda v: NS(Min=NS(X=x0, Y=y0), Max=NS(X=x1, Y=y1)), **kw)

    def test_own_point_else_the_middle_of_all(self):
        self.assertEqual(se.rotation_centre([self.box(0, 0, 9, 9, Location=NS(Point=NS(X=1, Y=2)))]), (1, 2))
        self.assertEqual(se.rotation_centre([self.box(0, 0, 2, 2), self.box(8, 4, 10, 6)]), (5, 3))
        self.assertIsNone(se.rotation_centre([NS(get_BoundingBox=lambda v: None)]))


class Purge(unittest.TestCase):
    def test_usage_decides_what_is_unused(self):
        from Snippets import usage
        doc = Doc(Symbol(1, 'tag'), Symbol(2, 'free'), View(3, IsTemplate=True), View(4, IsTemplate=True),
                  View(5, IsTemplate=False))
        with patch.multiple(usage, types_in_use=lambda d: {1}, template_views=lambda d: {3: ['v']}):
            self.assertEqual([e.Id for e in se.unused_family_types(doc)], [2])
            self.assertEqual([e.Id for e in se.unused_view_templates(doc)], [4])

    def test_an_id_that_went_with_another_counts_as_deleted(self):
        doc = Doc(*[Type(i, 'x') for i in ('wall', 'door', 'locked')])
        doc.cascade = {'wall': ['door']}
        gone, failed = se.delete_all(doc, ['wall', 'door', 'locked', 'never'])
        self.assertEqual(gone, ['wall', 'door'])
        self.assertEqual(sorted(i for i, _r in failed), ['locked', 'never'])


class Bindings(unittest.TestCase):
    def reinsert(self, varies, binding):
        d = NS(VariesAcrossGroups=varies, GetGroupTypeId=lambda: 'g')
        d.SetAllowVaryBetweenGroups = lambda doc, on: setattr(d, 'VariesAcrossGroups', on)

        def again(*args):
            d.VariesAcrossGroups = False        # what Revit does
            return True
        self.assertTrue(pt._reinsert(NS(ParameterBindings=NS(ReInsert=again)), d, binding))
        return d.VariesAcrossGroups

    def test_reinsert_keeps_values_that_vary_by_group(self):
        self.assertTrue(self.reinsert(True, InstanceBinding()))
        self.assertFalse(self.reinsert(False, InstanceBinding()))
        self.assertFalse(self.reinsert(True, NS()))             # a type binding cannot vary

    def bind(self, old, new):
        written = []
        doc = NS(ParameterBindings=NS(Insert=lambda *a: True))
        with patch.multiple(pt, _binding_of=lambda d, g: ('def' if old else None, old),
                            _reinsert=lambda d, known, b: written.append(list(b.Categories)) or True):
            return se.bind_parameter(doc, NS(GUID='g', Name='Mark'), new, 'grp'), written

    def test_a_bound_parameter_keeps_its_categories(self):
        self.assertEqual(self.bind(None, InstanceBinding('Doors')), (True, []))
        self.assertEqual(self.bind(InstanceBinding('Walls'), InstanceBinding('Doors')),
                         (False, [['Walls', 'Doors']]))
        with self.assertRaisesRegex(ValueError, 'would clear its values'):
            self.bind(TypeBinding('Walls'), InstanceBinding('Doors'))


class Server(unittest.TestCase):
    with io.open(os.path.join(LIB, 'core', 'server.py'), encoding='utf-8') as fh:
        source = fh.read()

    def test_no_commit_goes_unchecked(self):
        bare = [n.lineno for n in ast.walk(ast.parse(self.source)) if isinstance(n, ast.Call)
                and isinstance(n.func, ast.Attribute) and n.func.attr == 'Commit']
        self.assertEqual(bare, [], 'use _edits.commit(t) or committed(t)')

    def test_no_except_block_rolls_back_an_ended_transaction(self):
        bad = [n.lineno for h in ast.walk(ast.parse(self.source)) if isinstance(h, ast.ExceptHandler)
               for n in ast.walk(h) if isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)
               and n.func.attr == 'RollBack' and getattr(n.func.value, 'id', '') == 't']
        self.assertEqual(bad, [], 'use _edits.abort(t)')

    def test_nothing_falls_back_to_the_first_level_or_to_feet(self):
        self.assertIsNone(re.search(r'target_level = levels\[0\]', self.source))
        self.assertNotIn('.Set(float(value))', self.source)


if __name__ == '__main__':
    unittest.main()
