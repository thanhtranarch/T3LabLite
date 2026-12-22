#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Snippets/_workset.py: the one place that reads worksets and moves elements between them."""
import sys
import types
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

LIB = Path(__file__).resolve().parents[1]  / 'lib'
sys.path.insert(0, str(LIB))


class Collector(object):
    def __init__(self, doc):
        self.doc = doc

    def OfKind(self, _kind):
        return self

    def ToWorksets(self):
        return list(self.doc.worksets)

    def __iter__(self):
        return iter(self.doc.worksets)


class Sharing(object):
    """WorksharingUtils: element id -> user that holds it."""
    owners = {}

    @classmethod
    def GetWorksharingTooltipInfo(cls, _doc, element_id):
        return SimpleNamespace(Owner=cls.owners.get(element_id, ''))

    @classmethod
    def GetCheckoutStatus(cls, _doc, element_id):
        return 'other' if element_id in cls.owners else 'none'


def create(doc, name):
    ws = workset(90 + len(doc.worksets), name)
    doc.worksets.append(ws)
    return ws


def stub_modules():
    db = types.ModuleType('Autodesk.Revit.DB')
    db.BuiltInParameter = SimpleNamespace(ELEM_PARTITION_PARAM=1)
    db.CheckoutStatus = SimpleNamespace(OwnedByOtherUser='other')
    db.FilteredWorksetCollector = Collector
    db.Workset = SimpleNamespace(Create=create)
    db.WorksetKind = SimpleNamespace(UserWorkset=1)
    db.WorksetTable = SimpleNamespace(IsWorksetNameUnique=lambda doc, name: name != 'Reserved')
    db.WorksharingUtils = Sharing
    system = types.ModuleType('System')
    system.Int32 = int
    return {'Autodesk': types.ModuleType('Autodesk'),
            'Autodesk.Revit': types.ModuleType('Autodesk.Revit'),
            'Autodesk.Revit.DB': db, 'System': system}


with patch.dict(sys.modules, stub_modules()):
    from Snippets import _workset as W


def workset(value, name):
    return SimpleNamespace(Id=SimpleNamespace(IntegerValue=value), Name=name, IsOpen=True,
                           IsEditable=True, Owner='')


class Param(object):
    def __init__(self, value, read_only=False, accepts=True, error=None):
        self.value, self.IsReadOnly = value, read_only
        self.accepts, self.error = accepts, error

    def AsInteger(self):
        return self.value

    def AsValueString(self):
        return 'WS %d' % self.value

    def Set(self, value):
        if self.error:
            raise self.error
        if self.accepts:
            self.value = value
        return self.accepts


def element(param, element_id=1):
    return SimpleNamespace(Id=element_id, get_Parameter=lambda _bip: param)


class WorksetTests(unittest.TestCase):
    def setUp(self):
        Sharing.owners = {}
        self.doc = SimpleNamespace(IsWorkshared=True, worksets=[workset(2, 'b'), workset(1, 'A')])

    def move(self, param, target=2):
        return W.set_element_workset(self.doc, element(param), target)

    def test_moves_and_reports_what_is_already_there(self):
        param = Param(1)
        self.assertEqual(self.move(param), (True, 'Moved'))
        self.assertEqual(param.value, 2)
        self.assertEqual(self.move(param), (True, 'Already there'))

    def test_refusals_say_why(self):
        self.assertEqual(W.set_element_workset(self.doc, None, 2)[0], False)
        self.assertEqual(self.move(None), (False, 'No workset parameter'))
        self.assertEqual(self.move(Param(1, read_only=True)), (False, 'Workset is read-only'))
        self.assertEqual(self.move(Param(1, accepts=False)),
                         (False, 'Workset parameter rejected the value'))
        self.assertEqual(self.move(Param(1, error=RuntimeError('No\nstack'))), (False, 'No'))

    def test_an_element_held_by_someone_else_is_never_written(self):
        Sharing.owners = {1: 'Bo'}
        param = Param(1)
        self.assertEqual(self.move(param), (False, 'Owned by Bo'))
        self.assertEqual(param.value, 1)

    def test_lists_worksets_by_name(self):
        self.assertEqual([(w.workset_id, w.name) for w in W.get_host_worksets(self.doc)],
                         [(1, 'A'), (2, 'b')])
        self.doc.IsWorkshared = False
        self.assertEqual(W.get_host_worksets(self.doc), [])

    def test_ensure_reuses_before_it_creates(self):
        self.assertEqual(W.ensure_workset(self.doc, 'a'), 1)
        self.assertEqual(W.ensure_workset(self.doc, 'New'), 92)
        self.assertEqual(W.ensure_workset(self.doc, 'Reserved'), -1)
        self.assertEqual(W.ensure_workset(self.doc, ''), -1)

    def test_workset_name(self):
        table = SimpleNamespace(GetWorkset=lambda wid: SimpleNamespace(Name='WS%d' % wid))
        doc = SimpleNamespace(IsWorkshared=True, GetWorksetTable=lambda: table)
        self.assertEqual(W.workset_name(doc, SimpleNamespace(WorksetId=4)), 'WS4')
        self.assertEqual(W.workset_name(doc, None), '')
        doc.IsWorkshared = False
        self.assertEqual(W.workset_name(doc, SimpleNamespace(WorksetId=4)), '')

    def test_only_this_module_writes_the_partition_parameter(self):
        found = [p.name for p in LIB.rglob('*.py')
                 if 'BuiltInParameter.ELEM_PARTITION_PARAM' in p.read_text(encoding='utf-8')]
        self.assertEqual(found, ['_workset.py'])


if __name__ == '__main__':
    unittest.main()
