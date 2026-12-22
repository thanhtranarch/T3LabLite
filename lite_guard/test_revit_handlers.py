# -*- coding: utf-8 -*-
"""Snippets/revit_handlers.py: the shared warning / family-load handlers."""
import glob
import io
import os
import re
import sys
import types
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, "lib")
sys.path.insert(0, LIB)

DB = types.ModuleType("Autodesk.Revit.DB")
DB.IFailuresPreprocessor = DB.IFamilyLoadOptions = object
DB.FailureProcessingResult = types.SimpleNamespace(Continue="continue", ProceedWithCommit="proceed")
DB.FailureSeverity = types.SimpleNamespace(Warning="warning", Error="error")
DB.FamilySource = types.SimpleNamespace(Family="family")
for _name in ("Autodesk", "Autodesk.Revit"):
    sys.modules[_name] = types.ModuleType(_name)
sys.modules["Autodesk.Revit.DB"] = DB

from Snippets import revit_handlers as rh  # noqa: E402


class Failure(object):
    def __init__(self, severity):
        self.severity = severity

    def GetSeverity(self):
        return self.severity


class Accessor(object):
    def __init__(self, *severities):
        self.failures = [Failure(s) for s in severities]
        self.deleted, self.resolved = [], []

    def GetFailureMessages(self):
        return list(self.failures)

    def DeleteWarning(self, failure):
        self.deleted.append(failure.severity)

    def ResolveFailure(self, failure):
        self.resolved.append(failure.severity)


class Warnings(unittest.TestCase):
    def test_warnings_go_errors_stay(self):
        handler, accessor = rh.warning_swallower(), Accessor("warning", "error", "warning")
        self.assertEqual(handler.PreprocessFailures(accessor), "continue")
        self.assertEqual((accessor.deleted, accessor.resolved), (["warning"] * 2, []))
        self.assertEqual(handler.dismissed, 2)

    def test_resolve_errors_asks_revit_to_commit_again(self):
        handler, accessor = rh.warning_swallower(resolve_errors=True), Accessor("warning", "error")
        self.assertEqual(handler.PreprocessFailures(accessor), "proceed")
        self.assertEqual(accessor.resolved, ["error"])
        self.assertEqual(handler.PreprocessFailures(Accessor("warning")), "continue")

    def test_silence_sets_the_options_on_the_transaction(self):
        calls = []
        options = types.SimpleNamespace(SetFailuresPreprocessor=lambda h: calls.append(h),
                                        SetClearAfterRollback=lambda v: calls.append(v))
        transaction = types.SimpleNamespace(GetFailureHandlingOptions=lambda: options,
                                            SetFailureHandlingOptions=calls.append)
        handler = rh.silence_warnings(transaction)
        self.assertEqual(calls, [handler, options])
        calls[:] = []
        handler = rh.silence_warnings(transaction, clear_after_rollback=True)
        self.assertEqual(calls, [handler, True, options])


class FamilyLoad(unittest.TestCase):
    def test_pythonnet_gets_the_out_values_in_the_tuple(self):
        self.assertEqual(rh.overwrite_load_options().OnFamilyFound(True, None), (True, False))
        self.assertEqual(rh.overwrite_load_options(True).OnFamilyFound(True, None), (True, True))
        self.assertEqual(rh.overwrite_load_options(True).OnSharedFamilyFound(None, True, None, None),
                         (True, "family", True))

    def test_ironpython_gets_them_in_the_boxes(self):
        box, source = types.SimpleNamespace(Value=None), types.SimpleNamespace(Value=None)
        self.assertIs(rh.overwrite_load_options(True).OnSharedFamilyFound(None, True, source, box), True)
        self.assertEqual((source.Value, box.Value), ("family", True))

    def test_a_false_answer_inside_a_tuple_is_false(self):
        for answer, want in (((True, "fam"), True), ((False, None), False), (True, True), (False, False)):
            doc = types.SimpleNamespace(LoadFamily=lambda path, options, a=answer: a)
            self.assertIs(rh.load_family(doc, "a.rfa"), want)


class OneCopy(unittest.TestCase):
    ALLOWED = {"revit_handlers.py", "join_service.py"}

    def test_no_tool_writes_its_own_again(self):
        rule = re.compile(r"class \w+\([^)]*(IFailuresPreprocessor|IFamilyLoadOptions)")
        for path in glob.glob(os.path.join(REPO, "**", "*.py"), recursive=True):
            if os.path.basename(path) in self.ALLOWED:
                continue
            with io.open(path, encoding="utf-8") as fh:
                self.assertIsNone(rule.search(fh.read()), path)

    def test_one_persistent_engine_check(self):
        found = []
        for path in glob.glob(os.path.join(REPO, "**", "*.py"), recursive=True):
            with io.open(path, encoding="utf-8") as fh:
                if "\ndef detect_persistent_engine" in fh.read():
                    found.append(os.path.basename(path))
        self.assertEqual(found, ["_host.py"])


if __name__ == "__main__":
    unittest.main()
