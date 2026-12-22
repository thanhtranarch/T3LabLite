# -*- coding: utf-8 -*-
"""The .NET handler classes Revit calls back during a transaction or family load.

One copy for every tool: 13 modules had their own warning preprocessor and 3
their own IFamilyLoadOptions. Classes are built on first use, so importing this
module never touches Revit; it also runs in the IronPython 2.7 MCP server.
Services/join_service.py keeps its own (it resolves errors without
ProceedWithCommit). Test: dev/test_revit_handlers.py.
"""
from Snippets._compat import clr_namespace

_CLASSES = {}


def _warning_class():
    if 'warnings' not in _CLASSES:
        from Autodesk.Revit.DB import (IFailuresPreprocessor, FailureProcessingResult,
                                       FailureSeverity)

        class WarningSwallower(IFailuresPreprocessor):
            __namespace__ = clr_namespace('WarningSwallower')

            def __init__(self, resolve_errors=False):
                self.dismissed = 0
                self._resolve = bool(resolve_errors)

            def PreprocessFailures(self, accessor):
                resolved = False
                for failure in accessor.GetFailureMessages():
                    severity = failure.GetSeverity()
                    if severity == FailureSeverity.Warning:
                        accessor.DeleteWarning(failure)
                        self.dismissed += 1
                    elif self._resolve and severity == FailureSeverity.Error:
                        resolved = True
                        try:
                            accessor.ResolveFailure(failure)
                        except Exception:
                            pass            # no resolution: Revit rolls back
                return (FailureProcessingResult.ProceedWithCommit if resolved
                        else FailureProcessingResult.Continue)

        _CLASSES['warnings'] = WarningSwallower
    return _CLASSES['warnings']


def warning_swallower(resolve_errors=False):
    """IFailuresPreprocessor that dismisses warnings and counts them in `.dismissed`.

    resolve_errors: also apply Revit's default resolution to errors (link,
    dimension and point cloud batches); otherwise errors are left to Revit.
    """
    return _warning_class()(resolve_errors)


def silence_warnings(transaction, resolve_errors=False, clear_after_rollback=False):
    """Set a warning_swallower on `transaction`; returns it for its count."""
    handler = warning_swallower(resolve_errors)
    options = transaction.GetFailureHandlingOptions()
    options.SetFailuresPreprocessor(handler)
    if clear_after_rollback:
        options.SetClearAfterRollback(True)
    transaction.SetFailureHandlingOptions(options)
    return handler


def overwrite_load_options(overwrite_values=False):
    """IFamilyLoadOptions that reloads a family already in the project.

    overwrite_values: also replace the type values edited in the project.
    """
    if 'load' not in _CLASSES:
        from Autodesk.Revit.DB import IFamilyLoadOptions, FamilySource

        class OverwriteLoadOptions(IFamilyLoadOptions):
            __namespace__ = clr_namespace('OverwriteLoadOptions')

            def __init__(self, values=False):
                self._values = bool(values)

            # IronPython hands out params over as StrongBox; pythonnet 3 wants
            # them back in the tuple, in declaration order.
            def OnFamilyFound(self, familyInUse, overwriteParameterValues):
                try:
                    overwriteParameterValues.Value = self._values
                    return True
                except (AttributeError, TypeError):
                    return (True, self._values)

            def OnSharedFamilyFound(self, sharedFamily, familyInUse, source,
                                    overwriteParameterValues):
                try:
                    source.Value = FamilySource.Family
                    overwriteParameterValues.Value = self._values
                    return True
                except (AttributeError, TypeError):
                    return (True, FamilySource.Family, self._values)

        _CLASSES['load'] = OverwriteLoadOptions
    return _CLASSES['load'](overwrite_values)


def load_family(doc, path, overwrite_values=False):
    """Load or reload an .rfa. False when Revit changed nothing (same family).

    LoadFamily has an out Family, so pythonnet returns (bool, Family): a tuple
    that is always true, whatever Revit answered.
    """
    result = doc.LoadFamily(path, overwrite_load_options(overwrite_values))
    return bool(result[0] if isinstance(result, tuple) else result)
