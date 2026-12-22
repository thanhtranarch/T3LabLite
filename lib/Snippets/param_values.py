# -*- coding: utf-8 -*-
"""
param_values
============
Read a parameter as the text Revit shows, and write text or another parameter's
value into it. One engine for Parameter Manager (Copy Values), Text to Element,
Contains Manager, the Schedule Manager's Excel import and sheet parameters.

Every writer returns '' when the value is in the model, else the reason in
words. Text is always in the project's display units: Parameter.Set(float)
takes internal units (feet), so "1200" typed for 1200 mm must go through
SetValueString.

Callers own the transaction. Test: dev/test_param_values.py.

Author: T3Lab
"""
from collections import OrderedDict

NOT_FOUND = "parameter not found"
READ_ONLY = "read-only"
NO_VALUE = "the source is empty"


def _db():
    from Autodesk.Revit import DB
    return DB


def lookup(elem, name):
    try:
        return elem.LookupParameter(name)
    except Exception:
        return None


def names(elements, writable=False, text_only=False, sample=20):
    """Sorted parameter names found on the first `sample` elements."""
    DB = _db()
    found = set()
    for elem in list(elements)[:sample]:
        try:
            params = list(elem.Parameters)
        except Exception:
            continue
        for param in params:
            try:
                if writable and param.IsReadOnly:
                    continue
                if text_only and param.StorageType != DB.StorageType.String:
                    continue
                if param.Definition.Name:
                    found.add(param.Definition.Name)
            except Exception:
                continue
    return sorted(found)


def read_text(param):
    """What the Properties palette shows: units, "Yes", the element's name."""
    DB = _db()
    from Snippets._compat import eid_value
    try:
        if param is None:
            return ''
        kind = param.StorageType
        if kind == DB.StorageType.String:
            return param.AsString() or ''
        if not param.HasValue:
            return ''
        text = param.AsValueString()
        if text:
            return text
        if kind == DB.StorageType.Integer:
            return str(param.AsInteger())
        if kind == DB.StorageType.Double:
            return str(round(param.AsDouble(), 6))
        if kind == DB.StorageType.ElementId:
            eid = param.AsElementId()
            if eid is not None and eid_value(eid) != -1:
                ref = param.Element.Document.GetElement(eid)
                return ref.Name if ref is not None else ''
    except Exception:
        pass
    return ''


def format_number(doc, param, internal):
    """`internal` (a Double in Revit's internal units, e.g. a sum) as the text
    `param` would show for it."""
    DB = _db()
    try:
        return DB.UnitFormatUtils.Format(doc.GetUnits(), param.Definition.GetDataType(),
                                         internal, False)
    except Exception:
        return str(round(internal, 6))


def _done(accepted, value):
    # Set() returns nothing on some stand-ins; only an explicit False is a refusal.
    return "Revit refused '{}'".format(value) if accepted is False else ''


def write_text(param, value, blank_is_zero=False):
    """Write display text into a parameter. '' or the reason it was not written.

    blank_is_zero: an emptied number cell means 0 (Excel import); otherwise a
    blank never overwrites a number.
    """
    DB = _db()
    if param is None:
        return NOT_FOUND
    if param.IsReadOnly:
        return READ_ONLY
    text = '' if value is None else str(value)
    kind = param.StorageType
    try:
        if kind == DB.StorageType.String:
            return _done(param.Set(text), text)
        if kind == DB.StorageType.ElementId:
            return "element references cannot be set from text"
        if not text.strip():
            if not blank_is_zero:
                return "no value for a number"
            return _done(param.Set(0 if kind == DB.StorageType.Integer else 0.0), text)
        if kind == DB.StorageType.Integer:
            try:
                number = float(text)
            except ValueError:                      # "Yes", enum display names
                return '' if param.SetValueString(text) else "'{}' is not a valid value".format(text)
            if abs(number - round(number)) > 1e-6:
                return "'{}' is not a whole number".format(text)
            return _done(param.Set(int(round(number))), text)
        return '' if param.SetValueString(text) else "'{}' is not a valid value".format(text)
    except Exception as ex:
        return str(ex).strip().split("\n")[0] or "not written"


def set_named(elem, name, value):
    """write_text() into the parameter called `name` of `elem`."""
    return write_text(lookup(elem, name), value)


def _spec(param):
    try:
        return param.Definition.GetDataType().TypeId
    except Exception:
        return None


def copy_problem(source, target):
    """Why source -> target cannot be copied, or ''. Reads only (preview)."""
    DB = _db()
    if source is None:
        return "no source parameter"
    if target is None:
        return "no target parameter"
    if target.IsReadOnly:
        return READ_ONLY
    if not source.HasValue:
        return NO_VALUE
    if target.StorageType == DB.StorageType.ElementId \
            and source.StorageType != DB.StorageType.ElementId:
        return "element references cannot be set from text"
    return ''


def copy_value(source, target):
    """Copy one parameter's value into another of the same or another type."""
    DB = _db()
    problem = copy_problem(source, target)
    if problem:
        return problem
    kinds = DB.StorageType
    kind = source.StorageType
    try:
        if kind == target.StorageType:
            if kind == kinds.String:
                return write_text(target, source.AsString())
            if kind == kinds.Integer:
                return _done(target.Set(source.AsInteger()), source.AsInteger())
            if kind == kinds.ElementId:
                return _done(target.Set(source.AsElementId()), read_text(source))
            if _spec(source) == _spec(target):
                return _done(target.Set(source.AsDouble()), read_text(source))
        if kind == kinds.Double and target.StorageType in (kinds.Double, kinds.Integer):
            # Length -> Number, Area -> Integer: carry over the number that is
            # displayed (1200 for 1200 mm), not the internal feet.
            number = DB.UnitUtils.ConvertFromInternalUnits(source.AsDouble(), source.GetUnitTypeId())
            if target.StorageType == kinds.Integer:
                return write_text(target, repr(round(number, 6)))
            return _done(target.Set(DB.UnitUtils.ConvertToInternalUnits(
                number, target.GetUnitTypeId())), number)
        if kind == kinds.Integer and target.StorageType == kinds.Double:
            return write_text(target, source.AsInteger())
        return write_text(target, read_text(source))
    except Exception as ex:
        return str(ex).strip().split("\n")[0] or "not written"


class Tally(object):
    """Counts of a batch: how many were written, and why the others were not."""

    def __init__(self):
        self.written = 0
        self.reasons = OrderedDict()

    def add(self, problem):
        if problem:
            self.reasons[problem] = self.reasons.get(problem, 0) + 1
        else:
            self.written += 1

    @property
    def failed(self):
        return sum(self.reasons.values())

    @property
    def details(self):
        """One line per reason: '12 × read-only'."""
        return u"\n".join(u"{} × {}".format(n, why) for why, n in self.reasons.items())

    @property
    def message(self):
        text = u"Updated {} element{}.".format(self.written, "" if self.written == 1 else "s")
        if self.failed:
            text += u" {} not updated.".format(self.failed)
        return text
