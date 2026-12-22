# -*- coding: utf-8 -*-
"""Worksets of a model: read, create, and move elements between them. IronPython 2.7
safe: used by BatchLink, Mana Group, Cast Unit, Mana Select and the MCP tools.
Creating / renaming / deleting worksets as a list: Services/workset_service.py.
Test: dev/test_workset_ops.py.
"""
import System
from Autodesk.Revit.DB import (
    BuiltInParameter,
    CheckoutStatus,
    FilteredWorksetCollector,
    Workset,
    WorksetKind,
    WorksetTable,
    WorksharingUtils,
)

from Snippets._compat import short_error


def workset_int(workset_id):
    """Integer value of a WorksetId, -1 without one."""
    for member in ("IntegerValue", "Value"):
        value = getattr(workset_id, member, None)
        if value is not None:
            return int(value)
    return -1


def workset_name(doc, element):
    """Name of the workset an element sits on, "" when the model has none."""
    try:
        if not doc.IsWorkshared:
            return ""
        return doc.GetWorksetTable().GetWorkset(element.WorksetId).Name or ""
    except Exception:
        return ""


class HostWorkset(object):
    """A user workset of the host document."""

    def __init__(self, workset_id, name, is_open, is_editable, owner):
        self.workset_id = workset_id          # int
        self.name = name
        self.is_open = bool(is_open)
        self.is_editable = bool(is_editable)
        self.owner = owner or ""


def is_workshared(doc):
    """True when doc has worksharing enabled (worksets exist at all)."""
    try:
        return bool(doc is not None and doc.IsWorkshared)
    except Exception:
        return False


def get_host_worksets(doc):
    """User worksets of the host document, sorted by name."""
    result = []
    if not is_workshared(doc):
        return result
    try:
        for ws in FilteredWorksetCollector(doc).OfKind(WorksetKind.UserWorkset):
            result.append(HostWorkset(workset_int(ws.Id), ws.Name,
                                      ws.IsOpen, ws.IsEditable, ws.Owner))
    except Exception:
        pass
    result.sort(key=lambda w: w.name.lower())
    return result


def active_workset_id(doc):
    """Id of the workset new elements land on, or -1."""
    if not is_workshared(doc):
        return -1
    try:
        return workset_int(doc.GetWorksetTable().GetActiveWorksetId())
    except Exception:
        return -1


def _workset_param(element):
    if element is None:
        return None
    try:
        return element.get_Parameter(BuiltInParameter.ELEM_PARTITION_PARAM)
    except Exception:
        return None


def element_workset_name(element):
    """Name of the workset an element sits on ("" when it has none)."""
    p = _workset_param(element)
    if p is None:
        return ""
    try:
        return p.AsValueString() or ""
    except Exception:
        return ""


def element_workset_id(element):
    """Id of the workset an element sits on, or -1."""
    p = _workset_param(element)
    if p is None:
        return -1
    try:
        return int(p.AsInteger())
    except Exception:
        return -1


def element_owner(doc, element_id):
    """Username holding an element, "" when nobody does."""
    try:
        info = WorksharingUtils.GetWorksharingTooltipInfo(doc, element_id)
        return info.Owner or ""
    except Exception:
        return ""


def owned_by_other(doc, element_id):
    """True when another user has the element checked out."""
    try:
        return (WorksharingUtils.GetCheckoutStatus(doc, element_id)
                == CheckoutStatus.OwnedByOtherUser)
    except Exception:
        return False


def ensure_workset(doc, name):
    """Id of the user workset called `name`, created when missing. Needs an
    OPEN transaction and a workshared doc. Returns -1 when it cannot."""
    if not is_workshared(doc) or not name:
        return -1
    for ws in get_host_worksets(doc):
        if ws.name.lower() == name.lower():
            return ws.workset_id
    try:
        if not WorksetTable.IsWorksetNameUnique(doc, name):
            return -1
        return workset_int(Workset.Create(doc, name).Id)
    except Exception:
        return -1


def set_element_workset(doc, element, workset_id):
    """Move one element onto workset_id. Needs an OPEN transaction.

    Returns (ok, message); ok is True when the element already sat there.
    """
    if element is None:
        return False, "Element no longer exists"
    p = _workset_param(element)
    if p is None:
        return False, "No workset parameter"

    try:
        if int(p.AsInteger()) == int(workset_id):
            return True, "Already there"
    except Exception:
        pass

    try:
        if p.IsReadOnly:
            owner = element_owner(doc, element.Id)
            return False, ("Owned by %s" % owner) if owner else "Workset is read-only"
    except Exception:
        pass

    if owned_by_other(doc, element.Id):
        owner = element_owner(doc, element.Id)
        return False, ("Owned by %s" % owner) if owner else "Owned by another user"

    try:
        if not p.Set(System.Int32(int(workset_id))):
            return False, "Workset parameter rejected the value"
        return True, "Moved"
    except Exception as ex:
        owner = element_owner(doc, element.Id)
        if owner:
            return False, "Owned by %s" % owner
        return False, short_error(ex)
