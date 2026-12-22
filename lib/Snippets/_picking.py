# -*- coding: utf-8 -*-
"""Pick elements in the model for the window tools.

Call only with no modal window on screen: T3WPFWindow.request_pick() hides the
window and show_dialog_with_picks() runs the pick between two ShowDialog()
calls. Test: dev/test_pick_reopen.py.
"""


def pick_element_ids(uidoc, prompt, selection_filter=None):
    """(ids, error). `ids` is None when nothing changed: Esc, or `error` says why."""
    from Autodesk.Revit.UI.Selection import ObjectType
    try:
        if selection_filter is None:
            refs = uidoc.Selection.PickObjects(ObjectType.Element, prompt)
        else:
            refs = uidoc.Selection.PickObjects(ObjectType.Element, selection_filter, prompt)
    except Exception as exc:
        if "Cancel" in type(exc).__name__:       # OperationCanceledException = Esc
            return None, None
        return None, "{}".format(exc) or type(exc).__name__
    return [ref.ElementId for ref in refs or ()], None
