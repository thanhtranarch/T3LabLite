# -*- coding: utf-8 -*-
"""Create floors and ceilings (Revit 2022+ API). IronPython 2.7 safe, Revit imports
inside the functions. The caller owns the transaction, the type choice and the report.
Used by Finish Floors, CAD to Elements, Point Cloud to Model and the MCP server.
Test: dev/test_builders.py.
"""

NO_OFFSET_FT = 0.0001


def make_loops(curve_lists):
    """List[CurveLoop] from [[Curve]]; an open boundary is left out."""
    from Autodesk.Revit.DB import CurveLoop
    from System.Collections.Generic import List
    loops = List[CurveLoop]()
    for curves in curve_lists:
        loop = CurveLoop()
        for curve in curves:
            if curve is not None:
                loop.Append(curve)
        if not loop.IsOpen():
            loops.Add(loop)
    return loops


def _set(element, parameter, value):
    p = element.get_Parameter(parameter)
    if p is not None and not p.IsReadOnly:
        p.Set(value)


def create_floor(doc, loops, type_id, level_id, offset_ft=0.0, structural=False):
    """Floor from List[CurveLoop], outer loop first, the rest are openings."""
    from Autodesk.Revit.DB import BuiltInParameter, Floor
    floor = Floor.Create(doc, loops, type_id, level_id)
    if floor is not None:
        if abs(offset_ft) > NO_OFFSET_FT:
            _set(floor, BuiltInParameter.FLOOR_HEIGHTABOVELEVEL_PARAM, offset_ft)
        if structural:
            _set(floor, BuiltInParameter.FLOOR_PARAM_IS_STRUCTURAL, 1)
    return floor


def create_ceiling(doc, loops, type_id, level_id, offset_ft=None):
    """Ceiling from List[CurveLoop]. offset_ft None keeps the offset Revit gives it."""
    from Autodesk.Revit.DB import BuiltInParameter, Ceiling
    ceiling = Ceiling.Create(doc, loops, type_id, level_id)
    if ceiling is not None and offset_ft is not None:
        _set(ceiling, BuiltInParameter.CEILING_HEIGHTABOVELEVEL_PARAM, offset_ft)
    return ceiling


def create_footprint_roof(doc, curves, level, roof_type):
    """NewFootPrintRoof; its last parameter is `out ModelCurveArray`."""
    import clr
    from Autodesk.Revit.DB import ModelCurveArray
    box = getattr(clr, 'Reference', None)
    if box is not None:                     # IronPython: a StrongBox for the out value
        return doc.Create.NewFootPrintRoof(curves, level, roof_type, box[ModelCurveArray]())
    # pythonnet 3 has no clr.Reference: pass a placeholder, get (roof, curves) back.
    out = doc.Create.NewFootPrintRoof(curves, level, roof_type, ModelCurveArray())
    return out[0] if isinstance(out, tuple) else out
