# -*- coding: utf-8 -*-
"""Checks on code an AI sends to send_code_to_revit. Pure text, IronPython-safe.

Test: lite_guard/test_code_guard.py.
"""
import re

# Geometry nobody can edit in Revit afterwards: no sketch, no parameter, no type.
# An AI asked to "build this in Revit" wrote DirectShapes for a 3D Builds design
# (owner, 2026-12-25) instead of famigen_import_3d_build.
_STATIC_RX = re.compile(
    r'\bDirectShape(?:Type)?\s*\.\s*Create\w*'
    r'|\bFreeFormElement\s*\.\s*Create\w*'
    r'|\bShapeImporter\b'
    r'|\b(?:SAT|STL|OBJ|SKP|AXM)ImportOptions\b|\bImportOptions3DM\b')

STATIC_ARG = 'static_geometry'
STATIC_ERROR = 'static_geometry'


def static_geometry_refs(code):
    """API names in `code` (comments stripped) that create uneditable geometry."""
    text = re.sub(r'#[^\n]*', '', code or '')
    return sorted(set(re.sub(r'\s+', '', m.group(0)) for m in _STATIC_RX.finditer(text)))


def static_geometry_refusal(code, allowed=False):
    """The refusal dict for code that would create uneditable geometry, else None."""
    if allowed:
        return None
    refs = static_geometry_refs(code)
    if not refs:
        return None
    return {
        'error': (u'This code creates geometry nobody can edit in Revit ({}): no sketch, '
                  u'no parameters, no type. Nothing ran.').format(', '.join(refs)),
        'error_code': STATIC_ERROR, 'nothing_ran': True,
        'hint': (u'A Claude 3D Builds design: famigen_import_3d_build (via t3lab_call; skill '
                 u'3d-build-to-revit) builds native forms with parameters, and '
                 u'famigen_patch_family + famigen_create_family update it later. Building '
                 u'elements: walls, floors, families (find_tools). Only when the user asked '
                 u'for a DirectShape or an imported solid: call again with {}=true.'
                 ).format(STATIC_ARG)}
