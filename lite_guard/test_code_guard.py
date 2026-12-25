# -*- coding: utf-8 -*-
"""send_code_to_revit refuses code that creates geometry nobody can edit.

An AI app asked to bring a Claude 3D Builds design into Revit wrote DirectShapes
(owner, 2026-12-25): hard lumps with no sketch and no parameter. The server now
says no once and names famigen_import_3d_build; `static_geometry: true` is the
way through when the user really wants one.

Run: python lite_guard/test_code_guard.py
"""
import io
import os
import sys
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

from core import code_guard as G  # noqa: E402


def _read(*parts):
    with io.open(os.path.join(LIB, *parts), encoding='utf-8') as f:
        return f.read()


class StaticGeometryTests(unittest.TestCase):

    def test_creating_a_directshape_is_refused(self):
        code = ("ds = DirectShape.CreateElement(doc, ElementId(BuiltInCategory.OST_GenericModel))\n"
                "ds.SetShape(solids)")
        r = G.static_geometry_refusal(code)
        self.assertEqual(r['error_code'], 'static_geometry')
        self.assertTrue(r['nothing_ran'])
        self.assertIn('DirectShape.CreateElement', r['error'])
        self.assertIn('famigen_import_3d_build', r['hint'])
        self.assertIn('static_geometry=true', r['hint'])

    def test_other_uneditable_geometry(self):
        for code in ("FreeFormElement.Create(fam_doc, solid)",
                     "ShapeImporter().Convert(doc, path)",
                     "doc.Import(path, SATImportOptions(), view)",
                     "DirectShape . CreateElementInstance(doc, tid, cid, 'x', t)"):
            self.assertTrue(G.static_geometry_refs(code), code)

    def test_reading_directshapes_is_fine(self):
        for code in ("n = FilteredElementCollector(doc).OfClass(DirectShape).GetElementCount()",
                     "result = [e.Id for e in col if isinstance(e, DirectShape)]",
                     "# DirectShape.CreateElement(doc, cat) was the old way\nresult = 1",
                     "w = Wall.Create(doc, line, level.Id, False)"):
            self.assertIsNone(G.static_geometry_refusal(code), code)

    def test_the_user_can_ask_for_one(self):
        code = "DirectShape.CreateElement(doc, cid)"
        self.assertIsNone(G.static_geometry_refusal(code, allowed=True))

    def test_empty_code(self):
        self.assertIsNone(G.static_geometry_refusal(None))
        self.assertEqual(G.static_geometry_refs(''), [])


class WiringTests(unittest.TestCase):

    def test_the_server_checks_before_it_runs_the_code(self):
        src = _read('core', 'server.py')
        handler = src[src.index("elif tool_name == 'send_code_to_revit':"):]
        self.assertLess(handler.index('static_geometry_refusal'), handler.index('local_ctx = {'))
        self.assertIn('code_guard.STATIC_ARG', handler[:handler.index('local_ctx = {')])
        # Not in the schema (manifest size), so it must be on the accepted list.
        self.assertIn("'send_code_to_revit': frozenset(['static_geometry'])", src)

    def test_the_bridge_tells_the_app_where_a_3d_build_goes(self):
        from core import bridge as B
        # T3Lab Lite's bridge names the same text SERVER_INSTRUCTIONS.
        text = getattr(B, 'INSTRUCTIONS', None) or B.SERVER_INSTRUCTIONS
        self.assertIn('famigen_import_3d_build', text)
        self.assertIn('DirectShape', text)
        self.assertLess(len(text), 4096)


if __name__ == '__main__':
    unittest.main()
