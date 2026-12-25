# -*- coding: utf-8 -*-
"""A family build of minutes keeps its answer: server and bridge wait for the same tools.

Lite's bridge has no job system (t3lab-revit-api's dev/test_long_builds.py covers that
one), so the call simply waits. Run: python lite_guard/test_long_builds_lite.py
"""
import io
import os
import sys
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

from core import bridge as B  # noqa: E402


class LongBuildTests(unittest.TestCase):

    def test_both_sides_wait_for_the_same_tools(self):
        with io.open(os.path.join(LIB, 'core', 'server.py'), encoding='utf-8') as f:
            server = f.read()
        block = server[server.index('_LONG_WRITE_TOOLS = frozenset('):][:200]
        for name in B.LONG_TOOLS:
            self.assertIn("'{}'".format(name), block)
        self.assertIn('if tool_name in self._LONG_WRITE_TOOLS', server)
        self.assertGreater(B.LONG_CALL_TIMEOUT, 1800)

    def test_the_bridge_waits_long_only_for_them(self):
        seen = []
        once = B._post_once
        B._post_once = lambda port, request, token, timeout: seen.append(timeout) or {}
        try:
            B._post_mcp(1, {'params': {'name': 'famigen_build_3d_design'}}, 't')
            B._post_mcp(1, {'params': {'name': 'set_parameter'}}, 't')
        finally:
            B._post_once = once
        self.assertEqual(seen, [B.LONG_CALL_TIMEOUT, B.CALL_TIMEOUT])


if __name__ == '__main__':
    unittest.main()
