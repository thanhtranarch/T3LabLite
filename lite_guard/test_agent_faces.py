# -*- coding: utf-8 -*-
"""Agent names and colours shared by Agent Cursors and Agent Studio (core/agent_faces.py)."""
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)
from core import agent_faces as F       # noqa: E402


class FaceTests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir, True)
        old = os.environ.get('APPDATA')
        os.environ['APPDATA'] = self.dir
        self.addCleanup(lambda: os.environ.pop('APPDATA') if old is None
                        else os.environ.__setitem__('APPDATA', old))

    def test_default_until_picked_and_back(self):
        self.assertEqual(F.agent_style('codex'), ('GPT', '#10A37F'))
        self.assertFalse(os.path.exists(F.colors_file()))
        F.set_colors({'codex-mcp-client': '#abcdef'})
        self.assertEqual(F.agent_style('codex'), ('GPT', '#ABCDEF'))
        self.assertEqual(F.agent_style('chatgpt')[1], '#ABCDEF')        # also "GPT"
        self.assertEqual(F.agent_style('cursor')[1], '#7C3AED')
        F.set_colors({'codex': None})
        self.assertEqual(F.agent_style('codex')[1], '#10A37F')

    def test_two_picks_in_one_second(self):
        for color in ('#111111', '#222222', '#333333'):
            F.set_colors({'cursor': color})
            stamp = os.stat(F.colors_file()).st_mtime
            os.utime(F.colors_file(), (int(stamp), int(stamp)))
            self.assertEqual(F.agent_style('cursor')[1], color)

    def test_other_process_keeps_both_picks(self):
        F.set_colors({'cursor': '#111111'})
        F.custom_colors()
        code = ("import sys; sys.path.insert(0, {!r}); from core import agent_faces as F; "
                "F.set_colors({{'codex': '#222222'}})").format(LIB)
        subprocess.check_call([sys.executable, '-c', code])
        F.set_colors({'antigravity': '#333333'})
        self.assertEqual(F.custom_colors(), {'cursor': '#111111', 'codex': '#222222',
                                             'antigravity': '#333333'})

    def test_bad_values_never_reach_the_overlay(self):
        F.set_colors({'codex': 'red', 'cursor': '#12345', 'cli': '#123456'})
        self.assertEqual(F.custom_colors(), {'cli': '#123456'})
        for text in ('[1]', '{"codex": "url(x)", "cursor": 5}', 'oops', ''):
            with open(F.colors_file(), 'w') as f:
                f.write(text)
            self.assertEqual(F.agent_style('codex')[1], '#10A37F', text)

    def test_pickable(self):
        F.set_colors({'my_bot': '#123456'})
        rows = F.pickable()
        self.assertEqual(rows[0], ('claude-desktop', 'Claude', '#D97757', '#D97757'))
        self.assertEqual(rows[-1][:3], ('my_bot', 'My Bot', '#123456'))

    def test_works_alone_next_to_the_deployed_bridge(self):
        path = os.path.join(self.dir, 'agent_faces.py')
        shutil.copy(os.path.join(LIB, 'core', 'agent_faces.py'), path)
        code = ("import importlib.util as u; s = u.spec_from_file_location('f', {!r}); "
                "m = u.module_from_spec(s); s.loader.exec_module(m); "
                "m.set_colors({{'codex': '#222222'}}); print(m.agent_style('codex')[1])"
                ).format(path)
        out = subprocess.check_output([sys.executable, '-I', '-c', code])
        self.assertEqual(out.decode().strip(), '#222222')
        self.assertEqual(F.agent_style('codex')[1], '#222222')


if __name__ == '__main__':
    unittest.main()
