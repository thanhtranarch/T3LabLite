# -*- coding: utf-8 -*-
"""The seasonal background's date and switch (core/season.py), and the two web pages that
show it: Agent Studio and FamiGen Studio (docs/snow-theme.md). No Revit, no browser.

Run:  python lite_guard/test_season.py
"""
import datetime
import io
import json
import os
import shutil
import sys
import tempfile
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, os.path.join(LIB, 'core'))
sys.path.insert(0, LIB)
sys.path.insert(0, os.path.join(REPO, 'lite_guard'))

from core import season                 # noqa: E402
import build_season_web                 # noqa: E402


def read(*parts):
    with io.open(os.path.join(LIB, *parts), encoding='utf-8') as f:
        return f.read()


class SeasonTests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir, True)
        saved = dict(os.environ)
        self.addCleanup(lambda: (os.environ.clear(), os.environ.update(saved)))
        os.environ['APPDATA'] = self.dir
        os.environ[season.SEASON_ENV] = 'snow'

    def test_tet_from_1_january(self):
        day = datetime.date
        self.assertEqual(season.season(day(2026, 12, 31), {}), 'snow')
        self.assertEqual(season.season(day(2027, 1, 1), {}), 'tet')
        self.assertEqual(season.season(day(2026, 12, 26), {season.SEASON_ENV: 'tet'}), 'tet')

    def test_one_switch_per_season_in_one_file(self):
        self.assertEqual(season.view(), {'season': 'snow', 'on': True})
        self.assertTrue(season.set_on(False))
        os.environ[season.SEASON_ENV] = 'tet'
        self.assertEqual(season.view(), {'season': 'tet', 'on': True})
        self.assertTrue(season.set_on(False))
        with io.open(season.snow_file(), encoding='utf-8') as f:
            self.assertEqual(json.load(f), {'on': False, 'tet': False, 'asked': True})

    def test_a_file_that_cannot_be_written_is_reported(self):
        with open(os.path.join(self.dir, 'T3LabAI'), 'w') as f:
            f.write('x')
        self.assertFalse(season.set_on(False))
        self.assertTrue(season.is_on())

    def test_both_pages_carry_the_current_script(self):
        self.assertEqual(build_season_web.main(['--check']), 0)
        block = build_season_web.block()
        for parts in (('core', 'agent_studio.html'), ('FamilyGen', 'studio', 'studio.js')):
            self.assertEqual(read(*parts).replace('\r\n', '\n').count(block), 1, parts)
        self.assertNotIn('</script', block.lower())     # FamiGen inlines studio.js
        for name, _glyph, _label, _tint, _count, _kinds in build_season_web.LOOKS:
            self.assertIn(name, season.KEYS)

    def test_agent_studio_shows_and_saves_the_switch(self):
        import agent_studio as A
        import task_board as T
        studio = A.Studio(T.Board(self.dir), lambda port: None, [], None, lambda: [],
                          folder=self.dir, audit=self.dir, token='secret')
        self.assertEqual(studio.state()['season'], {'season': 'snow', 'on': True})
        self.assertEqual(studio.act('season', {'on': False}), {'season': 'snow', 'on': False})
        self.assertFalse(season.is_on())
        page = read('core', 'agent_studio.html')
        self.assertIn('id="season"', page)
        self.assertIn("act('season',{on})", page)
        self.assertIn('T3Season.set(st.season)', page)

    def test_the_deployed_bridge_gets_the_module(self):
        import bridge_deploy
        self.assertIn(('season.py', 'season.py'), bridge_deploy.COMPANIONS)

    def test_famigen_studio_shows_and_saves_the_switch(self):
        from FamilyGen import studio_controller as sc
        posted = []
        controller = sc.StudioController.__new__(sc.StudioController)
        controller.post = posted.append
        controller._on_season({'on': False})
        self.assertEqual(posted, [{'type': 'season', 'season': 'snow', 'on': False}])
        self.assertIn("'season': season.view()", read('FamilyGen', 'studio_controller.py'))
        self.assertIn('id="btn-season"', read('FamilyGen', 'studio', 'studio.html'))
        script = read('FamilyGen', 'studio', 'studio.js')
        self.assertIn("bridge.send({ type: 'season', on: on })", script)
        self.assertIn('T3Season.set(m.season)', script)


if __name__ == '__main__':
    unittest.main()
