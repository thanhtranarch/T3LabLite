# -*- coding: utf-8 -*-
"""core/garden.py: the objects in the 3D garden of Agent Studio, and the AI that adds one."""
import json
import math
import os
import re
import shutil
import sys
import tempfile
import threading
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

from core import agent_studio, garden as G      # noqa: E402

SWING = {'name': 'Swing', 'parts': [{'shape': 'box', 'at': [0, .5, 0], 'size': [1, .1, .4],
                                     'color': '#c8453b', 'finish': 'wood'}]}


class Case(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir, True)
        self.g = G.Garden(self.dir)
        self.scene('Garden')

    def scene(self, name):
        with open(os.path.join(self.dir, 'look.json'), 'w') as f:
            json.dump({'scene': name}, f)

    def far(self, item):
        parts = self.g.kind(item['kind'])['parts']
        return max(math.hypot(item['x'] + x, item['z'] + z)
                   for x, z in G.corners(item, G.footprint(parts)))


class GardenTests(Case):
    def test_built_in_objects_pass_their_own_checks(self):
        for name, (title, parts) in G.KINDS.items():
            self.assertEqual(len(G.clean_kind({'name': title, 'parts': parts})['parts']),
                             len(parts), name)
        self.assertTrue(set(k for k, _x, _z, _t, _s in G.START) <= set(G.KINDS))

    def test_add_move_remove(self):
        n = len(self.g.view()['items'])
        a = self.g.add('table')
        self.assertEqual(self.g.move(a['id'], x=3, z=8, turn=-30, size=9)['turn'], 330)
        self.assertEqual(self.g.read()['items'][-1]['size'], G.SIZE_RANGE[1])
        self.g.remove(a['id'])
        self.assertEqual(len(self.g.view()['items']), n)
        self.assertRaises(G.GardenError, self.g.move, a['id'], 1)
        self.assertRaises(G.GardenError, self.g.add, 'castle')

    def test_nothing_sticks_out_of_the_island(self):
        """The owner's rule (2026-12-23): the whole object, not only its centre."""
        self.g.make(dict(SWING, parts=[dict(SWING['parts'][0], at=[3, .5, 3], turn=[0, 40, 0])]))
        self.g.clear()
        for kind in list(G.KINDS) + ['swing']:
            for a in range(0, 360, 60):
                item = self.g.add(kind, 40 * math.sin(a), 40 * math.cos(a), a * 1.3)
                self.assertLessEqual(self.far(item), G.EDGE + .01, (kind, a))
                item = self.g.move(item['id'], size=2.5)
                self.assertLessEqual(self.far(self.g.move(item['id'], turn=77)), G.EDGE + .01)
                self.g.remove(item['id'])
        self.g.clear(start=True)
        for item in self.g.read()['items']:
            self.assertLessEqual(self.far(item), G.EDGE + .01, item)

    def test_a_free_spot_is_free(self):
        for _ in range(6):
            a = self.g.add('chair')
            for x, z, r in G.TAKEN:
                self.assertGreater(math.hypot(a['x'] - x, a['z'] - z), r)
        with open(os.path.join(LIB, 'core', 'agent_studio.html'), encoding='utf-8') as f:
            homes = json.loads(re.search(r'const HOMES=(\[.*?\]\]);', f.read()).group(1)
                               .replace('[-.', '[-0.'))
        self.assertEqual([tuple(h) for h in homes], [t[:2] for t in G.TAKEN[4:]])

    def test_the_room_has_its_own_objects(self):
        n = len(self.g.view()['items'])
        self.scene('Studio')
        self.assertEqual((self.g.view()['place'], self.g.view()['edge']), ('Studio', G.HALF))
        for kind in ('sofa', 'house', 'plant'):
            for a in range(0, 360, 45):
                item = self.g.add(kind, 40 * math.sin(a), 40 * math.cos(a), a)
                ends = G.corners(item, G.footprint(self.g.kind(kind)['parts']))
                for x, z in ends:
                    self.assertLessEqual(max(abs(item['x'] + x), abs(item['z'] + z)),
                                         G.HALF + .01)
                self.g.remove(item['id'])
        a = self.g.add('chair')
        for x, z, r in G.TAKEN_ROOM:
            self.assertGreater(math.hypot(a['x'] - x, a['z'] - z), r)
        self.scene('Garden')
        self.assertEqual(len(self.g.view()['items']), n)

    def test_what_an_ai_sends_is_data_within_limits(self):
        made = self.g.make(json.loads(json.dumps(SWING)))
        self.assertEqual((made['kind'], made['title']), ('swing', 'Swing'))
        wild = {'name': 'X' * 500, 'parts': [
            {'shape': 'box', 'at': [1e9, -5, 0], 'size': [0, 1e9, 1], 'color': 'red;}<script>'}]}
        part = G.clean_kind(wild)['parts'][0]
        self.assertRegex(part['color'], r'^#[0-9a-f]{6}$')
        self.assertTrue(all(abs(v) <= G.HIGH for v in part['at'] + part['size']))
        for bad in ({}, {'name': 'a', 'parts': []}, {'parts': [{'shape': 'gun'}]}, None, 'x'):
            self.assertRaises(G.GardenError, G.clean_kind, bad)

    def test_replace_and_forget(self):
        a = self.g.add('chair')
        self.assertEqual(self.g.make(SWING, replace=a['id'])['id'], a['id'])
        self.g.forget('swing')
        self.assertNotIn('swing', [i['kind'] for i in self.g.read()['items']])
        self.assertRaises(G.GardenError, self.g.forget, 'tree')

    def test_tool(self):
        out = G.tool({'action': 'make', 'object': SWING}, self.g)
        self.assertEqual(out['kind'], 'swing')
        self.assertIn('swing', G.tool({}, self.g)['kinds'])
        self.assertEqual(G.tool({'action': 'fly'}, self.g)['error_code'], 'bad_arguments')


class StudioTests(Case):
    """Agent Studio > Garden: by hand, and asked from an AI."""

    def setUp(self):
        Case.setUp(self)
        test = self

        class Runner(object):
            def design(self, who, prompt, done):
                test.asked = (who, prompt)
                t = threading.Thread(target=done, args=test.answer)
                t.start()
                t.join()

            def designers(self):
                return ['claude-code']

        self.answer = ('Here:\n```json\n' + json.dumps(SWING) + '\n```', '')
        self.studio = agent_studio.Studio(None, None, [], None, None, folder=self.dir)
        self.studio.runner = Runner()

    def ask(self, **more):
        out = self.studio.act('garden', dict({'do': 'ask', 'who': 'claude-code',
                                              'text': 'a swing'}, **more))
        return out, self.studio.chat[-1] if self.studio.chat else None

    def test_ask_makes_the_object(self):
        _out, chat = self.ask()
        self.assertEqual((chat['state'], chat['made']), ('done', 'Swing'))
        self.assertIn('a swing', self.asked[1])
        self.assertEqual(self.studio.garden.read()['items'][-1]['kind'], 'swing')

    def test_ask_to_change_the_selected_one(self):
        item = self.studio.act('garden', {'do': 'add', 'kind': 'chair'})
        _out, chat = self.ask(item=item['id'])
        self.assertEqual(chat['item'], item['id'])
        self.assertIn('0.45', self.asked[1])

    def test_failures_are_said(self):
        for answer, words in ((('no idea', ''), 'Try other words'),
                              (('Please log in', 'stopped'), 'Please log in'),
                              (('', 'timeout'), '5 minutes')):
            self.answer = answer
            _out, chat = self.ask()
            self.assertEqual(chat['state'], 'failed')
            self.assertIn(words, chat['error'])
        self.assertEqual(self.ask(text=' ')[0]['error_code'], 'bad_arguments')
        self.assertEqual(self.studio.act('garden', {'do': 'x'})['error_code'], 'bad_arguments')


if __name__ == '__main__':
    unittest.main()
