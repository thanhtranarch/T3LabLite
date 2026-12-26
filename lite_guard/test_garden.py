# -*- coding: utf-8 -*-
"""core/garden.py: the objects in the office of Agent Studio, and the AI that adds one."""
import contextlib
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
    def far(self, item):
        parts = self.g.kind(item['kind'])['parts']
        return max(max(abs(item['x'] + x), abs(item['z'] + z))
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

    def test_nothing_sticks_out_of_the_room(self):
        """The owner's rule (2026-12-23): the whole object, not only its centre."""
        self.g.make(dict(SWING, parts=[dict(SWING['parts'][0], at=[3, .5, 3], turn=[0, 40, 0])]))
        self.g.clear()
        for kind in list(G.KINDS) + ['swing']:
            for a in range(0, 360, 60):
                item = self.g.add(kind, 40 * math.sin(a), 40 * math.cos(a), a * 1.3)
                self.assertLessEqual(self.far(item), G.HALF + .01, (kind, a))
                item = self.g.move(item['id'], size=2.5)
                self.assertLessEqual(self.far(self.g.move(item['id'], turn=77)), G.HALF + .01)
                self.g.remove(item['id'])
        self.g.clear(start=True)
        for item in self.g.read()['items']:
            self.assertLessEqual(self.far(item), G.HALF + .01, item)

    def test_what_stood_in_the_middle_makes_room_for_the_table(self):
        """The owner (2026-12-26): no lone pole there, a table; the season stands on the table."""
        x, z, r = G.TAKEN[0]
        plain = {'x': .3, 'z': -2.6, 'turn': 0, 'size': 1}
        marked = dict(plain, kind='neu', season=True)
        with self.g._change() as data:
            data['items'] = [dict(marked, id=50), dict(marked, id=51, x=9, z=9),
                             dict(marked, id=52, stored=True), dict(plain, id=53, kind='chair')]
            del data['hub']
        items = dict((i['id'], i) for i in self.g.read()['items'])
        self.assertEqual(sorted(items), [51, 52, 53])       # moved away or stored = the person's own
        self.assertFalse([i for i in items.values() if 'season' in i])
        self.assertGreater(math.hypot(items[53]['x'] - x, items[53]['z'] - z), r)
        self.g.move(53, x=x, z=z)                           # once: put there by hand it stays
        self.assertEqual([(i['x'], i['z']) for i in self.g.read()['items'] if i['id'] == 53], [(x, z)])

    def test_a_setup_file_of_the_pole_loads_without_it(self):
        saved = self.g.export()
        pole = {'kind': 'neu', 'x': .5, 'z': -2.5, 'turn': 0, 'size': 1.4, 'season': True}
        self.g.load(dict(saved, items=saved['items'] + [pole, dict(pole, x=9, z=9)]))
        self.assertEqual([(i['kind'], i['x']) for i in self.g.read()['items'] if i['kind'] == 'neu'], [('neu', 9)])

    def test_the_table_wears_objects_that_exist(self):
        with open(os.path.join(LIB, 'core', 'agent_studio.html'), encoding='utf-8') as f:
            page = f.read()
        decor = page[page.index('const DECOR='):]
        kinds = re.findall(r"\['(\w+)',", decor[:decor.index(';')])
        self.assertIn('peach', kinds)
        self.assertTrue(set(kinds) <= set(G.KINDS), kinds)
        hub = re.search(r'const HUB=\[(-?[\d.]+),(-?[\d.]+),', page)
        self.assertEqual(tuple(float(v) for v in hub.groups()), G.TAKEN[0][:2])

    def test_a_free_spot_is_free(self):
        for _ in range(6):
            a = self.g.add('chair')
            for x, z, r in G.TAKEN:
                self.assertGreater(math.hypot(a['x'] - x, a['z'] - z), r)

    def test_the_outdoor_garden_saved_before_is_left_alone(self):
        with contextlib.closing(self.g._open()) as db:
            db.execute("INSERT INTO garden VALUES (1, 'old')")
        self.g.add('chair')
        with contextlib.closing(self.g._open()) as db:
            self.assertEqual(db.execute('SELECT data FROM garden WHERE id = 1').fetchone(), ('old',))

    def test_outdoor_objects_saved_before_are_gone(self):
        with self.g._change() as data:
            data['items'].append({'id': 99, 'kind': 'pond', 'x': 0, 'z': 0, 'turn': 0, 'size': 1})
        self.assertNotIn('pond', [i['kind'] for i in self.g.view()['items']])

    def test_objects_of_the_old_small_room_leave_the_new_desks(self):
        a, b = self.g.add('plant', 4.6, 3.4), self.g.add('chair', 4.6, 4)
        with self.g._change() as data:
            data['items'] = [i for i in data['items'] if i['id'] in (a['id'], b['id'])]
            data['items'][0].update(x=-7.2, z=7.3)
        with self.g._change() as data:
            data['items'][0].update(x=-7.2, z=7.3)
            del data['office']
        moved, kept = self.g.read()['items']
        for x, z, r in G.TAKEN:
            self.assertGreaterEqual(math.hypot(moved['x'] - x, moved['z'] - z), r)
        self.assertEqual((kept['x'], kept['z']), (4.6, 4))

    def test_the_page_and_the_objects_agree_on_the_office(self):
        with open(os.path.join(LIB, 'core', 'agent_studio.html'), encoding='utf-8') as f:
            page = f.read()
        solid = page[page.index('const SOLID='):]
        boxes = [[float(n) for n in m] for m in re.findall(
            r'\[(-?[\d.]+),(-?[\d.]+),(-?[\d.]+),(-?[\d.]+)\]', solid[:solid.index(']];') + 2])]
        self.assertGreater(len(boxes), 8)
        for a, b, c, d in boxes:                # the middle of each large piece is taken
            if min(b - a, d - c) > 1:
                x, z = (a + b) / 2, (c + d) / 2
                self.assertTrue(any(math.hypot(x - p, z - q) < r for p, q, r in G.TAKEN), (x, z))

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
        self.assertRaises(G.GardenError, self.g.forget, 'chair')

    def test_storage_keeps_an_object_as_it_was(self):
        a = self.g.move(self.g.add('snowman')['id'], x=3, z=8, turn=45, size=1.5)
        n = len(self.g.view()['items'])
        self.g.store(a['id'])
        view = self.g.view()
        self.assertEqual(len(view['items']), n - 1)
        self.assertEqual([(i['kind'], i['turn'], i['size']) for i in view['stored']],
                         [('snowman', 45, 1.5)])
        self.g.clear()                          # Remove all leaves storage alone
        self.assertEqual(len(self.g.view()['stored']), 1)
        back = self.g.take(a['id'])
        self.assertEqual((back['turn'], back['size'], 'stored' in back), (45, 1.5, False))
        self.assertEqual(self.g.view()['stored'], [])
        self.g.add('lamp')
        self.assertEqual(self.g.store()['stored'], 2)       # no item = everything
        self.assertEqual(self.g.view()['items'], [])
        ids = [i['id'] for i in self.g.read()['items']]
        self.g.clear(start=True)
        self.assertEqual(len(set(ids + [i['id'] for i in self.g.view()['items']])),
                         len(ids) + len(G.START))           # a fresh id never meets a stored one

    def test_shelves_put_the_event_of_the_month_first(self):
        """The owner (2026-12-25): event objects, snow for now."""
        self.assertEqual(G.groups(12)[0], {'id': 'winter', 'title': 'Winter', 'event': True,
                                           'now': True})
        self.assertEqual([g['id'] for g in G.groups(12)][-1], 'tet')     # not its month yet
        self.assertEqual([g['id'] for g in G.groups(2)][:2], ['tet', 'winter'])
        july = G.groups(7)
        self.assertEqual((july[0]['id'], [g['id'] for g in july[-2:]], july[-1]['now']),
                         ('furniture', ['tet', 'winter'], False))
        self.assertTrue(set(G.GROUP_OF) <= set(G.KINDS))
        self.assertTrue(set(G.GROUP_OF.values()) <= set(g for g, _t, _m in G.GROUPS))
        kinds = self.g.view(month=12)['kinds']
        self.assertGreaterEqual(len(kinds), 35)
        self.assertEqual(set(k['group'] for k in kinds), {'tet', 'winter', 'furniture', 'plants'})
        self.assertEqual(len(set(t for t, _p in G.KINDS.values())), len(G.KINDS))

    def test_tool(self):
        out = G.tool({'action': 'make', 'object': SWING}, self.g)
        self.assertEqual(G.tool({'action': 'store', 'item': out['id']}, self.g), {'stored': 1})
        self.assertEqual(G.tool({'action': 'take', 'item': out['id'], 'x': 2, 'z': 9},
                                self.g)['x'], 2)
        self.assertEqual(out['kind'], 'swing')
        self.assertIn('swing', G.tool({}, self.g)['kinds'])
        self.assertEqual(G.tool({'action': 'fly'}, self.g)['error_code'], 'bad_arguments')


class StudioTests(Case):
    """Agent Studio > Objects: by hand, and asked from an AI."""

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
