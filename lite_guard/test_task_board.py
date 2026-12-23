# -*- coding: utf-8 -*-
"""Shared task board: core/task_board.py and the t3lab_tasks tool of the bridge."""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CORE = os.path.join(REPO, 'lib', 'core')
sys.path.insert(0, CORE)
import bridge as B          # noqa: E402
import task_board as T      # noqa: E402

GRAB = '''import sys
sys.path.insert(0, {core!r})
import task_board as T
board, agent, got = T.Board({folder!r}), sys.argv[1], []
while True:
    task = board.take(agent)
    if task is None:
        break
    got.append(task['id'])
    board.done(agent, task['id'], 'ok')
print(','.join(str(i) for i in got))
'''


class Case(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir, True)
        self.board = T.Board(self.dir)

    def refused(self, code, fn, *args):
        with self.assertRaises(T.BoardError) as cm:
            fn(*args)
        self.assertEqual(cm.exception.payload['error_code'], code)


class BoardTests(Case):
    def test_order_hand_off_and_results(self):
        added = self.board.add('claude-desktop', [
            {'key': 'plan', 'title': 'List sheets', 'who': 'codex'},
            {'title': 'Rename them', 'who': 'antigravity', 'after': ['plan'], 'detail': 'A-1'}])
        self.assertEqual([t.get('ready') for t in added], [True, None])
        self.assertIsNone(self.board.take('antigravity'))
        self.refused('task_not_ready', self.board.take, 'antigravity', 2)
        self.assertEqual(self.board.take('codex')['id'], 1)
        task, freed = self.board.done('codex', 1, '34 sheets')
        self.assertEqual((task['status'], [t['id'] for t in freed]), ('done', [2]))
        got = self.board.take('antigravity')
        self.assertEqual((got['detail'], got['from_agent']), ('A-1', 'claude-desktop'))
        self.assertEqual(got['results_before'][0]['result'], '34 sheets')

    def test_an_agent_holds_one_task_and_takes_its_own_first(self):
        self.board.add('you', [{'title': 'free'}, {'title': 'mine', 'who': 'codex'}])
        self.assertEqual(self.board.take('codex')['title'], 'mine')
        self.assertEqual(self.board.take('codex')['title'], 'mine')
        self.assertEqual(self.board.held('codex'), ('2', 'mine'))
        self.assertIsNone(self.board.held('cursor'))
        self.refused('task_not_yours', self.board.done, 'cursor', 2, '')
        self.assertEqual(self.board.take('cursor')['title'], 'free')

    def test_person_reviews_sends_back_and_takes_back(self):
        self.board.add('you', [{'key': 'a', 'title': 'a', 'review': True},
                               {'title': 'b', 'after': ['a']}])
        self.board.take('codex')
        task, freed = self.board.done('codex', 1, 'x')
        self.assertEqual((task['status'], freed), ('review', []))
        self.board.decide(1, False, 'Level 2 too')
        self.assertEqual(self.board.take('codex')['person_says'], 'Level 2 too')
        self.assertEqual(self.board.assign(1, 'cursor')['status'], 'todo')
        self.refused('task_not_yours', self.board.done, 'codex', 1, 'late')
        self.board.take('cursor')
        self.refused('task_not_ready', self.board.remove, 1)
        self.board.done('cursor', 1, 'y')
        self.assertEqual(self.board.decide(1, True)['status'], 'done')
        self.assertEqual(self.board.take('codex')['title'], 'b')

    def test_failed_waits_for_the_person(self):
        self.board.add('you', [{'key': 'a', 'title': 'a'}, {'title': 'b', 'after': 'a'}])
        self.board.take('codex')
        self.assertEqual(self.board.done('codex', 1, 'no level', True)[0]['status'], 'failed')
        self.assertIsNone(self.board.take('codex'))
        self.board.decide(1, True)
        self.assertEqual(self.board.take('codex')['id'], 1)

    def test_untrusted_agent_only_proposes(self):
        self.board.add('openclaw', [{'title': 'x', 'who': 'codex'}], trusted=False)
        self.assertIsNone(self.board.take('codex'))
        self.refused('task_not_ready', self.board.take, 'codex', 1)
        self.board.decide(1, True)
        self.assertEqual(self.board.take('codex')['id'], 1)

    def test_bad_input_writes_nothing(self):
        self.refused('bad_arguments', self.board.add, 'a', [])
        self.refused('bad_arguments', self.board.add, 'a', [{'title': 'ok'}, {'title': ' '}])
        self.refused('task_not_found', self.board.add, 'a', [{'title': 'x', 'after': [9]}])
        self.refused('task_not_found', self.board.take, 'a', 'zz')
        self.assertEqual(self.board.read()['tasks'], [])

    def test_removed_task_does_not_block(self):
        self.board.add('you', [{'key': 'a', 'title': 'a'}, {'title': 'b', 'after': 'a'}])
        self.board.remove(1)
        self.assertEqual(self.board.take('codex')['id'], 2)
        self.board.done('codex', 2)
        self.assertEqual(self.board.clear_done(), {'removed': 1})
        self.assertEqual(self.board.add('you', [{'title': 'c'}])[0]['id'], 3)

    def test_two_processes_never_take_the_same_task(self):
        for _ in range(2):
            self.board.add('you', [{'title': 't'} for _i in range(20)])
        code = GRAB.format(core=CORE, folder=self.dir)
        runs = [subprocess.Popen([sys.executable, '-c', code, a], stdout=subprocess.PIPE)
                for a in ('codex', 'cursor', 'antigravity')]
        got = []
        for run in runs:
            text = run.communicate()[0].decode().strip()
            self.assertEqual(run.returncode, 0)
            got += [int(i) for i in text.split(',') if i]
        self.assertEqual(sorted(got), list(range(1, 41)))


class BridgeTests(Case):
    def setUp(self):
        Case.setUp(self)
        for key, value in (('T3LAB_STUDIO_DIR', self.dir), ('T3LAB_TIER', '')):
            old = os.environ.get(key)
            os.environ[key] = value
            self.addCleanup(lambda k=key, o=old: os.environ.pop(k, None) if o is None
                            else os.environ.__setitem__(k, o))

    def call(self, agent, name='t3lab_tasks', **args):
        current = {'port': 1, 'client': agent, 'agent_explicit': True, 'validated': True}
        return json.loads(B._answer(B._call_request(1, name, args), current, 't')
                          ['result']['content'][0]['text'])

    def test_take_and_done(self):
        self.assertIn(B.TASKS_TOOL, [t['name'] for t in B.BRIDGE_TOOLS])
        self.call('codex', action='add', tasks=[{'title': 'x'}])
        self.assertEqual(self.call('codex', action='take')['task']['title'], 'x')
        self.assertEqual(self.call('codex', action='done', task=1)['task']['status'], 'done')
        self.assertIsNone(self.call('codex', action='take')['task'])
        self.assertEqual(self.call('codex', action='eat')['error_code'], 'bad_arguments')

    def test_one_id_per_app(self):
        """Claude Desktop calls itself claude-ai; Studio assigns to claude-desktop."""
        self.board.add('you', [{'title': 'x', 'who': 'claude-desktop'}])
        out = self.call('claude-ai', action='take')
        self.assertEqual((out['you_are'], out['task']['id']), ('claude-desktop', 1))

    def test_an_agent_started_by_studio(self):
        """T3LAB_TIER (agent_runner.py): proposes tasks, never runs code."""
        os.environ['T3LAB_TIER'] = 'trusted'
        out = self.call('claude-code', action='add', tasks=[{'title': 'x'}])
        self.assertEqual(out['added'][0]['status'], 'proposed')
        real, B._forward = B._forward, lambda *a, **k: self.fail('reached Revit')
        self.addCleanup(setattr, B, '_forward', real)
        for name, args in (('send_code_to_revit', {'code': 'x'}),
                           ('run_batch', {'steps': [{'name': 'list_views'},
                                                    {'name': 'send_code_to_revit'}]})):
            self.assertEqual(self.call('claude-code', name, **args)['error_code'],
                             'code_not_allowed')
        self.assertFalse(B._runs_code('run_batch', {'steps': [{'name': 'list_views'}, 'x']}))


if __name__ == '__main__':
    unittest.main()
