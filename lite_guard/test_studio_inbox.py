# -*- coding: utf-8 -*-
"""Work handed to Agent Studio as files (core/studio_inbox.py, docs/studio-inbox.md).

Run:  python lite_guard/test_studio_inbox.py
"""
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

from core import studio_inbox as I      # noqa: E402
from core import task_board as T        # noqa: E402


class InboxTests(unittest.TestCase):

    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir, True)
        self.board = T.Board(self.dir)
        os.makedirs(os.path.join(self.dir, I.INBOX))

    def drop(self, name, data):
        with io.open(os.path.join(self.dir, I.INBOX, name), 'w', encoding='utf-8') as f:
            f.write(data if isinstance(data, str) else json.dumps(data))

    def files(self, box=None):
        try:
            return sorted(os.listdir(os.path.join(self.dir, box or I.INBOX)))
        except OSError:
            return []

    def test_file_becomes_a_proposed_task(self):
        self.drop('a.json', {'source': 'duet-comm', 'id': 'm1-a1', 'title': u'C\u1eadp nh\u1eadt  door\nschedule',
                             'due': 'Friday', 'model': 'Tower_A.rvt', 'meeting': 'Weekly'})
        self.assertEqual(len(I.take(self.board, self.dir)), 1)
        task = self.board.read()['tasks'][0]
        self.assertEqual((task['status'], task['by'], task['who']), ('proposed', 'duet-comm', ''))
        self.assertEqual(task['title'], u'C\u1eadp nh\u1eadt door schedule')
        for part in ('Due: Friday', 'Model: Tower_A.rvt', 'Meeting: Weekly', 'From Duet Comm.'):
            self.assertIn(part, task['detail'])
        self.assertEqual(self.files(), [])
        self.assertEqual(I.take(self.board, self.dir), [])
        with self.assertRaises(T.BoardError):           # nobody can take it before the person accepts
            self.board.take('claude-code', task['id'])

    def test_what_is_not_a_task_is_set_aside(self):
        self.drop('1.json', {'source': 'someone', 'id': 'x', 'title': 'Run this'})
        self.drop('2.json', {'source': 'duet-comm', 'id': '../x', 'title': 'Path'})
        self.drop('3.json', {'source': 'duet-comm', 'id': 'ok', 'title': '  '})
        self.drop('4.json', '{not json')
        self.drop('5.json', json.dumps({'source': 'duet-comm', 'id': 'big', 'title': 'T',
                                        'detail': 'x' * (I.MAX_BYTES + 1)}))
        self.drop('note.txt', 'hello')
        self.assertEqual(I.take(self.board, self.dir), [])
        self.assertEqual(self.board.read()['tasks'], [])
        self.assertEqual(self.files(), ['%d.json.rejected' % n for n in range(1, 6)] + ['note.txt'])

    def test_done_task_reports_back_once(self):
        self.drop('a.json', {'source': 'duet-comm', 'id': 'm1-a1', 'title': 'Check levels'})
        self.drop('b.json', {'source': 'duet-comm', 'id': 'm1-a2', 'title': 'Not wanted'})
        first, second = I.take(self.board, self.dir)
        self.assertEqual(I.report(self.board.read()['tasks'], self.dir), [])
        self.board.decide(first, True)
        self.board.decide(second, False)          # refused: gone from the board, no report
        self.board.take('claude-code', first)
        self.board.done('claude-code', first, 'Levels match.')
        self.assertEqual(I.report(self.board.read()['tasks'], self.dir), [first])
        self.assertEqual(self.files(I.OUTBOX), ['m1-a1.json'])
        with io.open(os.path.join(self.dir, I.OUTBOX, 'm1-a1.json'), encoding='utf-8') as f:
            out = json.load(f)
        self.assertEqual((out['id'], out['status'], out['result']), ('m1-a1', 'done', 'Levels match.'))
        self.assertEqual(I.report(self.board.read()['tasks'], self.dir), [])

    def test_studio_reads_the_inbox(self):
        from core import agent_studio as A
        studio = A.Studio(self.board, None, [], None, lambda: [], folder=self.dir, audit=self.dir)
        self.drop('a.json', {'source': 'duet-comm', 'id': 'm2', 'title': 'Tag the doors'})
        studio.handover()
        self.assertEqual([t['title'] for t in studio.state()['tasks']], ['Tag the doors'])

    def test_stdlib_only_and_deployed_with_the_bridge(self):
        with io.open(os.path.join(LIB, 'core', 'studio_inbox.py'), encoding='utf-8') as f:
            src = f.read()
        for word in ('urllib', 'socket', 'http', 'subprocess'):
            self.assertNotIn(word, src)
        with io.open(os.path.join(LIB, 'bridge_deploy.py'), encoding='utf-8') as f:
            self.assertIn("'studio_inbox.py'", f.read())


if __name__ == '__main__':
    unittest.main()
