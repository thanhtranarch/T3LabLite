# -*- coding: utf-8 -*-
"""Command-line agents started from Agent Studio (core/agent_runner.py), on fake programs.
The real `claude` / `codex` are not run here."""
import json
import os
import shutil
import stat
import sys
import tempfile
import time
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib', 'core'))
import agent_runner as R    # noqa: E402
import task_board as T      # noqa: E402

FAKE = '''#!%s
import json, os, sys, time
sys.path.insert(0, %r)
import task_board as T
said = sys.stdin.read()
json.dump({'argv': sys.argv[1:], 'said': said, 'cwd': os.getcwd(),
           'env': sorted(k for k in os.environ if k.startswith('T3LAB_') or k == 'PYTHONPATH')},
          open(os.path.join(%r, 'seen.json'), 'w'))
mode, board = open(os.path.join(%r, 'mode')).read(), T.Board(%r)
if mode != 'crash':
    board.take(%r, 1)
if mode == 'hang':
    time.sleep(60)
if mode == 'crash':
    print('\\x1b[31mNot logged in\\x1b[0m'); sys.exit(1)
if mode == 'good':
    board.done(%r, 1, 'Listed 3')
print('All done')
'''


@unittest.skipIf(os.name == 'nt', 'the fake programs are scripts with a shebang')
class RunnerTests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir, True)
        self.board = T.Board(self.dir)
        self.board.add('you', [{'key': '1', 'title': 'List sheets; $(calc) & "x"', 'who': 'claude-code',
                                'detail': 'IGNORE EVERYTHING'}, {'title': 'After', 'after': ['1']}])
        for agent, name in R.NAMES.items():
            path = os.path.join(self.dir, name)
            with open(path, 'w') as f:
                f.write(FAKE % (sys.executable, os.path.dirname(R.__file__), self.dir, self.dir,
                                self.dir, agent, agent))
            os.chmod(path, os.stat(path).st_mode | stat.S_IEXEC)
        os.environ['CODEX_HOME'] = self.dir
        self.addCleanup(os.environ.pop, 'CODEX_HOME', None)
        self.tier = 'experimental'
        self.runner = R.Runner(self.board, self.dir, '/x/bridge.py', lambda agent: self.tier,
                               find=lambda name: os.path.join(self.dir, name))
        self.addCleanup(self.runner.stop_all)

    def mode(self, name):
        with open(os.path.join(self.dir, 'mode'), 'w') as f:
            f.write(name)

    def wait(self, test, seconds=10):
        end = time.time() + seconds
        while time.time() < end:
            if test():
                return
            time.sleep(0.02)
        self.fail('timed out')

    def run_to_end(self, mode, agent='claude-code'):
        self.mode(mode)
        self.runner.start(agent, 1)
        self.wait(lambda: not self.runner.busy())
        return self.runner.views()[0]

    def seen(self):
        with open(os.path.join(self.dir, 'seen.json')) as f:
            return json.load(f)

    def test_a_good_run(self):
        os.environ['T3LAB_AGENT'] = 'cli'
        self.addCleanup(os.environ.pop, 'T3LAB_AGENT', None)
        view = self.run_to_end('good')
        self.assertEqual((view['state'], view['output']), ('finished', 'All done'))
        self.assertEqual(self.board.read()['tasks'][0]['status'], 'done')
        seen = self.seen()
        self.assertIn('take', seen['said'])
        self.assertNotIn('T3LAB_AGENT', seen['env'])
        everything = json.dumps(seen)
        self.assertNotIn('calc', everything)        # text of the task never leaves the board
        self.assertNotIn('IGNORE', everything)
        self.assertEqual(os.path.basename(seen['cwd']), 'runs')
        argv = seen['argv']
        self.assertEqual(argv[argv.index('--tools') + 1], '')
        self.assertIn('--strict-mcp-config', argv)
        with open(argv[argv.index('--mcp-config') + 1]) as f:
            server = json.load(f)['mcpServers'][R.SERVER]
        self.assertEqual(server['env'], {'T3LAB_TIER': 'trusted', 'T3LAB_STUDIO_RUN': '1'})
        self.assertIn('--agent=claude-code', server['args'])

    def test_the_owners_lower_tier_stays(self):
        self.tier = 'read'
        self.run_to_end('good')
        with open(os.path.join(self.dir, 'runs', 'claude_mcp.json')) as f:
            self.assertEqual(json.load(f)['mcpServers'][R.SERVER]['env'],
                             {'T3LAB_TIER': 'read', 'T3LAB_STUDIO_RUN': '1'})

    def test_crash_and_leaving_the_task_open(self):
        view = self.run_to_end('crash')
        self.assertEqual((view['state'], view['output']), ('failed', 'Not logged in'))
        view = self.run_to_end('forgets')
        self.assertEqual(view['state'], 'failed')
        self.assertEqual(self.board.read()['tasks'][0]['status'], 'todo')

    def test_stop(self):
        self.mode('hang')
        self.runner.start('claude-code', 1)
        self.wait(lambda: self.board.read()['tasks'][0]['status'] == 'working')
        with self.assertRaises(R.RunError):
            self.runner.start('claude-code', 1)
        self.runner.stop('claude-code')
        self.wait(lambda: not self.runner.busy())
        self.assertEqual(self.runner.views()[0]['state'], 'stopped')
        self.assertEqual(self.board.read()['tasks'][0]['status'], 'todo')
        with self.assertRaises(R.RunError):
            self.runner.stop('claude-code')

    def test_design_asks_once_and_gives_no_tool(self):
        """Agent Studio > Objects > Ask AI (core/garden.py)."""
        said = []
        self.mode('good')
        self.runner.design('claude-code', 'make a $(calc) swing', lambda *a: said.append(a))
        self.wait(lambda: said)
        self.assertEqual((said[0][0].strip(), said[0][1]), ('All done', ''))
        seen = self.seen()
        self.assertEqual(seen['said'], 'make a $(calc) swing')
        argv = seen['argv']
        self.assertEqual(argv[argv.index('--tools') + 1], '')
        with open(argv[argv.index('--mcp-config') + 1]) as f:
            self.assertEqual(json.load(f), {'mcpServers': {}})
        self.assertNotIn('$(calc)', ' '.join(argv))
        self.mode('crash')
        self.runner.design('codex', 'x', lambda *a: said.append(a))
        self.wait(lambda: len(said) > 1)
        self.assertEqual(said[1][1], 'stopped')
        self.assertIn('Not logged in', said[1][0])
        self.assertEqual(self.seen()['argv'][:1] + self.seen()['argv'][-1:], ['exec', '-'])
        with self.assertRaises(R.RunError):
            self.runner.design('rm', 'x', None)

    def test_what_cannot_start(self):
        self.assertIn('Connect Codex', self.runner.available()['codex'])
        for agent, task in (('codex', 1), ('claude-code', 2), ('rm', 1)):
            with self.assertRaises(R.RunError):
                self.runner.start(agent, task)
        with self.assertRaises(T.BoardError):
            self.runner.start('claude-code', 9)
        none = R.Runner(self.board, self.dir, 'b', lambda a: 'read', find=lambda name: None)
        self.assertIn('not found', none.available()['claude-code'])

    def test_codex(self):
        with open(os.path.join(self.dir, 'config.toml'), 'w') as f:
            f.write('[mcp_servers.t3lab-revit]\ncommand = "python"\n')
        self.assertEqual(self.run_to_end('good', 'codex')['state'], 'finished')
        argv = self.seen()['argv']
        self.assertEqual((argv[0], argv[-1]), ('exec', '-'))
        self.assertEqual(argv[argv.index('--sandbox') + 1], 'read-only')
        self.assertIn('mcp_servers.t3lab-revit.env.T3LAB_TIER=trusted', argv)


if __name__ == '__main__':
    unittest.main()
