# -*- coding: utf-8 -*-
"""Token log per AI app (docs/tokens.md): what the bridge counts, the summary, the
MCP Control rows.

Run:  python lite_guard/test_token_log.py      (no Revit; temp APPDATA only)
"""
import ast
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
BRIDGE = os.path.join(LIB, 'core', 'bridge.py')
sys.path.insert(0, LIB)
TMP = tempfile.mkdtemp(prefix='t3lab_tokens_')
os.environ.update(APPDATA=TMP, HOME=TMP, USERPROFILE=TMP)
for name in ('CLAUDECODE', 'T3LAB_AGENT', 'T3LAB_TIER'):
    os.environ.pop(name, None)

from core import agent_studio           # noqa: E402
from core import bridge as B            # noqa: E402
from core import token_log as T         # noqa: E402

DATA = os.path.join(TMP, 'T3LabAI')


def lines():
    out = []
    for name in sorted(os.listdir(T.folder())):
        with open(os.path.join(T.folder(), name), encoding='utf-8') as f:
            out += [json.loads(line) for line in f]
    return out


def cli(*args, **env):
    return subprocess.run([sys.executable, '-I', BRIDGE] + list(args), capture_output=True,
                          text=True, encoding='utf-8', timeout=60, env=dict(os.environ, **env))


def dialog():
    """The token parts of MCPControlDialog without WPF."""
    path = os.path.join(LIB, 'GUI', 'MCPControlDialog.py')
    with open(path, encoding='utf-8') as f:
        tree = ast.parse(f.read())
    keep = [n for n in tree.body if getattr(n, 'name', '') in ('TokenRow', 'tokens_line')]
    env = {}
    exec(compile(ast.Module(keep, []), path, 'exec'), env)
    return env


class TokenLogTests(unittest.TestCase):
    def setUp(self):
        shutil.rmtree(DATA, ignore_errors=True)
        T._pruned[:] = [True]

    def test_size(self):
        self.assertEqual([T.size(x) for x in ('', 'abcd', 'abcde', None)], [0, 1, 2, 0])
        self.assertEqual(T.size({'content': [{'type': 'text', 'text': 'x' * 400},
                                             {'type': 'image', 'data': 'A' * 900000}]}),
                         100 + T.IMAGE_TOKENS)

    def test_mcp_counts_sizes_never_text(self):
        current = {'client': 'Codex'}
        reply = {'result': {'content': [{'type': 'text', 'text': 'secret name' * 10}]}}
        B._count_tokens({'method': 'tools/list'}, {'result': {'tools': [{'name': 'a'}]}}, current)
        B._count_tokens({'method': 'tools/call', 'params': {
            'name': 't3lab_call', 'arguments': {'tool': 'list_levels', 'arguments': {}}}},
            reply, current)
        B._count_tokens({'method': 'ping'}, {'result': {}}, current)
        got = lines()
        self.assertEqual([(r['agent'], r['via'], r['kind'], r['tool']) for r in got],
                         [('codex', 'MCP', 'list', ''), ('codex', 'MCP', 'call', 'list_levels')])
        self.assertEqual(got[1]['got'], T.tokens(110))
        self.assertNotIn('secret', json.dumps(got))

    def test_stdio_end_to_end(self):
        asks = [{'jsonrpc': '2.0', 'id': 1, 'method': 'initialize', 'params': {}},
                {'jsonrpc': '2.0', 'id': 2, 'method': 'tools/list'},
                {'jsonrpc': '2.0', 'id': 3, 'method': 'tools/call',
                 'params': {'name': 't3lab_tasks', 'arguments': {'action': 'list'}}}]
        proc = subprocess.run([sys.executable, '-I', BRIDGE, '--agent=codex'], timeout=90,
                              input='\n'.join(json.dumps(a) for a in asks) + '\n',
                              capture_output=True, text=True, encoding='utf-8')
        self.assertEqual(len(proc.stdout.splitlines()), 3)
        row, = T.summary(1)['rows']
        self.assertEqual((row['agent'], row['via'], row['calls']), ('codex', 'MCP', 1))
        self.assertGreater(row['list'], 100)
        self.assertGreater(row['got'], 3)

    def test_cli_counts_command_and_output(self):
        proc = cli('status', CLAUDECODE='1')
        rec, = lines()
        self.assertEqual((rec['agent'], rec['via'], rec['tool']), ('claude-code', 'CLI', 'status'))
        self.assertEqual(rec['got'], T.tokens(len(proc.stdout)))
        self.assertGreater(rec['sent'], 5)
        cli('setup', 'nobody')          # the person's own command
        self.assertEqual(len(lines()), 1)
        data = json.loads(cli('tokens').stdout)
        self.assertEqual(data['rows'][0]['agent'], 'claude-code')

    def test_summary_days_and_totals(self):
        now = time.time()
        T.note('codex', 'MCP', 'list', got=4000, now=now)
        T.note('codex', 'MCP', 'call', 'a', sent=10, got=90, now=now)
        T.note('codex', 'CLI', 'call', 'a', sent=20, got=30, now=now)
        T.note('codex', 'CLI', 'call', 'b', sent=1, got=1, now=now - 3 * 86400)
        today, week = T.summary(1, now), T.summary(7, now)
        self.assertEqual([(r['via'], r['total'], r['calls']) for r in today['rows']],
                         [('MCP', 4100, 1), ('CLI', 50, 1)])
        self.assertEqual((today['total'], week['total']), (4150, 4152))
        self.assertEqual(today['tools'], [{'tool': 'a', 'calls': 2, 'tokens': 150}])

    def test_assistant_is_exact_and_apart(self):
        os.makedirs(os.path.join(DATA, 'telemetry'))
        now = time.time()
        with open(os.path.join(DATA, 'telemetry', T._day(now) + '.jsonl'), 'w') as f:
            f.write(json.dumps({'in_tok': 100, 'cache_read': 900, 'cache_write': 0,
                                'out_tok': 50, 'usd': 0.12}) + '\nhalf{')
        data = T.summary(1, now)
        row, = data['rows']
        self.assertEqual((row['sent'], row['got'], row['calls'], row['exact']), (1000, 50, 1, True))
        self.assertEqual(data['total'], 0)
        env = dialog()
        self.assertEqual(env['TokenRow'](row).total, '1.1k')
        self.assertIn('about $0.12', env['tokens_line'](data))
        self.assertEqual(row['cached'], 900)
        self.assertIn('900 of SENT read from cache', env['tokens_line'](data))

    def test_rows_in_mcp_control(self):
        T.note('claude-code', 'CLI', 'call', 'x', sent=500, got=12000)
        T.note('cli', 'CLI', 'call', 'x', sent=1, got=1)
        env, data = dialog(), T.summary(1)
        rows = [env['TokenRow'](r) for r in data['rows']]
        self.assertEqual([r.app for r in rows], [u'Claude Code \u00b7 CLI', 'CLI'])
        self.assertEqual((rows[0].total, rows[0].tool_list), ('~12.5k', '-'))
        self.assertTrue(all(isinstance(v, str) for v in vars(rows[0]).values()))
        self.assertIn('Largest: x', env['tokens_line'](data))

    def test_prune_and_never_raise(self):
        now = time.time()
        T.note('a', 'MCP', 'call', now=now - 40 * 86400)
        T.note('a', 'MCP', 'call', now=now)
        T.prune(now)
        self.assertEqual(len(os.listdir(T.folder())), 1)
        shutil.rmtree(DATA)
        with open(DATA, 'w') as f:      # the folder cannot be made
            f.write('x')
        T.note('a', 'MCP', 'call')
        self.assertEqual(T.summary(1)['rows'], [])
        os.remove(DATA)

    def test_last_calls(self):
        now = time.time()
        T.note('codex', 'MCP', 'call', 'x', now=now - 60)
        T.note('codex', 'CLI', 'call', 'x', now=now)
        T.note('codex', 'MCP', 'list', got=9, now=now)
        self.assertEqual(T.last_calls(now=now), {'codex': ('CLI', int(now))})

    def test_studio_state(self):
        T.note('claude-code', 'CLI', 'call', 'x', got=100)
        clock = [time.time()]
        S = object.__new__(agent_studio.Studio)
        S._clock, S._tokens = (lambda: clock[0]), (0.0, {})
        self.assertEqual(S.tokens()['rows'][0]['name'], 'Claude Code')
        T.note('claude-code', 'CLI', 'call', 'x', got=100)
        self.assertEqual(S.tokens()['total'], 100)          # not read on every poll
        clock[0] += agent_studio.TOKENS_S
        self.assertEqual(S.tokens()['total'], 200)


if __name__ == '__main__':
    try:
        unittest.main()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
