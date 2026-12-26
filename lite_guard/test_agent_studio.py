# -*- coding: utf-8 -*-
"""Agent Studio server (core/agent_studio.py): state from known facts, locked to this PC."""
import http.client
import io
import json
import os
import re
import shutil
import sys
import tempfile
import threading
import time
import unittest
from unittest import mock

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, os.path.join(LIB, 'core'))
sys.path.insert(0, LIB)
import agent_studio as A    # noqa: E402
import task_board as T      # noqa: E402


def record(agent, tool, status='ok', ts='2026-12-23T06:00:00.000Z', **extra):
    return json.dumps(dict({'event': 'call', 'ts': ts, 'agent': agent, 'tool': tool,
                            'status': status}, **extra)) + '\n'


class Case(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir, True)
        old = os.environ.get('APPDATA')         # agent_colors.json
        os.environ['APPDATA'] = self.dir
        self.addCleanup(lambda: os.environ.pop('APPDATA') if old is None
                        else os.environ.__setitem__('APPDATA', old))
        self.now = A._epoch('2026-12-23T06:00:10')
        self.health, self.asked, self.approvals, self.decided = {}, [], [], []
        self.board = T.Board(self.dir, clock=lambda: self.now)

        def health(port):
            self.asked.append(port)
            return self.health.get(port)

        def approve(action, approval_id):
            self.decided.append((action, approval_id))
            return {'ok': True}
        self.studio = A.Studio(self.board, health, [1, 2, 3], approve,
                               lambda: self.approvals, folder=self.dir, audit=self.dir,
                               token='secret', clock=lambda: self.now)

    def log(self, text):
        with open(os.path.join(self.dir, 'audit-2026-12-23.jsonl'), 'a',
                  encoding='utf-8') as f:
            f.write(text)

    def agent(self, name):
        return [a for a in self.studio.state()['agents'] if a['id'] == name][0]


class StateTests(Case):
    def test_nothing_running(self):
        state = self.studio.state()
        self.assertIsNone(state['revit'])
        self.studio.probe()
        state = self.studio.state()
        self.assertEqual((state['revit'], state['tasks'], list(self.studio._tail.calls)), ([], [], []))
        self.assertEqual(set(a['state'] for a in state['agents']), {'away'})
        self.assertFalse(os.path.exists(self.board.path))

    def test_who_runs_waits_and_works(self):
        self.board.add('you', [{'title': 'a', 'who': 'codex'}, {'title': 'b', 'who': 'cursor'}])
        self.board.take('codex')
        self.board.take('cursor')
        self.health[2] = {'revit': '2025', 'queue': {
            'busy': True, 'agent': 'codex', 'tool': 'set_parameter', 'running_s': 3,
            'waiting': 1, 'waiting_agents': ['my_bot']}}
        self.studio.probe()
        self.assertEqual((self.agent('codex')['state'], self.agent('codex')['tool']),
                         ('running', 'set_parameter'))
        self.assertEqual(self.agent('cursor')['state'], 'task')
        self.assertEqual((self.agent('my_bot')['state'], self.agent('my_bot')['name']),
                         ('waiting', 'My Bot'))

    def test_older_server_without_queue(self):
        self.health[1] = {'status': 'ok'}
        self.studio.probe()
        self.assertFalse(self.studio.state()['revit'][0]['busy'])

    def test_only_known_ports_between_scans(self):
        self.health[2] = {}
        self.studio.probe()
        del self.asked[:]
        self.now += 1
        self.studio.probe()
        self.assertEqual(self.asked, [2])
        self.now += A.SCAN_S
        self.studio.probe()
        self.assertEqual(sorted(self.asked), [1, 2, 2, 3])

    def test_audit_tail(self):
        self.log(record('codex', 'create_wall', changes={'added': 3, 'modified': 1},
                        doc_title='Tower'))
        self.log('{"event": "dropped"}\nnot json\n' + record(None, 'x', 'error', error='bad')[:-1])
        state = self.studio.state()
        self.assertEqual([c['tool'] for c in self.studio._tail.calls], ['create_wall'])
        self.assertEqual((state['changes'], state['writes'], state['document']), (4, 1, 'Tower'))
        self.assertEqual(self.agent('codex')['last']['tool'], 'create_wall')
        self.log('\n')                          # the half written line is now whole
        state = self.studio.state()
        self.assertEqual((self.studio._tail.calls[-1]['agent'], self.studio._tail.calls[-1]['error']),
                         ('mcp-client', 'bad'))
        self.assertEqual(state['writes'], 1)

    def test_one_board_for_every_window_and_model(self):
        self.health = {
            1: {'revit': '2026', 'pid': 11, 'documents': ['ARC', 'STR', 'SITE'],
                'active_document': 'ARC',
                'plans': {'claude-desktop': {'goal': 'Walls', 'tasks': ['Read', 'Place', 'Check'],
                                             'step': 2}},
                'queue': {'busy': True, 'agent': 'claude-desktop', 'tool': 'create_walls',
                          'running_s': 4, 'waiting_agents': ['codex']}},
            2: {'revit': '2023', 'pid': 22, 'queue': {'busy': False}}}
        task = self.board.add('you', [{'title': 'Level 8 walls', 'who': 'claude-desktop'}])[0]
        self.log(record('claude-desktop', 'list_levels', revit_port=1, revit_pid=11,
                        doc_title='ARC', task=task['id'], changes={'added': 3}))
        self.log(record('claude-desktop', 'list_revit_instances', revit_port=1, revit_pid=11))
        self.log(record('codex', 'set_parameter', 'error', revit_port=1, revit_pid=11,
                        doc_title='STR', error='Read-only'))
        self.log(record('codex', 'x', revit_port=2, revit_pid=22, doc_title='TWR'))
        self.log(record('codex', 'x', revit_port=1, revit_pid=99, doc_title='GONE'))  # port reused
        self.log(json.dumps({'event': 'call', 'ts': '2026-12-23T06:00:00.000Z', 'status': 'ok',
                             'tool': 'list_open_documents', 'source': 'external',
                             'revit_port': 1, 'revit_pid': 11, 'doc_title': 'PROBED'}) + '\n')
        self.studio.probe()
        board = self.studio.state()['board']
        rows = dict(((e['port'], e['model']), e) for e in board)
        self.assertEqual(set(rows), {(1, 'ARC'), (1, 'STR'), (1, 'SITE'), (2, 'TWR'), (None, 'GONE')})
        arc = rows[(1, 'ARC')]
        self.assertEqual((arc['state'], arc['active'], arc['open'], arc['revit']),
                         ('running', True, True, '2026'))
        claude = arc['agents'][0]
        self.assertEqual((claude['id'], claude['state'], claude['tool'], claude['calls'],
                          claude['changes']), ('claude-desktop', 'running', 'create_walls', 1, 3))
        self.assertEqual([s['state'] for s in claude['steps']], ['done', 'now', 'next'])
        self.assertEqual(claude['goal'], 'Walls')
        self.assertEqual(claude['now'], 'Step 2 of 3: Place')       # in words, first on its card
        self.assertEqual(claude['tasks'], [{'id': task['id'], 'title': 'Level 8 walls',
                                            'status': 'todo'}])
        codex = rows[(1, 'STR')]['agents'][0]
        self.assertEqual((codex['state'], codex['failed'], codex['last']['error']),
                         ('waiting', 1, 'Read-only'))
        self.assertEqual(rows[(1, 'SITE')]['agents'], [])
        self.assertEqual(rows[(2, 'TWR')]['open'], None)        # an older server names no models
        self.assertFalse(rows[(None, 'GONE')]['window'])
        self.assertEqual(board[0], arc)                         # who works comes first
        self.assertEqual(board[-1]['model'], 'GONE')            # closed windows last

    def test_board_of_a_window_without_a_model(self):
        self.health = {1: {'revit': '2026', 'queue': {'busy': False}}}
        self.log(record('codex', 'list_revit_instances', 'error', revit_port=1))
        self.studio.probe()
        entry, = self.studio.state()['board']
        self.assertEqual((entry['model'], entry['state']), ('', 'failed'))
        self.assertEqual(entry['agents'][0]['now'], '')
        self.assertEqual(A._purpose('{"code": "x", "purpose": "Tag the \\"A\\" doors on L2", "re'),
                         'Tag the "A" doors on L2')
        self.assertEqual(A._purpose('{"code": "purpose"'), '')
        self.approvals = [{'approval_id': 'a', 'agent': 'codex', 'tool': 'delete_elements'}]
        self.log(record('codex', 'x', revit_port=1, doc_title='ARC'))
        board = self.studio.state()['board']
        self.assertEqual([(e['model'], e['state']) for e in board], [('ARC', 'approval')])

    def test_revit_reports_plans_and_open_models(self):
        with open(os.path.join(LIB, 'core', 'server.py'), encoding='utf-8') as f:
            server = f.read()
        health = server[server.index("if path == '/health':"):][:1600]
        self.assertIn("health['plans'] = agent_cursors.plans_view()", health)
        self.assertIn("getattr(owner, '_open_docs', None)", health)
        self.assertEqual(server.count('_open_docs = _open_documents('), 2)   # start + each call
        with open(os.path.join(LIB, 'core', 'agent_studio.html'), encoding='utf-8') as f:
            page = f.read()
        self.assertIn("block('board',[st.board,", page)
        self.assertIn('id="s_board"', page)

    def test_hub_reads(self):
        A.note_read('codex', self.dir, lambda: self.now)
        self.assertEqual(self.agent('codex')['state'], 'away')      # no Studio: nothing kept
        A._write_json(os.path.join(self.dir, A.RUNNING_FILE), {})
        A.note_read('codex', self.dir, lambda: self.now)
        self.assertEqual((self.agent('codex')['state'], self.agent('codex')['read_at']),
                         ('free', self.now))

    def test_colours_are_the_ones_of_agent_cursors(self):
        from core import agent_cursors
        self.log(record('my_bot-mcp', 'x'))
        self.assertEqual((self.agent('my_bot-mcp')['name'], self.agent('my_bot-mcp')['color']),
                         agent_cursors.agent_style('my_bot-mcp'))
        self.studio.act('colors', {'colors': {'codex': '#112233', 'x<': '#112233',
                                              'cursor': 'red;}', 'my_bot-mcp': '#445566'}})
        self.assertEqual(agent_cursors.agent_style('codex'), ('GPT', '#112233'))
        self.assertEqual(agent_cursors.agent_style('my_bot-mcp')[1], '#445566')
        agent_cursors.set_colors({'antigravity': '#ABCDEF'})        # picked in Revit
        self.assertEqual(self.agent('antigravity')['color'], '#ABCDEF')
        self.studio.act('colors', {'reset': True})
        self.assertEqual(agent_cursors.custom_colors(), {})

    def test_same_paths_as_the_modules_it_mirrors(self):
        from core import t3lab_audit
        self.assertEqual(A.studio_dir(), T.studio_dir())
        os.environ['T3LAB_AUDIT_DIR'] = self.dir
        self.addCleanup(os.environ.pop, 'T3LAB_AUDIT_DIR')
        self.assertEqual(A.audit_dir(), t3lab_audit.audit_dir())


class HttpTests(Case):
    def setUp(self):
        Case.setUp(self)
        self.httpd = A.make_server(self.studio, 0)
        threading.Thread(target=self.httpd.serve_forever, daemon=True).start()
        self.addCleanup(self.httpd.server_close)
        self.addCleanup(self.httpd.shutdown)

    def ask(self, path, body=None, token='secret', **headers):
        conn = http.client.HTTPConnection('127.0.0.1', self.httpd.server_address[1], timeout=5)
        self.addCleanup(conn.close)
        headers = dict((k.replace('_', '-'), v) for k, v in headers.items())
        if token:
            headers[A.TOKEN_HEADER] = token
        conn.request('POST' if body is not None else 'GET', path,
                     None if body is None else body if isinstance(body, bytes)
                     else json.dumps(body).encode(), headers)
        response = conn.getresponse()
        data = response.read()
        return response, json.loads(data) if 'json' in response.getheader('Content-Type') else data

    def test_only_this_pc_with_the_token(self):
        self.assertEqual(self.ask('/api/state')[0].status, 200)
        self.assertEqual(self.ask('/api/state', token='')[0].status, 401)
        self.assertEqual(self.ask('/api/state', token='s\xe9')[0].status, 401)
        self.assertEqual(self.ask('/api/act', {'action': 'clear_done'}, token='')[0].status, 401)
        self.assertEqual(self.ask('/api/state', Host='evil.example:80')[0].status, 403)
        self.assertEqual(self.ask('/api/act', {}, Origin='https://evil.example')[0].status, 403)
        self.assertEqual(self.ask('/task_board.py')[0].status, 404)
        self.assertEqual(self.ask('/../bridge.py')[0].status, 404)
        self.assertEqual(self.ask('/api/act', b'[1]')[0].status, 400)
        self.assertEqual(self.ask('/api/act', b'{}', Content_Length='99999999')[0].status, 413)

    def test_page_and_three_are_local(self):
        response, page = self.ask('/', token='')
        self.assertEqual(response.status, 200)
        self.assertIn("default-src 'none'", response.getheader('Content-Security-Policy'))
        self.assertNotIn(b'secret', page)
        text = page.decode('utf-8')
        self.assertIsNone(re.search(r'innerHTML|insertAdjacentHTML|document\.write|https?://',
                                    text))
        self.assertGreater(len(self.ask('/three.min.js', token='')[1]), 500000)

    def test_log_page_reads_new_calls_and_tasks_carry_their_calls(self):
        self.board.add('you', [{'title': 'Tag doors', 'who': 'claude-code'}])
        self.log(record('claude-code', 'tag_elements', task=1, doc_title='A.rvt',
                        changes={'added': 3}))
        self.log(record('codex', 'list_views', 'error', error='No view'))
        first = self.studio.act('log', {})
        self.assertEqual([(c['tool'], c['status'], c['name']) for c in first['calls']],
                         [('tag_elements', 'ok', 'Claude Code'), ('list_views', 'error', first['calls'][1]['name'])])
        after = first['calls'][-1]['n']
        self.assertEqual(self.studio.act('log', {'after': after})['calls'], [])
        self.log(record('codex', 'list_sheets'))
        self.assertEqual([c['tool'] for c in self.studio.act('log', {'after': after})['calls']],
                         ['list_sheets'])
        self.assertEqual(self.studio.act('log', {'after': 'x'})['calls'][0]['tool'], 'tag_elements')
        task, = self.studio.state()['tasks']
        self.assertEqual((task['calls'], task['failed_calls'], task['changes']), (1, 0, 3))

    def test_two_chats_of_one_app_are_two_agents(self):
        """Owner, 2026-12-26: the same app twice at work shows as two characters."""
        self.log(record('claude-code', 'list_views', session='stdio-a', doc_title='A.rvt'))
        self.log(record('claude-code', 'list_sheets', session='stdio-b', doc_title='B.rvt'))
        self.log(record('codex', 'list_views', session='stdio-c'))
        state = self.studio.state()
        names = dict((a['id'], a['name']) for a in state['agents'])
        self.assertIn('claude-code', names)
        self.assertIn('claude-code/2', names)
        self.assertNotIn('codex/2', names)
        self.assertEqual(names['claude-code/2'], names['claude-code'] + u' \u00b7 2')
        self.assertEqual(self.agent('claude-code/2')['last']['tool'], 'list_sheets')
        # an hour later the second chat alone is the app again
        self.now += 3600
        self.log(record('claude-code', 'list_levels', session='stdio-b',
                        ts='2026-12-23T07:00:05.000Z'))
        self.assertEqual(self.agent('claude-code')['last']['tool'], 'list_levels')

    def test_each_agent_shows_its_mana_and_its_task(self):
        """Mana = the tokens T3Lab added to the app's chats today (core/token_log.py)."""
        self.log(record('claude-code', 'list_views', session='stdio-a'))
        self.log(record('claude-code', 'list_sheets', session='stdio-b'))
        self.studio._tokens = (self.now, {'rows': [
            {'agent': 'claude-code', 'via': 'MCP', 'total': 1200, 'exact': False},
            {'agent': 'claude-code', 'via': 'CLI', 'total': 300, 'exact': True}]})
        for name in ('claude-code', 'claude-code/2'):       # one app, one pool
            self.assertEqual((self.agent(name)['mana'], self.agent(name)['mana_exact']), (1500, False))
        self.assertEqual(self.agent('codex')['mana'], 0)
        with open(os.path.join(LIB, 'core', 'agent_studio.html'), encoding='utf-8') as f:
            html = f.read()
        self.assertIn("job?job.title:'Running '", html)     # the tag names the task, not the call
        self.assertIn("'Mana'", html)
        self.assertIn("at(a,a.home);else if(a.s.state==='waiting')", html)     # works at its own desk
        self.assertIn("$('season').after(b)", html)                             # one panel button, right
        self.assertIn("st.season&&st.season.on?st.season.season:''", html)      # clothes follow the switch

    def test_setup_file_carries_office_colours_and_switch(self):
        self.studio.act('garden', {'do': 'add', 'kind': 'plant', 'x': 1.26, 'z': 2.2, 'turn': 40})
        self.assertGreaterEqual(self.studio.act('garden', {'do': 'tidy'})['moved'], 1)
        self.studio.act('colors', {'colors': {'codex': '#123456'}})
        self.studio.act('season', {'on': False})
        setup = json.loads(json.dumps(self.studio.act('setup', {})))
        placed = [(i['x'], i['z'], i['turn']) for i in setup['garden']['items']]
        self.assertIn((1.5, 2.0, 0.0), placed)
        other = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, other, True)
        os.environ['APPDATA'] = other                   # another PC
        there = A.Studio(T.Board(other), None, [], None, lambda: [], folder=other, audit=other)
        self.assertEqual(there.act('setup', {'load': {'garden': {}}})['error_code'], 'bad_arguments')
        done = there.act('setup', {'load': setup})
        self.assertEqual(done['objects'], len(placed))
        self.assertEqual(there.act('setup', {})['garden'], setup['garden'])
        self.assertEqual(there.act('setup', {})['colors'], {'codex': '#123456'})
        self.assertEqual(there.state()['season']['on'], False)
        bad = dict(setup, garden={'kinds': {}, 'items': [{'kind': 'no-such-thing'}]})
        self.assertIn('error', self.ask_act(there, bad))
        self.assertEqual(there.act('setup', {})['garden'], setup['garden'])     # nothing half loaded

    @staticmethod
    def ask_act(studio, bundle):
        try:
            return studio.act('setup', {'load': bundle})
        except Exception as ex:
            return {'error': '{}'.format(ex)}

    def test_stats_count_done_tasks_per_agent(self):
        """The owner (2026-12-25): a table of the tasks that were done."""
        call = dict(status='ok', added=0, deleted=0, own=False)
        calls = [dict(call, task=1, document='A.rvt', modified=4),
                 dict(call, task=1, document='B.rvt', modified=1, status='error'),
                 dict(call, task=1, document='A.rvt', modified=2),
                 dict(call, task=1, document='PROBE', modified=9, own=True)]
        now, day = self.now, 86400
        task = lambda i, who, status, started=None, ended=None: {
            'id': i, 'title': 'T{}'.format(i), 'who': who, 'status': status,
            'started': started, 'ended': ended, 'result': 'r'}
        out = A.task_stats([task(1, 'codex', 'done', now - 400, now - 100),
                            task(2, 'codex', 'done', now - 3 * day - 60, now - 3 * day),
                            task(3, 'codex', 'done', now - 9 * day - 50, now - 9 * day),
                            task(4, 'codex', 'failed'), task(5, 'cursor', 'working'),
                            task(6, '', 'todo')], calls, now)
        codex, cursor = out['rows']
        self.assertEqual([codex[k] for k in ('today', 'week', 'done', 'failed', 'open',
                                             'changes', 'avg_s')], [1, 2, 3, 1, 0, 6, 137])
        self.assertEqual((cursor['open'], cursor['done'], cursor['avg_s']), (1, 0, None))
        self.assertEqual((out['total']['done'], out['total']['open']), (3, 1))
        first = out['done'][0]
        self.assertEqual([t['id'] for t in out['done']], [1, 2, 3])
        self.assertEqual((first['models'], first['calls'], first['changes'], first['took_s']),
                         (['A.rvt', 'B.rvt'], 3, 6, 300))
        self.assertEqual(out['done'][1]['models'], [])      # its calls left the log tail
        self.board.add('you', [{'title': 'Walls', 'who': 'codex'}])
        self.board.take('codex')
        self.now += 30
        self.board.done('codex', 1, 'ok')
        self.assertEqual(self.studio.state()['stats']['done'][0]['took_s'], 30)

    def test_board_and_approvals(self):
        def act(action, **args):
            return self.ask('/api/act', {'action': action, 'args': args})[1]
        self.assertEqual(act('add', title='Walls', who='codex')['added'][0]['id'], 1)
        self.board.take('codex')
        self.board.done('codex', 1, 'no', failed=True)
        self.assertEqual(act('accept', task=1)['status'], 'todo')
        self.assertEqual(act('assign', task=1, who='cursor')['who'], 'cursor')
        self.assertEqual(act('accept', task=1)['error_code'], 'task_not_ready')
        self.assertEqual(act('remove', task=1), {'removed': 1})
        act('approve', approval_id='a1')
        act('reject', approval_id='a2')
        self.assertEqual(self.decided, [('approve', 'a1'), ('reject', 'a2')])
        self.assertIn('error', act('send_code_to_revit', code='x'))


class ServeTests(Case):
    def test_second_start_reuses_the_first_and_idle_stops(self):
        said = []
        self.studio._clock = time.time
        th = threading.Thread(target=A.serve, args=(self.studio, 0, False, said.append))
        th.daemon = True
        th.start()
        for _ in range(100):
            url = A.running_url(self.dir)
            if url:
                break
            time.sleep(0.05)
        self.assertTrue(url.endswith('/#secret'))
        other = A.Studio(self.board, None, [], None, None, folder=self.dir)
        self.assertEqual(A.serve(other, open_browser=False, say=said.append), 0)
        self.assertIn('already running', said[-1])

    def test_opens_in_its_own_window(self):
        edge = 'C:\\PF\\Microsoft\\Edge\\Application\\msedge.exe'
        self.assertEqual(A.app_browser({'ProgramFiles': 'C:\\PF'}, lambda p: p == edge), edge)
        self.assertEqual(A.app_browser({'ProgramFiles': 'C:\\PF'}, lambda p: False), '')
        ran, tabs, no = [], [], lambda url: False
        self.assertEqual(A.open_window('u', edge, None, tabs.append, lambda url: True), 'own')
        self.assertEqual(A.open_window('http://x/#t', edge, lambda a, **kw: ran.append(a),
                                       tabs.append, no), 'window')
        self.assertEqual(ran[0][:2], [edge, '--app=http://x/#t'])

        def broken(args, **kw):
            raise OSError('blocked')
        self.assertEqual(A.open_window('u', edge, broken, tabs.append, no), 'tab')
        self.assertEqual(A.open_window('u', '', None, tabs.append, no), 'tab')
        self.assertEqual(tabs, ['u', 'u'])

    def test_own_window_uses_the_webview_of_pyrevit_or_says_no(self):
        with tempfile.TemporaryDirectory() as home:
            def put(*path):
                path = os.path.join(home, *path)
                os.makedirs(os.path.dirname(path), exist_ok=True)
                open(path, 'w').close()
                return path
            env = {'APPDATA': home}
            self.assertIsNone(A.webview_files(env))
            core = put('pyRevit-Master', 'bin', 'netfx', 'Microsoft.Web.WebView2.Core.dll')
            self.assertIsNone(A.webview_files(env))         # no loader: the browser then
            loader = put('pyRevit-Master', 'bin', 'netcore', 'isolated', 'WebView2Loader.dll')
            self.assertEqual(A.webview_files(env), (core, os.path.dirname(loader)))
            other = put('work', 'bin', 'netfx', 'Microsoft.Web.WebView2.Core.dll')
            put('work', 'bin', 'netfx', 'WebView2Loader.dll')
            with open(put('pyRevit', 'pyRevit_config.ini'), 'w') as f:
                f.write('[environment]\nclones = {"dev":"%s"}\n' % os.path.join(home, 'work'))
            self.assertEqual(A.webview_files(env)[0], other)
            env['T3LAB_PYREVIT_HOME'] = os.path.join(home, 'pyRevit-Master')     # the one Revit runs
            self.assertEqual(A.webview_files(env)[0], core)

        class Shell(object):
            def __init__(self, line, why=b''):
                self.stdout, self.stderr = io.BytesIO(line), io.BytesIO(why)
                self.killed, self.args, self.env = False, None, None

            def __call__(self, args, **kw):
                self.args, self.env = args, kw['env']
                return self

            def kill(self):
                self.killed = True
        good, bad = Shell(b'ready\r\n'), Shell(b'', b'Add-Type failed')
        self.assertTrue(A.own_window('http://x/#secret', ('c', 'l'), good))
        self.assertNotIn('secret', ' '.join(good.args))     # a command line is no place for the token
        self.assertEqual((good.env['T3LAB_STUDIO_URL'], good.killed), ('http://x/#secret', False))
        with tempfile.TemporaryDirectory() as home, mock.patch.dict(os.environ, APPDATA=home):
            os.mkdir(os.path.join(home, 'T3LabAI'))
            self.assertFalse(A.own_window('u', ('c', 'l'), bad))
            with open(os.path.join(home, 'T3LabAI', 'agent_window.log')) as f:
                self.assertIn('Add-Type failed', f.read())      # why it is in Edge
        self.assertTrue(bad.killed)
        self.assertFalse(A.own_window('u', (), good))

    def test_the_page_and_its_window_speak_the_same_words(self):
        with open(os.path.join(LIB, 'core', 'agent_window.ps1'), encoding='utf-8') as f:
            host = f.read()
        with open(os.path.join(LIB, 'core', 'agent_studio.html'), encoding='utf-8') as f:
            page = f.read()
        for word in ('min', 'max', 'close', 'drag', 'dark'):
            self.assertIn('m == "%s"' % word, host)
            self.assertIn("'%s'" % word, page)
        self.assertIn('-IgnoreWarnings', host)              # else a compiler warning is an error
        self.assertTrue(all(ord(c) < 128 for c in host))    # PowerShell 5.1 reads a file without BOM as ANSI

    def test_started_from_mcp_control(self):
        from Services import mcp_agent_settings as M
        got = []
        M.open_studio('py', 'bridge.py', lambda args, **kw: got.append(args))
        self.assertEqual(got, [['py', 'bridge.py', 'studio', '--idle-exit=10']])
        with open(os.path.join(LIB, 'GUI', 'MCPControlDialog.py'), encoding='utf-8') as f:
            self.assertIn('agent_settings.open_studio()', f.read())

    def test_started_from_the_agent_cursors_bar(self):
        # The bar runs in IronPython: its subprocess has no file as stdout ([Errno 9]).
        from Services import mcp_agent_settings as M

        class Vars(dict):
            def Remove(self, name):
                self.pop(name, None)

        info, started = mock.Mock(EnvironmentVariables=Vars(PYTHONHOME='revit')), []
        real = M._net_start
        with mock.patch.object(M, '_ironpython', return_value=True), mock.patch.object(
                M, '_net_start', lambda argv, env: real(argv, env, info, started.append)):
            M.open_studio('C:/Program Files/py.exe', 'C:/my data/bridge.py')
        self.assertEqual(started, [info])
        self.assertEqual(info.FileName, 'C:/Program Files/py.exe')
        self.assertEqual(info.Arguments, '"C:/my data/bridge.py" studio --idle-exit=10')
        self.assertFalse(info.UseShellExecute)
        self.assertNotIn('PYTHONHOME', info.EnvironmentVariables)
        self.assertEqual(info.EnvironmentVariables['PYTHONIOENCODING'], 'utf-8')


class LookTests(unittest.TestCase):
    """The page follows T3Lab Design System v2 (owner, 2026-12-23)."""

    @classmethod
    def setUpClass(cls):
        with open(os.path.join(LIB, 'core', 'agent_studio.html'), encoding='utf-8') as f:
            cls.html = f.read()
        cls.css = cls.html.split('<style>')[1].split('</style>')[0]

    def test_every_known_app_has_its_logo(self):
        from core import agent_faces as F
        alias = dict(re.findall(r"'?([\w-]+)'?:'([\w-]+)'",
                                self.html.split('const APP={')[1].split('}')[0]))
        for agent in F._PICKABLE:
            self.assertTrue('id="g-app-{}"'.format(alias.get(agent, agent)) in self.html, agent)

    def test_no_colour_stripe_on_a_card(self):
        self.assertNotRegex(self.css, r'border-(left|right|top|inline)')
        self.assertIn('background:var(--c);color:var(--on)', self.css)

    def test_colours_come_from_the_stylesheet(self):
        with open(os.path.join(LIB, 'GUI', 'Tools', 'BGTheme.xaml'), encoding='utf-8') as f:
            tokens = dict(re.findall(r'x:Key="T3\.([\w.]+)"\s+Color="(#\w+)"', f.read()))

        def argb(css):
            h = css.lower().lstrip('#')
            h = ''.join(c * 2 for c in h) if len(h) == 3 else h
            return '#' + h[6:] + h[:6]

        for var, key in (('ink', 'Ink'), ('text2', 'TextSecondary'), ('mute', 'TextMuted'),
                         ('canvas', 'Canvas'), ('surface', 'Surface'), ('sunken', 'SurfaceSunken'),
                         ('hover', 'Hover'), ('pressed', 'Pressed'), ('line', 'Border'),
                         ('line2', 'BorderStrong'), ('focus', 'Focus'), ('ok', 'Success.Text'),
                         ('bad', 'Danger.Text'), ('bad-fill', 'Danger.Fill')):
            light = re.search(r'--%s:light-dark\((#\w+)' % var, self.css).group(1)
            self.assertEqual(argb(light), tokens[key].lower(), var)

    def test_same_look_as_famigen_studio(self):
        with open(os.path.join(LIB, 'FamilyGen', 'studio', 'studio.css'), encoding='utf-8') as f:
            css = f.read()
        self.assertIn('color-scheme: light;', css)
        self.assertIn(':root{color-scheme:light;', self.css)
        self.assertIn("const dark=sky==='Night'", self.html)       # dark only with the office
        self.assertNotIn('prefers-color-scheme', self.html)
        self.assertIn('class="sub"', self.html)

    def test_every_place_has_a_job_the_character_knows(self):
        room = self.html[self.html.index('ROOM='):]
        jobs = set(re.findall(r"'(\w+)'\]", room[:room.index('};')]))
        self.assertTrue({'book', 'tablet', 'sip', 'nap'} <= jobs, jobs)
        for job in jobs:
            self.assertIn("job==='%s'" % job, self.html)

    def test_book_and_tablet_face_the_reader(self):
        # A positive turn shows the pages to the viewer (owner, 2026-12-24).
        self.assertIn('h.rotation.x=-.95', self.html)

    def test_no_line_on_the_floor(self):
        self.assertNotIn('THREE.Line(', self.html)

    def test_four_pages(self):
        """The owner (2026-12-26): tasks, coordination and the log each get room again;
        what needs the person stays on Agents."""
        pages = re.search(r'const PAGES=\{(.*?)\};', self.html, re.S).group(1)
        self.assertEqual(re.findall(r'(\w+):\[', pages), ['board', 'tasks', 'log', 'garden'])
        for page, blocks in (('board', ('needs', 'queue', 'board')),
                             ('tasks', ('t_filter', 'call', 'tasks', 'done')),
                             ('log', ('l_a', 'l_s', 'l_q', 'log'))):
            section = re.search(r'<section id="s_{}">(.*?)</section>'.format(page), self.html).group(1)
            for block in blocks:
                self.assertIn('id="{}"'.format(block), section)
        # Tasks come from the AI apps (owner, 2026-12-25 and 12-26): the add form is never shown.
        self.assertNotIn("$('f').hidden=", self.html)
        self.assertIn('<form class="foot" id="f" data-p="tasks" hidden>', self.html)
        for name in ('storeItem', "garden('take'", 'G.groups', 'arrowup'):
            self.assertIn(name, self.html)
        # 2026-12-25: the done-task table took the class of the status pill and drew as one
        self.assertIn("el('table','tally')", self.html)
        self.assertEqual(re.findall(r'(?<![\w.])\.tally\b', self.html.split('</style>')[0]), [])

    def test_icons_are_the_glyphs_of_the_stylesheet(self):
        with open(os.path.join(LIB, 'GUI', 'Tools', 'BGTheme.xaml'), encoding='utf-8') as f:
            glyphs = dict(re.findall(r'x:Key="T3\.Glyph\.([\w-]+)">F[01] ([^<]+)<', f.read()))
        icons = dict(re.findall(r'<symbol id="g-([\w-]+)"[^>]*><path[^>]* d="([^"]+)"/></symbol>',
                                self.html))
        for name in ('agent', 'list', 'close', 'add', 'delete', 'undo'):
            self.assertEqual(icons[name], glyphs[name].strip(), name)
        used = set(re.findall(r"\bic\('([\w-]+)'", self.html))
        self.assertTrue(used <= set(re.findall(r'<symbol id="g-([\w-]+)"', self.html)), used)

    def test_nothing_is_loaded_from_outside(self):
        self.assertNotRegex(self.html, r'(src|href)="https?:|url\(')


if __name__ == '__main__':
    unittest.main()
