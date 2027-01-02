# -*- coding: utf-8 -*-
"""CLI setup per AI app and "CLI or MCP?" (docs/cli.md): the skill files, bridge
`setup` / `status`, turning MCP off for one app, the CLI / MCP label.

Run:  python lite_guard/test_cli_setup.py      (no Revit; temp HOME / APPDATA only)
"""
import ast
import io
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

TMP = tempfile.mkdtemp(prefix='t3lab_cli_setup_')
os.environ.update(HOME=TMP, USERPROFILE=TMP, APPDATA=os.path.join(TMP, 'Roaming'),
                  LOCALAPPDATA=os.path.join(TMP, 'Local'),
                  T3LAB_AUDIT_DIR=os.path.join(TMP, 'audit'),
                  T3LAB_PORT_RANGE='49894-49896')     # "Revit down" also while it is open
for name in ('CODEX_HOME', 'COPILOT_HOME', 'CLAUDECODE', 'T3LAB_AGENT', 'T3LAB_TIER'):
    os.environ.pop(name, None)

import Services.mcp_service as M        # noqa: E402
from core import agent_faces as F       # noqa: E402
from core import bridge as B            # noqa: E402
from core import token_log              # noqa: E402
from core import tool_cli as T          # noqa: E402

S = M.MCPService
LIST = {'jsonrpc': '2.0', 'id': 1, 'method': 'tools/list'}


def manifest():
    import server_registry
    import core.server as srv
    server = object.__new__(srv.T3LabAIServer)
    server._tools = server_registry.registry()
    return server._handle_tools_list()['tools']


def read(*parts):
    with io.open(os.path.join(TMP, *parts), encoding='utf-8') as f:
        return f.read()


def write(text, *parts):
    path = os.path.join(TMP, *parts)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with io.open(path, 'w', encoding='utf-8') as f:
        f.write(text)
    return path


def cli(*args, **env):
    proc = subprocess.run([sys.executable, '-I', BRIDGE] + list(args), capture_output=True,
                          text=True, encoding='utf-8', timeout=60, env=dict(os.environ, **env))
    return proc.returncode, proc.stdout


def dialog(name):
    """One function of MCPControlDialog without importing WPF."""
    path = os.path.join(LIB, 'GUI', 'MCPControlDialog.py')
    tree = ast.parse(read(path))
    keep = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == name]
    env = {}
    exec(compile(ast.Module(keep, []), path, 'exec'), env)
    return env[name]


class CliSetupTests(unittest.TestCase):
    def setUp(self):
        for name in os.listdir(TMP):
            shutil.rmtree(os.path.join(TMP, name), ignore_errors=True)
            if os.path.isfile(os.path.join(TMP, name)):
                os.remove(os.path.join(TMP, name))

    def row(self, key):
        return next(r for r in S.cli_apps(dialog('last_connections')()) if r['key'] == key)

    # ── skill files ──
    def test_setup_only_apps_on_this_pc(self):
        rc, out = cli('setup')
        self.assertEqual(rc, 1)
        os.makedirs(os.path.join(TMP, '.claude'))
        os.makedirs(os.path.join(TMP, '.codex'))
        rc, out = cli('setup')
        self.assertEqual((rc, sorted(json.loads(out)['apps'])), (0, ['claude_code', 'codex']))
        text = read('.claude', 'skills', 't3lab-cli', 'SKILL.md')
        self.assertIn('--agent=claude-code', text)
        self.assertIn(BRIDGE.replace('\\', '/'), text)
        self.assertNotIn('%APPDATA%', text)
        self.assertNotIn('<COMMAND>', text)
        self.assertNotIn('<SHELL_NOTE>', text)
        # read by Copilot CLI and Antigravity too: must not name Codex
        self.assertNotIn('--agent=', read('.agents', 'skills', 't3lab-cli', 'SKILL.md'))
        self.assertFalse(os.path.exists(os.path.join(TMP, '.copilot')))

    def test_unknown_app_and_remove_keeps_other_files(self):
        self.assertEqual(cli('setup', 'notepad')[0], 2)
        self.assertEqual(cli('setup', 'claude-code')[0], 0)
        write('mine', '.claude', 'skills', 't3lab-cli', 'notes.md')
        self.assertEqual(cli('setup', 'claude_code', '--remove')[0], 0)
        self.assertEqual(read('.claude', 'skills', 't3lab-cli', 'notes.md'), 'mine')
        self.assertFalse(T.app_status('claude_code')['installed'])

    def test_out_of_date_when_text_or_python_changes(self):
        path = T.install_app('codex', sys.executable, BRIDGE)
        self.assertTrue(T.app_status('codex')['current'])
        T.install_app('codex', os.path.join(TMP, 'gone', 'python.exe'), BRIDGE)
        self.assertFalse(T.app_status('codex')['current'])
        T.install_app('codex', sys.executable, BRIDGE)
        with io.open(path, 'a', encoding='utf-8') as f:
            f.write('old line')
        self.assertFalse(T.app_status('codex')['current'])

    def test_paths_with_spaces(self):
        exe = write('', 'My PC', 'python.exe')
        text = T.skill_text(exe, BRIDGE, 'claude-code')
        self.assertIn('"{}" -I'.format(exe.replace('\\', '/')), text)
        self.assertIn('PowerShell put `& ` in front', text)
        T.install_app('claude_code', exe, BRIDGE)
        self.assertTrue(T.app_status('claude_code')['current'])

    # ── CLI or MCP ──
    def test_status_says_cli_and_who(self):
        rc, out = cli('status')
        data = json.loads(out)
        # 'cli' from a person's terminal; the app's id when an AI app runs this test
        self.assertEqual((rc, data['connection'], data['agent']), (1, 'CLI', B._host_label()))
        self.assertEqual(json.loads(cli('status', CLAUDECODE='1')[1])['agent'], 'claude-code')
        self.assertEqual(json.loads(cli('status', '--agent=codex', CLAUDECODE='1')[1])['agent'],
                         'codex')
        self.assertLess(len(out), 400)
        self.assertEqual(len(out.strip().splitlines()), 1)      # compact for a program

    def test_label_from_the_session(self):
        self.assertEqual([F.via_of(s) for s in ('cli-1', 'stdio-1', 'http-none', 'studio-1', None)],
                         ['CLI', 'MCP', 'MCP', '', ''])
        self.assertEqual(F.agent_title('claude-code'), 'Claude Code')
        F.note_via('claude-code', 'cli-1')
        self.assertEqual(F.agent_title('claude-code'), u'Claude Code \u00b7 CLI')
        F.note_via('claude-code', 'stdio-2')
        self.assertEqual(F.agent_title('claude-code'), u'Claude Code \u00b7 MCP')
        F.note_via('cli', 'cli-3')
        self.assertEqual(F.agent_title('cli'), 'CLI')

    def test_last_connection(self):
        for via in ('MCP', 'CLI'):
            token_log.note('claude-code', via, 'call', 'list_levels')
        self.assertEqual(self.row('claude_code')['last'][0], 'CLI')
        self.assertIsNone(self.row('codex')['last'])

    # ── MCP off for one app ──
    def test_disconnect_json_keeps_everything_else(self):
        path = write(json.dumps({'mcpServers': {'other': {'command': 'x'},
                                                't3lab-revit': {'command': 'y'}}, 'k': 1}),
                     '.copilot', 'mcp-config.json')
        self.assertEqual(S.disconnect_client('copilot')[0], True)
        self.assertEqual(json.loads(read(path)), {'mcpServers': {'other': {'command': 'x'}}, 'k': 1})
        self.assertIn('t3lab-revit', read(path + '.t3lab-backup'))
        self.assertFalse(self.row('copilot')['mcp'])
        self.assertTrue(S.disconnect_client('copilot')[0])      # twice is fine

    def test_disconnect_toml_keeps_everything_else(self):
        path = write('model = "x"\n\n[mcp_servers.t3lab-revit]\ncommand = "y"\n\n'
                     '[mcp_servers.t3lab-revit.env]\nA = "1"\n\n[mcp_servers.other]\ncommand = "z"\n',
                     '.codex', 'config.toml')
        self.assertTrue(S.disconnect_client('chatgpt')[0])
        self.assertEqual(read(path), 'model = "x"\n\n[mcp_servers.other]\ncommand = "z"\n')

    def test_disconnect_refuses_what_it_cannot_rewrite(self):
        text = '[mcp_servers]\nt3lab-revit = { command = "y" }\n'
        path = write(text, '.codex', 'config.toml')
        ok, msg = S.disconnect_client('chatgpt')
        self.assertFalse(ok)
        self.assertIn('by hand', msg)
        self.assertEqual(read(path), text)

    def test_looking_never_deploys_the_bridge(self):
        S.cli_apps()        # T3Lab and T3Lab Lite share the deployed copy
        self.assertFalse(os.path.exists(os.path.join(TMP, 'Roaming', 'T3LabAI', 'bridge.py')))

    # ── modes ──
    def mcp_list(self, agent, **extra):
        current = dict({'port': 1, 'client': agent, 'agent_explicit': True}, **extra)
        init = B._handle({'id': 1, 'method': 'initialize', 'params': {}}, current, '')
        names = [t['name'] for t in B._handle(LIST, current, '')['result']['tools']]
        return names, 'T3Lab CLI' in init['result']['instructions']

    def test_hybrid_detects_the_app(self):
        self.assertEqual(S.connection_mode(), 'hybrid')
        self.assertFalse(self.mcp_list('codex')[1])         # no skill: as before
        T.install_app('codex', sys.executable, BRIDGE)
        self.assertEqual(self.mcp_list('Codex'), ([B.CALL_TOOL], True))
        for agent, extra in (('claude-desktop', {}), ('codex', {'transport': 'cli'})):
            names, cli_first = self.mcp_list(agent, **extra)
            self.assertFalse(cli_first)
            self.assertNotIn(B.CALL_TOOL, names)
        os.environ['T3LAB_STUDIO_RUN'] = '1'                # a run without a shell
        self.addCleanup(os.environ.pop, 'T3LAB_STUDIO_RUN', None)
        self.assertFalse(self.mcp_list('codex')[1])

    def test_t3lab_call_reaches_every_tool_through_the_same_gate(self):
        B._save_cached_tools(manifest())
        seen, real = [], B._forward
        B._forward = lambda request, *a, **k: seen.append(request) or B._tool_response(
            request['id'], {'success': True})
        self.addCleanup(setattr, B, '_forward', real)

        def call(**args):
            return B._tool_payload(B._handle(B._call_request(1, B.CALL_TOOL, args),
                                             {'port': 1, 'client': 'codex'}, ''))
        self.assertTrue(any('set_parameter' in line for line in call(find='parameter')['tools']))
        self.assertIn('--parameter_name', call(tool='set_parameter', help=True)['help'])
        self.assertEqual(call(tool='nope')['error_code'], 'unknown_tool')
        self.assertEqual(call(tool='t3lab_call', arguments={})['error_code'], 'unknown_tool')
        self.assertEqual(call(tool='set_parameter', arguments={'element_id': 1})['error_code'],
                         'bad_arguments')
        os.environ['T3LAB_TIER'] = 'trusted'                # started by Agent Studio
        refused = call(tool='send_code_to_revit', arguments={'code': 'x'})
        os.environ.pop('T3LAB_TIER')
        self.assertTrue(refused.get('error'))
        self.assertEqual([r for r in seen if r['method'] == 'tools/call'], [])
        call(tool='set_parameter', arguments={'element_id': 1, 'parameter_name': 'M', 'value': 'A'})
        params = [r for r in seen if r['method'] == 'tools/call'][0]['params']
        self.assertEqual((params['name'], params['_meta'][B.AGENT_META],
                          params['_meta'][B.SESSION_META]), ('set_parameter', 'codex', 'stdio'))

    def test_modes_there_and_back(self):
        config = 'model = "x"\n'
        path = write(config, '.codex', 'config.toml')
        os.makedirs(os.path.join(TMP, '.claude'))
        self.assertTrue(S.configure_client('chatgpt', port=48884)[0])
        connected = read(path)
        done, failed = S.set_connection_mode('cli', port=48884)
        self.assertEqual((done, failed), (['Claude Code', 'Codex'], []))
        self.assertEqual(read(path), config)
        self.assertTrue(T.app_status('codex')['installed'])
        S.set_connection_mode('cli', port=48884)            # again: still remembers Codex
        self.assertEqual(S.set_connection_mode('hybrid', port=48884)[1], [])
        self.assertEqual(read(path), connected)
        self.assertTrue(T.app_status('codex')['installed'])
        self.assertEqual(S.set_connection_mode('mcp', port=48884)[1], [])
        self.assertFalse(T.app_status('codex')['installed'])
        self.assertEqual(read(path), connected)
        self.assertEqual(S.connection_mode(), 'mcp')
        T.install_app('codex', sys.executable, BRIDGE)      # left by hand: MCP mode wins
        self.assertFalse(self.mcp_list('codex')[1])

    def test_startup_keeps_mcp_off_in_cli_mode(self):
        path = write('model = "x"\n', '.codex', 'config.toml')
        S.set_connection_mode('cli', port=48884)
        done = [r['label'] for r in S.auto_connect_clients(port=48884)]
        self.assertEqual(read(path), 'model = "x"\n', done)
        S.set_connection_mode('hybrid', port=48884)
        S.auto_connect_clients(port=48884)
        self.assertIn('t3lab-revit', read(path))

    def test_a_skill_the_user_removed_stays_away(self):
        write('model = "x"\n', '.codex', 'config.toml')
        S.set_connection_mode('hybrid')
        self.assertTrue(S.remove_cli('codex')[0])
        S.remember_cli_choice('codex', True)
        S.set_connection_mode('hybrid')                     # Connect all
        self.assertFalse(T.app_status('codex')['installed'])
        S.set_connection_mode('mcp')
        S.set_connection_mode('hybrid')                     # the user picked a mode again
        self.assertTrue(T.app_status('codex')['installed'])

    def test_never_connects_an_app_the_user_did_not(self):
        write('model = "x"\n', '.codex', 'config.toml')
        for mode in ('cli', 'hybrid', 'mcp'):
            S.set_connection_mode(mode)
            self.assertFalse(S.client_status('chatgpt')['configured'])

    # ── the row in MCP Control ──
    def test_row_view(self):
        view, now = dialog('cli_row_view'), 10000
        base = {'key': 'codex', 'installed': True, 'current': True, 'mcp': False, 'last': None}

        def show(mode='hybrid', **kw):
            return view(dict(base, **kw), mode, now)
        self.assertEqual(show(), ('Uses the CLI.', '', ''))
        self.assertEqual(show(installed=False)[1], 'Set up CLI')
        self.assertEqual(show(current=False)[1], 'Update')
        self.assertIn('fallback', show(mcp=True)[0])
        self.assertEqual(show('mcp', installed=False, mcp=True), ('Uses MCP.', '', ''))
        self.assertIn('claude mcp remove t3lab-revit', show('cli', key='claude_code', mcp=True)[0])
        self.assertIn('Last call: CLI, 5 min ago.', show(last=('CLI', now - 300))[0])
        self.assertIn('just now', show(last=('MCP', now + 5))[0])

    # ── playbooks ──
    def test_cli_start_is_smaller_than_the_mcp_list(self):
        full = len(json.dumps(manifest()))
        skill = len(T.skill_text(sys.executable, BRIDGE, 'claude-code'))
        short = len(json.dumps(B.CALL_TOOL_DEF))
        print('chars: MCP list {}, t3lab_call {}, skill when used {}'.format(full, short, skill))
        self.assertLess(skill + short, full / 10)


if __name__ == '__main__':
    try:
        unittest.main()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
