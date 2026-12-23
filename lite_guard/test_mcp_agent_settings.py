# -*- coding: utf-8 -*-
"""MCP Control > Agents (turbo per document) and Windows Copilot, ported from
t3lab_dev without its bridge approvals: the file MCP Control writes is the one
core/turbo.py reads in Revit, `bridge.py copilot windows` registers a manifest
the bridge then serves, and the dialog / XAML are wired.

Run:  python lite_guard/test_mcp_agent_settings.py      (no Revit)
"""
import ast
import io
import json
import os
import re
import sys
import tempfile

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)
os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_lite_agents_')

from Services import mcp_agent_settings as A   # noqa: E402
from core import turbo as T                     # noqa: E402
from core import ms_copilot as MS               # noqa: E402
import core.bridge as B                         # noqa: E402
import bridge_deploy                            # noqa: E402

FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok    {}'.format(name))
    else:
        FAILURES.append(name)
        print('  FAIL  {}  {}'.format(name, detail))


def read(*parts):
    with io.open(os.path.join(REPO, *parts), encoding='utf-8') as f:
        return f.read()


print('turbo per document')
check('same file as core/turbo.py', A.TURBO_DOCS_FILE == T.DOCS_FILE)
check('no turbo by default', A.list_turbo_docs() == [] and not T.doc_enabled('Tower A', 'codex'))
glob = A.title_glob('Tower [A]*')
check('title_glob escapes [ * ?', glob == 'Tower [[]A][*]', glob)
entry = A.turbo_on(A.title_glob('Tower A'), hours=A.UI_TURBO_HOURS)
check('turbo_on: all agents, expires', entry['agents'] == ['*'] and entry['expires_at'])
check('server sees it for any agent', T.doc_enabled('Tower A', 'codex')
      and T.doc_enabled('tower a', 'claude-desktop'))
check('other documents stay off', not T.doc_enabled('Tower B', 'codex'))
A.turbo_on('Old', hours=1, now=0)
check('expired entries are dropped', [e['glob'] for e in A.list_turbo_docs()] == ['Tower A'])
check('turbo_off removes the picked rows', A.turbo_off(['Tower A']) == 1
      and not T.doc_enabled('Tower A', 'codex'))
check('expires_text', A.expires_text(None) == 'Never'
      and re.match(r'^\d\d [A-Z][a-z]{2} \d\d:\d\d$', A.expires_text(1.7e9)))
check('no approvals in Lite', not hasattr(A, 'list_pending_approvals')
      and not hasattr(A, 'approve'))

print('server hook')
src = read('lib', 'core', 'server.py')
check('server.py has _doc_turbo', re.search(r'^def _doc_turbo\(uiapp, agent, expected=None\)', src, re.M))
check('external calls run under turbo.guard',
      'if task.agent and _doc_turbo(app, task.agent, task.expect_document):' in src
      and 'with _turbo.guard(app) as session:' in src)


class _Win(object):
    def __init__(self, title):
        self.Title = title


class _UIApp(object):
    def __init__(self, title):
        self.ActiveUIDocument = type('U', (), {'Document': _Win(title)})()


import core.server as S                         # noqa: E402
A.turbo_on('Tower A', hours=1)
check('_doc_turbo reads the active document', S._doc_turbo(_UIApp('Tower A'), 'codex')
      and not S._doc_turbo(_UIApp('Tower B'), 'codex'))
check('_doc_turbo never raises', S._doc_turbo(object(), 'codex') is False)
A.turbo_off()

print('Windows Copilot')
check('ms_copilot deploys with the bridge',
      ('ms_copilot.py', 'ms_copilot.py') in bridge_deploy.COMPANIONS)
check('bridge has the copilot command', 'copilot' in B.CLI_COMMANDS and B._ms is not None)
calls = []
MS.odr = lambda args, run=None, timeout=60: (calls.append(args) or (0, 'ok'))
tools = [{'name': 'get_project_info', 'description': 'x', 'inputSchema': {'type': 'object'}}]
B._handle_tools_list = lambda req, cur, tok: {'result': {'tools': tools + B.BRIDGE_TOOLS}}
res = B._copilot_windows('register', ['--port=48885'])
check('register writes the manifest and calls odr', res.get('ok') and os.path.isfile(res['manifest'])
      and calls[-1] == ['mcp', 'add', res['manifest']], res)
check('MCP Control sees it registered', A.windows_copilot_registered())
with io.open(res['manifest'], encoding='utf-8') as f:
    args = json.load(f)['server']['mcp_config']['args']
check('manifest launches this bridge as windows-copilot',
      '--agent=windows-copilot' in args and '48885' in args, args)
static = MS.load_static(res['manifest'])
cur = {'port': 48885, 'static': static}
init = B._dispatch({'jsonrpc': '2.0', 'id': 1, 'method': 'initialize', 'params': {}}, cur, '')
lst = B._dispatch({'jsonrpc': '2.0', 'id': 2, 'method': 'tools/list'}, cur, '')
check('--static-manifest answers initialize and tools/list',
      init['result']['serverInfo']['name'] == MS.MCPB_NAME
      and len(lst['result']['tools']) == len(tools) + len(B.BRIDGE_TOOLS))
B._handle_tools_list = lambda req, cur, tok: {'result': {'tools': list(B.BRIDGE_TOOLS)}}
check('no Revit tool list = not registered',
      B._copilot_windows('register', []).get('error_code') == 'revit_unreachable')

print('dialog + XAML')
xaml = read('lib', 'GUI', 'Tools', 'MCPControl.xaml')
for name in ('chip_tab_agents', 'ms_panel', 'ms_windows_btn', 'ms_windows_label',
             'ms_windows_indicator', 'turbo_grid', 'turbo_empty', 'turbo_on_btn',
             'turbo_remove_btn', 'agents_status_dot', 'agents_status_label'):
    check('XAML has ' + name, 'x:Name="{}"'.format(name) in xaml)
check('no dev-only Copilot Studio / approvals UI',
      'ms_cloud_btn' not in xaml and 'approvals_grid' not in xaml)
dlg = read('lib', 'GUI', 'MCPControlDialog.py')
tree = ast.parse(dlg)
methods = set(n.name for n in ast.walk(tree) if isinstance(n, ast.FunctionDef))
for name in ('_refresh_agents', '_on_turbo_on', '_on_turbo_remove', '_on_ms_windows',
             '_on_ms_tick', '_init_ms_rows'):
    check('dialog defines ' + name, name in methods)
closed = next(n for n in ast.walk(tree)
              if isinstance(n, ast.FunctionDef) and n.name == '_on_window_closed')
check('closing stops the Windows Copilot timer', '_ms_timer.Stop' in ast.unparse(closed))
check('Agents tab refreshes when shown', 'SelectedIndex == 2' in dlg)
check('ms_panel is Revit only', '(self._ms_panel, revit)' in dlg)

print('')
if FAILURES:
    print('{} FAILED: {}'.format(len(FAILURES), ', '.join(FAILURES)))
    sys.exit(1)
print('all passed')
