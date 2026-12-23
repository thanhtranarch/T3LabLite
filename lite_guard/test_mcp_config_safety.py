# -*- coding: utf-8 -*-
"""
CPython 3 test: MCP Control never destroys a config file it cannot read.
No Revit needed; every file lives in a temp HOME / APPDATA.

  - AI-app configs (Claude Desktop / Antigravity JSON, Codex TOML): a BOM is
    read, other servers survive; a file that does not parse is refused and
    left byte-for-byte unchanged (it used to be replaced by our entry alone).
  - Client paths: opening MCP Control before an AI app exists does not pin a
    path; a pinned path that does not exist yields to the real file.
  - Codex entry and manual snippets: -E and --agent as Connect writes them;
    a hand-written TOML key is never declared a second time; Python discovery
    skips the Microsoft Store alias and sorts Python3xx folders by number.
  - Connect feedback: "ready" only when the entry's Python and bridge.py exist
    (JSON and TOML, bare / Store-placeholder Python); a write that does not
    read back fails; the status line names the reason for every app.
  - mcp_paths.json: a BOM is read; a file that does not parse is kept as
    .unreadable before it is overwritten.

Run:  python3 lite_guard/test_mcp_config_safety.py   (exit 0 = all pass)
"""
import codecs
import json
import os
import shutil
import sys
import tempfile
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))

import Services.mcp_service as M  # noqa: E402
from core import paths  # noqa: E402

PY = 'C:\\Py\\python.exe'


def _read(path):
    with open(path, 'rb') as f:
        return f.read()


def _write(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'wb') as f:
        f.write(data)


class _TempHome(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix='t3lab_cfg_')
        self.env = {k: os.environ.get(k) for k in ('HOME', 'USERPROFILE', 'APPDATA', 'CODEX_HOME',
                                                   'CLAUDE_CONFIG_DIR')}
        os.environ['HOME'] = os.environ['USERPROFILE'] = self.dir
        os.environ['APPDATA'] = os.path.join(self.dir, 'AppData')
        os.environ.pop('CODEX_HOME', None)
        os.environ.pop('CLAUDE_CONFIG_DIR', None)
        self.saved = {n: getattr(M, n) for n in ('_find_python_executable', '_get_bridge_path',
                                                  '_claude_desktop_running')}
        M._find_python_executable = lambda: PY
        M._get_bridge_path = lambda take_ownership=True: 'C:/T3LabAI/bridge.py'
        M._claude_desktop_running = lambda: False

    def tearDown(self):
        for n, v in self.saved.items():
            setattr(M, n, v)
        for k, v in self.env.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v
        shutil.rmtree(self.dir, ignore_errors=True)

    def ag_live(self):
        return os.path.join(self.dir, '.gemini', 'antigravity-ide', 'mcp_config.json')


class ClientConfigTests(_TempHome):
    def test_bom_json_keeps_other_servers(self):
        path = self.ag_live()
        _write(path, codecs.BOM_UTF8 + json.dumps(
            {'mcpServers': {'other': {'command': 'x'}}, 'globalShortcut': 'Ctrl+K'}).encode('utf-8'))
        ok, msg = M.MCPService.configure_client('antigravity')
        self.assertTrue(ok, msg)
        with open(path, encoding='utf-8') as f:
            data = json.load(f)
        self.assertIn('other', data['mcpServers'])
        self.assertIn('t3lab-revit', data['mcpServers'])
        self.assertEqual(data['globalShortcut'], 'Ctrl+K')

    def test_unparseable_json_is_refused_and_untouched(self):
        path = self.ag_live()
        original = b'{\n  // my servers\n  "mcpServers": {"other": {"command": "x"}},\n}\n'
        _write(path, original)
        ok, msg = M.MCPService.configure_client('antigravity')
        self.assertFalse(ok)
        self.assertIn('not valid JSON', msg)
        self.assertEqual(_read(path), original)

    def test_unreadable_toml_is_refused_and_untouched(self):
        path = os.path.join(self.dir, '.codex', 'config.toml')
        original = b'# caf\xe9 (saved as ANSI)\n[model_providers.x]\nname = "x"\n'
        _write(path, original)
        ok, msg = M.MCPService.configure_client('chatgpt')
        self.assertFalse(ok)
        self.assertEqual(_read(path), original)


class CodexAndSnippetTests(_TempHome):
    """From t3lab_dev 904a169, plus the --agent Lite's is_configured checks."""

    def codex(self):
        return os.path.join(self.dir, '.codex', 'config.toml')

    def test_codex_entry_isolates_pythonpath(self):
        ok, msg = M.MCPService.configure_client('chatgpt')
        self.assertTrue(ok, msg)
        with open(self.codex(), encoding='utf-8') as f:
            text = f.read()
        self.assertIn('args = ["-E", ', text)
        self.assertIn('"--agent=codex"', text)

    def test_json_snippet_matches_connect(self):
        data = json.loads(M.MCPService.config_snippet(port=48885))
        entry = data['mcpServers']['t3lab-revit']
        self.assertEqual(entry['args'][0], '-E')
        self.assertEqual(entry['args'][2:], ['48885', '--agent=claude-desktop'])
        self.assertEqual(entry['env'], {'PYTHONPATH': ''})

    def test_pasted_snippets_read_as_connected(self):
        """Without --agent a pasted entry read "Not connected" and auto-connect rewrote it."""
        toml = M.MCPService.config_snippet(port=48885, fmt='toml')
        self.assertIn('"-E", ', toml)
        self.assertIn('"--agent=codex"', toml)
        _write(self.codex(), (toml + '\n').encode('utf-8'))
        self.assertTrue(M._toml_is_configured(self.codex()))
        cmd = M.MCPService.config_snippet(port=48885, fmt='claude_code')
        self.assertTrue(cmd.endswith(' 48885 --agent=claude-code'), cmd)

    def _other_form(self, text):
        _write(self.codex(), text)
        self.assertTrue(M._toml_is_configured(self.codex()))
        ok, msg = M.MCPService.configure_client('chatgpt')
        self.assertFalse(ok)
        self.assertEqual(_read(self.codex()), text)

    def test_inline_key_under_mcp_servers_is_not_duplicated(self):
        self._other_form(b'[mcp_servers]\nt3lab-revit = { command = "py", args = ["b.py"] }\n')

    def test_dotted_key_is_not_duplicated(self):
        self._other_form(b'mcp_servers.t3lab-revit.command = "py"\n')

    def test_other_servers_under_mcp_servers_still_connect(self):
        _write(self.codex(), b'[mcp_servers]\nother = { command = "x" }\n')
        ok, msg = M.MCPService.configure_client('chatgpt')
        self.assertTrue(ok, msg)


class PythonDiscoveryTests(_TempHome):
    def setUp(self):
        _TempHome.setUp(self)
        M._find_python_executable = self.saved['_find_python_executable']
        self.path = os.environ.get('PATH')

    def tearDown(self):
        os.environ['PATH'] = self.path
        _TempHome.tearDown(self)

    def _exe(self, folder):
        name = 'python.exe' if os.name == 'nt' else 'python3'
        exe = os.path.join(self.dir, folder, name)
        _write(exe, b'')
        return exe

    def test_store_stub_is_skipped_and_never_cached(self):
        stub = self._exe('WindowsApps')
        real = self._exe('RealPython')
        os.environ['PATH'] = os.pathsep.join([os.path.dirname(stub), os.path.dirname(real)])
        self.assertEqual(M._find_python_executable(), real)
        # Only the stub on PATH: a real install found elsewhere wins; the
        # stub may be returned as a last resort but is never cached.
        os.environ['PATH'] = os.path.dirname(stub)
        paths.save_settings({})
        got = M._find_python_executable()
        if got == stub:
            self.assertNotIn('python_executable', paths.load_settings())
        else:
            self.assertFalse(M._is_store_stub(got), got)

    def test_cached_store_stub_is_not_reused(self):
        stub = self._exe('WindowsApps')
        real = self._exe('RealPython')
        paths.set_setting('python_executable', stub)
        os.environ['PATH'] = os.path.dirname(real)
        self.assertEqual(M._find_python_executable(), real)

    def test_version_sort_is_numeric(self):
        key = M._python_version_key
        self.assertGreater(key('C:/P/Python313/python.exe'), key('C:/P/Python39/python.exe'))

    def test_store_alias_is_no_fallback_glob(self):
        with open(M.__file__, encoding='utf-8') as f:
            self.assertNotIn("'Microsoft', 'WindowsApps', 'python.exe'", f.read())


class ClientPathTests(_TempHome):
    def spec(self):
        return M._client_spec('antigravity')

    def test_nothing_installed_pins_nothing(self):
        path = M._resolve_client_path(self.spec())
        self.assertEqual(path, self.ag_live())
        self.assertNotIn('antigravity_config', paths.load_settings())

    def test_stale_pin_yields_to_the_real_file(self):
        paths.set_setting('antigravity_config',
                          os.path.join(self.dir, '.gemini', 'config', 'mcp_config.json'))
        _write(self.ag_live(), b'{}')
        self.assertEqual(M._resolve_client_path(self.spec()), self.ag_live())
        self.assertEqual(paths.load_settings()['antigravity_config'], self.ag_live())

    def test_existing_pin_wins(self):
        mine = os.path.join(self.dir, 'custom', 'mcp_config.json')
        _write(mine, b'{}')
        _write(self.ag_live(), b'{}')
        paths.set_setting('antigravity_config', mine)
        self.assertEqual(M._resolve_client_path(self.spec()), mine)


class SettingsFileTests(_TempHome):
    def test_bom_settings_are_read(self):
        _write(paths.settings_file(), codecs.BOM_UTF8 + b'{"mcp_read_only": true}')
        self.assertTrue(paths.load_settings().get('mcp_read_only'))

    def test_unreadable_settings_are_kept_before_overwrite(self):
        bad = b'{"mcp_read_only": true,,}'
        _write(paths.settings_file(), bad)
        paths.set_setting('x', 1)
        self.assertEqual(_read(paths.settings_file() + '.unreadable'), bad)
        self.assertEqual(paths.load_settings(), {'x': 1})

    def test_non_object_root_is_ignored(self):
        _write(paths.settings_file(), b'"x"')
        self.assertEqual(paths.load_settings(), {})
        paths.set_setting('x', 1)
        self.assertEqual(paths.load_settings(), {'x': 1})


class StalePathsModuleTests(unittest.TestCase):
    """An update applied without a Revit restart left the old core.paths in
    sys.modules: MCP Control failed with "module 'core.paths' has no attribute
    'atomic_write'". _get_paths_module() reloads it from disk instead."""

    def test_stale_module_is_reloaded(self):
        saved = paths.atomic_write
        del paths.atomic_write
        try:
            fresh = M._get_paths_module()
            self.assertTrue(callable(getattr(fresh, 'atomic_write', None)))
        finally:
            if not hasattr(paths, 'atomic_write'):
                paths.atomic_write = saved

    def test_current_module_is_not_reloaded(self):
        import importlib
        calls = []
        real = importlib.reload
        importlib.reload = lambda m: calls.append(m) or m
        try:
            M._get_paths_module()
        finally:
            importlib.reload = real
        self.assertEqual(calls, [])

    def test_bootstrap_hot_reloads_paths(self):
        import _cpython_bootstrap as B
        self.assertIn('core.paths', B.HOT_RELOAD_MODULES)


class ClaudeDesktopTests(_TempHome):
    """Store / MSIX Claude Desktop reads its own copy of the config."""

    def setUp(self):
        _TempHome.setUp(self)
        import platform
        self.system = platform.system
        platform.system = lambda: 'Windows'
        self.local = os.environ.get('LOCALAPPDATA')
        os.environ['LOCALAPPDATA'] = os.path.join(self.dir, 'Local')

    def tearDown(self):
        import platform
        platform.system = self.system
        if self.local is None:
            os.environ.pop('LOCALAPPDATA', None)
        else:
            os.environ['LOCALAPPDATA'] = self.local
        _TempHome.tearDown(self)

    def classic(self):
        return os.path.join(self.dir, 'AppData', 'Claude', 'claude_desktop_config.json')

    def msix(self):
        return os.path.join(self.dir, 'Local', 'Packages', 'Claude_pzs8sxrjxfjjc', 'LocalCache',
                            'Roaming', 'Claude', 'claude_desktop_config.json')

    def test_classic_install_uses_appdata(self):
        ok, msg = M.MCPService.configure_client('claude')
        self.assertTrue(ok, msg)
        self.assertEqual(os.path.normpath(msg), os.path.normpath(self.classic()))

    def test_msix_copy_is_the_one_written(self):
        _write(self.msix(), b'{"mcpServers": {"other": {"command": "x"}}}')
        ok, msg = M.MCPService.configure_client('claude')
        self.assertTrue(ok, msg)
        self.assertEqual(os.path.normpath(msg), os.path.normpath(self.msix()))
        servers = json.loads(_read(self.msix()).decode('utf-8'))['mcpServers']
        self.assertIn('other', servers)
        self.assertIn(M.MCP_SERVER_NAME, servers)
        self.assertFalse(os.path.exists(self.classic()))

    def test_msix_folder_without_file_is_used(self):
        os.makedirs(os.path.dirname(self.msix()))
        ok, msg = M.MCPService.configure_client('claude')
        self.assertTrue(ok, msg)
        self.assertTrue(os.path.isfile(self.msix()))

    def test_msix_copy_replaces_a_remembered_classic_path(self):
        ok, _ = M.MCPService.configure_client('claude')          # classic, remembered
        self.assertTrue(ok)
        self.assertTrue(M.MCPService.client_status('claude')['configured'])
        _write(self.msix(), b'{}')                               # Store build installed
        status = M.MCPService.client_status('claude')
        self.assertEqual(os.path.normpath(status['path']), os.path.normpath(self.msix()))
        self.assertFalse(status['configured'])

    def test_hand_set_path_still_wins(self):
        custom = os.path.join(self.dir, 'my', 'claude.json')
        _write(custom, b'{}')
        _write(self.msix(), b'{}')
        paths.set_setting('claude_desktop_config', custom)
        self.assertEqual(M.MCPService.client_status('claude')['path'], custom)

    def test_revit_refused_while_claude_desktop_runs(self):
        M._claude_desktop_running = lambda: True
        ok, msg = M.MCPService.configure_client('claude')
        self.assertFalse(ok)
        self.assertIn('quit', msg.lower())
        self.assertFalse(os.path.exists(self.classic()))
        ok, msg = M.MCPService.configure_client('antigravity')
        self.assertTrue(ok, msg)


class AutoConnectTests(ClaudeDesktopTests):
    """Revit startup connects the installed AI apps by itself."""

    def setUp(self):
        ClaudeDesktopTests.setUp(self)
        self.py = os.path.join(self.dir, 'python.exe')
        _write(self.py, b'')
        M._find_python_executable = lambda: self.py

    def servers(self, path):
        return json.loads(_read(path).decode('utf-8')).get('mcpServers', {})

    def test_harness_gets_the_bridge_once(self):
        local, bridge = os.path.join(self.dir, 'Local'), os.path.join(paths.settings_dir(), 'bridge.py')
        before = os.environ.get('LOCALAPPDATA')
        os.environ['LOCALAPPDATA'] = local
        try:
            self.assertFalse(M.MCPService.harness_waits())               # not installed
            M.MCPService.auto_connect_clients()
            self.assertFalse(os.path.exists(bridge))
            os.makedirs(os.path.join(local, 'T3Lab', 'Harness'))
            paths.set_setting('auto_connect_clients', False)
            M.MCPService.auto_connect_clients()
            self.assertFalse(os.path.exists(bridge))
            paths.set_setting('auto_connect_clients', True)
            M._find_python_executable = lambda: 'python'                 # none on this PC
            self.assertTrue(M.MCPService.auto_connect_clients()[0]['need_python'])
            M._find_python_executable = lambda: self.py
            self.assertEqual(M.MCPService.auto_connect_clients(), [])
            self.assertTrue(os.path.isfile(bridge))
            self.assertFalse(M.MCPService.harness_waits())               # nothing left to do
        finally:
            if before is None:
                os.environ.pop('LOCALAPPDATA', None)
            else:
                os.environ['LOCALAPPDATA'] = before

    def test_installed_app_is_connected_once(self):
        _write(self.classic(), b'{"mcpServers": {"other": {"command": "x"}}}')
        done = M.MCPService.auto_connect_clients()
        self.assertEqual([(d['label'], d['ok']) for d in done], [('Claude Desktop', True)])
        self.assertEqual(sorted(self.servers(self.classic())), ['other', M.MCP_SERVER_NAME])
        self.assertEqual(M.MCPService.auto_connect_clients(), [])        # nothing left to do

    def test_app_folder_without_a_config_is_connected(self):
        os.makedirs(os.path.dirname(self.msix()))
        done = M.MCPService.auto_connect_clients()
        self.assertEqual(len(done), 1)
        self.assertIn(M.MCP_SERVER_NAME, self.servers(self.msix()))

    def test_app_that_is_not_installed_gets_no_config(self):
        self.assertEqual(M.MCPService.auto_connect_clients(), [])
        self.assertFalse(os.path.exists(os.path.dirname(self.classic())))
        self.assertFalse(os.path.exists(os.path.join(self.dir, '.codex')))
        self.assertFalse(os.path.exists(os.path.join(self.dir, '.gemini')))

    def test_existing_entry_on_another_port_is_kept(self):
        _write(self.classic(), b'{}')
        ok, _ = M.MCPService.configure_client('claude', port=48885)
        self.assertTrue(ok)
        before = _read(self.classic())
        self.assertEqual(M.MCPService.auto_connect_clients(port=48884), [])
        self.assertEqual(_read(self.classic()), before)

    def test_running_claude_desktop_is_skipped_not_written(self):
        _write(self.classic(), b'{}')
        M._claude_desktop_running = lambda: True
        done = M.MCPService.auto_connect_clients()
        self.assertEqual([d['ok'] for d in done], [False])
        self.assertEqual(_read(self.classic()), b'{}')

    def test_unreadable_config_is_left_alone(self):
        _write(self.classic(), b'{ not json')
        self.assertEqual(M.MCPService.auto_connect_clients(), [])
        self.assertEqual(_read(self.classic()), b'{ not json')

    def test_no_python_writes_nothing(self):
        _write(self.classic(), b'{}')
        M._find_python_executable = lambda: 'python'
        done = M.MCPService.auto_connect_clients()
        self.assertEqual([d['ok'] for d in done], [False])
        self.assertEqual(_read(self.classic()), b'{}')

    def test_switched_off_in_settings(self):
        _write(self.classic(), b'{}')
        paths.set_setting('auto_connect_clients', False)
        self.assertEqual(M.MCPService.auto_connect_clients(), [])
        self.assertEqual(_read(self.classic()), b'{}')

    def test_autocad_entry_only_with_its_addin_and_no_download(self):
        _write(self.classic(), b'{}')
        calls = []
        real = M.MCPService.update_addin
        M.MCPService.update_addin = staticmethod(lambda *a, **k: calls.append(a) or '')
        self.addCleanup(setattr, M.MCPService, 'update_addin', real)
        M.MCPService.auto_connect_clients()
        self.assertNotIn(M.CAD_SERVER_NAME, self.servers(self.classic()))
        _write(os.path.join(self.dir, 'AppData', 'T3LabCAD', 'bridge.py'), b'# bridge')
        done = M.MCPService.auto_connect_clients()
        self.assertEqual([(d['server'], d['ok']) for d in done], [(M.CAD_SERVER_NAME, True)])
        self.assertIn(M.CAD_SERVER_NAME, self.servers(self.classic()))
        self.assertEqual(calls, [])

    def test_every_installed_mcp_bridge_gets_its_entry(self):
        _write(self.classic(), b'{}')
        real = M.MCPService.update_addin
        M.MCPService.update_addin = staticmethod(lambda *a, **k: '')
        self.addCleanup(setattr, M.MCPService, 'update_addin', real)
        for folder in ('T3LabCAD', 'T3LabSketchUp', 'T3LabTekla'):
            _write(os.path.join(self.dir, 'AppData', folder, 'bridge.py'), b'# bridge')
        done = M.MCPService.auto_connect_clients()
        self.assertEqual(sorted(d['server'] for d in done),
                         sorted([M.MCP_SERVER_NAME, M.CAD_SERVER_NAME, 't3lab-sketchup-mcp', 't3lab-tekla-mcp']))
        self.assertNotIn('t3lab-archicad-mcp', self.servers(self.classic()))   # not installed


class UpdateButtonTests(ClaudeDesktopTests):
    def test_unchanged_entry_is_fine_while_claude_desktop_runs(self):
        ok, _ = M.MCPService.configure_client('claude')
        self.assertTrue(ok)
        before = _read(self.classic())
        M._claude_desktop_running = lambda: True
        ok, msg = M.MCPService.configure_client('claude')
        self.assertTrue(ok, msg)
        self.assertEqual(_read(self.classic()), before)
        ok, msg = M.MCPService.configure_client('claude', port=48890)   # a change: refused
        self.assertFalse(ok)


class ConnectFeedbackTests(_TempHome):
    """Connect says "connected" only when the AI app would really start the entry."""

    def setUp(self):
        _TempHome.setUp(self)
        self.py = os.path.join(self.dir, 'py', 'python.exe')
        self.bridge = os.path.join(self.dir, 'T3LabAI', 'bridge.py')
        _write(self.py, b'')
        _write(self.bridge, b'')
        M._find_python_executable = lambda: self.py
        M._get_bridge_path = lambda take_ownership=True: self.bridge
        self.path = os.environ.get('PATH')

    def tearDown(self):
        os.environ['PATH'] = self.path
        _TempHome.tearDown(self)

    def connect(self, key='antigravity'):
        ok, msg = M.MCPService.configure_client(key)
        return M.MCPService.connect_result(key, ok, msg)

    def test_ready_when_python_and_bridge_exist(self):
        for key in ('antigravity', 'chatgpt'):
            r = self.connect(key)
            self.assertTrue(r['ok'] and r['ready'], r)
            self.assertEqual(r['problem'], '')

    def test_missing_python_is_not_ready(self):
        M._find_python_executable = lambda: PY            # not on this PC
        for key in ('antigravity', 'chatgpt'):
            r = self.connect(key)
            self.assertTrue(r['ok'], r)
            self.assertFalse(r['ready'])
            self.assertIn('Python not found', r['problem'])
            status = M.MCPService.client_status(key)
            self.assertTrue(status['configured'])
            self.assertFalse(status['ready'])

    def test_missing_bridge_is_not_ready(self):
        os.remove(self.bridge)
        r = self.connect('chatgpt')
        self.assertFalse(r['ready'])
        self.assertIn('bridge not found', r['problem'])

    def test_bare_python_needs_it_on_path(self):
        M._find_python_executable = lambda: 'python'
        os.environ['PATH'] = os.path.join(self.dir, 'nothing')
        r = self.connect()
        self.assertIn('no Python 3 on this PC', r['problem'])
        name = 'python.exe' if os.name == 'nt' else 'python'
        _write(os.path.join(self.dir, 'bin', name), b'')
        os.environ['PATH'] = os.path.join(self.dir, 'bin')
        self.assertTrue(M.MCPService.client_status('antigravity')['ready'])

    def test_store_placeholder_is_not_python(self):
        stub = os.path.join(self.dir, 'Microsoft', 'WindowsApps', 'python.exe')
        _write(stub, b'')
        M._find_python_executable = lambda: stub
        self.assertIn('placeholder', self.connect()['problem'])
        os.makedirs(os.path.join(os.path.dirname(stub),
                                 'PythonSoftwareFoundation.Python.3.12_qbz5n2kfra8p0'))
        self.assertTrue(M.MCPService.client_status('antigravity')['ready'])

    def test_toml_strings_are_unescaped(self):
        self.assertEqual(M._toml_strings('["-E", "C:\\\\Py\\\\b.py", \'x\\y\', "4"]'),
                         ['-E', 'C:\\Py\\b.py', 'x\\y', '4'])

    def test_hand_written_multiline_toml(self):
        path = os.path.join(self.dir, '.codex', 'config.toml')
        _write(path, ('[mcp_servers.t3lab-revit]\ncommand = "{}"\nargs = [\n  "-E",\n'
                      '  "{}",\n  "48884",\n  "--agent=codex",\n]\n').format(
                          self.py, self.dir + '/gone.py').encode('utf-8'))
        status = M.MCPService.client_status('chatgpt')
        self.assertTrue(status['configured'])
        self.assertIn('bridge not found', status['problem'])

    def test_write_that_does_not_read_back_fails(self):
        M._write_json_config, saved = (lambda *a, **k: None), M._write_json_config
        try:
            ok, msg = M.MCPService.configure_client('antigravity')
        finally:
            M._write_json_config = saved
        self.assertFalse(ok)
        self.assertIn('read back', msg)

    def test_connect_all_message_names_each_problem(self):
        M._claude_desktop_running = lambda: True
        os.remove(self.bridge)
        results = M.MCPService.configure_all_clients()
        self.assertFalse(any(r['ready'] for r in results), results)
        text = M.MCPService.connect_message(results, 'Revit', 't3lab-revit')
        self.assertTrue(text.startswith('Ready 0 of {}.'.format(len(results))), text)
        self.assertIn('Claude Desktop: failed — Claude Desktop is running', text)
        others = ', '.join(r['label'] for r in results if r['key'] != 'claude')
        self.assertIn(others + ': entry written, but bridge not found', text)

    def test_connect_all_message_when_everything_is_ready(self):
        results = M.MCPService.configure_all_clients()
        self.assertTrue(all(r['ready'] for r in results), results)
        self.assertEqual(M.MCPService.connect_message(results, 'Revit', 't3lab-revit'),
                         'Connected {} apps to Revit. Restart them so they load t3lab-revit.'
                         .format(len(results)))

    def test_single_connect_message(self):
        r = self.connect()
        self.assertIn('Antigravity connected to Revit (', M.MCPService.connect_message([r], 'Revit', 't3lab-revit'))
        M._find_python_executable = lambda: PY
        r = self.connect()
        text = M.MCPService.connect_message([r], 'Revit', 't3lab-revit')
        self.assertTrue(text.startswith('Antigravity: entry written to '), text)
        self.assertIn('Python not found', text)

if __name__ == '__main__':
    unittest.main()
