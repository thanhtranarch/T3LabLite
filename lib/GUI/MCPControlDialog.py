# -*- coding: utf-8 -*-
"""
MCP Control Dialog

Thin WPF wrapper around MCPService. All backend logic lives in
Services/mcp_service.py and can be reused by any other tool.

Layout — tabs, ordered by who needs them:
  Connect       design app (Revit, or another app through its T3Lab MCP,
                Services/mcp_service.py AUTODESK_APPS) with its server / add-in
                and active model; the AI apps found on this PC
                (MCPService.scan_clients — the rest are named in one line);
                CLI or MCP: the CLI skill per app and the connection mode;
                Windows Copilot (`bridge.py copilot windows`); manual config
                for any other app.
  Settings      what AI apps may do (read-only, confirmations, code execution,
                toolset), auto-start, port, the Python the bridge uses (status
                only), file task watcher, teaching capture.
  Tokens        per app, CLI and MCP apart (core/token_log.py).
  Agents        turbo per document (Services/mcp_agent_settings.py).
Every status refreshes on a timer while the window is open (LIVE_MS), so the
window shows what is on disk and on the port now. Footer: Connect all
(Connect tab only).
"""

import os
import sys
import time

try:
    import clr
    for _ref in ('System', 'WindowsBase', 'PresentationCore', 'PresentationFramework'):
        try:
            clr.AddReference(_ref)
        except Exception:
            pass
except Exception:
    clr = None

try:
    from System.Windows import WindowState
except Exception:
    WindowState = None

try:
    from System import TimeSpan
    from System.Windows import Visibility
    from System.Windows.Threading import DispatcherTimer
except Exception:
    TimeSpan = Visibility = DispatcherTimer = None

from GUI.WPF_Base import T3WPFWindow, set_items_source

_XAML = os.path.join(os.path.dirname(__file__), 'Tools', 'MCPControl.xaml')

# ─── Backend service ───────────────────────────────────────────────────────────
try:
    _LIB_DIR = os.path.dirname(os.path.dirname(__file__))
    if _LIB_DIR not in sys.path:
        sys.path.insert(0, _LIB_DIR)
    from Services.mcp_service import MCPService
    HAS_SERVICE = True
except Exception as _svc_err:
    HAS_SERVICE  = False
    _SVC_ERR_MSG = str(_svc_err)

try:
    from Services import mcp_agent_settings as agent_settings
except Exception as _agent_err:
    agent_settings = None
    _AGENT_ERR_MSG = str(_agent_err)

# Auto-configurable MCP clients, in the order their rows appear in the XAML.
# Read from the service so adding a client there needs no change here.
try:
    CLIENTS = [(key, label) for key, label, _fmt in MCPService.clients()]
except Exception:
    CLIENTS = [('claude', 'Claude Desktop'), ('claudecode', 'Claude Code'),
               ('chatgpt', 'ChatGPT (Codex)'),
               ('antigravity', 'Antigravity'), ('copilot', 'GitHub Copilot')]
CLIENT_KEYS = [key for key, _label in CLIENTS]
try:
    from core.tool_cli import CLI_APPS
    CLI_KEYS = [app[0] for app in CLI_APPS]
except Exception:
    CLI_KEYS = []

DEFAULT_PORT = 48884
# `bridge.py copilot windows` runs as a child process polled on the UI thread.
JOB_POLL_MS = 250
# Live refresh: config files and app folders every tick, the server probe and
# open models every LIVE_SLOW ticks (a stopped server means a port scan).
LIVE_MS = 3000
LIVE_SLOW = 3

def _get_logger():
    # pyrevit.script imports pyrevit.revit at module level. When the CPython
    # engine cannot import that package ("cannot import name 'revit' from
    # 'pyrevit'") MCP Control must still open: it needs nothing from it.
    try:
        from pyrevit import script
        return script.get_logger()
    except Exception:
        import logging
        return logging.getLogger("T3Lab.MCPControl")

logger = _get_logger()


MODE_HINTS = {
    'hybrid': 'T3Lab detects the app: one that can run commands uses the CLI, a chat app uses MCP.',
    'cli': 'Apps that can run commands use the CLI only. Chat apps such as Claude Desktop keep MCP.',
    'mcp': 'Every app uses MCP.',
}


def last_connections():
    """{agent id: ('CLI' | 'MCP', epoch)} of each app's newest call this week, from the
    token log: the audit file of Lite is only written while Agent Studio is open."""
    from core import token_log
    return token_log.last_calls(7)


def cli_row_view(row, mode, now):
    """(status text, setup button caption or '', tooltip) of one app from
    MCPService.cli_apps() in a connection mode. Test: lite_guard/test_cli_setup.py."""
    caption = tip = ''
    if mode == 'mcp':
        text = 'Uses MCP.' if row['mcp'] else 'MCP is not connected yet.'
    elif not row['installed']:
        text = 'Uses MCP.' if row['mcp'] else 'Not set up.'
        caption, tip = 'Set up CLI', 'Teach this app the T3Lab commands (one skill file)'
    elif not row['current']:
        text = 'The CLI setup is out of date.'
        caption, tip = 'Update', 'Write the skill again: T3Lab was updated, or Python moved'
    elif row['mcp']:
        text = 'Uses the CLI. MCP stays as a short fallback list.'
        if mode == 'cli' and row['key'] == 'claude_code':
            # Claude Code rewrites its config while it runs: only the user removes it there.
            text = ('Uses the CLI. To take MCP out too, run: '
                    'claude mcp remove t3lab-revit -s user')
    else:
        text = 'Uses the CLI.'
    if row['last']:
        via, at = row['last']
        minutes = max(0, int((now - at) // 60))
        ago = ('just now' if minutes < 1 else '{} min ago'.format(minutes) if minutes < 60
               else '{} h ago'.format(minutes // 60) if minutes < 1440
               else '{} d ago'.format(minutes // 1440))
        text += ' Last call: {}, {}.'.format(via, ago)
    return text, caption, tip


class TurboRow(object):
    """One turbo_docs.json entry; plain str attributes for DataGrid text columns."""

    def __init__(self, entry):
        self.glob = entry.get('glob') or ''
        agents = entry.get('agents') or ['*']
        self.agents = 'All agents' if '*' in agents else ', '.join(agents)
        self.expires = agent_settings.expires_text(entry.get('expires_at'))


class TokenRow(object):
    """One token_log.summary row; plain str attributes for DataGrid text columns."""

    def __init__(self, row):
        from core import agent_faces, token_log
        name, via = agent_faces.agent_style(row['agent'])[0], row['via']
        mark = '' if row['exact'] else '~'
        self.app = '{} \u00b7 {}'.format(name, via) if via and via != name else name
        self.calls = '{}'.format(row['calls'])
        self.tool_list = mark + token_log.short(row['list']) if row['list'] else '-'
        self.sent, self.got, self.total = (mark + token_log.short(row[k])
                                           for k in ('sent', 'got', 'total'))


def tokens_line(data):
    """Status line under the token table."""
    from core import token_log
    parts = []
    if data['tools']:
        top = data['tools'][0]
        parts.append('Largest: {}, ~{} in {} calls.'.format(
            top['tool'], token_log.short(top['tokens']), top['calls']))
    billed = [r for r in data['rows'] if r['exact']]
    if billed:
        row = billed[0]
        cached = row.get('cached') or 0
        parts.append('T3Lab Assistant shows billed tokens{}{}.'.format(
            ', {} of SENT read from cache at about 10% of the price'.format(
                token_log.short(cached)) if cached else '',
            ', about ${:.2f}'.format(row['usd']) if row['usd'] else ''))
    parts.append("The other apps' own prompts and answers are not included.")
    return ' '.join(parts)


def _brush(key, target=None, resources=None):
    """Resolve a shared T3 semantic brush for standalone or embedded widgets."""
    if target is not None:
        try:
            brush = target.TryFindResource(key)
            if brush is not None:
                return brush
        except Exception:
            pass
    if resources is not None:
        try:
            return resources[key]
        except Exception:
            pass
    return None


def _apply_btn_style(btn, style_key, resources=None):
    """Safely apply a resource style to a button using WPF TryFindResource."""
    if not btn or not style_key:
        return
    try:
        if hasattr(btn, 'TryFindResource'):
            st = btn.TryFindResource(style_key)
            if st is not None:
                btn.Style = st
                return
    except Exception:
        pass
    try:
        if resources is not None:
            if hasattr(resources, 'Contains') and resources.Contains(style_key):
                btn.Style = resources[style_key]
                return
            elif hasattr(resources, '__contains__') and style_key in resources:
                btn.Style = resources[style_key]
                return
    except Exception:
        pass


# ─── Status helpers shared with embedded widgets ───────────────────────────────

def apply_server_status(status, indicator, label, btn, resources=None,
                        start_style='T3.Button.Secondary', stop_style='T3.Button.Danger'):
    """
    Update server status widgets from an MCPService.server_status() dict.
    All widget args may be None (skipped gracefully).

    Start / Stop use `start_style` / `stop_style` (Secondary / Danger by default).
    """
    if not status:
        status = {}
    if status.get('error'):
        color, text = 'T3.Danger.Accent', 'Error: {}'.format(status['error'])
        btn_content, btn_style_key = 'Start Server', start_style
        enabled = True
    elif status.get('running') and status.get('foreign'):
        # Live and serving, but owned by another pyRevit engine in this Revit
        # session — its Python object is not callable from here, so Stop would
        # only throw. Say who owns it and what actually releases it.
        color       = 'T3.Success.Accent'
        text        = ('Running on port {} — started by another pyRevit engine; '
                       'restart Revit to stop it').format(status.get('port', 48884))
        btn_content = 'Stop Server'
        btn_style_key = stop_style
        enabled     = False
    elif status.get('running'):
        color       = 'T3.Success.Accent'
        text        = 'Running on port {}'.format(status.get('port', 48884))
        btn_content = 'Stop Server'
        btn_style_key = stop_style
        enabled     = True
    else:
        color, text = 'T3.TextMuted', 'Stopped'
        btn_content, btn_style_key = 'Start Server', start_style
        enabled = True

    if indicator:
        b = _brush(color, indicator, resources)
        if b is not None:
            indicator.Background = b
    if label:
        label.Text = text
    if btn:
        btn.Content   = btn_content
        btn.IsEnabled = enabled
        _apply_btn_style(btn, btn_style_key, resources)


def apply_watcher_status(status, indicator, label, btn, resources=None,
                         start_style='T3.Button.Secondary', stop_style='T3.Button.Danger'):
    """
    Update watcher status widgets from an MCPService.watcher_status() dict.
    """
    if not status:
        status = {}
    if not HAS_SERVICE or status.get('error'):
        err = status.get('error', 'Service unavailable') if status else 'Service unavailable'
        if indicator:
            b = _brush('T3.TextDisabled', indicator, resources)
            if b is not None:
                indicator.Background = b
        if label:
            label.Text = err
        if btn:
            btn.IsEnabled = False
        return

    if status.get('running'):
        color = 'T3.Success.Accent'
        text  = 'Running — watching task.json'
        btn_content, btn_style_key = 'Stop Watcher', stop_style
    else:
        color = 'T3.TextMuted'
        text  = 'Stopped'
        btn_content, btn_style_key = 'Start Watcher', start_style

    if indicator:
        b = _brush(color, indicator, resources)
        if b is not None:
            indicator.Background = b
    if label:
        label.Text = text
    if btn:
        btn.Content   = btn_content
        btn.IsEnabled = True
        _apply_btn_style(btn, btn_style_key, resources)


# ─── Dialog ────────────────────────────────────────────────────────────────────

class MCPControlWindow(T3WPFWindow):
    """
    MCP Control dialog — thin UI layer over MCPService.
    """

    def __init__(self):
        T3WPFWindow.__init__(self, _XAML)

        # Last known state of each step.
        self._server_state  = {}
        self._server_error  = None     # last Start/Stop failure, shown in step 1
        self._active_doc_ok = False
        self._auto_start    = True

        # Tabs (chips are wired from the XAML: Checked="tab_chip_checked")
        self._tab_control = self.FindName('tab_control')

        # Step 1 · server
        self.toggle_btn        = self.FindName('toggle_btn')
        self.status_indicator  = self.FindName('status_indicator')
        self.status_label      = self.FindName('status_label')
        self._server_hint      = self.FindName('server_hint_label')
        if self.toggle_btn:
            self.toggle_btn.Click += self._on_toggle

        # Step 2 · AI apps — one row per client key, plus "Connect All".
        # Widget names follow <key>_cfg_* so a client added to
        # MCPService.AI_CLIENTS only needs its row in the XAML.
        self._client_labels  = dict(CLIENTS)
        self._client_widgets = {}
        # Strong refs to the per-client closures: PythonNet wraps each one in a
        # .NET delegate, and a closure kept alive only by the event can be
        # collected — the button then silently stops responding.
        self._client_handlers = []
        for key in CLIENT_KEYS:
            btn = self.FindName('configure_{}_btn'.format(key))
            self._client_widgets[key] = {
                'row':       self.FindName('{}_row'.format(key)),
                'indicator': self.FindName('{}_cfg_indicator'.format(key)),
                'label':     self.FindName('{}_cfg_label'.format(key)),
                'status':    self.FindName('{}_cfg_status'.format(key)),
                'button':    btn,
                'tooltip':   btn.ToolTip if btn else None,
            }
            if btn:
                handler = self._make_configure_handler(key)
                self._client_handlers.append(handler)
                btn.Click += handler

        self._installed = set(CLIENT_KEYS)     # MCPService.scan_clients(), every tick
        self._not_found_label = self.FindName('not_found_label')
        self._apps_empty      = self.FindName('apps_empty')
        self._configure_all_label = self.FindName('configure_all_label')
        # Kept on self: _refresh_clients() enables/disables it per app.
        self._configure_all_btn   = self.FindName('configure_all_btn')
        if self._configure_all_btn:
            self._configure_all_btn.Click += self._on_configure_all

        # Command line (Revit only) — the CLI skill of each app that can run commands
        self._cli_panel  = self.FindName('cli_panel')
        self._cli_status = self.FindName('cli_status_label')
        self._cli_widgets = {}
        for key in CLI_KEYS:
            row = dict((part, self.FindName('cli_{}_{}'.format(key, part)))
                       for part in ('row', 'label', 'btn', 'remove_btn'))
            self._cli_widgets[key] = row
            for part, remove in (('btn', False), ('remove_btn', True)):
                if row[part] is not None:
                    handler = self._make_cli_handler(key, remove)
                    self._client_handlers.append(handler)
                    row[part].Click += handler

        self._mode_hint = self.FindName('mode_hint')
        self._mode_loading = False
        self._mode_buttons = {}
        for mode in MODE_HINTS:
            rb = self.FindName('mode_{}'.format(mode))
            if rb is not None:
                self._mode_buttons[mode] = rb
                rb.Checked += self._on_mode_checked

        # Step 3 · active model (read-only status)
        self._doc_indicator = self.FindName('active_doc_indicator')
        self._doc_label     = self.FindName('active_doc_label')

        self.config_box          = self.FindName('config_box')
        self.copy_btn            = self.FindName('copy_btn')
        self._copy_status        = self.FindName('copy_status_label')
        self._snippet_format_cb  = self.FindName('snippet_format_cb')
        if self.copy_btn:
            self.copy_btn.Click += self._on_copy
        if self._snippet_format_cb:
            self._snippet_format_cb.SelectionChanged += self._on_snippet_format_changed
        self._manual_body = self.FindName('manual_body')
        self._manual_btn  = self.FindName('manual_toggle_btn')
        if self._manual_btn:
            self._manual_btn.Click += self._on_manual_toggle

        # Settings tab · Python for the bridge
        self._py_dot   = self.FindName('python_indicator')
        self._py_label = self.FindName('python_status_label')

        # Advanced tab · server
        self._auto_start_toggle = self.FindName('auto_start_toggle')
        self.port_tb            = self.FindName('port_tb')
        self._port_hint         = self.FindName('port_hint_label')
        self._port_hint_default = self._port_hint.Text if self._port_hint else ''
        if self._auto_start_toggle:
            self._auto_start_toggle.Click += self._on_auto_start_toggle
        if self.port_tb:
            self.port_tb.TextChanged += self._on_port_changed

        # Advanced tab · security (core/mcp_policy.py)
        self._read_only_toggle   = self.FindName('read_only_toggle')
        self._confirm_toggle     = self.FindName('confirm_destructive_toggle')
        self._code_exec_toggle   = self.FindName('code_exec_toggle')
        self._code_ask_toggle    = self.FindName('code_ask_toggle')
        self._code_exec_hint     = self.FindName('code_exec_hint_label')
        self._toolset_cb         = self.FindName('toolset_cb')
        self._toolset_hint       = self.FindName('toolset_hint_label')
        self._toolset_loading    = False
        if self._read_only_toggle:
            self._read_only_toggle.Click += self._on_read_only_toggle
        if self._confirm_toggle:
            self._confirm_toggle.Click += self._on_confirm_toggle
        if self._code_exec_toggle:
            self._code_exec_toggle.Click += self._on_code_exec_toggle
        if self._code_ask_toggle:
            self._code_ask_toggle.Click += self._on_code_ask_toggle
        if self._toolset_cb:
            self._toolset_cb.SelectionChanged += self._on_toolset_changed

        # Advanced tab · file watcher
        self._watcher_indicator = self.FindName('watcher_indicator')
        self._watcher_label     = self.FindName('watcher_label')
        self._watcher_btn       = self.FindName('watcher_toggle_btn')
        self._dir_label         = self.FindName('data_dir_label')
        open_dir_btn            = self.FindName('open_dir_btn')
        if self._watcher_btn:
            self._watcher_btn.Click += self._on_watcher_toggle
        if open_dir_btn:
            open_dir_btn.Click += self._on_open_dir

        # Advanced tab · teaching capture
        self._teaching_toggle    = self.FindName('teaching_toggle')
        self._teaching_indicator = self.FindName('teaching_indicator')
        self._teaching_label     = self.FindName('teaching_status_label')
        self._sandbox_label      = self.FindName('sandbox_label')
        mark_sandbox_btn         = self.FindName('mark_sandbox_btn')
        if self._teaching_toggle:
            self._teaching_toggle.Click += self._on_teaching_toggle
        if mark_sandbox_btn:
            mark_sandbox_btn.Click += self._on_mark_sandbox

        # Connect tab · one AI-app list for the app picked in app_cb: Revit
        # (t3lab-revit, Step 1 = the server) or an Autodesk app (Step 1 = its
        # add-in bridge). The pick is remembered (mcp_paths.json).
        self._app = 'revit'
        self._apps = [('revit', 'Revit', 't3lab-revit')]
        self._addin_installed = True
        self._addin_installable = False
        self._app_cb             = self.FindName('app_cb')
        self._revit_server_panel = self.FindName('revit_server_panel')
        self._addin_panel        = self.FindName('addin_panel')
        self._ask_panel          = self.FindName('ask_panel')
        self._addin_dot          = self.FindName('addin_indicator')
        self._addin_label        = self.FindName('addin_label')
        self._addin_hint         = self.FindName('addin_hint')
        if HAS_SERVICE:
            try:
                self._apps += list(MCPService.autodesk_apps())
            except Exception as ex:
                logger.debug('Autodesk app list: {}'.format(ex))
        try:
            from core import paths as _paths
            saved = _paths.load_settings().get(self._APP_KEY)
            if saved in [a[0] for a in self._apps]:
                self._app = saved
        except Exception:
            pass
        if self._app_cb is not None:
            for _key, app_label, server_name in self._apps:
                self._app_cb.Items.Add(u'{}  ·  {}'.format(app_label, server_name))
            self._app_cb.SelectedIndex = [a[0] for a in self._apps].index(self._app)
            self._app_cb.SelectionChanged += self._on_app_changed
        self._apply_app_panels()

        refresh_btn = self.FindName('refresh_btn')
        if refresh_btn:
            refresh_btn.Click += self._on_refresh

        # Windows Copilot (Revit only) — `bridge.py copilot windows` child process
        self._ms_panel         = self.FindName('ms_panel')
        self._ms_windows_dot   = self.FindName('ms_windows_indicator')
        self._ms_windows_label = self.FindName('ms_windows_label')
        self._ms_windows_btn   = self.FindName('ms_windows_btn')
        self._ms_job = None         # (BridgeJob, on_done, started)
        self._ms_timer = None
        if self._ms_windows_btn:
            self._ms_windows_btn.Click += self._on_ms_windows
        self._init_ms_rows()

        # Agents tab · turbo per document
        self.turbo_grid        = self.FindName('turbo_grid')
        self._turbo_empty      = self.FindName('turbo_empty')
        self._turbo_on_btn     = self.FindName('turbo_on_btn')
        self._turbo_remove_btn = self.FindName('turbo_remove_btn')
        self.tokens_grid          = self.FindName('tokens_grid')
        self._tokens_empty        = self.FindName('tokens_empty')
        self._tokens_status       = self.FindName('tokens_status')
        self._tokens_days = {}
        for days in (1, 7, 30):
            rb = self.FindName('tokens_{}'.format(days))
            if rb is not None:
                self._tokens_days[days] = rb
                rb.Checked += self._on_tokens_days
        self._agents_dot       = self.FindName('agents_status_dot')
        self._agents_status    = self.FindName('agents_status_label')
        if self._turbo_on_btn:
            self._turbo_on_btn.Click += self._on_turbo_on
        if self._turbo_remove_btn:
            self._turbo_remove_btn.Click += self._on_turbo_remove
        studio_btn = self.FindName('studio_btn')
        if studio_btn:
            studio_btn.Click += self._on_open_studio
        if self.turbo_grid:
            self.turbo_grid.SelectionChanged += self._on_turbo_selection

        self._init_port()
        self._refresh_python()
        self._refresh_all()

        # Live refresh while the window is open (stopped in _on_window_closed).
        self._live_ticks = 0
        self._live_timer = None
        if DispatcherTimer is not None:
            self._live_timer = DispatcherTimer()
            self._live_timer.Interval = TimeSpan.FromMilliseconds(LIVE_MS)
            self._live_timer.Tick += self._on_live_tick
            self._live_timer.Start()
        self.Closed += self._on_window_closed

    # ── Window chrome ──────────────────────────────────────────────────────────

    def minimize_button_clicked(self, sender, e):
        if WindowState is not None:
            self.WindowState = WindowState.Minimized

    def close_button_clicked(self, sender, e):
        self.Close()

    def tab_chip_checked(self, sender, e):
        if self._tab_control is None:
            return
        try:
            self._tab_control.SelectedIndex = int(str(sender.Tag))
        except Exception as ex:
            logger.debug('Tab switch failed: {}'.format(ex))
            return
        if self._configure_all_btn is not None and Visibility is not None:
            self._configure_all_btn.Visibility = (
                Visibility.Visible if self._tab_control.SelectedIndex == 0 else Visibility.Collapsed)
        if self._tab_control.SelectedIndex == 2:
            self._refresh_agents()
        elif self._tab_control.SelectedIndex == 3:
            self._refresh_tokens()

    # ── Small helpers ──────────────────────────────────────────────────────────

    def _set_dot(self, dot, key):
        if dot is None:
            return
        b = _brush(key, resources=self.Resources)
        if b is not None:
            dot.Background = b

    def _current_port(self):
        """Valid port typed in the box, or None to let the service decide."""
        try:
            port = int(self.port_tb.Text.strip()) if self.port_tb else None
        except Exception:
            return None
        # bridge.py only looks for Revit inside this range.
        if port is None or not (48884 <= port <= 48894):
            return None
        return port

    # ── Init helpers ───────────────────────────────────────────────────────────

    def _init_port(self):
        # No server_status() here: it probes the ports, and _refresh_server()
        # (next, in _refresh_all) writes the real port of a running server.
        if self.port_tb:
            self.port_tb.Text = str(DEFAULT_PORT)

    # ── Refresh ────────────────────────────────────────────────────────────────

    def _refresh_all(self):
        # Order matters: the step-1 hint reads the auto-start flag.
        for name, refresh in (('auto-start',  self._refresh_auto_start),
                              ('server',      self._refresh_server),
                              ('documents',   self._refresh_documents),
                              ('add-in',      self._refresh_addin),
                              ('AI clients',  self._refresh_clients),
                              ('CLI',         self._refresh_cli),
                              ('security',    self._refresh_security),
                              ('watcher',     self._refresh_watcher),
                              ('teaching',    self._refresh_teaching)):
            try:
                refresh()
            except Exception as ex:
                logger.debug('Error refreshing {}: {}'.format(name, ex))

    def _refresh_server(self):
        if not HAS_SERVICE:
            self._server_state = {'error': 'Service unavailable: ' + _SVC_ERR_MSG}
            self._set_dot(self.status_indicator, 'T3.TextDisabled')
            if self.status_label:
                self.status_label.Text = 'Service unavailable: ' + _SVC_ERR_MSG
            if self._server_hint:
                self._server_hint.Text = 'The MCP service failed to load — restart Revit and try again.'
            if self.toggle_btn:
                self.toggle_btn.IsEnabled = False
            return

        status = MCPService.server_status() or {}
        self._server_state = status
        apply_server_status(
            status,
            self.status_indicator,
            self.status_label,
            self.toggle_btn,
            self.Resources,
            start_style='T3.Button.Soft',
            stop_style='T3.Button.Soft',
        )

        running = bool(status.get('running'))
        if self._server_hint:
            tools = status.get('tools_count') or 0
            if self._server_error:
                hint = 'Could not change the server: {}'.format(self._server_error)
            elif running and tools:
                hint = '{} tools ready · keeps running after you close this window.'.format(tools)
            elif running:
                hint = 'Keeps running after you close this window.'
            elif self._auto_start:
                hint = 'Starts by itself when a model opens in Revit.'
            else:
                hint = 'Auto-start is off (Settings) — start it here each session.'
            self._server_hint.Text = hint

        # A running server has its port fixed: show the real one and lock the
        # box, so the snippet and every Connect write the port that answers.
        if self.port_tb:
            if running:
                self.port_tb.Text = str(status.get('port', 48884))
            self.port_tb.IsEnabled = not running
        self._refresh_snippet()

    def _refresh_documents(self):
        self._active_doc_ok = False
        if not self._doc_label:
            return
        if not HAS_SERVICE:
            self._set_dot(self._doc_indicator, 'T3.TextDisabled')
            self._doc_label.Text = 'Service unavailable'
            return

        docs, err = MCPService.list_open_documents()
        if err:
            self._set_dot(self._doc_indicator, 'T3.Danger.Accent')
            self._doc_label.Text = 'Error: {}'.format(err)
            return

        active_title = next((d['title'] for d in (docs or []) if d.get('is_active')), None)
        if active_title:
            self._active_doc_ok = True
            self._set_dot(self._doc_indicator, 'T3.Success.Accent')
            self._doc_label.Text = 'Active model: {}'.format(active_title)
        elif docs:
            self._set_dot(self._doc_indicator, 'T3.Warning.Accent')
            self._doc_label.Text = '{} model(s) open — none active'.format(len(docs))
        else:
            self._set_dot(self._doc_indicator, 'T3.TextDisabled')
            self._doc_label.Text = 'No model open — open one in Revit first'

    def _scan_clients(self):
        """Which AI apps are on this PC: hide the rest and name them in one line."""
        try:
            found = MCPService.scan_clients()
        except Exception as ex:
            logger.debug('AI app scan failed: {}'.format(ex))
            return
        self._installed = set(key for key, _label, ok in found if ok)
        missing = [label for _key, label, ok in found if not ok]
        for key, widgets in self._client_widgets.items():
            self._show(widgets.get('row'), key in self._installed)
        self._show(self._apps_empty, not self._installed)
        if self._not_found_label is not None:
            self._not_found_label.Text = (
                'Not on this PC: {}'.format(', '.join(missing)) if missing else '')
            self._show(self._not_found_label, bool(missing))

    @staticmethod
    def _show(element, show):
        if element is not None and Visibility is not None:
            element.Visibility = Visibility.Visible if show else Visibility.Collapsed

    def _refresh_clients(self):
        """Refresh the row of every AI app found on this PC."""
        if not HAS_SERVICE:
            for widgets in self._client_widgets.values():
                self._set_dot(widgets.get('indicator'), 'T3.TextDisabled')
                if widgets.get('status'):
                    widgets['status'].Text = 'Service unavailable'
                if widgets.get('button'):
                    widgets['button'].IsEnabled = False
            return

        self._scan_clients()
        revit = self._app == 'revit'
        _label, server_name = self._app_spec()
        for key, widgets in self._client_widgets.items():
            if key not in self._installed:
                continue
            try:
                status = (MCPService.client_status(key) if revit
                          else MCPService.client_status(key, server=self._app))
            except Exception as ex:
                status = {'error': str(ex)}
            self._apply_client_row(
                widgets, status, 'T3Lab' if revit else server_name,
                'Rewrite the T3Lab entry — use after changing the port' if revit
                else 'Download and install the newest {} add-in, then rewrite the {} entry'.format(
                    _label, server_name),
                enabled=revit or self._addin_installed or self._addin_installable)
        if self._configure_all_btn is not None:
            self._configure_all_btn.IsEnabled = bool(self._installed) and (
                revit or self._addin_installed or self._addin_installable)

    def _apply_client_row(self, widgets, status, entry, update_tip, enabled=True):
        """One AI app row from a client_status() dict: a warning line under the
        name when something is wrong, and on the right either "Connected" or
        the Connect / Update button."""
        path = status.get('path') or ''
        note, tone = '', 'T3.TextMuted'
        if status.get('error'):
            note, tone = 'Error: {}'.format(status['error']), 'T3.Danger.Text'
            btn_txt, tip = 'Connect', path
        elif status.get('configured') and status.get('problem'):
            # The entry is there but would not start: never green.
            note, tone = 'Not working · {}'.format(status['problem']), 'T3.Warning.Text'
            btn_txt = 'Update'
            tip = '{} entry in {}, but {}'.format(entry, path, status['problem'])
        elif status.get('configured'):
            btn_txt, tip = None, '{} entry found in {}'.format(entry, path)
        elif not status.get('file_exists'):
            btn_txt = 'Connect'
            tip = '{} does not exist yet — Connect creates it.'.format(path)
        else:
            btn_txt, tip = 'Connect', 'No {} entry in {}'.format(entry, path)

        connected = btn_txt is None
        self._set_dot(widgets.get('indicator'), 'T3.Success.Accent')
        self._show(widgets.get('indicator'), connected)
        if widgets.get('status'):
            widgets['status'].Text = 'Connected'
            widgets['status'].ToolTip = tip or None
            self._show(widgets['status'], connected)
        label = widgets.get('label')
        if label is not None:
            label.Text = note
            label.ToolTip = tip or None
            b = _brush(tone, resources=self.Resources)
            if b is not None:
                label.Foreground = b
            self._show(label, bool(note))
        btn = widgets.get('button')
        if btn:
            self._show(btn, not connected)
            btn.Content = btn_txt or 'Update'
            btn.IsEnabled = enabled
            btn.ToolTip = update_tip if btn_txt == 'Update' else widgets.get('tooltip')

    def _refresh_watcher(self):
        if not HAS_SERVICE:
            apply_watcher_status(None, self._watcher_indicator,
                                 self._watcher_label, self._watcher_btn, self.Resources)
            return
        status = MCPService.watcher_status()
        apply_watcher_status(
            status,
            self._watcher_indicator,
            self._watcher_label,
            self._watcher_btn,
            self.Resources,
            start_style='T3.Button.Soft',
            stop_style='T3.Button.Soft',
        )
        if self._dir_label:
            data_dir = status.get('data_dir') if status else None
            self._dir_label.Text = data_dir or MCPService.data_dir()

    # ── Server ─────────────────────────────────────────────────────────────────

    def _toggle_server(self):
        if not HAS_SERVICE:
            return
        new_state, err = MCPService.toggle_server(current_port=self._current_port())
        self._server_error = err
        if err:
            logger.error('MCP server toggle error: {}'.format(err))
        elif new_state == 'running':
            ok, ee_err = MCPService.ensure_external_event()
            if not ok:
                logger.error('MCP ExternalEvent init error: {}'.format(ee_err))
        # Documents come from the server, so refresh every step, not just 1.
        self._refresh_all()

    def _on_toggle(self, sender, e):
        self._toggle_server()

    def _on_refresh(self, sender, e):
        # A Start/Stop failure stays visible until the user asks for a fresh
        # look — from then on the live state speaks for itself.
        self._server_error = None
        self._refresh_all()

    def _refresh_auto_start(self):
        if not HAS_SERVICE:
            if self._auto_start_toggle is not None:
                self._auto_start_toggle.IsEnabled = False
            return
        self._auto_start = MCPService.auto_start_enabled()
        if self._auto_start_toggle is not None:
            self._auto_start_toggle.IsChecked = self._auto_start

    def _on_auto_start_toggle(self, sender, e):
        if not HAS_SERVICE or self._auto_start_toggle is None:
            return
        want = bool(self._auto_start_toggle.IsChecked)
        _state, err = MCPService.set_auto_start(want)
        if err:
            logger.error('Auto-start setting error: {}'.format(err))
        self._refresh_auto_start()
        self._refresh_server()

    # ── AI apps ────────────────────────────────────────────────────────────────

    def _make_configure_handler(self, key):
        """Per-client Click handler — `key` is captured for the closure."""
        def _handler(sender, e):
            self._configure_one(key)
        return _handler

    def _configure_one(self, key):
        if not HAS_SERVICE:
            return
        app_label, server_name = self._app_spec()
        ok, msg = MCPService.configure_client(key, port=self._current_port(),
                                              server=self._app, fresh_addin=True)
        self._refresh_addin()
        self._refresh_python()      # Connect may have unpacked one
        # Worded from the file as it is now, not from configure_client's ok alone.
        result = MCPService.connect_result(key, ok, msg, server=self._app)
        text = MCPService.connect_message([result], app_label, server_name)
        if result['ready']:
            logger.info('{} configured for {}: {}'.format(key, app_label, msg))
        else:
            logger.error('{} {}: {}'.format(key, app_label, text))
        if self._configure_all_label:
            self._configure_all_label.Text = text + self._addin_note()
        self._refresh_clients()

    def _on_configure_all(self, sender, e):
        if not HAS_SERVICE:
            return
        app_label, server_name = self._app_spec()
        mode = MCPService.connection_mode() if self._app == 'revit' else 'mcp'
        # CLI mode: an app that can run commands gets no MCP entry back.
        shell_apps = set(MCPService.CLI_MCP_KEY.values()) if mode == 'cli' else set()
        results = MCPService.configure_all_clients(port=self._current_port(),
                                                   server=self._app,
                                                   keys=sorted(self._installed - shell_apps))
        self._refresh_addin()
        self._refresh_python()
        for r in results:
            if not r['ready']:
                logger.error('{} configure: {}'.format(
                    r['label'], r['message'] if not r['ok'] else r['problem']))
        if self._configure_all_label:
            self._configure_all_label.Text = (
                MCPService.connect_message(results, app_label, server_name) + self._addin_note()
                if results else 'These apps use the CLI: see CLI or MCP below.')
        if mode != 'mcp':
            self._apply_mode(mode)
        self._refresh_clients()

    def _addin_note(self):
        """' <what Connect installed or updated>' for the status line, or ''."""
        if self._app == 'revit':
            return ''
        note = getattr(MCPService, 'last_addin_note', '') or ''
        return ' ' + note if note else ''

    # ── Command line (CLI) ─────────────────────────────────────────────────────

    def _refresh_cli(self):
        if not HAS_SERVICE or not self._cli_widgets:
            return
        mode = MCPService.connection_mode()
        self._mode_loading = True
        try:
            if mode in self._mode_buttons:
                self._mode_buttons[mode].IsChecked = True
        finally:
            self._mode_loading = False
        if self._mode_hint is not None:
            self._mode_hint.Text = MODE_HINTS[mode]
        try:
            last = last_connections()
        except Exception as ex:
            logger.debug('Last connections: {}'.format(ex))
            last = {}
        for row in MCPService.cli_apps(last):
            widgets = self._cli_widgets.get(row['key'])
            if widgets is None:
                continue
            self._show(widgets['row'], row['found'] or row['installed'])
            text, caption, tip = cli_row_view(row, mode, time.time())
            if widgets['label'] is not None:
                widgets['label'].Text = text
                widgets['label'].ToolTip = row['path']
            if widgets['btn'] is not None:
                self._show(widgets['btn'], bool(caption))
                widgets['btn'].Content = caption
                widgets['btn'].ToolTip = tip
            self._show(widgets['remove_btn'], row['installed'] and mode == 'hybrid')

    def _cli_say(self, text):
        if self._cli_status is not None:
            self._cli_status.Text = text

    def _on_mode_checked(self, sender, e):
        if not HAS_SERVICE or self._mode_loading:
            return
        mode = next((m for m, rb in self._mode_buttons.items() if rb.IsChecked), None)
        if mode is None or mode == MCPService.connection_mode():
            return
        self._apply_mode(mode)

    def _apply_mode(self, mode):
        try:
            done, failed = MCPService.set_connection_mode(mode, port=self._current_port())
        except Exception as ex:
            done, failed = [], [str(ex)]
        for line in failed:
            logger.error('Connection mode {}: {}'.format(mode, line))
        text = ('Set for {}. Restart these apps.'.format(', '.join(done)) if done
                else 'No app that can run commands is set.')
        if failed:
            text += ' Not done: {}.'.format('; '.join(f.rstrip('.') for f in failed))
        self._cli_say(text)
        self._refresh_clients()
        self._refresh_cli()

    def _make_cli_handler(self, key, remove):
        def _handler(sender, e):
            self._run_cli(key, remove)
        return _handler

    def _run_cli(self, key, remove):
        if not HAS_SERVICE:
            return
        ok, msg = MCPService.remove_cli(key) if remove else MCPService.setup_cli(key)
        if ok:
            MCPService.remember_cli_choice(key, remove)
        if not ok:
            logger.error('CLI {}: {}'.format(key, msg))
            self._cli_say('Nothing changed: {}.'.format(msg.rstrip('.')))
        elif remove:
            self._cli_say('The CLI skill was removed. This app uses MCP when it is connected.')
        else:
            self._cli_say('CLI is ready ({}). Start a new chat in the app.'.format(msg))
        self._refresh_cli()

    # ── Manual config snippet ──────────────────────────────────────────────────

    def _snippet_fmt(self):
        """'json' | 'toml' (Codex) | 'claude_code' from the format combo."""
        try:
            if self._snippet_format_cb is not None:
                return {1: 'toml', 2: 'claude_code'}.get(
                    self._snippet_format_cb.SelectedIndex, 'json')
        except Exception:
            pass
        return 'json'

    def _refresh_snippet(self):
        if not (HAS_SERVICE and self.config_box):
            return
        try:
            self.config_box.Text = MCPService.config_snippet(
                port=self._current_port(), fmt=self._snippet_fmt(), server=self._app)
        except Exception as ex:
            logger.error('Snippet error: {}'.format(ex))

    def _on_snippet_format_changed(self, sender, e):
        self._refresh_snippet()

    def _on_port_changed(self, sender, e):
        if self._port_hint:
            text = self.port_tb.Text.strip() if self.port_tb else ''
            self._port_hint.Text = (
                self._port_hint_default if self._current_port() is not None
                else '"{}" is not a valid port — enter a number from 48884 to 48894.'.format(text))
        self._refresh_snippet()

    def _on_copy(self, sender, e):
        try:
            from System.Windows import Clipboard
            text = self.config_box.Text if self.config_box else ''
            Clipboard.SetText(text)
            msg = ('Copied — run it in a terminal.' if self._snippet_fmt() == 'claude_code'
                   else 'Copied — paste it into the app\'s MCP config file, then restart the app.')
        except Exception as ex:
            logger.error('Clipboard error: {}'.format(ex))
            msg = 'Copy failed: {} — select the text and press Ctrl+C instead.'.format(ex)
        if self._copy_status:
            self._copy_status.Text = msg

    # ── App picker (Connect tab) ───────────────────────────────────────────────

    _APP_KEY = 'mcp_control_app'

    def _app_spec(self):
        """(label, server name) of the app picked in the Connect tab."""
        for key, app_label, server_name in self._apps:
            if key == self._app:
                return app_label, server_name
        return 'Revit', 't3lab-revit'

    def _apply_app_panels(self):
        """Revit: server step + ask step. Other apps: their add-in step."""
        try:
            revit = self._app == 'revit'
            for panel, show in ((self._revit_server_panel, revit),
                                (self._ask_panel, revit),
                                (self._cli_panel, revit),
                                (self._ms_panel, revit),
                                (self._addin_panel, not revit)):
                if panel is not None:
                    panel.Visibility = Visibility.Visible if show else Visibility.Collapsed
        except Exception as ex:
            logger.debug('App panels: {}'.format(ex))

    def _on_app_changed(self, sender, e):
        try:
            idx = self._app_cb.SelectedIndex
            if not (0 <= idx < len(self._apps)):
                return
            self._app = self._apps[idx][0]
            try:
                from core import paths as _paths
                _paths.set_setting(self._APP_KEY, self._app)
            except Exception:
                pass
            if self._configure_all_label:
                self._configure_all_label.Text = ''
            self._apply_app_panels()
            self._refresh_addin()
            self._refresh_clients()
            self._refresh_snippet()
        except Exception as ex:
            logger.error('App switch failed: {}'.format(ex))

    def _refresh_addin(self):
        """Step 1 of an Autodesk app: is its add-in bridge on this machine?"""
        if self._app == 'revit':
            self._addin_installed = True
            self._addin_installable = False
            return
        if not HAS_SERVICE:
            self._addin_installable = False
            self._addin_installed = False
            return
        app_label, _server = self._app_spec()
        bridge = MCPService.app_bridge_status(self._app)
        self._addin_installed = bool(bridge.get('installed'))
        self._addin_installable = bool(bridge.get('installable'))
        years = bridge.get('years') or []
        found = ('Found on this PC: {} {}.'.format(app_label, ', '.join(str(y) for y in years))
                 if years else 'No supported {} found on this PC.'.format(app_label))
        if self._addin_installed:
            self._set_dot(self._addin_dot, 'T3.Success.Accent')
            label = '{} add-in installed'.format(app_label)
            hint = '{} Update below downloads and installs the newest add-in. {}'.format(
                found, bridge.get('path') or '')
        elif self._addin_installable:
            self._set_dot(self._addin_dot, 'T3.Warning.Accent')
            label = '{} add-in not installed yet'.format(app_label)
            hint = '{} Connect below downloads and installs it ({}).'.format(
                found, bridge.get('hint') or '')
        else:
            self._set_dot(self._addin_dot, 'T3.Warning.Accent')
            label = 'No T3Lab add-in for {} yet'.format(app_label)
            hint = '{} Connect cannot install it; Connect stays off.'.format(found)
        if self._addin_label:
            self._addin_label.Text = label
        if self._addin_hint:
            self._addin_hint.Text = hint

    # ── File watcher ───────────────────────────────────────────────────────────

    def _on_watcher_toggle(self, sender, e):
        if not HAS_SERVICE:
            return
        new_state, err = MCPService.toggle_watcher()
        if err:
            logger.error('File watcher toggle error: {}'.format(err))
        else:
            logger.info('File watcher: {}'.format(new_state))
        self._refresh_watcher()

    def _on_open_dir(self, sender, e):
        if not HAS_SERVICE:
            return
        ok, err = MCPService.open_data_dir()
        if not ok:
            logger.error('Could not open data dir: {}'.format(err))

    # ── Security ───────────────────────────────────────────────────────────────

    _CODE_HINTS = {
        'off':   'Off: AI apps do not see the code tool at all.',
        'ask':   'Revit shows the code and asks before each run.',
        'allow': ('Runs at once, with no dialog in Revit. Any connected AI app can '
                  'change the model through code; tick "Ask" again to review each run.'),
    }

    # ComboBox item order in MCPControl.xaml (toolset_cb).
    _TOOLSETS = ('full', 'standard', 'documentation')
    _TOOLSET_HINTS = {
        'full':          'Every T3Lab tool. Applies from the next tool call.',
        'standard':      'Hides the teaching and training tools. Applies from the next tool call.',
        'documentation': ('Read tools plus views, sheets, annotation, schedules, revisions '
                          'and export. AI apps cannot model or delete elements.'),
    }

    def _refresh_security(self):
        toggles = (self._read_only_toggle, self._confirm_toggle,
                   self._code_exec_toggle, self._code_ask_toggle,
                   self._toolset_cb)
        if not HAS_SERVICE:
            for t in toggles:
                if t is not None:
                    t.IsEnabled = False
            return
        policy = MCPService.mcp_policy()
        if self._read_only_toggle is not None:
            self._read_only_toggle.IsChecked = bool(policy.get('read_only'))
        if self._confirm_toggle is not None:
            self._confirm_toggle.IsChecked = bool(policy.get('confirm_destructive'))
        mode = policy.get('code_execution') or 'ask'
        if self._code_exec_toggle is not None:
            self._code_exec_toggle.IsChecked = mode != 'off'
        if self._code_ask_toggle is not None:
            self._code_ask_toggle.IsChecked = mode != 'allow'
            self._code_ask_toggle.IsEnabled = mode != 'off'
        if self._code_exec_hint is not None:
            self._code_exec_hint.Text = self._CODE_HINTS.get(mode, '')
        toolset = policy.get('toolset') or 'full'
        if self._toolset_cb is not None and toolset in self._TOOLSETS:
            # Setting SelectedIndex raises SelectionChanged: not a user choice.
            self._toolset_loading = True
            try:
                self._toolset_cb.SelectedIndex = self._TOOLSETS.index(toolset)
            finally:
                self._toolset_loading = False
        if self._toolset_hint is not None:
            self._toolset_hint.Text = self._TOOLSET_HINTS.get(toolset, '')

    def _save_security(self, **fields):
        if not HAS_SERVICE:
            return
        _policy, err = MCPService.set_mcp_policy(**fields)
        if err:
            logger.error('Security setting error: {}'.format(err))
        self._refresh_security()

    def _on_read_only_toggle(self, sender, e):
        self._save_security(read_only=bool(self._read_only_toggle.IsChecked))

    def _on_confirm_toggle(self, sender, e):
        self._save_security(confirm_destructive=bool(self._confirm_toggle.IsChecked))

    def _on_code_exec_toggle(self, sender, e):
        if not bool(self._code_exec_toggle.IsChecked):
            self._save_security(code_execution='off')
            return
        # Turning it back on means "ask"; an "allow" set by hand is kept.
        current = MCPService.mcp_policy().get('code_execution') if HAS_SERVICE else 'ask'
        self._save_security(code_execution='allow' if current == 'allow' else 'ask')

    def _on_code_ask_toggle(self, sender, e):
        # Unticked = "allow": AI code runs with no confirmation dialog.
        self._save_security(code_execution='ask' if bool(self._code_ask_toggle.IsChecked)
                            else 'allow')

    def _on_toolset_changed(self, sender, e):
        if self._toolset_loading or self._toolset_cb is None:
            return
        index = self._toolset_cb.SelectedIndex
        if 0 <= index < len(self._TOOLSETS):
            self._save_security(toolset=self._TOOLSETS[index])

    # ── Teaching capture ────────────────────────────────────────────────────────

    def _refresh_teaching(self):
        if not HAS_SERVICE or self._teaching_label is None:
            return
        try:
            status = MCPService.teaching_status()
        except Exception as ex:
            status = {'enabled': False, 'error': str(ex)}
        enabled = bool(status.get('enabled'))
        if self._teaching_toggle is not None:
            self._teaching_toggle.IsChecked = enabled
        self._set_dot(self._teaching_indicator,
                      'T3.Success.Accent' if enabled else 'T3.TextDisabled')
        recorded = status.get('sessions_recorded', 0)
        if status.get('error'):
            self._teaching_label.Text = 'Teaching capture unavailable'
        elif enabled:
            self._teaching_label.Text = (
                'Recording MCP sessions — {} captured'.format(recorded))
        else:
            self._teaching_label.Text = 'Teaching capture off'
        if self._sandbox_label is not None:
            sb = status.get('sandbox')
            self._sandbox_label.Text = sb or 'None — mark a scratch model'

    def _on_teaching_toggle(self, sender, e):
        if not HAS_SERVICE:
            return
        want = bool(self._teaching_toggle.IsChecked) \
            if self._teaching_toggle is not None else False
        _new, err = MCPService.set_teaching_mode(want)
        if err:
            logger.error('Teaching mode error: {}'.format(err))
        self._refresh_teaching()
        if err and self._teaching_label is not None:
            self._teaching_label.Text = 'Not changed: {}'.format(err)

    def _on_mark_sandbox(self, sender, e):
        if not HAS_SERVICE:
            return
        info, err = MCPService.mark_active_document_as_sandbox()
        if err:
            logger.error('Mark sandbox error: {}'.format(err))
        else:
            logger.info('Sandbox document set: {}'.format(
                info.get('title') if info else ''))
        self._refresh_teaching()
        if err and self._sandbox_label is not None:
            self._sandbox_label.Text = 'Not changed: {}'.format(err)

    # ── Manual config (Other AI apps) ────────────────────────────────────────

    def _on_manual_toggle(self, sender, e):
        if self._manual_body is None or Visibility is None:
            return
        show = self._manual_body.Visibility != Visibility.Visible
        self._show(self._manual_body, show)
        if self._manual_btn is not None:
            self._manual_btn.Content = 'Hide' if show else 'Show'

    # ── Settings · Python for the bridge ─────────────────────────────────────

    def _refresh_python(self):
        """Dot + words of the Python row."""
        info = {}
        if HAS_SERVICE:
            try:
                info = MCPService.python_status()
            except Exception as ex:
                logger.debug('Python status: {}'.format(ex))
        state = info.get('state')
        tone = 'T3.Danger.Accent'
        if state in ('ok', 'private'):
            text = 'Python {}'.format(info['version'])
            if state == 'private':
                text = u"{} · T3Lab's own copy".format(text)
            tone = 'T3.Success.Accent'
            if info['version'].startswith('2.'):
                text, tone = '{} found. AI apps need Python 3.'.format(text), 'T3.Danger.Accent'
        elif state == 'missing' and info['download']:
            text = 'Not found. T3Lab downloads its own copy when you click Connect or Connect all'
            text += (', or at Revit start for an AI app not connected yet.'
                     if info['at_start'] else '.')
            tone = 'T3.Warning.Accent'
        elif state == 'missing':
            text = ('Not found. The download is turned off (auto_install_python in mcp_paths.json): '
                    'install Python 3 by hand.')
        elif state == 'broken':
            text = 'Python was found but did not run. Hover for its path.'
        else:
            text, tone = 'Python check unavailable', 'T3.TextDisabled'
        self._set_dot(self._py_dot, tone)
        if self._py_label is not None:
            self._py_label.Text = text
            self._py_label.ToolTip = info.get('path') or None

    # ── Live refresh ──────────────────────────────────────────────────────────

    def _on_live_tick(self, sender, e):
        """Re-read the state while the window is open; the slow probes only
        every LIVE_SLOW ticks. Skipped while the Windows Copilot job runs."""
        if self._ms_job is not None:
            return
        self._live_ticks += 1
        try:
            if self._live_ticks % LIVE_SLOW == 0:
                self._refresh_server()
                self._refresh_documents()
                self._refresh_watcher()
                self._refresh_teaching()
                self._refresh_cli()
                if self._tab_control is not None and self._tab_control.SelectedIndex == 3:
                    self._refresh_tokens()
            if self._app != 'revit':
                self._refresh_addin()
            self._refresh_clients()
        except Exception as ex:
            logger.debug('Live refresh failed: {}'.format(ex))

    # ── Agents · turbo per document ───────────────────────────────────────────

    def _agents_say(self, text, tone='T3.TextMuted'):
        """Tab status line: dot + words, never colour alone."""
        self._set_dot(self._agents_dot, tone)
        if self._agents_status is not None:
            self._agents_status.Text = text

    def _on_open_studio(self, sender, e):
        if agent_settings is None:
            self._refresh_agents()              # says why
            return
        try:
            agent_settings.open_studio()
        except Exception as ex:
            self._agents_say('Agent Studio did not start: {} — click Connect on the first '
                             'tab, then try again.'.format(ex), 'T3.Danger.Accent')
            return
        self._agents_say('Agent Studio opens in its own window. Close this window so the '
                         'agents can use Revit.', 'T3.Success.Accent')

    @staticmethod
    def _selected_rows(grid):
        try:
            return [item for item in grid.SelectedItems] if grid is not None else []
        except Exception:
            return []

    def _on_tokens_days(self, sender, e):
        self._refresh_tokens()

    def _refresh_tokens(self):
        if self.tokens_grid is None:
            return
        days = next((d for d, rb in self._tokens_days.items() if rb.IsChecked), 1)
        try:
            from core import token_log
            data = token_log.summary(days)
        except Exception as ex:
            logger.error('Token log: {}'.format(ex))
            if self._tokens_status is not None:
                self._tokens_status.Text = 'Cannot read the token log: {}.'.format(ex)
            return
        set_items_source(self.tokens_grid, [TokenRow(r) for r in data['rows']])
        if self._tokens_empty is not None and Visibility is not None:
            self._tokens_empty.Visibility = (Visibility.Collapsed if data['rows']
                                             else Visibility.Visible)
        if self._tokens_status is not None:
            self._tokens_status.Text = tokens_line(data)

    def _refresh_agents(self):
        if agent_settings is None:
            for btn in (self._turbo_on_btn, self._turbo_remove_btn):
                if btn is not None:
                    btn.IsEnabled = False
            self._agents_say('Agent settings unavailable: {} — restart Revit and try again.'.format(
                _AGENT_ERR_MSG), 'T3.Danger.Accent')
            return
        turbo = [TurboRow(e) for e in agent_settings.list_turbo_docs()]
        set_items_source(self.turbo_grid, turbo)
        self._show(self._turbo_empty, not turbo)
        self._on_turbo_selection(None, None)

    def _on_turbo_selection(self, sender, e):
        if self._turbo_remove_btn is not None:
            self._turbo_remove_btn.IsEnabled = bool(self._selected_rows(self.turbo_grid))

    def _active_doc_title(self):
        """Title of the active Revit document, or None."""
        if HAS_SERVICE:
            try:
                docs, _err = MCPService.list_open_documents()
            except Exception:
                docs = None
            title = next((d.get('title') for d in (docs or []) if d.get('is_active')), None)
            if title:
                return title
        try:
            from pyrevit import HOST_APP
            doc = HOST_APP.doc
            return doc.Title if doc is not None else None
        except Exception as ex:
            logger.debug('HOST_APP.doc unavailable: {}'.format(ex))
            return None

    def _on_turbo_on(self, sender, e):
        if agent_settings is None:
            return
        title = self._active_doc_title()
        if not title:
            self._agents_say('No active model — open the model in Revit, then click Turbo on again.',
                             'T3.Warning.Accent')
            return
        try:
            entry = agent_settings.turbo_on(agent_settings.title_glob(title),
                                           hours=agent_settings.UI_TURBO_HOURS)
        except Exception as ex:
            logger.error('Turbo on failed: {}'.format(ex))
            self._agents_say('Could not turn turbo on for "{}": {} — check that {} is writable.'.format(
                title, ex, agent_settings.data_dir()), 'T3.Danger.Accent')
            return
        self._refresh_agents()
        self._agents_say('Turbo on for "{}" — all agents, until {}. Remove it here when you are done.'
                         .format(entry['glob'], agent_settings.expires_text(entry['expires_at'])),
                         'T3.Success.Accent')

    def _on_turbo_remove(self, sender, e):
        rows = self._selected_rows(self.turbo_grid)
        if agent_settings is None or not rows:
            return
        try:
            removed = agent_settings.turbo_off([row.glob for row in rows])
        except Exception as ex:
            logger.error('Turbo off failed: {}'.format(ex))
            self._agents_say('Could not remove turbo: {} — check that {} is writable.'.format(
                ex, agent_settings.data_dir()), 'T3.Danger.Accent')
            return
        self._refresh_agents()
        self._agents_say('Turbo off for {} document{}.'.format(removed, '' if removed == 1 else 's'),
                         'T3.Success.Accent')

    # ── Windows Copilot ───────────────────────────────────────────────────────

    def _ms_say(self, text, tone):
        self._set_dot(self._ms_windows_dot, tone)
        if self._ms_windows_label is not None:
            self._ms_windows_label.Text = text

    def _init_ms_rows(self):
        if agent_settings is None:
            return
        try:
            if agent_settings.windows_copilot_registered():
                self._ms_say('Registered earlier. Register again after a T3Lab update.',
                             'T3.Success.Accent')
        except Exception as ex:
            logger.debug('Windows Copilot row: {}'.format(ex))

    def _ms_start(self, args, on_done):
        """Run `bridge.py <args>`; on_done((code, payload) or None) on the UI thread."""
        try:
            job = agent_settings.start_bridge(args)
        except Exception as ex:
            on_done((1, {'error': 'Could not start the bridge: {} — check that Python 3 is '
                                  'installed (Settings > Python).'.format(ex)}))
            return
        self._ms_job = (job, on_done, time.time())
        if self._ms_windows_btn is not None:
            self._ms_windows_btn.IsEnabled = False
        if DispatcherTimer is None:
            self._on_ms_tick(None, None, wait=True)
            return
        if self._ms_timer is None:
            self._ms_timer = DispatcherTimer()
            self._ms_timer.Interval = TimeSpan.FromMilliseconds(JOB_POLL_MS)
            self._ms_timer.Tick += self._on_ms_tick
        self._ms_timer.Start()

    def _on_ms_tick(self, sender, e, wait=False):
        if self._ms_job is None:
            if self._ms_timer is not None:
                self._ms_timer.Stop()
            return
        job, on_done, started = self._ms_job
        result = job.wait(90) if wait else job.poll()
        if result is None and not wait and time.time() - started < 90:
            return
        if self._ms_timer is not None:
            self._ms_timer.Stop()
        self._ms_job = None
        if self._ms_windows_btn is not None:
            self._ms_windows_btn.IsEnabled = True
        on_done(result)

    @staticmethod
    def _ms_error(result, fallback):
        if result is None:
            return 'The bridge did not answer in 90 s — try again.'
        payload = result[1]
        if isinstance(payload, dict):
            return payload.get('error') or payload.get('odr') or fallback
        return u'{}'.format(payload or fallback)[-300:]

    def _on_ms_windows(self, sender, e):
        if agent_settings is None or self._ms_job is not None:
            return
        self._ms_say('Registering with Windows...', 'T3.Progress.Fill')

        def done(result):
            payload = result[1] if result else None
            if result and result[0] == 0 and isinstance(payload, dict) and payload.get('ok'):
                self._ms_say('Registered ({} tools). Open Copilot on Windows and ask about '
                             'the open model.'.format(payload.get('tools')), 'T3.Success.Accent')
            else:
                self._ms_say('Not registered: {}'.format(
                    self._ms_error(result, 'odr.exe failed.')), 'T3.Danger.Accent')
        port = self._current_port() or DEFAULT_PORT
        self._ms_start(['copilot', 'windows', 'register', '--port={}'.format(port)], done)

    def _on_window_closed(self, sender, e):
        if self._live_timer is not None:
            self._live_timer.Stop()
        if self._ms_timer is not None:      # the bridge child finishes on its own
            self._ms_timer.Stop()


def show_mcp_control_dialog():
    """Show the MCP Control dialog."""
    MCPControlWindow().ShowDialog()
