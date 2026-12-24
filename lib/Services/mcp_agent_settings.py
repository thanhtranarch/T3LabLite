# -*- coding: utf-8 -*-
"""
Owner-side agent settings for MCP Control > Agents: turbo per document
(core/turbo.py reads the same file) and Windows Copilot (`bridge.py copilot
windows`). Lite has no bridge approvals: a call that needs consent is asked in
Revit (core/mcp_policy.py). Files in %APPDATA%\\T3LabAI\\.

Pure Python, CPython 3 + IronPython 2.7, no Revit imports.
Test: python lite_guard/test_mcp_agent_settings.py
"""
from __future__ import unicode_literals

import io
import json
import os
import sys
import time
import uuid

from core import jsonsafe
from Snippets._compat import replace_file

TURBO_DOCS_FILE = 'turbo_docs.json'     # = core/turbo.py DOCS_FILE
# Agent the bridge would otherwise read from Revit's environment.
_CHILD_ENV_DROP = ('PYTHONPATH', 'PYTHONHOME', 'T3LAB_AGENT', 'T3LAB_TIER')
_CREATE_NO_WINDOW = 0x08000000
# The MCP Control button expires turbo so a forgotten file does not stay in turbo
# (covers an overnight run).
UI_TURBO_HOURS = 24


def data_dir():
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.path.join(base, 'T3LabAI')


def _now(now):
    return time.time() if now is None else now


def _read_json(path):
    try:
        with io.open(path, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return None


def _write_json_atomic(path, data):
    """Unique tmp + replace: readers (bridge, Revit main thread) never see half a file."""
    folder = os.path.dirname(path)
    if not os.path.isdir(folder):
        os.makedirs(folder)
    tmp = '{}.{}.tmp'.format(path, uuid.uuid4().hex[:16])
    text = jsonsafe.dumps(data, indent=2)
    try:
        with io.open(tmp, 'wb') as f:
            f.write(text.encode('utf-8'))
        replace_file(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


# ─── Turbo per document ──────────────────────────────────────────────────────

def _turbo_path():
    return os.path.join(data_dir(), TURBO_DOCS_FILE)


def _turbo_entries():
    data = _read_json(_turbo_path())
    entries = data.get('docs') if isinstance(data, dict) else None
    return [e for e in (entries or []) if isinstance(e, dict) and e.get('glob')]


def _unexpired(entries, now):
    return [e for e in entries if not e.get('expires_at') or e['expires_at'] > now]


def list_turbo_docs(now=None):
    """Unexpired entries {glob, agents, expires_at, set_at, set_by}."""
    return _unexpired(_turbo_entries(), _now(now))


def title_glob(title):
    """Glob matching exactly this document title ([, *, ? escaped for fnmatch)."""
    out = []
    for ch in (title or '').strip():
        out.append('[{}]'.format(ch) if ch in '[*?' else ch)
    return ''.join(out)


def turbo_on(glob, agents=None, hours=None, now=None):
    """Add or replace the entry for `glob`; agents None = all ('*'). Returns the entry."""
    glob = (glob or '').strip()
    if not glob:
        raise ValueError('A document pattern is required.')
    now = _now(now)
    agents = [a.strip().lower() for a in (agents or []) if a and a.strip()] or ['*']
    entry = {'glob': glob, 'agents': agents,
             'expires_at': now + float(hours) * 3600 if hours else None,
             'set_at': now,
             'set_by': os.environ.get('USERNAME') or os.environ.get('USER') or ''}
    entries = [e for e in _unexpired(_turbo_entries(), now) if e['glob'] != glob]
    _write_json_atomic(_turbo_path(), {'docs': entries + [entry]})
    return entry


def turbo_off(glob=None, now=None):
    """Remove `glob` (a string or a list of them); None = every entry. Returns the count removed."""
    entries = _unexpired(_turbo_entries(), _now(now))
    if glob is None:
        keep = []
    else:
        globs = [glob] if not isinstance(glob, (list, tuple, set)) else list(glob)
        keep = [e for e in entries if e['glob'] not in globs]
    _write_json_atomic(_turbo_path(), {'docs': keep})
    return len(entries) - len(keep)


# ─── Bridge CLI ──────────────────────────────────────────────────────────────

def _parse_output(text):
    text = (text or '').strip()
    try:
        return json.loads(text)
    except ValueError:
        return text


def _read_text(path):
    try:
        with io.open(path, encoding='utf-8', errors='replace') as f:
            return f.read()
    except Exception:
        return ''


class BridgeJob(object):
    """One `python bridge.py <args>` run. Output goes to temp files, not pipes, so the
    child never blocks on a full pipe when nobody polls (window closed mid-run)."""

    def __init__(self, args, python=None, bridge=None):
        import subprocess
        import tempfile
        if python is None or bridge is None:
            from Services import mcp_service
            python = python or mcp_service._find_python_executable()
            bridge = bridge or mcp_service._get_bridge_path()
        env = dict((k, v) for k, v in os.environ.items() if k not in _CHILD_ENV_DROP)
        env['PYTHONIOENCODING'] = 'utf-8'
        fd_out, self._out = tempfile.mkstemp(prefix='t3lab_bridge_', suffix='.out')
        fd_err, self._err = tempfile.mkstemp(prefix='t3lab_bridge_', suffix='.err')
        kwargs = {}
        if os.name == 'nt':
            kwargs['creationflags'] = _CREATE_NO_WINDOW
        try:
            with os.fdopen(fd_out, 'wb') as out, os.fdopen(fd_err, 'wb') as err:
                self._proc = subprocess.Popen([python, bridge] + [str(a) for a in args],
                                              stdout=out, stderr=err, env=env, **kwargs)
        except Exception:
            self._cleanup()
            raise
        self._result = None

    def _cleanup(self):
        for path in (self._out, self._err):
            try:
                os.remove(path)
            except OSError:
                pass

    def poll(self):
        """None while running, else (exit_code, parsed JSON or text)."""
        if self._result is None:
            code = self._proc.poll()
            if code is None:
                return None
            out = _read_text(self._out)
            self._result = (code, _parse_output(out if out.strip() else _read_text(self._err)))
            self._cleanup()
        return self._result

    def wait(self, timeout=None):
        """poll() until done; None if still running after `timeout` seconds (child keeps running)."""
        deadline = None if timeout is None else time.time() + timeout
        while True:
            result = self.poll()
            if result is not None or (deadline is not None and time.time() >= deadline):
                return result
            time.sleep(0.05)


def start_bridge(args, python=None, bridge=None):
    return BridgeJob(args, python=python, bridge=bridge)


STUDIO_IDLE_EXIT_MIN = 10       # started from Revit it has no terminal to stop it


def _ironpython():
    return sys.platform == 'cli'


def _net_start(argv, env, info=None, start=None):
    """subprocess.Popen(argv, env=env) without a window, for the Agent Cursors bar: IronPython's
    subprocess refuses a file as stdout, '[Errno 9] Bad file descriptor' (2026-12-24)."""
    import subprocess
    if info is None:
        try:
            import clr
            clr.AddReference('System.Diagnostics.Process')      # .NET 8+; part of System before
        except Exception:
            pass
        from System.Diagnostics import Process, ProcessStartInfo
        info, start = ProcessStartInfo(), Process.Start
    info.FileName = argv[0]
    info.Arguments = subprocess.list2cmdline(argv[1:])
    info.UseShellExecute = False
    info.CreateNoWindow = True
    variables = info.EnvironmentVariables
    for name in _CHILD_ENV_DROP:
        variables.Remove(name)
    for name, value in env.items():
        variables[name] = value
    return start(info)


def open_studio(python=None, bridge=None, popen=None):
    """Start Agent Studio (docs/agent-studio.md) detached. It opens its
    window itself, on the Studio already running if there is one."""
    import subprocess
    if python is None or bridge is None:
        from Services import mcp_service
        python = python or mcp_service._find_python_executable()
        bridge = bridge or mcp_service._get_bridge_path()
    env = dict((k, v) for k, v in os.environ.items() if k not in _CHILD_ENV_DROP)
    env['PYTHONIOENCODING'] = 'utf-8'
    here = getattr(sys.modules.get('pyrevit'), '__file__', None)     # <home>/pyrevitlib/pyrevit/__init__.py
    if here:                    # its WebView2 files draw the window
        env['T3LAB_PYREVIT_HOME'] = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(here))))
    argv = [python, bridge, 'studio', '--idle-exit={}'.format(STUDIO_IDLE_EXIT_MIN)]
    if popen is None and _ironpython():
        return _net_start(argv, env)
    kwargs = {'creationflags': _CREATE_NO_WINDOW} if os.name == 'nt' else {}
    with io.open(os.devnull, 'wb') as sink:
        return (popen or subprocess.Popen)(argv, stdout=sink, stderr=sink, env=env, **kwargs)


# ─── Windows Copilot (core/ms_copilot.py, `bridge.py copilot windows`) ───

def copilot_folder():
    """%APPDATA%\\T3LabAI\\copilot: the registered MCPB manifest."""
    return os.path.join(data_dir(), 'copilot')


def windows_copilot_registered():
    """True when the last Register wrote the ODR manifest (odr.exe not asked)."""
    return os.path.isfile(os.path.join(copilot_folder(), 't3lab-revit.mcpb.json'))


def run_bridge(args, python=None, bridge=None, timeout=None):
    """(exit_code, parsed JSON or text); exit_code None if `timeout` ran out."""
    result = start_bridge(args, python, bridge).wait(timeout)
    return result if result is not None else (None, 'The bridge is still running.')


# ─── Display text (English UI) ───────────────────────────────────────────────

def minutes_left(expires_at, now=None):
    if not expires_at:
        return 0
    return max(0, int((expires_at - _now(now)) // 60))


_MONTHS = ('Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
           'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec')


def expires_text(expires_at):
    """'Never' or '17 Oct 18:30' local time; month names fixed, not the Windows locale's."""
    if not expires_at:
        return 'Never'
    t = time.localtime(expires_at)
    return '{:02d} {} {:02d}:{:02d}'.format(t.tm_mday, _MONTHS[t.tm_mon - 1], t.tm_hour, t.tm_min)
