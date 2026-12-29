# -*- coding: utf-8 -*-
"""
MCPService — Shared MCP control backend

Single source of truth for all MCP-related operations:
  • MCP HTTP server (start / stop / status)
  • File-based task watcher (start / stop / status)
  • MCP client config snippet generation (JSON + Codex TOML)
  • Auto-configure Claude Desktop / ChatGPT (Codex) / Antigravity, for
    t3lab-revit and for the bridges of the other T3Lab MCPs (AUTODESK_APPS)
  • Data directory management

Import this from any dialog or tool that needs MCP control:
    from Services.mcp_service import MCPService
"""

from __future__ import unicode_literals

import os
import re
import sys
import time

# ─── Path helper ───────────────────────────────────────────────────────────────
def _ensure_lib_in_path():
    here    = os.path.dirname(os.path.abspath(__file__))   # lib/Services
    lib_dir = os.path.dirname(here)                        # lib
    if lib_dir not in sys.path:
        sys.path.insert(0, lib_dir)


# ─── Lazy imports (avoid crashing if running outside Revit) ────────────────────
def _get_server():
    _ensure_lib_in_path()
    from core.server import get_t3labai_server
    return get_t3labai_server()


def _get_watcher():
    _ensure_lib_in_path()
    from core.file_watcher import get_task_watcher
    return get_task_watcher()


# Newest core.paths API this module calls. When one is missing, the copy in
# sys.modules predates an update applied without a Revit restart (the CPython
# engine keeps modules for the whole session), and MCP Control failed with
# "module 'core.paths' has no attribute 'atomic_write'".
_PATHS_API = ('atomic_write', 'replace_file', 'get_setting', 'load_settings')


def _get_paths_module():
    _ensure_lib_in_path()
    from core import paths
    if not all(hasattr(paths, name) for name in _PATHS_API):
        try:
            import importlib
            paths = importlib.reload(paths)
        except Exception:
            pass
    return paths


def _get_data_dir():
    _ensure_lib_in_path()
    try:
        from core.file_watcher import T3LAB_DATA_DIR
        return T3LAB_DATA_DIR
    except Exception:
        try:
            return _get_paths_module().get_setting(
                'data_dir',
                lambda: os.path.join(os.path.expanduser('~'), 'T3Lab_AI_Data'))
        except Exception:
            return os.path.join(os.path.expanduser('~'), 'T3Lab_AI_Data')


def _source_bridge_path():
    """Absolute path to the bridge.py shipped inside this extension."""
    here    = os.path.dirname(os.path.abspath(__file__))   # lib/Services
    lib_dir = os.path.dirname(here)                        # lib
    return os.path.join(lib_dir, 'core', 'bridge.py')


def _get_bridge_path(take_ownership=True):
    """
    Bridge path to embed in Claude Desktop / Cursor configs.

    Always the machine-stable deployed copy (%APPDATA%/T3LabAI/bridge.py,
    see MCPService.deploy_bridge) — never a path inside the extension
    folder, so the config keeps working when the extension is moved,
    re-downloaded or updated. Falls back to the in-extension copy only if
    deployment fails (e.g. APPDATA not writable).
    """
    if not take_ownership:
        # Revit startup: a bridge that is already deployed stays its owner's
        # (T3Lab and T3Lab Lite share the folder); only a first one is deployed.
        try:
            existing = os.path.join(_get_paths_module().settings_dir(), 'bridge.py')
            if os.path.isfile(existing):
                return existing.replace('\\', '/')
        except Exception:
            pass
    deployed, _err = MCPService.deploy_bridge()
    return (deployed or _source_bridge_path()).replace('\\', '/')


def _is_store_stub(path):
    """The WindowsApps app-execution alias: opens the Microsoft Store unless
    Python was installed from there. Tried last, never cached."""
    return '\\windowsapps\\' in (path or '').replace('/', '\\').lower()


def _python_version_key(path):
    m = re.search(r'python(\d)(\d+)', os.path.basename(os.path.dirname(path)).lower())
    return (int(m.group(1)), int(m.group(2))) if m else (0, 0)


def _find_python_executable():
    """
    Locate a CPython 3 interpreter to run core/bridge.py.

    bridge.py needs f-strings and urllib.request (Python 3.6+) — the
    IronPython interpreter running this Revit process can't run it, and a
    bare "python" command isn't guaranteed to resolve on every machine
    (e.g. python.org installs that only register "python3", or a PATH
    that hasn't picked up a fresh install yet). Search PATH first, then
    fall back to common per-user/system install locations, and only use
    the bare command name as a last resort so Claude Desktop still gets
    something to try.

    The resolved path is read from / written to mcp_paths.json (see
    core/paths.py) so the scan only runs once per machine and the result
    is hand-editable afterwards; the cached value is revalidated on every
    call in case Python was reinstalled elsewhere.
    """
    paths = _get_paths_module()
    cached_path = paths.load_settings().get('python_executable')
    if cached_path and os.path.isfile(cached_path) and not _is_store_stub(cached_path):
        return cached_path

    is_windows = os.name == 'nt'
    exe_names = ['python.exe', 'python3.exe'] if is_windows else ['python3', 'python']
    found = None

    # 1) Search PATH directories for a real interpreter.
    path_dirs = os.environ.get('PATH', '').split(os.pathsep)
    stub = None
    for d in path_dirs:
        for name in exe_names:
            candidate = os.path.join(d, name)
            if os.path.isfile(candidate):
                if _is_store_stub(candidate):
                    stub = stub or candidate
                    continue
                found = candidate
                break
        if found:
            break

    # 2) Common install locations not always present on PATH.
    if not found:
        home = os.path.expanduser('~')
        fallback_globs = []
        if is_windows:
            fallback_globs.append(os.path.join(home, 'AppData', 'Local', 'Programs', 'Python', 'Python*', 'python.exe'))
            fallback_globs.append('C:/Python*/python.exe')
            fallback_globs.append('C:/Program Files/Python*/python.exe')
        else:
            fallback_globs.append('/usr/local/bin/python3')
            fallback_globs.append('/usr/bin/python3')
            fallback_globs.append(os.path.join(home, '.pyenv', 'shims', 'python3'))

        try:
            import glob
            for pattern in fallback_globs:
                # Newest first by number: a string sort puts Python39 above Python313.
                matches = sorted(glob.glob(pattern), key=_python_version_key, reverse=True)
                if matches:
                    found = matches[0]
                    break
        except Exception:
            pass

    # 3) The private copy T3Lab unpacked itself (Services/python_installer.py).
    if not found:
        try:
            from Services import python_installer
            found = python_installer.find() or None
        except Exception:
            found = None

    if found:
        paths.set_setting('python_executable', found)
        return found
    if stub:
        return stub     # may work (Store Python installed); never cached

    # 4) Give up — return the bare command name and let the OS PATH try.
    # Not cached: it isn't a real resolved path, so nothing to reuse.
    return 'python' if is_windows else 'python3'


def _interpreter_version(path, timeout=3):
    """(3, 12, 1) of the interpreter at `path`, None when it does not run."""
    import subprocess
    kw = {'creationflags': 0x08000000} if os.name == 'nt' else {}     # no console
    if sys.version_info[0] >= 3:
        kw['timeout'] = timeout           # called on the UI thread
    try:
        out = subprocess.check_output(
            [path, '-c', 'import sys; print("%d.%d.%d" % sys.version_info[:3])'],
            stderr=subprocess.STDOUT, **kw)
        return tuple(int(v) for v in out.decode('ascii', 'ignore').strip().split('.')[:3])
    except Exception:
        return None


# ─── Cross-engine server detection ───
# startup.py (IronPython) and `#! python3` buttons (CPython) share one Revit process,
# but core/server.py's AppDomain singleton is opaque to the other engine, which then
# binds a SECOND port. /health reports the owning pid whatever engine started it, so
# probing it is the only reliable "does THIS process already host a server?".

SERVER_PORT_MIN, SERVER_PORT_MAX = 48884, 48894


def _probe_health(port, timeout=0.35):
    """Return the /health payload for `port`, or None if nothing answers."""
    try:
        import json as _json
        try:
            from urllib.request import build_opener, ProxyHandler
        except ImportError:                       # IronPython 2
            from urllib2 import build_opener, ProxyHandler
        # No proxy for 127.0.0.1: a system / HTTP_PROXY proxy without a
        # localhost bypass made a running server look "Stopped" and let
        # Start bind a second one.
        opener = build_opener(ProxyHandler({}))
        raw = opener.open('http://127.0.0.1:{}/health'.format(port), timeout=timeout).read()
        if isinstance(raw, bytes):
            raw = raw.decode('utf-8', 'replace')
        return _json.loads(raw)
    except Exception:
        return None


def _local_servers():
    """
    [(port, /health payload)] for every T3Lab server inside THIS Revit process.

    Matched by pid, so a server in another Revit window is correctly ignored —
    those are legitimate and the bridge switches between them on purpose.
    """
    try:
        mypid = os.getpid()
    except Exception:
        return []
    ports = list(range(SERVER_PORT_MIN, SERVER_PORT_MAX + 1))
    infos = _probe_ports(ports)
    return [(port, infos[port]) for port in ports
            if infos.get(port) and infos[port].get('status') == 'ok'
            and infos[port].get('pid') == mypid]


def _probe_ports(ports, probe=None):
    """{port: /health payload or None}, all ports probed at once.

    A closed port costs the whole probe timeout on Windows, so one after the
    other the 9 ports took ~3 s per status read (2026-12-25: MCP Control opened
    in 5.4 s and stalled on every live refresh). The caller waits in join(),
    which releases the GIL, so the threads also run in pyRevit's CPython engine.
    """
    probe = probe or _probe_health
    infos = {}

    def _one(port):
        infos[port] = probe(port)

    try:
        import threading
        probe(0)        # imports urllib here, not under the import lock in 9 threads
        threads = [threading.Thread(target=_one, args=(port,)) for port in ports]
        for thread in threads:
            thread.daemon = True
            thread.start()
        for thread in threads:
            thread.join(2.0)
    except Exception:
        for port in ports:
            if port not in infos:
                _one(port)
    return dict(infos)


def _local_server_ports():
    """Ports already hosting a T3Lab server inside THIS Revit process."""
    return [port for port, _info in _local_servers()]


# ─── Engine routing: the HTTP server lives in IronPython ──────────────────────
# pyRevit's CPython engine keeps the GIL on Revit's main thread whenever no
# CPython code is running (see core/server.py, start_server). A server thread
# started from a `#! python3` tool therefore froze as soon as the tool's window
# closed: MCP Control said "Running on port 48884" while the bridge found no
# server. So CPython never hosts it. It asks pyRevit's script executor to run
# core/mcp_ipy_host.py in the IronPython engine — the same engine and the same
# call pyRevit uses for the DocumentOpened hook that auto-starts the server.

IPY_HOST_ID     = 't3lab-mcp-ipy-host'
IPY_HOST_RESULT = '_t3lab_mcp_ipy_host_result'     # = mcp_ipy_host.RESULT_KEY
_EXEC_SUCCEEDED, _EXEC_DELAYED = 0, 11             # ScriptExecutorResultCodes


def _cpython_in_revit():
    """True in pyRevit's CPython engine inside Revit — the one engine that
    must not host the HTTP server. False under IronPython and in dev runs."""
    if sys.platform == 'cli':
        return False
    try:
        _ensure_lib_in_path()
        from core import server as _srv
        return bool(_srv.HAS_REVIT_UI)
    except Exception:
        return False


def _lib_dir():
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _pyrevit_runtime():
    """pyRevit's PyRevitLabs.PyRevit.Runtime namespace (ScriptExecutor & co)."""
    import clr
    try:
        import PyRevitLabs.PyRevit.Runtime as runtime
        runtime.ScriptExecutor
        return runtime
    except Exception:
        pass
    # Not registered with pythonnet yet: find the loaded assembly that holds
    # the executor and add it by path, as pyrevit.runtime.types does.
    from System import AppDomain
    for asm in AppDomain.CurrentDomain.GetAssemblies():
        try:
            if asm.GetType('PyRevitLabs.PyRevit.Runtime.ScriptExecutor') is not None:
                clr.AddReference(asm.Location)
                break
        except Exception:
            continue
    import PyRevitLabs.PyRevit.Runtime as runtime
    return runtime


def _ipy_search_paths(runtime):
    """sys.path for the IronPython host: the search paths pyRevit gave this
    extension's own hooks when it can tell, else the extension and pyRevit's
    library folders. Never CPython's sys.path — its stdlib is Python 3."""
    lib_dir = _lib_dir()
    ext_dir = os.path.dirname(lib_dir)
    hooks_dir = os.path.normcase(os.path.join(ext_dir, 'hooks'))
    try:
        for hook in runtime.EventHooks.GetAllEventHooks():
            script = os.path.normcase(os.path.dirname(str(hook.Script)))
            if script == hooks_dir:
                paths = [str(p) for p in hook.SearchPaths if p]
                if paths:
                    return paths
    except Exception:
        pass
    paths = [lib_dir, ext_dir]
    try:
        import pyrevit
        pyrevitlib = os.path.dirname(os.path.dirname(os.path.abspath(pyrevit.__file__)))
        paths.append(pyrevitlib)
        site = os.path.join(os.path.dirname(pyrevitlib), 'site-packages')
        if os.path.isdir(site):
            paths.append(site)
    except Exception:
        pass
    return paths


def _host_uiapp():
    """The UIApplication of this pyRevit session, or None."""
    try:
        import builtins
        app = getattr(builtins, '__revit__', None)
        if app is not None and hasattr(app, 'ActiveUIDocument'):
            return app
    except Exception:
        pass
    try:
        from pyrevit import HOST_APP
        return HOST_APP.uiapp
    except Exception:
        return None


def _run_ipy_host(action, port=None):
    """
    Run core/mcp_ipy_host.py in pyRevit's IronPython engine.

    On Revit's main thread pyRevit runs it right away and the host's answer is
    returned. From a worker thread pyRevit queues it on its own ExternalEvent
    and it runs when Revit is idle — that request returns (True, None) at once.

    Returns:
        (success: bool, error_message: str|None)
    """
    try:
        from System import AppDomain, String
        from Autodesk.Revit.DB import ElementSet
        _ensure_lib_in_path()
        from Snippets._compat import net_list
        runtime = _pyrevit_runtime()

        script = os.path.join(_lib_dir(), 'core', 'mcp_ipy_host.py')
        data = runtime.ScriptData()
        data.ScriptPath = script
        data.ConfigScriptPath = script
        data.CommandUniqueId = IPY_HOST_ID
        data.CommandName = 'T3Lab MCP server host'
        data.CommandBundle = 'T3Lab.hooks'
        data.CommandExtension = 'T3Lab'
        data.HelpSource = ''

        args = [action] + ([str(port)] if port else [])
        cfg = runtime.ScriptRuntimeConfigs()
        cfg.CommandData = None
        cfg.SelectedElements = ElementSet()
        cfg.SearchPaths = net_list(String, _ipy_search_paths(runtime))
        cfg.Arguments = net_list(String, args)
        # Same frame settings as pyRevit's hooks; the type keys pin IronPython
        # on pyRevit 6 and are ignored by older builds, where the missing
        # shebang already selects it.
        cfg.EngineConfigs = ('{"full_frame": true, "type": "IronPython", '
                             '"type_explicit": true}')
        cfg.RefreshEngine = False
        cfg.ConfigMode = False
        cfg.DebugMode = False
        cfg.ExecutedFromUI = False
        try:
            cfg.SuppressOutput = True       # pyRevit 6+: no output window
        except Exception:
            pass
        uiapp = _host_uiapp()
        if uiapp is not None:
            cfg.UIApp = uiapp

        exec_cfg = runtime.ScriptExecutorConfigs()
        exec_cfg.WaitForResult = False      # never spin a worker thread
        exec_cfg.SendTelemetry = False

        AppDomain.CurrentDomain.SetData(IPY_HOST_RESULT, None)
        code = int(runtime.ScriptExecutor.ExecuteScript(data, cfg, exec_cfg))
        result = AppDomain.CurrentDomain.GetData(IPY_HOST_RESULT)
    except Exception as ex:
        return False, 'Could not run the IronPython server host: {}'.format(ex)
    return _host_outcome(code, result)


def _host_outcome(code, result):
    """(success, error) from pyRevit's result code and the host's report."""
    if code == _EXEC_DELAYED:
        return True, None
    result = str(result) if result is not None else ''
    if code == _EXEC_SUCCEEDED and result == 'ok':
        return True, None
    if result.startswith('error: '):
        return False, result[len('error: '):]
    return False, 'The IronPython server host ended with code {}'.format(code)


# ─── AI client registry ────────────────────────────────────────────────────────
# Every MCP client that can be auto-configured launches the SAME stdio bridge
# (%APPDATA%/T3LabAI/bridge.py). Only the config file location and its syntax
# differ:
#
#   Claude Desktop   claude_desktop_config.json          JSON  "mcpServers"
#   Claude Code      ~/.claude.json (user scope)         JSON  "mcpServers"
#   ChatGPT (Codex)  ~/.codex/config.toml                TOML  [mcp_servers.X]
#   Antigravity      ~/.gemini/antigravity-ide/
#                        mcp_config.json                 JSON  "mcpServers"
#   GitHub Copilot   ~/.copilot/mcp-config.json          JSON  "mcpServers"
#
# Cursor and Windsurf use the same JSON shape as Claude Desktop, so
# config_snippet(fmt='json') can be pasted into those by hand as well.
#
# ChatGPT note: the ChatGPT app's own "Connectors" (developer mode) only accept
# a PUBLIC https MCP endpoint — a local stdio bridge cannot be registered there.
# The supported local path is Codex (the CLI and the Codex panel inside the
# ChatGPT desktop app), which reads ~/.codex/config.toml. That is what we write.

MCP_SERVER_NAME = 't3lab-revit'

# The other T3Lab MCPs: each ships its own stdio bridge, deployed to
# %APPDATA%/<folder>/bridge.py (by Connect, or by the repo's install.ps1).
# A bridge takes no port (it finds its app itself) and runs with `python -I`.
# mcp_paths.json '<key>_bridge' overrides the path. Only MCPs whose package CI
# builds and Connect installs in one click are listed (owner, 2026-11-17:
# Navisworks, 3ds Max, Inventor dropped; 2026-12-02: SketchUp, Archicad and the
# T3Lab Revit MCP add-in added; 2026-12-07: Tekla). Order = the list. The name stays
# AUTODESK_APPS for older callers although SketchUp, Archicad and Tekla are not Autodesk apps.
AUTODESK_APPS = (
    # key,         label,        server name,        %APPDATA% folder,   add-in hint
    # A folder named in Services.addin_installer.PACKAGES is installed by Connect.
    # Civil 3D runs the AutoCAD add-in (T3LabCAD loads in every AutoCAD-based
    # product), so it shares AutoCAD's bridge and server entry.
    ('autocad',    'AutoCAD',    't3lab-cad-mcp',    'T3LabCAD',
     'Connect installs it (AutoCAD and Civil 3D 2022-2027)'),
    ('civil3d',    'Civil 3D',   't3lab-cad-mcp',    'T3LabCAD',
     'Connect installs it (the AutoCAD add-in also runs in Civil 3D 2022-2027)'),
    ('sketchup',   'SketchUp',   't3lab-sketchup-mcp', 'T3LabSketchUp',
     'Connect installs it (the extension for SketchUp 2021-2026, then restart SketchUp)'),
    ('archicad',   'Archicad',   't3lab-archicad-mcp', 'T3LabArchicad',
     'Connect installs the bridge; Archicad 25+ answers through its own JSON API (Tapir add-on recommended)'),
    ('tekla',      'Tekla Structures', 't3lab-tekla-mcp', 'T3LabTekla',
     'Connect installs the bridge and the Tekla agent (Tekla Structures 2023-2026); it connects through the Tekla Open API'),
    # The T3Lab Revit MCP add-in (t3lab_mcp-revit): a second, compiled Revit server that runs beside this one.
    ('revitmcp',   'Revit (T3Lab Revit MCP add-in)', 't3lab-revit-mcp', 'T3LabRevit',
     'Connect installs it (Revit 2022-2027, then restart Revit); it runs beside T3Lab'),
)
CAD_SERVER_NAME = 't3lab-cad-mcp'
# Earlier server names (2026-11-27: t3lab-autocad -> t3lab-cad-mcp, same name as the add-in's own Connect AI).
# Connect drops such an entry, but only when it runs the add-in's bridge (text in _LEGACY_MARKS).
_LEGACY_NAMES = {'t3lab-cad-mcp': ('t3lab-autocad',)}
_LEGACY_MARKS = ('t3labcad', 't3lab_cad_bridge')
SERVERS = dict([('revit', MCP_SERVER_NAME)] + [(a[0], a[2]) for a in AUTODESK_APPS])
_APP_BY_KEY = dict((a[0], a) for a in AUTODESK_APPS)
_BRIDGE_SERVERS = frozenset(a[2] for a in AUTODESK_APPS)
# Connect also pulls the latest add-in release when one is installed, at most
# once per package per _ADDIN_REFRESH_S (Connect All writes three clients).
_ADDIN_REFRESH_S = 600
_addin_refreshed = {}
_addin_failed = {}              # package -> (time, message)


def _server_name(server):
    try:
        return SERVERS[server]
    except KeyError:
        raise KeyError('Unknown MCP server: {}'.format(server))


def _app_bridge_path(app='autocad'):
    """%APPDATA%/<folder>/bridge.py of an Autodesk app, or mcp_paths.json
    '<key>_bridge' if set."""
    spec = _APP_BY_KEY[app]
    try:
        override = _get_paths_module().load_settings().get(app + '_bridge')
    except Exception:
        override = None
    path = override or os.path.join(_appdata(), spec[3], 'bridge.py')
    return path.replace('\\', '/')


def _cad_bridge_path():
    return _app_bridge_path('autocad')


def _claude_desktop_running():
    """
    True while the Claude Desktop app runs: it rewrites its config when it
    quits, so an entry written meanwhile is lost (t3lab_CADmcp 4b04809).
    Claude Code also ships a claude.exe, so match by install folder.
    """
    def _is_desktop(path):
        p = (path or '').replace('/', '\\').lower()
        return '\\anthropicclaude\\' in p or '\\windowsapps\\' in p

    try:
        from System.Diagnostics import Process
        for proc in Process.GetProcessesByName('claude'):
            try:
                if _is_desktop(proc.MainModule.FileName):
                    return True
            except Exception:
                continue
        return False
    except Exception:
        pass
    if os.name != 'nt':
        return False
    try:
        import subprocess
        out = subprocess.check_output(
            ['powershell', '-NoProfile', '-Command',
             '(Get-Process claude -ErrorAction SilentlyContinue).Path'],
            stderr=subprocess.STDOUT, creationflags=0x08000000)
        return any(_is_desktop(line.decode('utf-8', 'ignore').strip())
                   for line in out.splitlines())
    except Exception:
        return False


def _home():
    return os.path.expanduser('~')


def _appdata():
    return os.environ.get('APPDATA', os.path.join(_home(), 'AppData', 'Roaming'))


def _local_appdata():
    return os.environ.get('LOCALAPPDATA', os.path.join(_home(), 'AppData', 'Local'))


def _claude_msix_candidates():
    """claude_desktop_config.json of every packaged (Store / MSIX) Claude
    Desktop on this PC; [] when Claude Desktop is the classic installer."""
    import glob
    pattern = os.path.join(_local_appdata(), 'Packages', 'Claude_*', 'LocalCache',
                           'Roaming', 'Claude')
    try:
        return [os.path.join(d, 'claude_desktop_config.json')
                for d in sorted(glob.glob(pattern)) if os.path.isdir(d)]
    except Exception:
        return []


def _claude_candidates():
    import platform
    system = platform.system()
    if system == 'Windows':
        # The Store / MSIX build reads its own copy of %APPDATA%\Claude: Windows
        # redirects it to %LOCALAPPDATA%\Packages\Claude_<id>\LocalCache\Roaming.
        # When that copy exists it is the live file and the plain one is dead.
        return _claude_msix_candidates() + [
            os.path.join(_appdata(), 'Claude', 'claude_desktop_config.json')]
    if system == 'Darwin':
        return [os.path.join(_home(), 'Library', 'Application Support', 'Claude',
                             'claude_desktop_config.json')]
    return [os.path.join(_home(), '.config', 'Claude', 'claude_desktop_config.json')]


def _claude_code_candidates():
    """Claude Code keeps its user-scope servers ("mcpServers", every project)
    in ~/.claude.json, or in $CLAUDE_CONFIG_DIR/.claude.json when that is set."""
    out = []
    config_dir = os.environ.get('CLAUDE_CONFIG_DIR')
    if config_dir:
        out.append(os.path.join(config_dir, '.claude.json'))
    out.append(os.path.join(_home(), '.claude.json'))
    return out


def _claude_code_installed():
    """~/.claude.json sits in the home folder, which always exists: Claude
    Code is here when its file or its ~/.claude folder is."""
    if any(os.path.isfile(c) for c in _claude_code_candidates()):
        return True
    config_dir = os.environ.get('CLAUDE_CONFIG_DIR')
    return os.path.isdir(config_dir or os.path.join(_home(), '.claude'))


def _codex_candidates():
    """Codex reads $CODEX_HOME/config.toml, defaulting to ~/.codex/config.toml."""
    out = []
    codex_home = os.environ.get('CODEX_HOME')
    if codex_home:
        out.append(os.path.join(codex_home, 'config.toml'))
    out.append(os.path.join(_home(), '.codex', 'config.toml'))
    return out


def _antigravity_candidates():
    """
    Antigravity keeps its MCP registry outside the VS Code-style user folder —
    it inherits Cascade's layout, so the live file is
    ~/.gemini/antigravity-ide/mcp_config.json. The other entries cover
    alternative layouts; whichever exists first wins.
    """
    return [
        # The live file first: when none exists yet, Connect creates this one.
        os.path.join(_home(), '.gemini', 'antigravity-ide', 'mcp_config.json'),
        os.path.join(_home(), '.gemini', 'config', 'mcp_config.json'),
        os.path.join(_home(), '.gemini', 'antigravity', 'mcp_config.json'),
        os.path.join(_home(), '.antigravity', 'mcp_config.json'),
        os.path.join(_appdata(), 'Antigravity', 'User', 'globalStorage', 'mcp_config.json'),
    ]


def _any_dir(paths, patterns=()):
    """First existing folder of `paths` or of the glob `patterns`, else ''."""
    import glob
    for p in paths:
        if p and os.path.isdir(p):
            return p
    for pat in patterns:
        try:
            hits = [h for h in glob.glob(pat) if os.path.isdir(h)]
        except Exception:
            hits = []
        if hits:
            return hits[0]
    return ''


def _claude_presence():
    """Claude Desktop's own folders (classic installer, MSIX, user data)."""
    import platform
    if platform.system() == 'Darwin':
        return _any_dir([os.path.join(_home(), 'Library', 'Application Support', 'Claude'),
                         '/Applications/Claude.app'])
    return _any_dir([os.path.join(_local_appdata(), 'AnthropicClaude'),
                     os.path.join(_appdata(), 'Claude'),
                     os.path.join(_home(), '.config', 'Claude')],
                    [os.path.join(_local_appdata(), 'Packages', 'Claude_*')])


def _codex_presence():
    """Codex app / CLI: its home folder exists after the first run."""
    return _any_dir([os.environ.get('CODEX_HOME') or '', os.path.join(_home(), '.codex')])


def _antigravity_presence():
    """Antigravity's install or user folders; not ~/.gemini alone (Gemini CLI uses it too)."""
    return _any_dir([os.path.join(_local_appdata(), 'Programs', 'Antigravity'),
                     os.path.join(_appdata(), 'Antigravity'),
                     os.path.join(_home(), '.gemini', 'antigravity-ide'),
                     os.path.join(_home(), '.gemini', 'antigravity'),
                     os.path.join(_home(), '.antigravity')])


def _copilot_candidates():
    """GitHub Copilot's user file, read by Copilot CLI and by VS Code's Copilot
    harness: $COPILOT_HOME/mcp-config.json, else ~/.copilot/mcp-config.json
    (code.visualstudio.com/docs/copilot/reference/mcp-configuration)."""
    out = []
    copilot_home = os.environ.get('COPILOT_HOME')
    if copilot_home:
        out.append(os.path.join(copilot_home, 'mcp-config.json'))
    out.append(os.path.join(_home(), '.copilot', 'mcp-config.json'))
    return out


def _copilot_presence():
    """Copilot CLI's home, or the Copilot Chat extension of VS Code."""
    return _any_dir([os.environ.get('COPILOT_HOME') or '', os.path.join(_home(), '.copilot')],
                    [os.path.join(_home(), '.vscode', 'extensions', 'github.copilot*')])


# key -> descriptor. `setting` is the mcp_paths.json key that overrides the
# auto-detected path, so a non-standard install stays hand-editable.
AI_CLIENTS = [
    {'key': 'claude',
     'label': 'Claude Desktop',
     'fmt': 'json',
     'setting': 'claude_desktop_config',
     'candidates': _claude_candidates,
     'presence': _claude_presence,
     'agent': 'claude-desktop'},
    {'key': 'claudecode',
     'label': 'Claude Code',
     'fmt': 'json',
     'setting': 'claude_code_config',
     'candidates': _claude_code_candidates,
     'installed': _claude_code_installed,
     'presence': _claude_code_installed,
     'agent': 'claude-code'},
    {'key': 'chatgpt',
     'label': 'ChatGPT (Codex)',
     'fmt': 'toml',
     'setting': 'codex_config',
     'candidates': _codex_candidates,
     'presence': _codex_presence,
     'agent': 'codex'},
    {'key': 'antigravity',
     'label': 'Antigravity',
     'fmt': 'json',
     'setting': 'antigravity_config',
     'candidates': _antigravity_candidates,
     'presence': _antigravity_presence,
     'agent': 'antigravity'},
    {'key': 'copilot',
     'label': 'GitHub Copilot',
     'fmt': 'json',
     'setting': 'copilot_config',
     'candidates': _copilot_candidates,
     'presence': _copilot_presence,
     'agent': 'github-copilot'},
]


def _client_spec(key):
    for spec in AI_CLIENTS:
        if spec['key'] == key:
            return spec
    raise KeyError('Unknown MCP client: {}'.format(key))


def _same_path(a, b):
    return os.path.normcase(os.path.normpath(a)) == os.path.normcase(os.path.normpath(b))


def _resolve_client_path(spec):
    """
    Config path for one client.

    mcp_paths.json wins if it names a file that exists (or nothing better
    exists); otherwise the first candidate that already exists on disk is
    chosen and persisted, so it becomes editable. When no candidate exists
    yet, the primary one is returned but NOT persisted: opening MCP Control
    before the AI app is installed (or before CODEX_HOME is set) must not pin
    a path the app will never read.
    """
    candidates = spec['candidates']()
    found = next((c for c in candidates if os.path.isfile(c)), None)
    if spec['key'] == 'claude':
        # A Store build that has not written its config yet: the classic file next to
        # it is a leftover that build never reads.
        store = _claude_msix_candidates()
        if store and found not in store:
            found = store[0]
    try:
        paths = _get_paths_module()
        stored = paths.load_settings().get(spec['setting'])
    except Exception:
        paths, stored = None, None
    # A stored path that is one of the candidates was only remembered by an
    # earlier look, not typed by the user: a candidate that ranks higher and
    # exists now (Claude Desktop moved to the Store build) replaces it.
    if stored and found and not _same_path(stored, found):
        ranks = [i for i, c in enumerate(candidates) if _same_path(c, stored)]
        if ranks and candidates.index(found) < ranks[0]:
            stored = None
    if stored and (os.path.isfile(stored) or not found):
        return stored
    if found:
        if paths is not None and os.path.isfile(found):
            try:
                paths.set_setting(spec['setting'], found)
            except Exception:
                pass
        return found
    return candidates[0]


def _backup_once(path):
    """
    Keep a pristine copy of a user config the first time we touch it.

    These files hold the user's other MCP servers, model providers and plugins;
    `<path>.t3lab-backup` is written only when it does not already exist, so the
    very first pre-T3Lab state stays recoverable. Best-effort — a failed backup
    never blocks the write.
    """
    try:
        backup = path + '.t3lab-backup'
        if os.path.isfile(path) and not os.path.isfile(backup):
            with open(path, 'rb') as f:
                data = f.read()
            with open(backup, 'wb') as f:
                f.write(data)
    except Exception:
        pass


def _agent_args(agent):
    """['--agent=<id>']: the bridge names the AI app with it (Agent Cursors,
    audit) instead of the app's self-declared clientInfo, which Antigravity
    sends as 'local-agent-mode-...' (owner, 2026-11-17: shown as "Claude")."""
    return ['--agent={}'.format(agent)] if agent else []


def _server_entry(python, bridge, port, name=MCP_SERVER_NAME, agent=None):
    """The JSON object describing our stdio server (Claude / Antigravity)."""
    if name in _BRIDGE_SERVERS:
        # -I = isolated: pyRevit's machine-wide PYTHONPATH cannot break it.
        return {'type': 'stdio', 'command': python, 'args': ['-I', bridge]}
    return {
        'type': 'stdio',
        'command': python,
        'args': ['-E', bridge, str(port)] + _agent_args(agent),
        'env': {'PYTHONPATH': ''},
    }


# ── JSON clients (Claude Desktop, Antigravity) ────────────────────────────────

def _read_json_config(path):
    import json as _json
    import codecs
    if not os.path.isfile(path):
        return {}
    # utf-8-sig: Notepad / PowerShell 5.1 save UTF-8 with a BOM, which
    # json.loads rejects ("Unexpected UTF-8 BOM").
    with codecs.open(path, 'r', encoding='utf-8-sig') as f:
        raw = f.read().strip()
    if not raw:
        return {}
    # Key order survives a rewrite under IronPython 2.7 too (unordered dict).
    try:
        from collections import OrderedDict
        return _json.loads(raw, object_pairs_hook=OrderedDict)
    except ImportError:
        return _json.loads(raw)


def _write_text(path, text):
    """Write a client config through a temp file: never half-written."""
    data = text.encode('utf-8') if not isinstance(text, bytes) else text
    _get_paths_module().atomic_write(path, data)


def _json_is_configured(path, name=MCP_SERVER_NAME):
    config = _read_json_config(path)
    servers = config.get('mcpServers') if isinstance(config, dict) else None
    entry = (servers or {}).get(name)
    if entry is None:
        return False
    if name == MCP_SERVER_NAME:
        # An entry from before --agent (2026-11-17) runs under the app's
        # self-declared name: show Connect again so one click updates it.
        args = entry.get('args') if isinstance(entry, dict) else None
        return any('{}'.format(a).startswith('--agent=') for a in (args or []))
    return True


def _json_entry_is_current(path, python, bridge, port, name=MCP_SERVER_NAME, agent=None):
    """True when the file already holds exactly the entry Connect would write."""
    try:
        config = _read_json_config(path)
        previous = dict(config['mcpServers'][name])
    except Exception:
        return False
    previous.pop('$typeName', None)
    return previous == _server_entry(python, bridge, port, name, agent)


def _write_json_config(path, python, bridge, port, name=MCP_SERVER_NAME, agent=None):
    import json as _json
    import codecs

    # A file we cannot parse (comments, trailing comma, hand-edit typo) holds
    # the user's other MCP servers and settings: never replace it with only
    # our entry -- the one-time backup may be from long ago.
    try:
        config = _read_json_config(path)
    except Exception as ex:
        raise ValueError('{} is not valid JSON ({}). Fix it by hand (or add the '
                         'entry from Manual Config), then Connect again.'.format(path, ex))
    if not isinstance(config, dict):
        raise ValueError('{} does not hold a JSON object. Fix it by hand, then '
                         'Connect again.'.format(path))

    servers = config.get('mcpServers')
    if not isinstance(servers, dict):
        servers = {}
        config['mcpServers'] = servers

    entry = _server_entry(python, bridge, port, name, agent)
    # Antigravity stamps its own entries with a protobuf type marker; keep it
    # if a previous entry had one so the client still recognises the record.
    previous = servers.get(name)
    if isinstance(previous, dict) and '$typeName' in previous:
        entry['$typeName'] = previous['$typeName']
    servers[name] = entry
    for old in _legacy_json(servers, name):
        del servers[old]

    cfg_dir = os.path.dirname(path)
    if cfg_dir and not os.path.isdir(cfg_dir):
        os.makedirs(cfg_dir)

    _backup_once(path)
    _write_text(path, _json.dumps(config, indent=2, ensure_ascii=False))


# ── TOML client (Codex / ChatGPT) ─────────────────────────────────────────────

# A TOML table header alone on its line: [x], [x.y], [[x]] — deliberately
# stricter than "starts with [" so a line of an inline array is never mistaken
# for the start of the next table.
_TOML_HEADER_RE = re.compile(r'^\s*\[\[?[^\[\]]+\]\]?\s*(?:#.*)?$')


def _toml_section_re(name):
    """Matches `[mcp_servers.<name>]` and any of its sub-tables (.env etc.)."""
    return re.compile(
        r'^\s*\[\s*mcp_servers\s*\.\s*["\']?' + re.escape(name) +
        r'["\']?\s*(?:\.[^\]]*)?\]\s*(?:#.*)?$')


def _is_legacy_ours(text):
    text = (text or '').lower()
    return any(m in text for m in _LEGACY_MARKS)


def _legacy_json(servers, name):
    """Earlier names of `name` in a JSON config whose entry runs the add-in's bridge."""
    import json as _json
    return [old for old in _LEGACY_NAMES.get(name, ())
            if old in servers and _is_legacy_ours(_json.dumps(servers[old], ensure_ascii=False))]


def _toml_split(text, name):
    """(lines outside the `[mcp_servers.<name>]` table and its sub-tables, lines inside)."""
    section_re = _toml_section_re(name)
    out, inside, skip = [], [], False
    for line in text.splitlines():
        if section_re.match(line):
            skip = True
        elif skip and _TOML_HEADER_RE.match(line):
            skip = False
        (inside if skip else out).append(line)
    return out, inside


def _toml_drop_legacy(text, name):
    """`text` without the tables of earlier names of `name` that run the add-in's bridge."""
    for old in _LEGACY_NAMES.get(name, ()):
        out, inside = _toml_split(text, old)
        if inside and _is_legacy_ours('\n'.join(inside)):
            while out and not out[-1].strip():
                out.pop()
            text = '\n'.join(out) + ('\n' if out else '')
    return text


def _toml_quote(value):
    """Basic TOML string — backslashes and quotes escaped (Windows paths)."""
    return value.replace('\\', '\\\\').replace('"', '\\"')


def _codex_block(python, bridge, port, name=MCP_SERVER_NAME, agent=None):
    if name in _BRIDGE_SERVERS:
        args = 'args = ["-I", "{}"]\n'.format(_toml_quote(bridge))
    else:
        # -E: pyRevit's machine-wide PYTHONPATH must not reach the bridge
        # (same as _server_entry; the Codex entry had none).
        args = 'args = [{}]\n'.format(', '.join('"{}"'.format(_toml_quote(a)) for a in
                                               ['-E', bridge, str(port)] + _agent_args(agent)))
    return (
        '[mcp_servers.{}]\n'.format(name) +
        'type = "stdio"\n' +
        'command = "{}"\n'.format(_toml_quote(python)) +
        args +
        # Revit can be slow to answer the first probe on a cold start; Codex
        # kills a server that has not handshaken within 10s by default.
        'startup_timeout_sec = 60\n'
    )


# Codex options a person sets on our table; Connect must not reset them.
_TOML_USER_KEYS = ('tool_timeout_sec', 'enabled_tools', 'disabled_tools',
                   'default_tools_approval_mode')


def _toml_user_lines(lines):
    """The _TOML_USER_KEYS entries among `lines`, arrays over several lines included."""
    out, depth, keep = [], 0, False
    for line in lines:
        if depth <= 0:
            key = re.match(r'\s*["\']?([\w-]+)["\']?\s*=', line)
            depth, keep = 0, bool(key and key.group(1) in _TOML_USER_KEYS)
        depth += line.count('[') - line.count(']')
        if keep:
            out.append(line)
    return out


def _toml_upsert(text, block, name=MCP_SERVER_NAME):
    """
    Replace the `[mcp_servers.<name>]` table (and its sub-tables) in
    `text` with `block`, or append it when absent.

    Everything outside our own table is preserved line-for-line — the file
    holds the user's model providers, other MCP servers and plugins. Inside it,
    the choices the user made about our tools stay (_TOML_USER_KEYS, .tools.*).
    """
    section_re = _toml_section_re(name)
    lines = text.splitlines()
    out = []
    i, n = 0, len(lines)
    replaced = False

    while i < n:
        if section_re.match(lines[i]):
            sub = re.search(r'["\']?' + re.escape(name) + r'["\']?\s*\.\s*(\w+)', lines[i])
            j = i + 1
            while j < n and not _TOML_HEADER_RE.match(lines[j]):
                j += 1
            if sub and sub.group(1) == 'tools':
                out.extend(lines[i:j])
            elif not replaced:
                out.extend(block.rstrip('\n').split('\n'))
                replaced = True
            if not sub:
                out.extend(_toml_user_lines(lines[i + 1:j]))
            i = j
            continue
        out.append(lines[i])
        i += 1

    if not replaced:
        if out and out[-1].strip():
            out.append('')
        out.extend(block.rstrip('\n').split('\n'))

    return '\n'.join(out) + '\n'


def _read_toml_text(path):
    import codecs
    if not os.path.isfile(path):
        return ''
    with codecs.open(path, 'r', encoding='utf-8-sig') as f:
        return f.read()


def _toml_other_form(text, name=MCP_SERVER_NAME):
    """True when `name` is declared other than as a [mcp_servers.<name>]
    header: a key under [mcp_servers], a dotted key, or an inline
    `mcp_servers = {...}`. _toml_upsert cannot rewrite those, and appending a
    table would declare it twice: Codex then rejects the whole file."""
    key = r'["\']?' + re.escape(name) + r'["\']?'
    in_servers = False
    for line in text.splitlines():
        if _TOML_HEADER_RE.match(line):
            in_servers = re.match(r'^\s*\[\s*mcp_servers\s*\]', line) is not None
            continue
        if in_servers and re.match(r'^\s*' + key + r'\s*[=.]', line):
            return True
        if re.match(r'^\s*mcp_servers\s*\.\s*' + key + r'\s*[=.]', line):
            return True
        if re.match(r'^\s*mcp_servers\s*=', line) and name in text:
            return True
    return False


def _toml_is_configured(path, name=MCP_SERVER_NAME):
    section_re = _toml_section_re(name)
    text = _read_toml_text(path)
    if _toml_other_form(text, name):
        return True         # hand-written entry: Connect refuses to add a second one
    inside = found = False
    for line in text.splitlines():
        if section_re.match(line):
            inside = found = True
            continue
        if inside and _TOML_HEADER_RE.match(line):
            inside = False
        if inside and name == MCP_SERVER_NAME and '--agent=' in line:
            return True
    return found and name != MCP_SERVER_NAME     # revit entry without --agent: Connect again


def _write_toml_config(path, python, bridge, port, name=MCP_SERVER_NAME, agent=None):
    # A read error (non-UTF-8 byte, file locked) must not turn into '' and
    # overwrite the user's providers and servers: let configure_client
    # report it.
    try:
        text = _read_toml_text(path)
    except Exception as ex:
        raise ValueError('Could not read {} ({}). Save it as UTF-8, then '
                         'Connect again.'.format(path, ex))

    if _toml_other_form(text, name):
        raise ValueError('{} already declares {} as a key under [mcp_servers] (not '
                         'as its own [mcp_servers.{}] table). Remove that entry by '
                         'hand, then Connect again.'.format(path, name, name))

    cfg_dir = os.path.dirname(path)
    if cfg_dir and not os.path.isdir(cfg_dir):
        os.makedirs(cfg_dir)

    _backup_once(path)
    text = _toml_drop_legacy(text, name)
    _write_text(path, _toml_upsert(text, _codex_block(python, bridge, port, name, agent), name))


def _remove_json_entry(path, name=MCP_SERVER_NAME):
    import json as _json
    config = _read_json_config(path)
    del config['mcpServers'][name]
    _backup_once(path)
    _write_text(path, _json.dumps(config, indent=2, ensure_ascii=False))


def _remove_toml_entry(path, name=MCP_SERVER_NAME):
    text = _read_toml_text(path)
    if _toml_other_form(text, name):
        raise ValueError('{} is written as a key under [mcp_servers]; remove it by hand'.format(name))
    out, _inside = _toml_split(text, name)
    while out and not out[-1].strip():
        out.pop()
    _backup_once(path)
    _write_text(path, '\n'.join(out) + ('\n' if out else ''))


# ── Entry health: will the AI app really start what Connect wrote? ───────────
# "Connected" used to mean only "the key is in the file" (2026-12-03: green on a
# PC without Python, the AI app never reached Revit). Test: lite_guard/test_mcp_config_safety.py.

_TOML_STRING_RE = re.compile(r'"((?:[^"\\]|\\.)*)"|\'([^\']*)\'')


def _toml_strings(value):
    """The strings of a TOML value (basic or literal), unescaped as _toml_quote escapes them."""
    return [re.sub(r'\\(.)', r'\1', basic) if basic else literal
            for basic, literal in _TOML_STRING_RE.findall(value)]


def _toml_entry(text, name):
    """(command, args) of the [mcp_servers.<name>] table in `text`, or None."""
    section_re = _toml_section_re(name)
    inside = found = False
    command, args, pending = '', [], None
    for line in text.splitlines():
        if section_re.match(line):
            inside = found = True
            continue
        if inside and _TOML_HEADER_RE.match(line):
            inside = False
        if not inside:
            continue
        if pending is not None:                     # args array over several lines
            pending += ' ' + line
            if ']' in line:
                args, pending = _toml_strings(pending), None
            continue
        m = re.match(r'^\s*(command|args)\s*=\s*(.*)$', line)
        if not m:
            continue
        if m.group(1) == 'command':
            command = (_toml_strings(m.group(2)) or [''])[0]
        elif ']' in m.group(2):
            args = _toml_strings(m.group(2))
        else:
            pending = m.group(2)
    return (command, args) if found else None


def _entry_target(path, fmt, name):
    """(command, bridge script or None) of the `name` entry in `path`; None when there is none."""
    if fmt == 'toml':
        entry = _toml_entry(_read_toml_text(path), name)
    else:
        config = _read_json_config(path)
        servers = config.get('mcpServers') if isinstance(config, dict) else None
        raw = servers.get(name) if isinstance(servers, dict) else None
        entry = (raw.get('command') or '', raw.get('args') or []) if isinstance(raw, dict) else None
    if entry is None:
        return None
    args = ['{}'.format(a) for a in entry[1]] if isinstance(entry[1], list) else []
    return '{}'.format(entry[0]), next((a for a in args if a.lower().endswith('.py')), None)


def _store_python_installed(exe):
    """A real Store Python is behind this WindowsApps path (else the alias only opens the Store)."""
    import glob
    if '\\pythonsoftwarefoundation.python' in exe.replace('/', '\\').lower():
        return True
    return bool(glob.glob(os.path.join(os.path.dirname(exe), 'PythonSoftwareFoundation.Python.3*')))


def _is_python(path):
    """False when T3Lab should get its own: nothing there, or only the Store alias."""
    return os.path.isfile(path) and (not _is_store_stub(path) or _store_python_installed(path))


_NO_PYTHON_FIX = 'install Python 3 from python.org, then click Connect again'


def _python_problem(command):
    """'' when `command` starts a Python on this PC, else why it does not."""
    if not command:
        return 'the entry has no command'
    if '/' in command or '\\' in command:
        if not os.path.isfile(command):
            return 'Python not found at {} — {}'.format(command, _NO_PYTHON_FIX)
        if _is_store_stub(command) and not _store_python_installed(command):
            return '{} is the Microsoft Store placeholder, not Python — {}'.format(
                command, _NO_PYTHON_FIX)
        return ''
    names = [command]
    if os.name == 'nt' and not command.lower().endswith('.exe'):
        names.append(command + '.exe')
    for folder in os.environ.get('PATH', '').split(os.pathsep):
        for exe_name in names:
            exe = os.path.join(folder, exe_name)
            if folder and os.path.isfile(exe) and (
                    not _is_store_stub(exe) or _store_python_installed(exe)):
                return ''
    return 'no Python 3 on this PC ("{}" is not on PATH) — {}'.format(command, _NO_PYTHON_FIX)


def _entry_problem(path, fmt, name):
    """What stops the AI app starting the `name` entry in `path` on this PC; '' when nothing does."""
    target = _entry_target(path, fmt, name)
    if target is None:
        return ''
    command, bridge = target
    problem = _python_problem(command)
    if not problem and bridge and not os.path.isfile(bridge):
        problem = 'bridge not found at {} — click Connect again'.format(bridge)
    return problem


def _has_entry(path, fmt, name=MCP_SERVER_NAME):
    if fmt == 'toml' and _toml_other_form(_read_toml_text(path), name):
        return True
    return _entry_target(path, fmt, name) is not None


def _read_back_ok(path, fmt, name):
    return _toml_is_configured(path, name) if fmt == 'toml' else _json_is_configured(path, name)


# ─── MCPService ────────────────────────────────────────────────────────────────

class MCPService(object):
    """
    Stateless helper that wraps MCP server + file watcher operations.

    All methods return simple dicts so callers don't need to handle exceptions
    — failures come back as {'error': '<message>'}.

    Typical usage in a dialog:
        status = MCPService.server_status()
        if not status.get('error'):
            print(status['running'], status['port'])

        ok, err = MCPService.start_server()
        ok, err = MCPService.stop_server()
        on, err = MCPService.set_auto_start(False)

        ok, err = MCPService.start_watcher()
        ok, err = MCPService.stop_watcher()

        snippet = MCPService.config_snippet()
    """

    # ── MCP HTTP server ────────────────────────────────────────────────────────

    @staticmethod
    def server_status():
        """
        Return status of the MCP HTTP server.

        Returns:
            dict with keys: running (bool), port (int), tools_count (int),
                            commands_processed (int), foreign (bool),
                            error (str|None)

        `foreign` is True when the live server belongs to ANOTHER pyRevit engine
        in this same Revit process (see the cross-engine note above) and
        cannot be stopped from here. From CPython it is always False: the
        server lives in IronPython by design and Stop is routed there.
        `engine` names the Python that serves the port ('IronPython 2.7' …).
        """
        try:
            server = _get_server()
            stats  = server.get_server_stats()
            if stats.get('running'):
                return {
                    'running':              True,
                    'port':                 stats.get('port', 48884),
                    'tools_count':          stats.get('tools_count', 0),
                    'commands_processed':   stats.get('commands_processed', 0),
                    'external_event_ready': stats.get('external_event_ready', False),
                    'foreign':              False,
                    'engine':               stats.get('engine'),
                    'error':                None,
                }
            own_error = None
        except Exception as ex:
            # An uncallable cross-engine anchor lands here. Never surface the
            # raw AttributeError: the server may well be up and serving.
            own_error = str(ex)

        servers = _local_servers()
        if servers:
            port, info = servers[0]
            return {'running': True, 'port': port,
                    'tools_count': info.get('tools') or 0,
                    'commands_processed': 0, 'external_event_ready': False,
                    'foreign': not _cpython_in_revit(),
                    'engine': info.get('engine'), 'error': None}

        return {'running': False, 'port': 48884, 'tools_count': 0,
                'commands_processed': 0, 'external_event_ready': False,
                'foreign': False, 'engine': None, 'error': own_error}

    @staticmethod
    def ensure_external_event():
        """
        Create the Revit ExternalEvent that marshals model-editing tools onto
        Revit's main thread.

        MUST be called from Revit's UI thread (e.g. a pushbutton's main body),
        NOT from a background worker — ExternalEvent.Create throws outside a
        Revit API context. Without this, every create/modify/rename MCP tool
        fails with "transaction outside API context". Safe and idempotent.

        Returns:
            (success: bool, error_message: str|None)
        """
        try:
            server = _get_server()
            return server.ensure_external_event()
        except Exception as ex:
            return False, str(ex)

    @staticmethod
    def start_server(port=None):
        """
        Start the MCP HTTP server.

        Args:
            port (int|None): Override port. Uses server default if None.

        Returns:
            (success: bool, error_message: str)
        """
        # One Revit process must expose exactly one port. A server started by
        # another engine in this process is invisible to the object above, so
        # without this check start_server() binds a second port — which is how
        # one Revit ended up LISTENING on 48884 AND 48885.
        existing = _local_server_ports()
        if existing:
            return True, None

        # A `#! python3` tool must not host the server itself — it would stop
        # answering once the tool's window closes. IronPython hosts it.
        if _cpython_in_revit():
            return _run_ipy_host('start', port)

        try:
            server = _get_server()
            if port:
                server.port = int(port)
            ok = server.start_server()
            if ok:
                return True, None
            reason = getattr(server, '_start_error', None)
            return False, ('start_server() failed: {}'.format(reason)
                           if reason else 'start_server() returned False')
        except Exception as ex:
            return False, str(ex)

    @staticmethod
    def stop_server():
        """
        Stop the MCP HTTP server.

        Returns:
            (success: bool, error_message: str)
        """
        try:
            server = _get_server()
            ok = server.stop_server()
            if ok:
                return True, None
            err = 'stop_server() returned False'
        except Exception as ex:
            err = str(ex)

        # The object we hold could not stop it. If a server in this process is
        # still answering, it belongs to another pyRevit engine. From CPython
        # that is the IronPython host by design, so ask it to stop. Anywhere
        # else only a Revit restart releases it — say so instead of repeating
        # a raw AttributeError.
        if _local_server_ports():
            if _cpython_in_revit():
                return _run_ipy_host('stop')
            return False, ('The running server was started by another pyRevit '
                           'engine in this Revit session and cannot be stopped '
                           'from here — restart Revit to release it.')
        return False, err

    @staticmethod
    def toggle_server(current_port=None):
        """
        Start server if stopped, stop it if running.

        Returns:
            (new_state: 'running'|'stopped', error_message: str|None)
        """
        status = MCPService.server_status()
        if status.get('error'):
            return 'unknown', status['error']
        if status['running']:
            ok, err = MCPService.stop_server()
            return ('stopped' if ok else 'running'), err
        else:
            ok, err = MCPService.start_server(port=current_port)
            return ('running' if ok else 'stopped'), err

    # ── Auto-start (hooks/doc-opened.py · hooks/doc-created.py) ───────────────

    @staticmethod
    def auto_start_enabled():
        """
        True unless "auto_start_mcp" is explicitly false in mcp_paths.json —
        the same rule the document hooks apply (absent = on).
        """
        try:
            value = _get_paths_module().load_settings().get('auto_start_mcp')
        except Exception:
            return True
        return value is None or bool(value)

    @staticmethod
    def set_auto_start(on):
        """
        Persist the auto-start choice read by the document hooks.

        Returns:
            (state: bool, error_message: str|None) — state is what the file
            holds afterwards, so a failed write reports the old value.
        """
        want = bool(on)
        try:
            _get_paths_module().set_setting('auto_start_mcp', want)
        except Exception as ex:
            return MCPService.auto_start_enabled(), str(ex)
        # save_settings() is best-effort and swallows write errors — read the
        # file back so a locked/read-only settings file is reported, not hidden.
        state = MCPService.auto_start_enabled()
        if state != want:
            return state, 'Could not save the setting to mcp_paths.json'
        return state, None

    # ── Security policy for external MCP clients ──────────────────────────────

    @staticmethod
    def mcp_policy():
        """Current external-client policy: read_only, confirm_destructive,
        code_execution ('off' | 'ask' | 'allow'), toolset ('full' |
        'standard' | 'documentation'). See core/mcp_policy.py."""
        _ensure_lib_in_path()
        from core import mcp_policy
        return mcp_policy.load_policy()

    @staticmethod
    def set_mcp_policy(read_only=None, confirm_destructive=None,
                       code_execution=None, toolset=None):
        """
        Persist one or more policy fields. Applies to the next tool call; no
        restart needed.

        Returns:
            (policy: dict, error_message: str|None) — the policy as stored
            afterwards, so a failed write reports the old values.
        """
        _ensure_lib_in_path()
        from core import mcp_policy
        try:
            mcp_policy.save_policy(read_only=read_only,
                                   confirm_destructive=confirm_destructive,
                                   code_execution=code_execution,
                                   toolset=toolset)
        except Exception as ex:
            return mcp_policy.load_policy(), str(ex)
        stored = mcp_policy.load_policy()
        wanted = {'read_only': read_only,
                  'confirm_destructive': confirm_destructive,
                  'code_execution': code_execution,
                  'toolset': toolset}
        for key, value in wanted.items():
            if value is None:
                continue
            expected = (u'{}'.format(value).strip().lower()
                        if key in ('code_execution', 'toolset') else bool(value))
            if stored.get(key) != expected:
                return stored, 'Could not save the setting to mcp_paths.json'
        return stored, None

    # ── Open documents ─────────────────────────────────────────────────────────

    @staticmethod
    def list_open_documents():
        """
        List documents open in this Revit instance.

        Tool calls always target the ACTIVE document (what the user sees) —
        switching is done through the switch_active_document / open_document
        MCP tools, which activate the target's window for real.

        Returns:
            (documents: list[dict] with keys title/path/is_active, error: str|None)
        """
        try:
            server = _get_server()
            return server.get_open_documents(), None
        except Exception as ex:
            return [], str(ex)

    # ── Teaching capture (Opus distils via MCP) ────────────────────────────────

    @staticmethod
    def teaching_status():
        """Return the server's teaching-capture status dict.

        Keys: enabled (bool), sandbox (str|None), session_open (bool),
        sessions_recorded (int), error (str|None).
        """
        try:
            server = _get_server()
            info = server.get_teaching_status()
            info['error'] = None
            return info
        except Exception as ex:
            return {'enabled': False, 'sandbox': None, 'session_open': False,
                    'sessions_recorded': 0, 'error': str(ex)}

    @staticmethod
    def set_teaching_mode(on):
        """Enable/disable teaching capture. Returns (new_state: bool, err|None)."""
        try:
            server = _get_server()
            state = bool(server.set_teaching_mode(bool(on)))
            # The running server (IronPython) reads it from the file, so an
            # unsaved change is no change.
            saved = _get_paths_module().load_settings().get('teaching_enabled')
            if bool(saved) != state:
                return bool(saved), 'mcp_paths.json could not be written.'
            return state, None
        except Exception as ex:
            return False, str(ex)


    @staticmethod
    def mark_active_document_as_sandbox():
        """Designate the ACTIVE document as the teaching sandbox — the only doc
        model-modifying tools may touch while teaching mode is on.

        Resolves the active document via the server's open-documents list (safe,
        already used by the dialog). Returns (info: dict|None, error: str|None).
        """
        try:
            server = _get_server()
            docs = server.get_open_documents() or []
            active = None
            for d in docs:
                if d.get('is_active'):
                    active = d
                    break
            if active is None and docs:
                active = docs[0]
            if active is None:
                return None, 'No open document to mark as sandbox.'
            info = {'title': active.get('title') or '',
                    'path':  active.get('path') or ''}
            server.set_sandbox_document(info)
            if _get_paths_module().load_settings().get('sandbox_doc') != info:
                return None, 'mcp_paths.json could not be written.'
            return info, None
        except Exception as ex:
            return None, str(ex)


    # ── File watcher ───────────────────────────────────────────────────────────

    @staticmethod
    def watcher_status():
        """
        Return status of the file-based task watcher.

        Returns:
            dict with keys: running (bool), data_dir (str),
                            has_ext_event (bool), error (str|None)
        """
        try:
            watcher = _get_watcher()
            info    = watcher.get_status()
            info['error'] = None
            return info
        except Exception as ex:
            return {'running': False, 'data_dir': _get_data_dir(),
                    'has_ext_event': False, 'error': str(ex)}

    @staticmethod
    def start_watcher():
        """
        Start the file task watcher.

        Returns:
            (success: bool, error_message: str)
        """
        # A CPython thread freezes while Revit is idle: IronPython hosts it.
        if _cpython_in_revit():
            return _run_ipy_host('start_watcher')
        try:
            watcher = _get_watcher()
            ok = watcher.start()
            return (True, None) if ok else (False, 'start() returned False')
        except Exception as ex:
            return False, str(ex)

    @staticmethod
    def stop_watcher():
        """
        Stop the file task watcher.

        Returns:
            (success: bool, error_message: str)
        """
        if _cpython_in_revit():
            return _run_ipy_host('stop_watcher')
        try:
            watcher = _get_watcher()
            watcher.stop()
            return True, None
        except Exception as ex:
            return False, str(ex)

    @staticmethod
    def auto_start_watcher():
        """
        Start the file task watcher only if the user opted in
        ("auto_start_file_watcher" in mcp_paths.json). For automatic starts.

        Returns:
            (started: bool, error_message: str|None)
        """
        try:
            if _cpython_in_revit():
                from core.file_watcher import auto_start_enabled
                if not auto_start_enabled():
                    return False, None
                return MCPService.start_watcher()
            return bool(_get_watcher().start_if_enabled()), None
        except Exception as ex:
            return False, str(ex)

    @staticmethod
    def toggle_watcher():
        """
        Start watcher if stopped, stop it if running.

        Returns:
            (new_state: 'running'|'stopped', error_message: str|None)
        """
        status = MCPService.watcher_status()
        if status.get('error'):
            return 'unknown', status['error']
        # The button is the user's opt-in (or opt-out) for later Revit
        # sessions too: the watcher never starts on its own otherwise.
        try:
            from core.file_watcher import set_auto_start
        except Exception:
            set_auto_start = None
        if status['running']:
            ok, err = MCPService.stop_watcher()
            if ok and set_auto_start:
                set_auto_start(False)
            return ('stopped' if ok else 'running'), err
        else:
            ok, err = MCPService.start_watcher()
            if ok and set_auto_start:
                set_auto_start(True)
            return ('running' if ok else 'stopped'), err

    # ── Config & paths ─────────────────────────────────────────────────────────

    @staticmethod
    def deploy_bridge():
        """
        Copy the extension's core/bridge.py to the machine-stable location
        %APPDATA%/T3LabAI/bridge.py (next to mcp_token.txt / mcp_paths.json).

        The Claude Desktop config points at the deployed copy, never inside
        the extension folder — anyone can download the extension anywhere on
        their machine, and updating/moving/re-cloning it never breaks the MCP
        connection. Content-compared before writing. Called from Connect
        only: it always takes ownership, so startup.py refreshes through
        bridge_deploy.refresh() instead (T3Lab and Lite share the folder).

        hub_store.py (t3lab_hub) goes with it, and this extension becomes the
        bridge's owner, so startup.py keeps it current (lib/bridge_deploy.py).

        Returns:
            (deployed_path: str|None, error: str|None)
        """
        _ensure_lib_in_path()
        import bridge_deploy
        deployed, error, _written = bridge_deploy.deploy(
            _get_paths_module().settings_dir(), os.path.dirname(_source_bridge_path()))
        return deployed, error

    @staticmethod
    def config_snippet(port=None, fmt='json', server='revit'):
        """
        Return a ready-to-paste MCP server entry for this machine.

        Args:
            port (int|None): Port number to embed. Reads from running server if None.
                Ignored for an Autodesk app bridge (it finds its app itself).
            fmt (str): 'json' for the "mcpServers" block used by Claude Desktop,
                Antigravity, Cursor, Windsurf and Claude Code; 'toml' for the
                `[mcp_servers.<name>]` table used by ChatGPT's Codex;
                'claude_code' for a `claude mcp add` command line.
            server (str): 'revit' (t3lab-revit) or an AUTODESK_APPS key.

        Returns:
            str: Formatted snippet.
        """
        name = _server_name(server)
        fmt = str(fmt).lower()
        if name in _BRIDGE_SERVERS:
            python = _find_python_executable()
            bridge = _app_bridge_path(server)
            if fmt == 'toml':
                return _codex_block(python, bridge, 0, name).rstrip('\n')
            if fmt == 'claude_code':
                return 'claude mcp add --scope user {} -- "{}" -I "{}"'.format(
                    name, python, bridge)
            from core import jsonsafe
            return jsonsafe.dumps(
                {'mcpServers': {name: _server_entry(python.replace('\\', '/'),
                                                    bridge, 0, name)}},
                indent=2)

        if port is None:
            try:
                server = _get_server()
                port   = server.port
            except Exception:
                port = 48884

        bridge = _get_bridge_path()

        # --agent like Connect writes: without it a pasted entry reads "Not
        # connected" and auto-connect rewrites it.
        if fmt == 'claude_code':
            return 'claude mcp add --scope user {} -- "{}" -E "{}" {} --agent={}'.format(
                name, _find_python_executable(), bridge, port,
                _client_spec('claudecode')['agent'])
        if fmt == 'toml':
            # Codex reads real TOML — Windows backslashes must stay escaped.
            return _codex_block(_find_python_executable(), bridge, port,
                                agent=_client_spec('chatgpt')['agent']).rstrip('\n')

        python = _find_python_executable().replace('\\', '/')
        # The same entry configure_client() writes (-E and an empty
        # PYTHONPATH keep pyRevit's paths out of the bridge's Python), built
        # with a JSON encoder: pasted by hand, a raw Windows path such as
        # C:\Users\... was invalid JSON.
        snippet = {'mcpServers': {
            MCP_SERVER_NAME: _server_entry(python, bridge, port,
                                           agent=_client_spec('claude')['agent'])}}
        from core import jsonsafe
        return jsonsafe.dumps(snippet, indent=2)

    @staticmethod
    def data_dir():
        """Return the T3Lab_AI_Data directory path (created if absent)."""
        d = _get_data_dir()
        try:
            if not os.path.isdir(d):
                os.makedirs(d)
        except OSError:
            pass
        return d

    @staticmethod
    def open_data_dir():
        """Open the T3Lab_AI_Data directory in the system file explorer."""
        d = MCPService.data_dir()
        try:
            import subprocess
            import platform
            if platform.system() == 'Windows':
                subprocess.Popen(['explorer', d])
            elif platform.system() == 'Darwin':
                subprocess.Popen(['open', d])
            else:
                subprocess.Popen(['xdg-open', d])
            return True, None
        except Exception as ex:
            return False, str(ex)

    # ── AI client auto-configure (Claude Desktop · ChatGPT/Codex · Antigravity) ─

    @staticmethod
    def clients():
        """Return [(key, label, fmt)] for every auto-configurable MCP client."""
        return [(c['key'], c['label'], c['fmt']) for c in AI_CLIENTS]


    @staticmethod
    def autodesk_apps():
        """[(key, label, server name)] of the Autodesk apps the tab lists."""
        return [(a[0], a[1], a[2]) for a in AUTODESK_APPS]

    @staticmethod
    def app_bridge_status(app='autocad'):
        """
        Is this Autodesk app's add-in bridge deployed on this machine?

        Returns:
            dict: installed (bool), path (str), label, server, hint,
            installable (Connect can install it), years (versions found on this PC)
        """
        spec = _APP_BY_KEY[app]
        path = _app_bridge_path(app)
        try:
            from Services import addin_installer
            installable = spec[3] in addin_installer.PACKAGES
            years = addin_installer.installed_years(app)
        except Exception:
            installable, years = False, []
        return {'installed': os.path.isfile(path), 'path': path, 'label': spec[1],
                'server': spec[2], 'hint': spec[4], 'installable': installable,
                'years': years}

    @staticmethod
    def install_addin(app='autocad', retry=True):
        """
        Download and install the app's T3Lab add-in (bundle + bridge) from its
        GitHub release (Services/addin_installer.py).

        `retry` False: repeat a failure of the last 10 minutes instead of waiting for
        the network again (Connect all, once per AI app).

        Returns:
            (success: bool, message: str)
        """
        spec = _APP_BY_KEY[app]
        failed = _addin_failed.get(spec[3])
        if not retry and failed and time.time() - failed[0] < _ADDIN_REFRESH_S:
            return False, failed[1]
        ok, msg = MCPService._install_addin(spec)
        if ok:
            _addin_failed.pop(spec[3], None)
        else:
            _addin_failed[spec[3]] = (time.time(), msg)
        return ok, msg

    @staticmethod
    def _install_addin(spec):
        try:
            from Services import addin_installer
        except Exception as ex:
            return False, 'Add-in installer unavailable: {}'.format(ex)
        if spec[3] not in addin_installer.PACKAGES:
            return False, ('There is no T3Lab MCP package for {} that Connect can install.'.format(spec[1]))
        try:
            source = _get_paths_module().load_settings().get(spec[3] + '_addin_url')
        except Exception:
            source = None
        try:
            result = addin_installer.install(spec[3], source=source)
        except addin_installer.InstallError as ex:
            return False, '{} add-in not installed: {}'.format(spec[1], ex)
        except Exception as ex:
            return False, '{} add-in install failed: {}'.format(spec[1], ex)
        _addin_refreshed[spec[3]] = (time.time(), result)
        return True, addin_installer.summary(result)

    # Set by configure_client when Connect updated the add-in; MCP Control shows it.
    last_addin_note = ''

    @staticmethod
    def update_addin(app='autocad', force=False):
        """
        Bring an installed add-in up to its latest release (Connect). Never
        fatal: the installed copy keeps working offline.

        force: the user clicked one app's Connect / Update, so download now
        (no _ADDIN_REFRESH_S wait) and always say what happened.

        Returns:
            str: what changed. Without force, '' when nothing did or the check
            was skipped.
        """
        spec = _APP_BY_KEY[app]
        last = _addin_refreshed.get(spec[3])
        if not force and last and time.time() - last[0] < _ADDIN_REFRESH_S:
            return ''
        ok, msg = MCPService.install_addin(app)
        if not ok:
            _addin_refreshed[spec[3]] = (time.time(), None)
            return ('Add-in not updated, the installed one is kept: {}'.format(msg)
                    if force else '')
        result = _addin_refreshed[spec[3]][1]
        if result.get('written') or result.get('locked'):
            return msg
        if not force:
            return ''
        return 'The T3Lab add-in {} is already the latest.'.format(
            result.get('version') or '').replace('  ', ' ')

    @staticmethod
    def cad_bridge_status():
        """AutoCAD's app_bridge_status() (kept for older callers)."""
        return MCPService.app_bridge_status('autocad')

    @staticmethod
    def scan_clients():
        """[(key, label, installed)] for every AI_CLIENTS app, from its folders on
        this PC. An app whose config file already exists counts as installed."""
        out = []
        for spec in AI_CLIENTS:
            found = False
            try:
                found = bool(spec['presence']()) or any(
                    os.path.isfile(p) for p in spec['candidates']())
            except Exception:
                found = False
            out.append((spec['key'], spec['label'], found))
        return out

    @staticmethod
    def client_status(key, server='revit'):
        """
        Check one client's configuration status for `server` ('revit' or an AUTODESK_APPS key).

        Returns:
            dict: key, label, fmt, path, file_exists, configured, ready,
            problem, error. configured = the entry is in the file; ready = it
            would also start here (its Python and bridge.py exist); problem
            says why not.
        """
        label, fmt = key, 'json'
        try:
            name  = _server_name(server)
            spec  = _client_spec(key)
            label = spec['label']
            fmt   = spec['fmt']
            path  = _resolve_client_path(spec)
        except Exception as ex:
            return {'key': key, 'label': label, 'fmt': fmt, 'path': '', 'file_exists': False,
                    'configured': False, 'ready': False, 'problem': '', 'error': str(ex)}

        base = {'key': key, 'label': label, 'fmt': fmt, 'path': path,
                'ready': False, 'problem': ''}
        if not os.path.isfile(path):
            base.update({'file_exists': False, 'configured': False, 'error': None})
            return base
        try:
            configured = _read_back_ok(path, fmt, name)
            base.update({'file_exists': True, 'configured': configured, 'error': None})
        except Exception as ex:
            base.update({'file_exists': True, 'configured': False,
                         'error': 'Parse error: {}'.format(ex)})
            return base
        if configured:
            try:
                base['problem'] = _entry_problem(path, fmt, name)
            except Exception:
                base['problem'] = ''        # a hand-written form we cannot read: no false alarm
            base['ready'] = not base['problem']
        return base


    @staticmethod
    def configure_client(key, port=None, server='revit', fresh_addin=False):
        """
        Write the `server` entry (t3lab-revit / t3lab-cad-mcp / ...) into one
        client's config file.

        Creates the file and its directory if absent, merges with existing
        entries, and keeps a one-time `<path>.t3lab-backup` of the original.
        Another T3Lab MCP: refuses when its bridge is not deployed. Every server: refuses
        Claude Desktop while it runs (it would drop the entry on quit), unless
        the entry is already there unchanged.

        fresh_addin: True for one app's Connect / Update click (an installed
        T3Lab MCP package is downloaded again now, not at most every
        10 minutes); None is Revit startup: an installed add-in is not
        downloaded and a deployed Revit bridge keeps its owner.

        Returns:
            (success: bool, message: str) — config path on success, error text
            on failure.
        """
        try:
            name = _server_name(server)
            spec = _client_spec(key)
        except Exception as ex:
            return False, str(ex)

        try:
            python = _find_python_executable()
            if fresh_addin is not None and not _is_python(python):
                # A click on Connect: fetch a Python now (startup does it in
                # the background, see auto_connect_clients).
                python = MCPService.install_python()[0] or python
            path   = _resolve_client_path(spec)
            if name in _BRIDGE_SERVERS:
                port = 0
                app = _APP_BY_KEY[server]
                bridge = _app_bridge_path(server)
                MCPService.last_addin_note = ''
                if not os.path.isfile(bridge):
                    ok, msg = MCPService.install_addin(server, retry=False)
                    if not ok:
                        return False, msg
                    MCPService.last_addin_note = msg
                elif fresh_addin is not None:
                    MCPService.last_addin_note = (
                        MCPService.update_addin(server, force=True) if fresh_addin
                        else MCPService.update_addin(server))
                if not os.path.isfile(bridge):
                    return False, ('{} add-in not installed ({} is missing) — {}'.format(
                        app[1], bridge, app[4]))
            else:
                if port is None:
                    try:
                        port = _get_server().port
                    except Exception:
                        port = 48884
                bridge = (_get_bridge_path() if fresh_addin is not None
                          else _get_bridge_path(take_ownership=False))

            # Every server, Revit too: Claude Desktop saves its config when it
            # quits, and that drops an entry written while it ran.
            agent = None if name in _BRIDGE_SERVERS else spec.get('agent')
            if key == 'claude' and _claude_desktop_running():
                # Update with nothing to change (the add-in was refreshed
                # above): the entry Claude Desktop loaded is still right.
                if _json_entry_is_current(path, python, bridge, port, name, agent):
                    return True, path
                return False, ('Claude Desktop is running and would drop the entry '
                               'when it quits — quit it from the tray icon, then Connect again')

            if spec['fmt'] == 'toml':
                _write_toml_config(path, python, bridge, port, name, agent)
            else:
                _write_json_config(path, python, bridge, port, name, agent)
            if not _read_back_ok(path, spec['fmt'], name):
                return False, '{} was written but holds no {} entry when read back'.format(path, name)
            return True, path
        except Exception as ex:
            return False, str(ex)

    # ── CLI (core/tool_cli.py CLI_APPS, docs/cli.md) ────────────────────

    CLI_MCP_KEY = {'codex': 'chatgpt', 'antigravity': 'antigravity', 'copilot': 'copilot'}

    @staticmethod
    def _claude_code_has_mcp():
        """~/.claude.json holds our user-wide entry. Read only: Claude Code rewrites that
        file while it runs."""
        try:
            return _json_is_configured(os.path.join(_home(), '.claude.json'))
        except Exception:
            return False

    @staticmethod
    def cli_apps(last=None):
        """[tool_cli.app_status() + 'mcp' (the app also loads our MCP server) + 'last'].
        `last`: {agent id: ('CLI' | 'MCP', epoch)}, see MCPControlDialog.last_connections."""
        from core import tool_cli
        out = []
        for app in tool_cli.CLI_APPS:
            key = app[0]
            row = tool_cli.app_status(key)
            client = MCPService.CLI_MCP_KEY.get(key)
            row['mcp'] = (bool(MCPService.client_status(client).get('configured')) if client
                          else MCPService._claude_code_has_mcp())
            row['last'] = (last or {}).get(app[2] or key)
            out.append(row)
        return out

    _CLI_REMOVED_KEY = 'cli_removed'             # apps whose skill the user took out
    _CLI_OFF_KEY = 'connection_mode_mcp_off'     # clients the CLI mode disconnected

    @staticmethod
    def connection_mode():
        from core import tool_cli
        return tool_cli.connection_mode(_get_paths_module().load_settings())

    @staticmethod
    def set_connection_mode(mode, port=None):
        """Apply 'hybrid' | 'cli' | 'mcp' (core/tool_cli.py MODES) to the apps with a shell
        found on this PC: (names done, ['<app>: <reason>'] failed). Chat apps keep MCP in
        every mode; leaving 'cli' puts back the MCP entries it took out."""
        from core import tool_cli
        if mode not in tool_cli.MODES:
            raise ValueError('Unknown mode: {}'.format(mode))
        paths = _get_paths_module()
        off = [k for k in (paths.load_settings().get(MCPService._CLI_OFF_KEY) or [])
               if k in MCPService.CLI_MCP_KEY.values()]
        # An app whose skill the user removed stays without it until they pick another mode.
        removed = [] if mode != MCPService.connection_mode() else list(
            paths.load_settings().get(MCPService._CLI_REMOVED_KEY) or [])
        done, failed = [], []
        for app in tool_cli.CLI_APPS:
            key, label = app[0], app[1]
            if key in removed and mode != 'mcp':
                continue
            status = tool_cli.app_status(key)
            client = MCPService.CLI_MCP_KEY.get(key)
            if not (status['found'] or status['installed'] or client in off):
                continue
            ok, msg = (MCPService.remove_cli(key) if mode == 'mcp'
                       else MCPService.setup_cli(key))
            if ok and client and mode == 'cli':         # never both off: the skill is in place
                had = MCPService.client_status(client).get('configured')
                ok, msg = MCPService.disconnect_client(client)
                if ok and had and client not in off:
                    off.append(client)
            elif client in off and mode != 'cli':
                back, why = MCPService.configure_client(client, port=port)
                if back:
                    off.remove(client)
                ok, msg = ok and back, msg if not ok else why
            if ok:
                done.append(label)
            else:
                failed.append('{}: {}'.format(label, msg))
        paths.set_settings({tool_cli.MODE_KEY: mode, MCPService._CLI_OFF_KEY: off,
                            MCPService._CLI_REMOVED_KEY: removed})
        return done, failed

    @staticmethod
    def remember_cli_choice(key, removed):
        """The user removed (or set up) one app's skill by hand."""
        paths = _get_paths_module()
        keys = [k for k in (paths.load_settings().get(MCPService._CLI_REMOVED_KEY) or [])
                if k != key]
        paths.set_setting(MCPService._CLI_REMOVED_KEY, keys + [key] if removed else keys)

    @staticmethod
    def setup_cli(key):
        """Deploy the bridge and write the CLI skill for one app: (ok, path or error)."""
        from core import tool_cli
        try:
            python = _find_python_executable()
            problem = _python_problem(python)
            if problem:
                return False, problem
            return True, tool_cli.install_app(key, python, _get_bridge_path())
        except Exception as ex:
            return False, str(ex)

    @staticmethod
    def remove_cli(key):
        from core import tool_cli
        try:
            tool_cli.remove_app(key)
            return True, ''
        except Exception as ex:
            return False, str(ex)

    @staticmethod
    def disconnect_client(key):
        """Take only the t3lab-revit entry out of one app's MCP config: (ok, path or error).
        Connect puts it back."""
        try:
            spec = _client_spec(key)
            path = _resolve_client_path(spec)
            # _read_back_ok is False for our entries from before --agent: look for any.
            if not os.path.isfile(path) or not _has_entry(path, spec['fmt']):
                return True, path
            (_remove_toml_entry if spec['fmt'] == 'toml' else _remove_json_entry)(path)
            if _has_entry(path, spec['fmt']):
                return False, '{} still holds the entry'.format(path)
            return True, path
        except Exception as ex:
            return False, str(ex)

    @staticmethod
    def connect_result(key, ok, message, server='revit'):
        """
        configure_client's (ok, message) checked against the file as it is now.

        Returns:
            dict: key, label, ok, ready, problem, path, message — ready only
            when the entry is there and would start on this PC.
        """
        status = MCPService.client_status(key, server=server)
        ready = bool(ok and status.get('configured') and status.get('ready'))
        return {'key': key, 'label': status.get('label') or key, 'ok': ok, 'ready': ready,
                'problem': (status.get('problem') or '') if ok else '',
                'path': status.get('path') or '', 'message': message}

    @staticmethod
    def connect_message(results, app_label, server_name):
        """The status line under the Connect buttons, from connect_result() dicts."""
        def _why(r, where=''):
            if not r['ok']:
                return 'failed — {}'.format(r['message'])
            return 'entry written{}, but {}'.format(where, r['problem'] or 'it is not ready')

        if len(results) == 1:
            r = results[0]
            if r['ready']:
                return '{0} connected to {1} ({2}). Restart {0} so it loads {3}.'.format(
                    r['label'], app_label, r['path'], server_name)
            return '{}: {}.'.format(r['label'], _why(r, ' to ' + r['path']))
        ready = [r['label'] for r in results if r['ready']]
        if len(ready) == len(results):
            return 'Connected {} apps to {}. Restart them so they load {}.'.format(
                len(results), app_label, server_name)
        groups = []                                 # apps with the same reason share one clause
        for r in results:
            if r['ready']:
                continue
            why = _why(r)
            for g in groups:
                if g[0] == why:
                    g[1].append(r['label'])
                    break
            else:
                groups.append((why, [r['label']]))
        head = 'Ready {} of {}{}.'.format(
            len(ready), len(results), ' ({})'.format(', '.join(ready)) if ready else '')
        return '{} {}'.format(head, ' · '.join(
            '{}: {}'.format(', '.join(labels), why) for why, labels in groups))

    @staticmethod
    def configure_all_clients(port=None, server='revit', keys=None):
        """
        Configure every registered client (or only `keys`) in one go.

        Returns:
            list[dict]: connect_result() per client (key, label, ok, ready, problem, path, message).
        """
        results = []
        note = ''
        specs = [sp for sp in AI_CLIENTS if keys is None or sp['key'] in keys]
        for i, spec in enumerate(specs):
            # One download for the whole round: the first client fetches the
            # add-in, the others find it fresh.
            ok, msg = MCPService.configure_client(spec['key'], port=port, server=server,
                                                  fresh_addin=(i == 0))
            note = note or MCPService.last_addin_note
            results.append(MCPService.connect_result(spec['key'], ok, msg, server=server))
        MCPService.last_addin_note = note
        return results

    # ── Connect by itself (owner, 2026-11-23: nobody configures by hand) ──────

    @staticmethod
    def auto_connect_enabled():
        """mcp_paths.json "auto_connect_clients": false turns it off (default on)."""
        try:
            return _get_paths_module().load_settings().get('auto_connect_clients') is not False
        except Exception:
            return True

    @staticmethod
    def auto_connect_clients(port=None):
        """
        Revit startup: write the T3Lab entry into every AI app installed on
        this PC that does not have it yet, so nobody clicks Connect.

        Never creates a config for an app that is not installed, never touches
        an entry that is already there (a second Revit on another port leaves
        the first one's entry), never downloads an add-in. The entry of another
        T3Lab MCP (AUTODESK_APPS) is written too when its bridge is already
        installed. Everything
        configure_client refuses (Claude Desktop running, a file that does not
        parse) is skipped and tried again at the next start.

        With something to connect and no Python 3 for the bridge, nothing is
        written and the one result carries 'need_python': True -- startup.py
        then runs install_python() in the background and calls this again.

        Returns:
            list[dict]: label, server, ok, message -- one per entry written or
            refused; apps that need nothing are not listed.
        """
        out = []
        if not MCPService.auto_connect_enabled():
            return out
        servers, names = ['revit'], set()
        for app in AUTODESK_APPS:
            # Civil 3D shares AutoCAD's server: one entry per server name.
            if app[2] not in names and os.path.isfile(_app_bridge_path(app[0])):
                names.add(app[2])
                servers.append(app[0])
        pending = []
        # CLI mode took these apps' Revit entry out on purpose.
        cli_only = (set(MCPService.CLI_MCP_KEY.values())
                    if MCPService.connection_mode() == 'cli' else set())
        for spec in AI_CLIENTS:
            for server in servers:
                if server == 'revit' and spec['key'] in cli_only:
                    continue
                try:
                    status = MCPService.client_status(spec['key'], server=server)
                    if status.get('configured') or status.get('error'):
                        continue
                    if 'installed' in spec:
                        here = spec['installed']()
                    else:
                        folder = os.path.dirname(status.get('path') or '')
                        here = bool(folder) and os.path.isdir(folder)
                    if here:
                        pending.append((spec, server))
                except Exception:
                    continue
        if not pending:
            return out
        try:
            has_python = _is_python(_find_python_executable())
        except Exception:
            has_python = False
        if not has_python:
            return [{'label': 'AI apps', 'server': MCP_SERVER_NAME, 'ok': False,
                     'need_python': True,
                     'message': 'no Python 3 found for the MCP bridge'}]
        note = MCPService.last_addin_note
        for spec, server in pending:
            try:
                ok, msg = MCPService.configure_client(
                    spec['key'], port=port, server=server, fresh_addin=None)
            except Exception as ex:
                ok, msg = False, str(ex)
            out.append({'label': spec['label'], 'server': SERVERS[server],
                        'ok': ok, 'message': msg})
        MCPService.last_addin_note = note
        return out

    @staticmethod
    def install_python():
        """
        No Python 3 on this PC: unpack the newest official one into
        %APPDATA%/T3LabAI/python for the bridge (Services/python_installer.py).
        mcp_paths.json "auto_install_python": false turns it off.

        Returns:
            (path: str, message: str) -- path is '' when nothing was installed.
        """
        try:
            paths = _get_paths_module()
            settings = paths.load_settings()
            if settings.get('auto_install_python') is False:
                return '', 'Python download is turned off (auto_install_python)'
            from Services import python_installer
            if not python_installer.supported():
                return '', 'Python can only be installed by T3Lab on Windows'
            exe = python_installer.find() or python_installer.install(
                source=settings.get('python_package_url'))
            paths.set_setting('python_executable', exe)
            return exe, 'Python installed for the MCP bridge: {}'.format(exe)
        except Exception as ex:
            return '', 'Python was not installed: {}'.format(ex)

    @staticmethod
    def python_status():
        """
        The Python the bridge would use, for MCP Control. Installs nothing.

        Returns:
            dict: state 'ok' | 'private' (T3Lab's own copy) | 'missing' (also
            a lone Store alias) | 'broken' (does not run); path; version; download (bool);
            at_start (bool: Revit start may download too).
        """
        path = _find_python_executable()
        try:
            download = _get_paths_module().load_settings().get('auto_install_python') is not False
        except Exception:
            download = True
        out = {'state': 'missing', 'path': '', 'version': '', 'download': download,
               'at_start': MCPService.auto_connect_enabled()}
        if not (os.path.isabs(path) and _is_python(path)):
            return out                    # never run the alias: it opens the Store
        out['path'] = path
        version = _interpreter_version(path)
        if not version:
            out['state'] = 'broken'
            return out
        from Services import python_installer
        own = os.path.normcase(os.path.abspath(python_installer.private_dir())) + os.sep
        out['version'] = '.'.join(str(v) for v in version)
        out['state'] = 'private' if os.path.normcase(os.path.abspath(path)).startswith(own) else 'ok'
        return out

    # ── Backwards-compatible Claude Desktop wrappers ──────────────────────────


    # ── Combined snapshot (for dashboard widgets) ──────────────────────────────

