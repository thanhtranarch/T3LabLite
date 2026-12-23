# -*- coding: utf-8 -*-
"""Command-line agents started from Agent Studio (docs/agent-studio.md).

The person clicks Start on one task: `claude -p` or `codex exec` runs once, with the
T3Lab MCP server only, takes that task from the board and reports back to it.

* argv is a fixed list and the prompt goes through stdin: on Windows an npm install is a
  .cmd file, so text in an argument would pass through cmd.exe. The prompt holds the task
  number only, never text an agent wrote.
* Nobody watches this chat, so the tier is at most `trusted` (no send_code_to_revit);
  Revit's own approval cards and the agent's profile apply as always.
* No built-in tools for Claude, a read-only sandbox for Codex.

Standard library only, CPython 3, outside Revit. Test: lite_guard/test_agent_runner.py.
"""
import json
import os
import re
import shutil
import signal
import subprocess
import sys
import threading
import time

SERVER = 't3lab-revit'          # = Services.mcp_service.MCP_SERVER_NAME
MAX_DESIGN_S = 5 * 60         # one garden object (core/garden.py)
MAX_RUN_S = 60 * 60             # a run costs the person's credit: it never goes on for ever
OUTPUT_CHARS = 1500
NAMES = {'claude-code': 'claude', 'codex': 'codex'}
PROMPT = ('Use only the T3Lab MCP tools. Call t3lab_tasks with action "take" and task {n}. '
          'Do that task in Revit and nothing else. Then call t3lab_tasks with action "done", '
          'task {n} and a short result; if you could not finish, also failed = true and the '
          'reason. Nobody reads this chat while you work, so do not ask questions.\n')


class RunError(Exception):
    def __init__(self, message, code='run_unavailable'):
        Exception.__init__(self, message)
        self.payload = {'error': message, 'error_code': code}


def find_exe(name):
    """The program, also where its installer puts it when Revit's PATH is older."""
    home = os.path.expanduser('~')
    extra = [os.path.join(home, '.local', 'bin'),
             os.path.join(os.environ.get('APPDATA') or home, 'npm')]
    return shutil.which(name) or shutil.which(name, path=os.pathsep.join(extra))


def codex_connected():
    path = os.path.join(os.environ.get('CODEX_HOME') or
                        os.path.join(os.path.expanduser('~'), '.codex'), 'config.toml')
    try:
        with open(path, encoding='utf-8-sig') as f:
            return re.search(r'^\s*\[mcp_servers\."?{}"?\]'.format(re.escape(SERVER)),
                             f.read(), re.M) is not None
    except (OSError, ValueError):
        return False


def command(agent, exe, folder, bridge, tier):
    """argv; writes the MCP config Claude Code reads into `folder`."""
    if agent == 'claude-code':
        config = os.path.join(folder, 'claude_mcp.json')
        with open(config, 'w', encoding='utf-8') as f:
            json.dump({'mcpServers': {SERVER: {
                'type': 'stdio', 'command': sys.executable,
                'args': ['-E', bridge, '--agent=claude-code', '--toolset=full'],
                'env': {'T3LAB_TIER': tier, 'T3LAB_STUDIO_RUN': '1'}}}}, f)
        return [exe, '-p', '--strict-mcp-config', '--mcp-config', config, '--tools', '',
                '--allowedTools', 'mcp__' + SERVER, '--permission-mode', 'dontAsk',
                '--no-session-persistence', '--output-format', 'text']
    server = 'mcp_servers.{}.'.format(SERVER)       # the entry MCP Control > Connect wrote
    return [exe, 'exec', '--skip-git-repo-check', '--ephemeral', '--sandbox', 'read-only',
            '--color', 'never', '-c', server + 'default_tools_approval_mode=approve',
            '-c', server + 'env.T3LAB_TIER=' + tier,
            '-c', server + 'env.T3LAB_STUDIO_RUN="1"', '-']


def design_command(agent, exe, folder):
    """argv of a run that only answers: no tool, no T3Lab server."""
    if agent == 'claude-code':
        config = os.path.join(folder, 'no_mcp.json')
        with open(config, 'w', encoding='utf-8') as f:
            json.dump({'mcpServers': {}}, f)
        return [exe, '-p', '--strict-mcp-config', '--mcp-config', config, '--tools', '',
                '--permission-mode', 'dontAsk', '--no-session-persistence',
                '--output-format', 'text']
    off = ['-c', 'mcp_servers.{}.enabled=false'.format(SERVER)] if codex_connected() else []
    return [exe, 'exec', '--skip-git-repo-check', '--ephemeral', '--sandbox', 'read-only',
            '--color', 'never'] + off + ['-']


class Runner(object):
    """board: task_board.Board; tier(agent): the highest tier its profile allows."""

    def __init__(self, board, folder, bridge, tier, clock=time.time, find=find_exe):
        self.board, self.folder, self.bridge = board, os.path.join(folder, 'runs'), bridge
        self._tier, self._clock, self._find = tier, clock, find
        self._lock = threading.Lock()
        self._runs = {}             # agent -> its last run
        self._looked = (0, {})
        self._design = None         # the object being designed now

    def available(self):
        """{agent: '' when it can start, else what is missing}. Looked up every 30 s."""
        at, found = self._looked
        if not found or self._clock() - at > 30:
            for agent, name in NAMES.items():
                found[agent] = '' if self._find(name) else (
                    'The {} command was not found on this PC.'.format(name))
            if not found['codex'] and not codex_connected():
                found['codex'] = 'Connect Codex in MCP Control first.'
            self._looked = (self._clock(), found)
        return dict(found)

    def designers(self):
        """The command-line agents of this PC that can design a garden object."""
        self.available()
        return [a for a, name in NAMES.items() if self._find(name)]

    def design(self, agent, prompt, done):
        """Ask one agent once, with the person's own words on stdin; done(text, error)
        runs on another thread. Uses the person's plan or credit."""
        exe = self._find(NAMES[agent]) if agent in NAMES else None
        if not exe:
            raise RunError('Claude Code or Codex was not found on this PC.')
        with self._lock:
            if self._design is not None and self._design.poll() is None:
                raise RunError('It is still making the last object.', 'run_busy')
            os.makedirs(self.folder, exist_ok=True)
            proc = self._popen(design_command(agent, exe, self.folder), subprocess.PIPE)
            self._design = proc

        def wait():
            try:
                out = proc.communicate(prompt.encode('utf-8'), MAX_DESIGN_S)[0]
                error = '' if proc.returncode == 0 else 'stopped'
            except subprocess.TimeoutExpired:
                self._kill(proc)
                out, error = proc.communicate()[0], 'timeout'
            except OSError as ex:
                out, error = b'', '{}'.format(ex)
            done(out.decode('utf-8', 'replace'), error)
        threading.Thread(target=wait, daemon=True).start()

    def _popen(self, argv, out):
        env = dict((k, v) for k, v in os.environ.items()
                   if k not in ('PYTHONPATH', 'PYTHONHOME', 'T3LAB_AGENT', 'T3LAB_TURBO'))
        own = ({'creationflags': subprocess.CREATE_NO_WINDOW} if os.name == 'nt'
               else {'start_new_session': True})
        return subprocess.Popen(argv, stdin=subprocess.PIPE, stdout=out,
                                stderr=subprocess.STDOUT, cwd=self.folder, env=env, **own)

    def start(self, agent, task):
        reason = self.available().get(agent, 'Only Claude Code and Codex can start from here.')
        if reason:
            raise RunError(reason)
        with self._lock:
            run = self._runs.get(agent)
            if run is not None and run['ended'] is None:
                raise RunError('It is still working on task {}.'.format(run['task']), 'run_busy')
            data = self.board.read()
            item = self.board._find(data, task)
            if not self.board._ready(data, item):
                raise RunError('Task {} cannot start now: {}.'.format(
                    item['id'], self.board._why(data, item)), 'task_not_ready')
            if item['who'] != agent:
                self.board.assign(item['id'], agent)
            os.makedirs(self.folder, exist_ok=True)
            tier = 'read' if self._tier(agent) == 'read' else 'trusted'
            argv = command(agent, self._find(NAMES[agent]), self.folder, self.bridge, tier)
            log = os.path.join(self.folder, agent + '.log')
            with open(log, 'wb') as out:
                proc = self._popen(argv, out)
            run = {'agent': agent, 'task': item['id'], 'started': self._clock(), 'ended': None,
                   'state': 'running', 'proc': proc, 'log': log}
            self._runs[agent] = run
        try:
            proc.stdin.write(PROMPT.format(n=item['id']).encode('utf-8'))
            proc.stdin.close()
        except OSError:
            pass                        # it ended at once: the log says why
        threading.Thread(target=self._wait, args=(run,), daemon=True).start()
        return self.view(run)

    def _wait(self, run):
        try:
            code = run['proc'].wait(MAX_RUN_S)
        except subprocess.TimeoutExpired:
            run['state'] = 'timeout'
            self._kill(run['proc'])
            code = run['proc'].wait()
        self._finish(run, code)

    def _finish(self, run, code):
        """The board gets back a task the run left open; it never counts as done."""
        try:
            item = self.board._find(self.board.read(), run['task'])
            left = item['who'] == run['agent'] and item['status'] in ('working', 'todo')
            if left and item['status'] == 'working':
                self.board.assign(item['id'], run['agent'])
        except Exception:
            left = False
        if run['state'] == 'running':
            run['state'] = 'failed' if code or left else 'finished'
        run['output'] = self._output(run['log'])
        run['ended'] = self._clock()

    @staticmethod
    def _output(path):
        try:
            with open(path, 'rb') as f:
                text = f.read()[-OUTPUT_CHARS * 4:].decode('utf-8', 'replace').strip()
        except OSError:
            return ''
        return re.sub(r'\x1b\[[0-9;]*[A-Za-z]', '', text)[-OUTPUT_CHARS:]

    @staticmethod
    def _kill(proc):
        """The program and what it started (claude.cmd -> node -> the bridge)."""
        if proc.poll() is not None:
            return
        try:
            if os.name == 'nt':
                subprocess.call(['taskkill', '/T', '/F', '/PID', str(proc.pid)],
                                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                creationflags=subprocess.CREATE_NO_WINDOW)
            else:
                os.killpg(proc.pid, signal.SIGKILL)
        except OSError:
            proc.kill()

    def stop(self, agent):
        run = self._runs.get(agent)
        if run is None or run['ended'] is not None:
            raise RunError('It is not running.', 'run_not_found')
        run['state'] = 'stopped'
        self._kill(run['proc'])
        return self.view(run)

    def stop_all(self):
        if self._design is not None:
            self._kill(self._design)
        for run in list(self._runs.values()):
            if run['ended'] is None:
                run['state'] = 'stopped'
                self._kill(run['proc'])
                self._finish(run, None)

    def busy(self):
        return (any(r['ended'] is None for r in self._runs.values())
                or (self._design is not None and self._design.poll() is None))

    @staticmethod
    def view(run):
        return dict((k, run.get(k)) for k in ('agent', 'task', 'state', 'started', 'ended',
                                              'output'))

    def views(self):
        return [self.view(r) for r in list(self._runs.values())]
