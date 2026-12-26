# -*- coding: utf-8 -*-
"""Agent Studio: a 3D office in its own window where the AI agents work
(docs/agent-studio.md).

`bridge.py studio` serves agent_studio.html on 127.0.0.1, outside Revit. It shows
what is known, nothing guessed: /health (who holds Revit, who waits), the audit log
(calls that finished), the task board, pending approvals and the agents it started
(agent_runner.py). It changes only the board, approvals, the agents' colours and its own objects. Text written by agents is sent as JSON and shown
with textContent. Test: lite_guard/test_agent_studio.py.
"""
import collections
import glob
import hmac
import io
import json
import os
import re
import threading
import time
import uuid
from concurrent.futures import ThreadPoolExecutor

DEFAULT_PORT = 48871            # 48880 = MCP router, 48884-48892 = Revit servers
PORT_TRIES = 8
PAGE_FILE, THREE_FILE = 'agent_studio.html', 'three.min.js'
RUNNING_FILE = 'studio.json'    # {port, token} of the Studio that is up
READS_FILE = 'reads.json'       # agent -> time of its last data hub read
TOKEN_HEADER = 'X-T3Lab-Studio'
LOCAL_HOSTS = ('127.0.0.1', 'localhost', '[::1]', '::1')
MAX_BODY = 256 * 1024
POLL_S = 0.6                    # /health of the Revit windows found
SCAN_S = 6                      # all ports: a refused connect takes ~2 s on Windows
SLEEP_AFTER_S = 15              # no page asked: stop probing Revit
TAIL_BYTES = 1024 * 1024
LOG_KEPT = 2000
INBOX_S = 5                     # how often the hand-over folder is read
TWIN_S = 15 * 60                # two sessions of one app this close are shown as two agents
SETUP_KEY = 't3lab_setup'       # marks a setup file (Objects > Export setup)
LOG_PAGE = 500                  # calls one Log page request returns
TOKENS_S = 10
WISH_CHARS = 600
SEEN_S = 8 * 3600               # an agent stays in the garden this long after a call
ID_RE = re.compile(r'^[\w.@/-]{1,60}$')

ASSIGNABLE = ('claude-desktop', 'codex', 'antigravity', 'claude-code')


def _load(name):
    """core.<name>, or its copy next to the deployed bridge."""
    import importlib
    try:
        return importlib.import_module('core.' + name)
    except ImportError:
        import importlib.util
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), name + '.py')
        spec = importlib.util.spec_from_file_location(name, path)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return module


faces = _load('agent_faces')
token_log = _load('token_log')
garden = _load('garden')
studio_inbox = _load('studio_inbox')
season = _load('season')


def studio_dir():               # = core/task_board.studio_dir
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.environ.get('T3LAB_STUDIO_DIR') or os.path.join(base, 'T3LabAI', 'studio')


def audit_dir():                # = core/t3lab_audit.audit_dir, never created here
    base = os.environ.get('LOCALAPPDATA') or os.path.join(os.path.expanduser('~'), '.t3lab')
    return os.environ.get('T3LAB_AUDIT_DIR') or os.path.join(base, 'T3Lab', 'audit')


def _read_json(path):
    try:
        with open(path, encoding='utf-8') as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _write_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = '{}.{}.tmp'.format(path, uuid.uuid4().hex[:8])
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False)
    os.replace(tmp, path)


def note_read(agent, folder=None, now=time.time):
    """A data hub read, which never reaches Revit or its audit log. Kept only while a
    Studio is up; never fails the call."""
    folder = folder or studio_dir()
    try:
        if os.path.isfile(os.path.join(folder, RUNNING_FILE)):
            path = os.path.join(folder, READS_FILE)
            _write_json(path, dict(_read_json(path), **{agent or 'mcp-client': now()}))
    except Exception:
        pass


# ─── Audit log tail ──────────────────────────────────────────────────────────

class AuditTail(object):
    """New `call` records of the audit log, read by offset."""

    def __init__(self, folder=None):
        self._folder = folder
        self._offsets = {}
        self.calls = collections.deque(maxlen=LOG_KEPT)
        self._n = 0

    def _files(self):
        paths = glob.glob(os.path.join(self._folder or audit_dir(), 'audit-*.jsonl'))
        stamped = []
        for path in paths:
            try:
                stamped.append((os.path.getmtime(path), path))
            except OSError:
                pass
        return [p for _m, p in sorted(stamped)[-2:]]        # the day may have just turned

    def poll(self):
        for path in self._files():
            try:
                size = os.path.getsize(path)
                start = self._offsets.get(path)
                first = start is None
                if first:
                    start = max(0, size - TAIL_BYTES)
                if size <= start:
                    continue
                with open(path, 'rb') as f:
                    f.seek(start)
                    data = f.read()
            except OSError:
                continue
            end = data.rfind(b'\n') + 1             # a half written line waits
            self._offsets[path] = start + end
            lines = data[:end].split(b'\n')
            for line in lines[1:] if first and start else lines:
                self._add(line)

    def _add(self, line):
        try:
            rec = json.loads(line.decode('utf-8'))
        except ValueError:
            return
        if not isinstance(rec, dict) or rec.get('event') != 'call':
            return
        changes = rec.get('changes') or {}
        numbers = [int(changes.get(k) or 0) for k in ('added', 'modified', 'deleted')]
        self._n += 1
        self.calls.append({
            'n': self._n, 'at': _epoch(rec.get('ts')),
            'agent': rec.get('agent') or ('t3lab-assistant' if rec.get('source') == 'assistant'
                                          else 'mcp-client'),
            'via': faces.via_of(rec.get('session')), 'session': rec.get('session') or '',
            'tool': rec.get('tool') or '', 'status': rec.get('status') or '',
            'task': rec.get('task'), 'document': rec.get('doc_title') or '',
            'port': rec.get('revit_port'), 'pid': rec.get('revit_pid'),
            'purpose': _purpose(rec.get('args_preview')),
            # No agent, no session: the bridge looking at a window, nobody's work.
            'own': not (rec.get('agent') or rec.get('session')
                        or rec.get('source') == 'assistant'),
            'added': numbers[0], 'modified': numbers[1], 'deleted': numbers[2],
            'exec_ms': rec.get('exec_ms') or 0,
            'error': '{}'.format(rec.get('error') or '')[:200]})


PURPOSE_RE = re.compile(r'"purpose"\s*:\s*"((?:[^"\\]|\\.)*)')


def _purpose(preview):
    """What a send_code_to_revit call said it is for (its `purpose`), from the log's
    argument preview, which may be cut short."""
    found = PURPOSE_RE.search('{}'.format(preview or ''))
    if not found:
        return ''
    try:
        text = json.loads('"{}"'.format(found.group(1)))
    except ValueError:
        text = found.group(1)
    return ' '.join(text.split())[:120]


def _epoch(ts):
    """'2026-12-23T06:00:00.123Z' -> seconds; 0 when unreadable."""
    try:
        import calendar
        return calendar.timegm(time.strptime(ts[:19], '%Y-%m-%dT%H:%M:%S'))
    except (TypeError, ValueError):
        return 0


# ─── Studio: what the page shows and may change ──────────────────────────────

FAILED = ('error', 'crashed', 'rejected', 'denied')
RANK = {'running': 0, 'approval': 1, 'waiting': 2, 'failed': 3, 'idle': 4}


def task_stats(tasks, calls, now):
    """Tasks done, counted per agent, and the done tasks newest first.

    Only what the board and the audit log hold: the board keeps the last
    task_board.MAX_DONE_KEPT done tasks, and models / calls / changes of a task come
    from the calls the tail still has (older ones show as none)."""
    day = time.localtime(now)
    midnight = now - (day.tm_hour * 3600 + day.tm_min * 60 + day.tm_sec)
    work = {}
    for call in calls:
        if call.get('task') is None or call.get('own'):
            continue
        w = work.setdefault(call['task'], {'models': [], 'calls': 0, 'changes': 0})
        w['calls'] += 1
        if call['status'] == 'ok':
            w['changes'] += call['added'] + call['modified'] + call['deleted']
        if call['document'] and call['document'] not in w['models']:
            w['models'].append(call['document'])
    keys = ('today', 'week', 'done', 'failed', 'open', 'changes')
    rows, done = {}, []
    for task in tasks:
        who = task.get('who') or ''
        if task['status'] in ('proposed', 'todo') and not who:
            continue                              # given to nobody yet: nobody's number
        row = rows.setdefault(who, dict(dict.fromkeys(keys, 0), _took=[]))
        if task['status'] == 'failed':
            row['failed'] += 1
        elif task['status'] != 'done':
            row['open'] += 1
        else:
            ended, started = task.get('ended') or 0, task.get('started')
            w = work.get(task['id'], {'models': [], 'calls': 0, 'changes': 0})
            took = max(0, ended - started) if started and ended else None
            row['done'] += 1
            row['today'] += ended >= midnight
            row['week'] += ended >= now - 7 * 86400
            row['changes'] += w['changes']
            if took is not None:
                row['_took'].append(took)
            done.append({'id': task['id'], 'title': task['title'], 'who': who, 'ended': ended,
                         'took_s': took, 'result': task.get('result') or '',
                         'models': w['models'], 'calls': w['calls'], 'changes': w['changes']})
    out = []
    for who, row in sorted(rows.items()):
        took = row.pop('_took')
        out.append(dict(row, agent=who, name=faces.agent_style(who)[0] if who else 'Nobody',
                        avg_s=round(sum(took) / len(took)) if took else None))
    total = dict((k, sum(r[k] for r in out)) for k in keys)
    return {'rows': out, 'total': total,
            'done': sorted(done, key=lambda t: -t['ended'])[:STATS_DONE_SHOWN]}


STATS_DONE_SHOWN = 60


def model_board(revit, calls, tasks, approvals):
    """One board for every Revit window: [model] -> agents -> plan steps and tasks.

    A model is (window port, document title); port None = its Revit window is closed
    (a port is reused, so a call counts for a window only with the same pid). Known
    facts only: calls from the audit log (written when a call ends), /health of each
    window (who holds Revit, who waits, each agent's t3lab_narrate plan, the open
    models as of the window's last call) and the task board. /health names no model
    for a running call or a plan: both go to the model of that agent's last call in
    the window, else the active one. A call on no model counts only for an agent
    that has no model in that window.
    """
    windows = dict((w['port'], w) for w in revit or [])
    models, latest = {}, {}

    def window_of(call):
        w = windows.get(call.get('port'))
        same = w and (not w.get('pid') or not call.get('pid') or w['pid'] == call['pid'])
        return call.get('port') if same else None

    def model(port, document):
        key = (port, document or '')
        if key not in models:
            w = windows.get(port) or {}
            known = w.get('documents')
            models[key] = {
                'port': port, 'model': document or '', 'revit': w.get('revit') or '',
                'window': port in windows,
                'open': document in known if isinstance(known, list) and document else None,
                'active': bool(document) and document == w.get('active_document'),
                'at': 0, 'agents': {}}
        return models[key]

    def agent(entry, name):
        key = faces.agent_key(name) or 'mcp-client'
        if key not in entry['agents']:
            entry['agents'][key] = {'id': key, 'state': 'idle', 'calls': 0, 'failed': 0,
                                    'changes': 0, 'last': None, 'goal': '', 'steps': [],
                                    'tasks': [], '_tasks': []}
        return entry['agents'][key]

    def where(port, name):
        """The model `name` works in, in this window."""
        key = latest.get((port, faces.agent_key(name) or 'mcp-client'))
        if key is None:
            key = (port, (windows.get(port) or {}).get('active_document') or '')
        return agent(model(*key), name)

    calls = [c for c in calls if not c.get('own')]
    with_model = [c for c in calls if c['document']]
    seen = set((window_of(c), faces.agent_key(c['agent']) or 'mcp-client') for c in with_model)
    for call in calls:
        port = window_of(call)
        if not call['document'] and (port, faces.agent_key(call['agent']) or 'mcp-client') in seen:
            continue
        entry = model(port, call['document'])
        row = agent(entry, call['agent'])
        row['calls'] += 1
        row['failed'] += call['status'] in FAILED
        row['changes'] += call['added'] + call['modified'] + call['deleted']
        row['last'] = dict((k, call.get(k) or '') for k in ('at', 'tool', 'status', 'error',
                                                            'purpose'))
        if call.get('task') is not None and call['task'] not in row['_tasks']:
            row['_tasks'].append(call['task'])
        entry['at'] = max(entry['at'], call['at'] or 0)
        latest[(port, row['id'])] = (port, call['document'])
    for port, w in windows.items():
        for document in w.get('documents') or []:
            model(port, document)
        if not any(key[0] == port for key in models):
            model(port, w.get('active_document') or '')
    for entry in models.values():
        for row in entry['agents'].values():
            if row['last'] and row['last']['status'] in FAILED:
                row['state'] = 'failed'
    by_id = dict((t['id'], t) for t in tasks)
    for entry in models.values():
        for row in entry['agents'].values():
            row['tasks'] = [dict((k, by_id[i][k]) for k in ('id', 'title', 'status'))
                            for i in row.pop('_tasks') if i in by_id]
    for port, w in windows.items():
        for name, plan in sorted((w.get('plans') or {}).items()):
            if not isinstance(plan, dict):
                continue
            steps, step = plan.get('tasks') or [], plan.get('step') or 0
            row = where(port, name)
            row['goal'] = '{}'.format(plan.get('goal') or '')[:200]
            row['steps'] = [{'n': n, 'text': '{}'.format(text)[:120],
                             'state': 'done' if n < step else 'now' if n == step else 'next'}
                            for n, text in enumerate(steps[:12], 1)]
        for name in w.get('waiting_agents') or []:
            where(port, name)['state'] = 'waiting'
    for item in approvals:
        name = faces.agent_key(item.get('agent')) or 'mcp-client'
        last = [(models[key]['at'], key[1], key) for (port, who), key in latest.items()
                if who == name and port is not None]
        if last:
            agent(models[max(last)[2]], name).update(state='approval', tool=item.get('tool'))
    for port, w in windows.items():
        if w.get('busy'):
            where(port, w.get('agent')).update(state='running', tool=w.get('tool'),
                                               running_s=w.get('running_s'))
    out = []
    for entry in models.values():
        for row in entry['agents'].values():
            # What it is on right now, in words: its plan's step, else its board task.
            step = [s for s in row['steps'] if s['state'] == 'now']
            working = [t for t in row['tasks'] if t['status'] == 'working']
            if step:
                row['now'] = 'Step {} of {}: {}'.format(step[0]['n'], len(row['steps']),
                                                        step[0]['text'])
            elif working:
                row['now'] = 'Task {}: {}'.format(working[0]['id'], working[0]['title'])
            elif row['steps'] and all(s['state'] == 'done' for s in row['steps']):
                row['now'] = 'Plan finished ({} steps)'.format(len(row['steps']))
            else:
                row['now'] = ''
        rows = sorted(entry['agents'].values(),
                      key=lambda r: (RANK[r['state']], -((r['last'] or {}).get('at') or 0), r['id']))
        for row in rows:
            row['name'], row['color'] = faces.agent_style(row['id'])
        entry['agents'] = rows
        entry['state'] = min([r['state'] for r in rows] or ['idle'], key=RANK.get)
        out.append(entry)
    # Who works or waits first; then the latest call (an old failure is not news).
    out.sort(key=lambda e: (not e['window'], min(RANK[e['state']], RANK['failed']), -e['at'],
                            e['port'] or 0, e['model']))
    return out


def twins(calls, now):
    """Two chats of one app at work in the same TWIN_S are two agents: the calls of the
    second session go to '<agent>/2', and so on (owner, 2026-12-26). The task board still
    knows one agent per app."""
    seen = {}
    for call in calls:
        if call['session'] and '/' not in call['agent'] and now - call['at'] < TWIN_S:
            order = seen.setdefault(call['agent'], [])
            if call['session'] not in order:
                order.append(call['session'])
    out = []
    for call in calls:
        order = seen.get(call['agent']) or []
        n = order.index(call['session']) if call['session'] in order else 0
        out.append(dict(call, agent='{}/{}'.format(call['agent'], n + 1)) if n else call)
    return out


class Studio(object):

    def __init__(self, board, health, ports, approve, approvals, folder=None, audit=None,
                 token=None, clock=time.time, runner=None):
        self.board, self._health, self._ports = board, health, list(ports)
        self._approve, self._approvals = approve, approvals
        self.runner = runner            # None: no agent can be started from the page
        self.folder = folder or studio_dir()
        self.token = token or uuid.uuid4().hex + uuid.uuid4().hex
        self._tail = AuditTail(audit)
        self._clock = clock
        self._lock = threading.Lock()
        self._revit = None              # None until the first scan
        self._scanned = 0.0
        self.last_request = clock()
        self._tokens = (0.0, {})
        self.garden = garden.Garden(self.folder)
        self.chat = []                  # objects asked from an AI, newest last

    def tokens(self):
        """Today's token_log.summary, read again every TOKENS_S."""
        now = self._clock()
        if now - self._tokens[0] >= TOKENS_S:
            data = token_log.summary(1, now)
            for row in data['rows']:
                row['name'] = faces.agent_style(row['agent'])[0]
            self._tokens = (now, data)
        return self._tokens[1]

    # ── Revit, off the request thread ───────────────────────────────────
    def probe(self):
        """One look at Revit: known windows, or every port when it is time."""
        now = self._clock()
        full = self._revit is None or now - self._scanned >= SCAN_S
        ports = self._ports if full else [i['port'] for i in self._revit]
        found = []
        if ports:
            with ThreadPoolExecutor(max_workers=len(ports)) as pool:
                for port, info in zip(ports, pool.map(self._health, ports)):
                    if info is not None:
                        queue = info.get('queue') or {}
                        found.append({'port': port, 'revit': info.get('revit'),
                                      'pid': info.get('pid'),
                                      'documents': info.get('documents'),
                                      'active_document': info.get('active_document') or '',
                                      'plans': info.get('plans') or {},
                                      'busy': bool(queue.get('busy')),
                                      'agent': queue.get('agent'), 'tool': queue.get('tool'),
                                      'running_s': queue.get('running_s'),
                                      'waiting': queue.get('waiting') or 0,
                                      'waiting_agents': queue.get('waiting_agents') or []})
        if full:
            self._scanned = now
        self._revit = found
        return found

    def handover(self):
        """Work other T3Lab apps on this PC left for the Studio, and what became of it
        (core/studio_inbox.py)."""
        try:
            studio_inbox.take(self.board, self.folder)
            studio_inbox.report(self.board.read()['tasks'], self.folder)
        except Exception:
            pass                        # a locked file waits for the next look

    def watch(self, stop):
        looked = 0
        while not stop.wait(POLL_S):
            if self._clock() - looked >= INBOX_S:
                looked = self._clock()
                self.handover()
            if self._clock() - self.last_request < SLEEP_AFTER_S:
                try:
                    self.probe()
                except Exception:
                    pass

    # ── state ───────────────────────────────────────────────────────────
    def state(self):
        now = self._clock()
        with self._lock:
            self._tail.poll()
            calls = twins(list(self._tail.calls), now)
        data = self.board.read()
        tasks = [dict(self.board.view(data, t), detail=t['detail'], by=t['by'],
                      review=t['review'], result=t['result'], started=t.get('started'),
                      ended=t.get('ended')) for t in data['tasks']]
        work = {}                       # task -> what the audit log still knows of its calls
        for call in calls:
            if call['task'] is not None:
                tally = work.setdefault(call['task'], {'calls': 0, 'failed_calls': 0, 'changes': 0})
                tally['calls'] += 1
                tally['failed_calls'] += call['status'] != 'ok'
                tally['changes'] += call['added'] + call['modified'] + call['deleted']
                tally['last_at'] = call['at']
        for task in tasks:
            task.update(work.get(task['id']) or {})
        approvals = self._approvals()
        revit = self._revit
        reads = _read_json(os.path.join(self.folder, READS_FILE))
        recent = [c for c in calls if now - c['at'] < SEEN_S]
        agents = {}

        def add(agent):
            if agent and agent not in agents:
                agents[agent] = {'id': agent, 'state': 'free',
                                 'last': None, 'read_at': reads.get(agent), 'done': 0}
            return agents.get(agent)
        for call in recent:
            add(call['agent'])['last'] = {k: call[k] for k in ('n', 'at', 'tool', 'status')}
            agents[call['agent']]['via'] = call['via']
        for agent, at in reads.items():
            if isinstance(at, (int, float)) and now - at < SEEN_S:
                add(agent)
        for task in tasks:
            if task['status'] != 'done' or now - (task['ended'] or 0) < SEEN_S:
                entry = add(task.get('who'))
                if entry and task['status'] == 'done':
                    entry['done'] += 1
                if entry and task['status'] == 'working':
                    entry.update(state='task', task=task['id'])
        # Strongest fact last: waiting for the person, for Revit, holding Revit.
        for item in approvals:
            add(item.get('agent') or 'mcp-client').update(state='approval', tool=item.get('tool'))
        for window in revit or []:
            for agent in window['waiting_agents']:
                add(agent)['state'] = 'waiting'
        for window in revit or []:
            if window['busy']:
                add(window['agent'] or 'mcp-client').update(
                    state='running', tool=window['tool'], running_s=window['running_s'])
        writes = [c for c in recent if c['status'] == 'ok'
                  and c['added'] + c['modified'] + c['deleted']]
        for agent in ASSIGNABLE:
            if agent not in agents:
                agents[agent] = {'id': agent, 'state': 'away',
                                 'last': None, 'read_at': None, 'done': 0}
        used = {}                       # "mana": what T3Lab added to each app's chats today
        for row in self.tokens().get('rows') or []:
            mana = used.setdefault(faces.agent_key(row['agent']) or row['agent'],
                                   {'mana': 0, 'mana_exact': True})
            mana['mana'] += row['total']
            mana['mana_exact'] = mana['mana_exact'] and bool(row.get('exact'))
        for agent, entry in agents.items():
            entry['name'], entry['color'] = faces.agent_style(agent)
            entry.update(used.get(agent.split('/')[0]) or {'mana': 0, 'mana_exact': True})
        return {'now': now, 'agents': sorted(agents.values(), key=lambda a: a['id']),
                'revit': revit, 'tasks': tasks, 'approvals': approvals,
                'tokens': self.tokens(),
                'board': model_board(revit, recent, tasks, approvals),
                'stats': task_stats(tasks, calls, now),
                'changes': sum(c['added'] + c['modified'] + c['deleted'] for c in writes),
                'writes': len(writes),
                'runs': self.runner.views() if self.runner else [],
                'season': season.view(),
                'garden': {'rev': self.garden.read()['rev'],
                           'chat': self.chat[-8:],
                           'designers': self.runner.designers() if self.runner else []},
                'can_start': self.runner.available() if self.runner else {},
                'document': next((c['document'] for c in reversed(recent) if c['document']), '')}

    def log(self, after=None, limit=LOG_PAGE):
        """Audit-log calls newer than record number `after`, oldest first (the newest `limit`)."""
        try:
            after = int(after or 0)
        except (TypeError, ValueError):
            after = 0
        with self._lock:
            self._tail.poll()
            calls = [c for c in self._tail.calls if c['n'] > after][-limit:]
        return {'calls': [dict(c, name=faces.agent_style(c['agent'])[0]) for c in calls],
                'kept': LOG_KEPT}

    # ── actions of the person ───────────────────────────────────────────
    def act(self, action, args=None):
        args = args if isinstance(args, dict) else {}
        board = self.board
        if action == 'add':
            return {'added': board.add('you', [args])}
        if action == 'assign':
            return board.assign(args.get('task'), args.get('who'))
        if action in ('accept', 'send_back'):
            return board.decide(args.get('task'), action == 'accept', args.get('note'))
        if action == 'remove':
            return board.remove(args.get('task'))
        if action == 'clear_done':
            return board.clear_done()
        if action in ('approve', 'reject'):
            return self._approve(action, '{}'.format(args.get('approval_id') or ''))
        if action in ('start', 'stop') and self.runner:
            who = '{}'.format(args.get('who') or '')
            return self.runner.start(who, args.get('task')) if action == 'start' \
                else self.runner.stop(who)
        if action == 'log':             # read only: the Log page asks for what it has not shown
            return self.log(args.get('after'))
        if action == 'season':          # the snow / Tet background, shared with every T3 window
            if not season.set_on(bool(args.get('on'))):
                return {'error': 'The background setting could not be saved.'}
            return season.view()
        if action == 'setup':           # one file to carry the Studio's look to another PC
            return self._setup(args.get('load'))
        if action == 'garden':
            return self._garden('{}'.format(args.get('do') or ''), args)
        if action == 'colors':          # shared with Agent Cursors; None = its default
            colors = args.get('colors') if isinstance(args.get('colors'), dict) else {}
            if args.get('reset'):
                colors = dict.fromkeys(faces.custom_colors())
            return {'colors': faces.set_colors(dict((k, v) for k, v in colors.items()
                                                    if ID_RE.match(k)))}
        return {'error': 'Unknown action.', 'error_code': 'bad_arguments'}

    def _setup(self, bundle=None):
        """No bundle: the setup file (office, agent colours, season switches). A bundle:
        take it over. It is data from a file: each part goes through its own checks."""
        if bundle is None:
            return {SETUP_KEY: 1, 'garden': self.garden.export(),
                    'colors': faces.custom_colors(),
                    'season': dict((k, v) for k, v in season.read().items()
                                   if k in season.KEYS.values() and isinstance(v, bool))}
        if not isinstance(bundle, dict) or bundle.get(SETUP_KEY) != 1:
            return {'error': 'This is not a T3Lab setup file.', 'error_code': 'bad_arguments'}
        done = self.garden.load(bundle.get('garden'))
        colors = bundle.get('colors') if isinstance(bundle.get('colors'), dict) else {}
        colors = dict((k, v) for k, v in colors.items() if isinstance(k, str) and ID_RE.match(k)
                      and isinstance(v, str) and re.match(r'^#[0-9A-Fa-f]{6}$', v))
        if colors:
            faces.set_colors(colors)
        season.restore(bundle.get('season'))
        return dict(done, colors=len(colors))

    def _garden(self, do, args):
        """Furnish the garden (core/garden.py). `ask` has an AI design one object."""
        g, item = self.garden, args.get('item')
        put = dict((k, args.get(k)) for k in ('x', 'z', 'turn', 'size'))
        if do == 'add':
            return g.add(args.get('kind'), **put)
        if do == 'move':
            return g.move(item, **put)
        if do == 'remove':
            return g.remove(item)
        if do == 'store':
            return g.store(item)
        if do == 'take':
            return g.take(item, args.get('x'), args.get('z'))
        if do == 'forget':
            return g.forget(args.get('kind'))
        if do == 'clear':
            return g.clear(bool(args.get('start')))
        if do == 'tidy':
            return g.tidy()
        if do == 'ask' and self.runner:
            wish = _wish(args.get('text'))
            if not wish:
                return {'error': 'Say what to make.', 'error_code': 'bad_arguments'}
            base = None
            if item is not None:
                base = g.kind(g._find(g.read(), item)['kind'])
            who = '{}'.format(args.get('who') or '')
            entry = {'id': uuid.uuid4().hex[:8], 'who': who, 'text': wish, 'state': 'working',
                     'at': self._clock()}
            self.runner.design(who, garden.design_prompt(wish, base),
                               lambda text, error: self._made(entry, item, text, error))
            self.chat.append(entry)
            return dict(entry)
        return {'error': 'Unknown action.', 'error_code': 'bad_arguments'}

    def _made(self, entry, item, text, error):
        """What the AI answered: data that clean_kind checks, never run."""
        try:
            made = self.garden.make(garden.find_json(text), replace=item)
            entry.update(state='done', made=made['title'], item=made['id'])
        except Exception as ex:
            said = ' '.join(text.split())[-200:]
            entry.update(state='failed', error=(
                'It took longer than 5 minutes.' if error == 'timeout' else
                'The program said: ' + said if error and said else
                'It gave no object that can be drawn. Try other words.'
                if isinstance(ex, garden.GardenError) and ex.payload['error_code'] ==
                'bad_arguments' else '{}'.format(ex)))


def _wish(text):
    return re.sub(r'\s+', ' ', '{}'.format(text or '')).strip()[:WISH_CHARS]


# ─── HTTP ────────────────────────────────────────────────────────────────────

def _asset(name):
    """Next to this file when deployed; three.min.js lives in FamiGen Studio here."""
    here = os.path.dirname(os.path.abspath(__file__))
    for path in (os.path.join(here, name),
                 os.path.join(here, '..', 'FamilyGen', 'studio', 'vendor', name)):
        if os.path.isfile(path):
            with open(path, 'rb') as f:
                return f.read()
    return None


def make_handler(studio):
    from http.server import BaseHTTPRequestHandler
    from urllib.parse import urlparse

    class StudioHandler(BaseHTTPRequestHandler):
        protocol_version = 'HTTP/1.1'
        server_version = 'T3LabAgentStudio'

        def log_message(self, fmt, *args):
            pass

        def _send(self, code, body, kind='application/json'):
            if not isinstance(body, bytes):
                body = json.dumps(body, ensure_ascii=False).encode('utf-8')
            self.send_response(code)
            self.send_header('Content-Type', kind + '; charset=utf-8')
            self.send_header('Content-Length', str(len(body)))
            self.send_header('Cache-Control', 'no-store')
            self.send_header('X-Content-Type-Options', 'nosniff')
            self.send_header('Referrer-Policy', 'no-referrer')
            self.send_header('Content-Security-Policy',
                             "default-src 'none'; connect-src 'self'; script-src 'self' "
                             "'unsafe-inline'; style-src 'unsafe-inline'; img-src data:; "
                             "base-uri 'none'; form-action 'none'; frame-ancestors 'none'")
            self.end_headers()
            self.wfile.write(body)

        def _refusal(self):
            """Why this request is not from the person's own browser, or ''."""
            host = (self.headers.get('Host') or '').rsplit(':', 1)[0].lower()
            if host not in LOCAL_HOSTS:         # DNS rebinding
                return 'Host not allowed.'
            origin = self.headers.get('Origin')
            if origin and (urlparse(origin).hostname or '') not in ('127.0.0.1', 'localhost',
                                                                   '::1'):
                return 'Origin not allowed.'
            return ''

        def _authorized(self):
            given = self.headers.get(TOKEN_HEADER) or ''
            return hmac.compare_digest(given.encode('utf-8'), studio.token.encode('utf-8'))

        def do_GET(self):
            path = urlparse(self.path).path
            refusal = self._refusal()
            if refusal:
                return self._send(403, {'error': refusal})
            if path in ('/', '/' + THREE_FILE):
                body = _asset(PAGE_FILE if path == '/' else THREE_FILE)
                if body is None:
                    return self._send(500, {'error': 'A Studio file is missing. Open MCP '
                                                     'Control in Revit once.'})
                return self._send(200, body, 'text/html' if path == '/' else 'text/javascript')
            if path not in ('/api/state', '/api/garden'):
                return self._send(404, {'error': 'Not found'})
            if not self._authorized():
                return self._send(401, {'error': 'Open Agent Studio from MCP Control again.'})
            studio.last_request = studio._clock()
            try:
                self._send(200, studio.state() if path == '/api/state'
                           else studio.garden.view())
            except Exception as ex:
                self._send(200, {'error': '{}: {}'.format(type(ex).__name__, ex)})

        def do_POST(self):
            self.close_connection = True        # a refused body is never parsed as a request
            refusal = self._refusal()
            if refusal:
                return self._send(403, {'error': refusal})
            if not self._authorized():
                return self._send(401, {'error': 'Open Agent Studio from MCP Control again.'})
            if urlparse(self.path).path != '/api/act':
                return self._send(404, {'error': 'Not found'})
            try:
                length = int(self.headers.get('Content-Length') or 0)
                if not 0 <= length <= MAX_BODY:
                    return self._send(413, {'error': 'Request too large.'})
                body = json.loads(self.rfile.read(length).decode('utf-8') or '{}')
                if not isinstance(body, dict):
                    raise ValueError('not an object')
            except ValueError:
                return self._send(400, {'error': 'The request body is not a JSON object.'})
            try:
                out = studio.act(body.get('action'), body.get('args'))
            except Exception as ex:             # BoardError carries a payload
                out = getattr(ex, 'payload', None) or {
                    'error': '{}: {}'.format(type(ex).__name__, ex)}
            self._send(200, out)

    return StudioHandler


def make_server(studio, port=None):
    """On `port`, or on the first free of DEFAULT_PORT.. when None."""
    from http.server import ThreadingHTTPServer

    class Server(ThreadingHTTPServer):
        daemon_threads = True
        # Windows: SO_REUSEADDR would let two Studios share one port.
        allow_reuse_address = os.name != 'nt'

    ports = [port] if port is not None else range(DEFAULT_PORT, DEFAULT_PORT + PORT_TRIES)
    error = None
    for candidate in ports:
        try:
            return Server(('127.0.0.1', candidate), make_handler(studio))
        except OSError as ex:
            error = ex
    raise error


def running_url(folder):
    """URL of a Studio already up, or ''."""
    info = _read_json(os.path.join(folder, RUNNING_FILE))
    try:
        from urllib.request import ProxyHandler, Request, build_opener
        base = 'http://127.0.0.1:{}/'.format(int(info['port']))
        request = Request(base + 'api/state', headers={TOKEN_HEADER: info['token']})
        with build_opener(ProxyHandler({})).open(request, timeout=3) as response:
            return base + '#' + info['token'] if response.status == 200 else ''
    except Exception:
        return ''


APP_BROWSERS = (r'Microsoft\Edge\Application\msedge.exe', r'Google\Chrome\Application\chrome.exe')


def app_browser(environ=None, isfile=os.path.isfile):
    """Path of Edge or Chrome, or ''. Windows only."""
    environ = os.environ if environ is None else environ
    for name in APP_BROWSERS:
        for root in ('ProgramFiles(x86)', 'ProgramFiles', 'LOCALAPPDATA'):
            if environ.get(root):
                path = environ[root] + '\\' + name
                if isfile(path):
                    return path
    return ''


WINDOW_FILE = 'agent_window.ps1'
READY_S = 25


def webview_files(environ=None):
    """(Microsoft.Web.WebView2.Core.dll, folder of WebView2Loader.dll) of a pyRevit 7 on
    this PC, or None. The .NET Framework build: Windows PowerShell loads it."""
    environ = os.environ if environ is None else environ
    homes = [environ['T3LAB_PYREVIT_HOME']] if environ.get('T3LAB_PYREVIT_HOME') else []
    for root in ('APPDATA', 'LOCALAPPDATA', 'PROGRAMDATA', 'ProgramFiles'):
        if environ.get(root):
            homes += sorted(glob.glob(os.path.join(glob.escape(environ[root]), 'pyRevit*')), reverse=True)
    try:                        # clones in other folders, as `pyrevit clones` lists them
        with io.open(os.path.join(environ.get('APPDATA') or '', 'pyRevit', 'pyRevit_config.ini'),
                     encoding='utf-8-sig') as f:
            line = re.search(r'(?m)^\s*clones\s*=\s*(.+)$', f.read())
        homes = [c.replace('\\\\', '\\') for c in
                 re.findall(r':\s*"([^"]+)"', line.group(1) if line else '')] + homes
        homes.sort(key=lambda h: h != environ.get('T3LAB_PYREVIT_HOME'))     # the one Revit runs first
    except (IOError, OSError, ValueError):
        pass
    for home in homes:
        bin_dir = os.path.join(home, 'bin')
        core = os.path.join(bin_dir, 'netfx', 'Microsoft.Web.WebView2.Core.dll')
        if not os.path.isfile(core):
            continue
        for loader in (('netfx',), ('netfx', 'runtimes', 'win-x64', 'native'), ('netcore', 'isolated'),
                       ('netcore', 'isolated', 'runtimes', 'win-x64', 'native'), ()):
            folder = os.path.join(bin_dir, *loader)
            if os.path.isfile(os.path.join(folder, 'WebView2Loader.dll')):
                return core, folder
    return None


def _window_log(why):
    """Why the page opened in a browser and not in its own window (last time only)."""
    home = os.environ.get('APPDATA')
    if home:
        try:
            with io.open(os.path.join(home, 'T3LabAI', 'agent_window.log'), 'w', encoding='utf-8') as f:
                f.write(time.strftime('%Y-%m-%d %H:%M:%S ') + why + '\n')
        except (IOError, OSError):
            pass


def own_window(url, files=None, popen=None, wait_s=READY_S):
    """Open the page in agent_window.ps1. True once it shows the page; False when it could
    not (no WebView2, PowerShell scripts blocked by IT): the caller then uses a browser."""
    files = webview_files() if files is None else files
    here = os.path.dirname(os.path.abspath(__file__))
    script = os.path.join(here, WINDOW_FILE)
    if not files or not os.path.isfile(script):
        _window_log('No WebView2 files of pyRevit 7 found.' if not files else 'Not deployed: ' + WINDOW_FILE)
        return False
    import subprocess
    shell = os.path.join(os.environ.get('SystemRoot') or r'C:\Windows', 'System32',
                         'WindowsPowerShell', 'v1.0', 'powershell.exe')
    logo = [p for p in (os.path.join(here, 'agent_studio.png'),
                        os.path.join(here, '..', 'GUI', 'T3Lab_logo.png')) if os.path.isfile(p)]
    # PSModulePath of a PowerShell 7 parent hides Add-Type from Windows PowerShell.
    env = dict((k, v) for k, v in os.environ.items() if k.upper() != 'PSMODULEPATH')
    env['T3LAB_STUDIO_URL'] = url
    try:
        process = (popen or subprocess.Popen)(
            [shell, '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-STA', '-File', script,
             '-Core', files[0], '-Loader', files[1]] + (['-Logo', logo[0]] if logo else []),
            stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    except OSError as ex:
        _window_log(str(ex))
        return False
    said, wrong = [], []
    reader = threading.Thread(target=lambda: said.append(process.stdout.readline()), daemon=True)
    reader.start()
    errors = threading.Thread(target=lambda: wrong.append(process.stderr.read()), daemon=True)
    errors.start()              # read all the time: a full pipe would stop the window
    reader.join(wait_s)
    if said and said[0].strip() == b'ready':
        return True
    try:
        process.kill()          # never two windows
    except OSError:
        pass
    errors.join(2)
    _window_log((wrong[0] if wrong else b'').decode('utf-8', 'replace').strip()
                or 'The window did not show the page in {} s.'.format(wait_s))
    return False


def open_window(url, browser=None, popen=None, fallback=None, own=own_window):
    """Open the page: its own frameless window, else Edge or Chrome without tabs, else a
    browser tab. Outside Revit on purpose: it must stay up while Revit is busy or closed."""
    try:
        if own(url):
            return 'own'
    except Exception:           # whatever went wrong, the person still gets a page
        pass
    browser = app_browser() if browser is None else browser
    if browser:
        import subprocess
        try:
            (popen or subprocess.Popen)([browser, '--app=' + url, '--window-size=1320,860'],
                                        stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                                        stderr=subprocess.DEVNULL)
            return 'window'
        except OSError:
            pass
    import webbrowser
    (fallback or webbrowser.open)(url)
    return 'tab'


def serve(studio, port=None, open_browser=True, say=None, idle_exit_min=None):
    """Blocks until Ctrl+C, or idle_exit_min without a page. Exit code for the CLI."""
    say = say or (lambda text: None)

    def browse(url):
        if open_browser:
            try:
                open_window(url)
            except Exception:
                pass

    url = running_url(studio.folder)
    if url:
        say('Agent Studio is already running: {}'.format(url))
        browse(url)
        return 0
    try:
        httpd = make_server(studio, port)
    except OSError as ex:
        say('Agent Studio could not listen: {}. Pass --studio-port=<free port>.'.format(ex))
        return 1
    # The token travels after '#': it is never sent to a server or kept in a log.
    url = 'http://127.0.0.1:{}/#{}'.format(httpd.server_address[1], studio.token)
    running = os.path.join(studio.folder, RUNNING_FILE)
    try:
        _write_json(running, {'port': httpd.server_address[1], 'token': studio.token})
    except OSError:
        pass                    # a second start then opens its own Studio
    stop = threading.Event()
    threading.Thread(target=studio.watch, args=(stop,), daemon=True).start()

    def idle_watch():
        while not stop.wait(15):
            if studio.runner and studio.runner.busy():
                continue                # the page may be closed while an agent works
            if studio._clock() - studio.last_request > idle_exit_min * 60:
                httpd.shutdown()
                return
    if idle_exit_min:
        threading.Thread(target=idle_watch, daemon=True).start()
    say('Agent Studio: {}'.format(url))
    say('Only this PC can open it. Ctrl+C stops it.')
    # The window waits for the page, and the page for the server below.
    threading.Thread(target=browse, args=(url,), daemon=True).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        stop.set()
        if studio.runner:
            studio.runner.stop_all()
        httpd.server_close()
        if _read_json(running).get('token') == studio.token:
            try:
                os.remove(running)
            except OSError:
                pass
    return 0
