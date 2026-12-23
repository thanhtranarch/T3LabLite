# -*- coding: utf-8 -*-
"""Shared task board of the AI agents (docs/agent-studio.md).

One list of tasks for this PC. An agent adds tasks for itself or another agent,
takes the next one that is ready, and hands its result to the tasks after it.
The person assigns, reviews and removes in Agent Studio (core/agent_studio.py).

Runs in the bridge processes only (CPython), one per AI app, never in Revit: every
change is one IMMEDIATE SQLite transaction on a single JSON row. A chat app never
wakes up by itself: somebody asks it to take its next task.

Not a permission: each Revit call still passes the caller's own profile. Test:
lite_guard/test_task_board.py.
"""
import contextlib
import json
import os
import sqlite3
import time

STATUSES = ('proposed', 'todo', 'working', 'review', 'done', 'failed')
OPEN = ('proposed', 'todo', 'working', 'review', 'failed')
MAX_OPEN = 100
MAX_ADD = 30
MAX_DONE_KEPT = 200
TITLE_CHARS, DETAIL_CHARS, RESULT_CHARS = 120, 2000, 4000
AGENT_CHARS = 60
BUSY_S = 10


class BoardError(Exception):
    def __init__(self, message, code='bad_arguments', **extra):
        Exception.__init__(self, message)
        self.payload = dict({'error': message, 'error_code': code, 'retryable': False,
                             'nothing_ran': True}, **extra)


def studio_dir():
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.environ.get('T3LAB_STUDIO_DIR') or os.path.join(base, 'T3LabAI', 'studio')


def _text(value, limit):
    return ('' if value is None else '{}'.format(value)).strip()[:limit]


def _id(value):
    try:
        return int('{}'.format(value).strip().lstrip('#'))
    except ValueError:
        raise BoardError('"{}" is not a task number.'.format(_text(value, 40)), 'task_not_found')


class Board(object):

    def __init__(self, folder=None, clock=time.time):
        self.path = os.path.join(folder or studio_dir(), 'tasks.db')
        self._clock = clock

    # ── storage ─────────────────────────────────────────────────────────
    def _open(self):
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        db = sqlite3.connect(self.path, timeout=BUSY_S, isolation_level=None)
        db.execute('CREATE TABLE IF NOT EXISTS board (id INTEGER PRIMARY KEY, data TEXT)')
        return db

    @staticmethod
    def _load(db):
        row = db.execute('SELECT data FROM board WHERE id = 1').fetchone()
        return json.loads(row[0]) if row else {'next': 1, 'tasks': []}

    def read(self):
        """{next, tasks}; an empty board (and no file made) when nothing was added."""
        if not os.path.isfile(self.path):
            return {'next': 1, 'tasks': []}
        db = self._open()
        try:
            return self._load(db)
        finally:
            db.close()

    @contextlib.contextmanager
    def _change(self):
        """Read, change and write as one transaction; an exception writes nothing."""
        db = self._open()
        try:
            db.execute('BEGIN IMMEDIATE')
            try:
                data = self._load(db)
                yield data
                done = [t for t in data['tasks'] if t['status'] == 'done']
                if len(done) > MAX_DONE_KEPT:
                    old = set(t['id'] for t in done[:len(done) - MAX_DONE_KEPT])
                    data['tasks'] = [t for t in data['tasks'] if t['id'] not in old]
                db.execute('INSERT OR REPLACE INTO board (id, data) VALUES (1, ?)',
                           (json.dumps(data, ensure_ascii=False),))
                db.execute('COMMIT')
            except BaseException:
                db.execute('ROLLBACK')
                raise
        finally:
            db.close()

    # ── rules ───────────────────────────────────────────────────────────
    @staticmethod
    def _find(data, task):
        number = _id(task)
        for item in data['tasks']:
            if item['id'] == number:
                return item
        raise BoardError('There is no task {}.'.format(number), 'task_not_found')

    @staticmethod
    def _ready(data, item):
        """todo, and every task it comes after is done (a removed one counts as done)."""
        state = dict((t['id'], t['status']) for t in data['tasks'])
        return item['status'] == 'todo' and all(state.get(i, 'done') == 'done'
                                                for i in item['after'])

    @classmethod
    def view(cls, data, item):
        out = dict((k, item[k]) for k in ('id', 'title', 'status', 'who') if item.get(k))
        if item['after']:
            out['after'] = item['after']
        if cls._ready(data, item):
            out['ready'] = True
        return out

    # ── agents and the person ───────────────────────────────────────────
    def add(self, by, tasks, trusted=True):
        """tasks: [{title, detail, who, after, review, key}]. `after` holds numbers of
        tasks on the board or `key`s of this call. trusted=False (an agent nobody
        watches): the person must accept the tasks before anyone can take them, so a
        limited agent cannot use the board to steer one with more rights."""
        if isinstance(tasks, dict):
            tasks = [tasks]
        if not isinstance(tasks, list) or not tasks or len(tasks) > MAX_ADD:
            raise BoardError('tasks must be a list of 1 to {} tasks.'.format(MAX_ADD))
        with self._change() as data:
            if sum(t['status'] in OPEN for t in data['tasks']) + len(tasks) > MAX_OPEN:
                raise BoardError('The board holds {} open tasks at most.'.format(MAX_OPEN),
                                 'board_full')
            known = set(t['id'] for t in data['tasks'])
            keys, new = {}, []
            for raw in tasks:
                title = _text(raw.get('title'), TITLE_CHARS) if isinstance(raw, dict) else ''
                if not title:
                    raise BoardError('Every task needs a title.')
                after = raw.get('after') or []
                numbers = []
                for ref in after if isinstance(after, list) else [after]:
                    number = keys.get('{}'.format(ref))
                    if number is None:
                        number = _id(ref)
                        if number not in known:
                            raise BoardError('"{}" comes after task {}, which is not on the '
                                             'board.'.format(title, number), 'task_not_found')
                    if number not in numbers:
                        numbers.append(number)
                item = {'id': data['next'], 'title': title,
                        'detail': _text(raw.get('detail'), DETAIL_CHARS),
                        'who': _text(raw.get('who'), AGENT_CHARS).lower(), 'after': numbers,
                        'review': bool(raw.get('review')), 'by': by,
                        'status': 'todo' if trusted else 'proposed',
                        'result': '', 'added': self._clock()}
                data['next'] += 1
                if raw.get('key'):
                    keys['{}'.format(raw['key'])] = item['id']
                new.append(item)
            data['tasks'].extend(new)
            return [self.view(data, t) for t in new]

    def take(self, agent, task=None):
        """The task `agent` works on now: the one it already holds, the asked one, else
        the first ready one given to it, else the first ready one given to nobody.
        Carries the results of the tasks before it. None when nothing is ready."""
        with self._change() as data:
            if task not in (None, ''):
                item = self._find(data, task)
                if item['status'] == 'working' and item['who'] == agent:
                    pass
                elif not self._ready(data, item):
                    raise BoardError('Task {} cannot start now: {}.'.format(
                        item['id'], self._why(data, item)), 'task_not_ready')
                elif item['who'] and item['who'] != agent:
                    raise BoardError('Task {} is for {}.'.format(item['id'], item['who']),
                                     'task_not_yours')
            else:
                rows = data['tasks']
                item = next((t for t in rows if t['status'] == 'working'
                             and t['who'] == agent), None)
                item = item or next((t for t in rows if self._ready(data, t)
                                     and t['who'] == agent), None)
                item = item or next((t for t in rows if self._ready(data, t)
                                     and not t['who']), None)
                if item is None:
                    return None
            if item['status'] != 'working':
                item.update(status='working', who=agent, started=self._clock())
            out = dict(self.view(data, item), detail=item['detail'], from_agent=item['by'])
            before = [{'task': t['id'], 'title': t['title'], 'who': t['who'],
                       'result': t['result']} for t in data['tasks']
                      if t['id'] in item['after'] and t['result']]
            if before:
                out['results_before'] = before
            if item.get('note'):
                out['person_says'] = item['note']
            return out

    @staticmethod
    def _why(data, item):
        if item['status'] != 'todo':
            return {'proposed': 'a person must accept it first',
                    'working': '{} works on it'.format(item['who']),
                    'review': 'it waits for the person',
                    'failed': 'it failed and waits for the person',
                    'done': 'it is done'}[item['status']]
        state = dict((t['id'], t['status']) for t in data['tasks'])
        return 'it comes after task {}'.format(
            ', '.join('{}'.format(i) for i in item['after'] if state.get(i, 'done') != 'done'))

    def done(self, agent, task, result='', failed=False):
        """(task, tasks that can start now)."""
        with self._change() as data:
            item = self._find(data, task)
            if item['status'] != 'working' or item['who'] != agent:
                raise BoardError('You do not hold task {}: {}.'.format(
                    item['id'], self._why(data, item)), 'task_not_yours')
            item['result'] = _text(result, RESULT_CHARS)
            item['ended'] = self._clock()
            item['status'] = 'failed' if failed else 'review' if item['review'] else 'done'
            return self.view(data, item), self._freed(data, item)

    def _freed(self, data, item):
        if item['status'] != 'done':
            return []
        return [self.view(data, t) for t in data['tasks']
                if item['id'] in t['after'] and self._ready(data, t)]

    # ── the person only (Agent Studio) ──────────────────────────────────
    def decide(self, task, ok, note=''):
        """Accept a proposed or reviewed task, or send it back."""
        with self._change() as data:
            item = self._find(data, task)
            if item['status'] not in ('proposed', 'review', 'failed'):
                raise BoardError('Task {} does not wait for you.'.format(item['id']),
                                 'task_not_ready')
            if ok and item['status'] == 'review':
                item['status'] = 'done'
            elif not ok and item['status'] == 'proposed':
                data['tasks'].remove(item)
                self._unlink(data, item['id'])
                return {'removed': item['id']}
            else:                       # accept a proposal, or try again
                item['status'] = 'todo'
                item['note'] = _text(note, DETAIL_CHARS)
            return self.view(data, item)

    def assign(self, task, who):
        """Give a task to another agent ('' = anyone). A working task goes back to todo:
        the way out when an app closed in the middle of one."""
        with self._change() as data:
            item = self._find(data, task)
            if item['status'] not in ('proposed', 'todo', 'working'):
                raise BoardError('Task {} is over.'.format(item['id']), 'task_not_ready')
            if item['status'] == 'working':
                item['status'] = 'todo'
            item['who'] = _text(who, AGENT_CHARS).lower()
            return self.view(data, item)

    @staticmethod
    def _unlink(data, number):
        for t in data['tasks']:
            t['after'] = [i for i in t['after'] if i != number]

    def remove(self, task):
        with self._change() as data:
            item = self._find(data, task)
            if item['status'] == 'working':
                raise BoardError('{} works on task {}. Take it back first.'.format(
                    item['who'], item['id']), 'task_not_ready')
            data['tasks'].remove(item)
            self._unlink(data, item['id'])
            return {'removed': item['id']}

    def clear_done(self):
        with self._change() as data:
            before = len(data['tasks'])
            data['tasks'] = [t for t in data['tasks'] if t['status'] != 'done']
            return {'removed': before - len(data['tasks'])}

    # ── for the bridge ──────────────────────────────────────────────────
    def held(self, agent):
        """(id, title) of the task `agent` works on, for the audit log; never raises."""
        try:
            for t in self.read()['tasks']:
                if t['status'] == 'working' and t['who'] == agent:
                    return '{}'.format(t['id']), t['title']
        except Exception:
            pass
        return None
