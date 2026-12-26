# -*- coding: utf-8 -*-
"""Work that another T3Lab app on this PC hands to Agent Studio, as files.

Duet Comm (desktop) writes one JSON file per action item the person chose into
studio/inbox; take() puts it on the task board as a *proposed* task, so nothing starts
before the person accepts it. report() writes studio/outbox/<id>.json when that task is
done, for the app to show. Files only, same PC, no network. Stdlib only.
docs/studio-inbox.md. Test: python lite_guard/test_studio_inbox.py.
"""
import io
import json
import os
import re

INBOX, OUTBOX, LINKS = 'inbox', 'outbox', 'inbox_links.json'
SOURCES = {'duet-comm': 'Duet Comm'}        # who may hand work over
MAX_BYTES = 16 * 1024
MAX_FILES = 20                              # read per look
ID_RE = re.compile(r'^[A-Za-z0-9_-]{1,64}$')
REJECTED = '.rejected'                      # a file that is not a task stays, renamed


def _read_json(path, default):
    try:
        with io.open(path, 'r', encoding='utf-8') as f:
            data = json.loads(f.read(MAX_BYTES + 1))
        return data if isinstance(data, type(default)) else default
    except (IOError, OSError, ValueError):
        return default


def _write_json(path, data):
    tmp = path + '.tmp'
    with io.open(tmp, 'wb') as f:
        f.write(json.dumps(data, ensure_ascii=False, sort_keys=True).encode('utf-8'))
    if os.path.exists(path):
        os.remove(path)
    os.rename(tmp, path)


def _line(value, limit):
    return u' '.join(u'{}'.format(value or u'').split())[:limit]


def task_of(raw):
    """The board task of one inbox file, or None when it is not one."""
    if not isinstance(raw, dict) or raw.get('source') not in SOURCES:
        return None
    title = _line(raw.get('title'), 120)
    if not title or not ID_RE.match(u'{}'.format(raw.get('id') or u'')):
        return None
    detail = [_line(raw.get('detail'), 1200)]
    for label, key in ((u'Due', 'due'), (u'Model', 'model'), (u'Meeting', 'meeting')):
        if _line(raw.get(key), 160):
            detail.append(u'{}: {}'.format(label, _line(raw.get(key), 160)))
    detail.append(u'From {}.'.format(SOURCES[raw['source']]))
    return {'title': title, 'detail': u'\n'.join(d for d in detail if d)}


def take(board, folder):
    """Inbox files -> proposed tasks. Returns the numbers of the new tasks."""
    inbox = os.path.join(folder, INBOX)
    try:
        names = sorted(n for n in os.listdir(inbox) if n.endswith('.json'))[:MAX_FILES]
    except OSError:
        return []
    links, added = _read_json(os.path.join(folder, LINKS), {}), []
    for name in names:
        path = os.path.join(inbox, name)
        try:
            small = os.path.getsize(path) <= MAX_BYTES
        except OSError:
            continue
        raw = _read_json(path, {}) if small else {}
        task = task_of(raw)
        try:
            if task is None:
                os.rename(path, path + REJECTED)
                continue
            number = board.add(raw['source'], [task], trusted=False)[0]['id']
            os.remove(path)
        except OSError:
            continue
        except Exception:               # board full: the file waits for the next look
            break
        links['{}'.format(number)] = {'source': raw['source'], 'id': raw['id']}
        added.append(number)
    if added:
        _write_json(os.path.join(folder, LINKS), links)
    return added


def report(tasks, folder):
    """Write the outbox file of every handed-over task that is done. Returns their numbers."""
    path = os.path.join(folder, LINKS)
    links = _read_json(path, {})
    if not links:
        return []
    by_id, out = dict(('{}'.format(t['id']), t) for t in tasks), []
    for number in sorted(links):
        task, link = by_id.get(number), links[number]
        if task is not None and task.get('status') != 'done':     # failed waits for the person
            continue
        if task is not None and isinstance(link, dict) and ID_RE.match('{}'.format(link.get('id'))):
            box = os.path.join(folder, OUTBOX)
            if not os.path.isdir(box):
                os.makedirs(box)
            _write_json(os.path.join(box, link['id'] + '.json'),
                        {'id': link['id'], 'task': task['id'], 'title': task['title'],
                         'status': task['status'], 'result': task.get('result') or u'',
                         'ended': task.get('ended')})
            out.append(task['id'])
        del links[number]               # ended, or no longer on the board
    _write_json(path, links)
    return out
