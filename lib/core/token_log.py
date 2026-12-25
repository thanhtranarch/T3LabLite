# -*- coding: utf-8 -*-
"""How many tokens T3Lab adds to each AI app's chats (docs/tokens.md).

The bridge notes the size of what an app sends and gets, never the text:
%APPDATA%\\T3LabAI\\tokens\\<day>.jsonl. Tokens are an estimate, 4 characters = 1.
The app's own part (your prompts, its thinking and answers, a tool list read again on
every turn) is unknown here. The T3Lab Assistant is exact: Intelligence/telemetry.py
stores what its provider billed. Stdlib only, deployed next to bridge.py.
Test: lite_guard/test_token_log.py.
"""
from __future__ import unicode_literals

import io
import json
import os
import time

CHARS_PER_TOKEN = 4
IMAGE_TOKENS = 1500         # one picture, whatever its base64 length
KEEP_DAYS = 30
ASSISTANT = 't3lab-assistant'
_pruned = []


def data_dir():
    return os.path.join(os.environ.get('APPDATA') or os.path.expanduser('~'), 'T3LabAI')


def folder():
    return os.path.join(data_dir(), 'tokens')


def tokens(chars):
    return int((chars + CHARS_PER_TOKEN - 1) // CHARS_PER_TOKEN)


def _day(at):
    return time.strftime('%Y-%m-%d', time.localtime(at))


def size(value):
    """Tokens of a text, a JSON value or an MCP result (`content` blocks)."""
    if isinstance(value, dict) and isinstance(value.get('content'), list):
        total = 0
        for block in value['content']:
            if not isinstance(block, dict):
                continue
            total += (IMAGE_TOKENS if block.get('type') == 'image'
                      else tokens(len(block.get('text') or '')))
        return total
    if isinstance(value, (dict, list)):
        value = json.dumps(value, ensure_ascii=False, separators=(',', ':'))
    return tokens(len(value or ''))


def note(agent, via, kind, tool='', sent=0, got=0, now=None):
    """One line per call. kind: 'list' (tool list + instructions) | 'call'.
    Never raises: counting must not cost a call."""
    try:
        now = time.time() if now is None else now
        where = folder()
        if not os.path.isdir(where):
            os.makedirs(where)
        if not _pruned:
            _pruned.append(True)
            prune(now)
        line = json.dumps({'at': int(now), 'agent': agent or 'mcp-client', 'via': via,
                           'kind': kind, 'tool': tool or '', 'sent': sent, 'got': got})
        with io.open(os.path.join(where, _day(now) + '.jsonl'), 'a', encoding='utf-8') as f:
            f.write('{}\n'.format(line))
    except Exception:
        pass


def prune(now):
    oldest = _day(now - KEEP_DAYS * 86400)
    for name in os.listdir(folder()):
        if name.endswith('.jsonl') and name[:10] < oldest:
            os.remove(os.path.join(folder(), name))


def _records(where, days, now):
    """The JSON lines of the last `days` local days (1 = today)."""
    names = set(_day(now - i * 86400) + '.jsonl' for i in range(days))
    for name in sorted(names):
        try:
            with io.open(os.path.join(where, name), encoding='utf-8') as f:
                lines = f.readlines()
        except (IOError, OSError, UnicodeDecodeError):
            continue
        for line in lines:
            try:
                rec = json.loads(line)
            except ValueError:
                continue            # half written
            if isinstance(rec, dict):
                yield rec


def _int(value):
    return int(value) if isinstance(value, (int, float)) else 0


def _assistant(days, now):
    row = {'agent': ASSISTANT, 'via': '', 'calls': 0, 'list': 0, 'sent': 0, 'got': 0,
           'exact': True, 'usd': 0.0, 'cached': 0}
    for rec in _records(os.path.join(data_dir(), 'telemetry'), days, now):
        row['calls'] += 1
        row['sent'] += sum(_int(rec.get(k)) for k in ('in_tok', 'cache_read', 'cache_write'))
        row['cached'] += _int(rec.get('cache_read'))
        row['got'] += _int(rec.get('out_tok'))
        row['usd'] += rec['usd'] if isinstance(rec.get('usd'), (int, float)) else 0
    return row


def summary(days=1, now=None):
    """{'days', 'rows': [per app and way, biggest first], 'tools': [biggest results],
    'total'}. A row: agent, via, calls, list, sent, got, total, exact. For the Assistant
    `sent` is the whole prompt (`cached` = the part read from the prompt cache, about a
    tenth of the price), `got` its answer and `calls` its turns; `total` of the
    summary leaves it out: billed tokens and an estimate do not add up."""
    now = time.time() if now is None else now
    days = max(1, min(int(days), KEEP_DAYS))
    rows, tools = {}, {}
    for rec in _records(folder(), days, now):
        key = ('{}'.format(rec.get('agent') or ''), '{}'.format(rec.get('via') or ''))
        row = rows.setdefault(key, {'agent': key[0], 'via': key[1], 'calls': 0, 'list': 0,
                                    'sent': 0, 'got': 0, 'exact': False})
        sent, got = _int(rec.get('sent')), _int(rec.get('got'))
        if rec.get('kind') == 'list':
            row['list'] += got
            continue
        row['calls'] += 1
        row['sent'] += sent
        row['got'] += got
        tool = tools.setdefault('{}'.format(rec.get('tool') or ''), [0, 0])
        tool[0] += 1
        tool[1] += sent + got
    out = list(rows.values())
    total = 0
    for row in out:
        row['total'] = row['list'] + row['sent'] + row['got']
        total += row['total']
    assistant = _assistant(days, now)
    assistant['total'] = assistant['sent'] + assistant['got']
    if assistant['total']:
        out.append(assistant)
    return {'days': days, 'total': total,
            'rows': sorted(out, key=lambda r: -r['total']),
            'tools': [{'tool': name, 'calls': n, 'tokens': size_}
                      for name, (n, size_) in sorted(tools.items(), key=lambda kv: -kv[1][1])[:10]
                      if name]}


def last_calls(days=7, now=None):
    """{agent: ('CLI' | 'MCP', epoch)} of each app's newest call."""
    out = {}
    for rec in _records(folder(), days, time.time() if now is None else now):
        if rec.get('kind') == 'call' and rec.get('via'):
            out[rec.get('agent')] = (rec['via'], _int(rec.get('at')))
    return out


def short(count):
    """950 | 12.3k | 1.2M"""
    if count < 1000:
        return '{}'.format(count)
    if count < 999950:
        return '{:.1f}k'.format(count / 1000.0)
    return '{:.1f}M'.format(count / 1000000.0)
