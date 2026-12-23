# -*- coding: utf-8 -*-
"""Finished tool calls for Agent Studio (docs/agent-studio.md): who, which tool, ok or
error, how many elements changed. Never the arguments, the code or the result.

Lite keeps no audit log, so a line is written only while a Studio is open
(studio.json), on this PC, in %APPDATA%\\T3LabAI\\studio\\log. Same fields as
t3lab_dev's audit log: agent_studio.AuditTail reads both.
Imported by the MCP server (IronPython 2.7). Test: lite_guard/test_studio_log.py.
"""
from __future__ import unicode_literals

import io
import os
import time

from core import agent_faces, jsonsafe

RUNNING_FILE = 'studio.json'        # = agent_studio.RUNNING_FILE
MAX_BYTES = 5 * 1024 * 1024         # a crashed Studio leaves its running file behind
_WATCH_KEY = 'T3Lab.StudioLog.DocumentChanged'
_state = {'counts': None, 'watch': None}


def studio_dir():                   # = agent_studio.studio_dir
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.environ.get('T3LAB_STUDIO_DIR') or os.path.join(base, 'T3LabAI', 'studio')


def is_open():
    return os.path.isfile(os.path.join(studio_dir(), RUNNING_FILE))


def _on_changed(sender, args):
    """DocumentChanged: count for the running call. Never raises."""
    counts = _state['counts']
    if counts is None:
        return
    try:
        for kind, ids in (('added', args.GetAddedElementIds()),
                          ('modified', args.GetModifiedElementIds()),
                          ('deleted', args.GetDeletedElementIds())):
            counts[kind] += ids.Count
    except Exception:
        pass


def _watch(app):
    """Hook DocumentChanged once; the AppDomain keeps it so a reload detaches the old one."""
    if _state['watch'] is not None:
        return
    _state['watch'] = False             # tried: never again this session
    try:
        from System import AppDomain, EventHandler
        from Autodesk.Revit.DB.Events import DocumentChangedEventArgs
        application, domain = app.Application, AppDomain.CurrentDomain
        old = domain.GetData(_WATCH_KEY)
        if old is not None:
            try:
                application.DocumentChanged -= old
            except Exception:
                pass
        delegate = EventHandler[DocumentChangedEventArgs](_on_changed)
        application.DocumentChanged += delegate
        domain.SetData(_WATCH_KEY, delegate)
        _state['watch'] = delegate
    except Exception:
        pass


def begin(app):
    """Revit's main thread, right before the tool runs. Never raises."""
    try:
        _state['counts'] = None
        if is_open():
            _watch(app)
            _state['counts'] = {'added': 0, 'modified': 0, 'deleted': 0}
    except Exception:
        pass


def end(app, task, started):
    """Right after the tool ran: one line, or nothing when no Studio is open."""
    counts, _state['counts'] = _state['counts'], None
    if counts is None:
        return
    try:
        result = task.result if isinstance(task.result, dict) else {}
        error = task.exception or result.get('error') or ''
        failed = bool(error) or result.get('success') is False
        document = result.get('document') if result.get('background_document') else None
        if not document and app.ActiveUIDocument is not None:
            document = app.ActiveUIDocument.Document.Title
        _write({'event': 'call', 'ts': time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime()),
                'source': 'external' if task.agent else 'assistant',
                'agent': agent_faces.agent_key(task.agent) or None,
                'session': {'CLI': 'cli', 'MCP': 'stdio'}.get(agent_faces.agent_via(task.agent)),
                'tool': task.tool_name, 'status': 'error' if failed else 'ok',
                'error': '{}'.format(error)[:200], 'doc_title': '{}'.format(document or ''),
                'changes': counts, 'exec_ms': int((time.time() - started) * 1000)})
    except Exception:
        pass


def _write(record):
    folder = os.path.join(studio_dir(), 'log')
    path = os.path.join(folder, time.strftime('audit-%Y-%m-%d.jsonl'))
    if not os.path.isdir(folder):
        os.makedirs(folder)
    if not os.path.isfile(path):                    # a new day: the older ones go
        for name in os.listdir(folder):
            if name.startswith('audit-') and name.endswith('.jsonl'):
                os.remove(os.path.join(folder, name))
    elif os.path.getsize(path) > MAX_BYTES:
        return
    with io.open(path, 'ab') as f:
        f.write((jsonsafe.dumps(record) + '\n').encode('utf-8'))
