# -*- coding: utf-8 -*-
"""Name and colour of each AI agent: one source for Agent Cursors (in Revit) and Agent
Studio (in the bridge process), so an agent looks the same in both.

Colours the user picked live in %APPDATA%\\T3LabAI\\agent_colors.json, not in
mcp_paths.json: two processes write them, and a read-modify-write of the shared
settings from outside Revit could drop another setting. Either side reads the file
again when it changes.

Deployed next to bridge.py; IronPython 2.7 + CPython 3. Test: lite_guard/test_agent_faces.py.
"""

from __future__ import unicode_literals

import io
import json
import os
import re
import time

COLORS_FILE = 'agent_colors.json'
COLOR_RE = re.compile(r'^#[0-9a-fA-F]{6}$')
MAX_COLORS = 100
NAME_MAX = 16               # characters of an unknown agent's name on its tag

# agent id (bridge `t3lab/agent`) -> (tag, colour). Unknown agents get a
# stable colour from _SPARE by name.
AGENTS = {
    'claude-desktop':  ('Claude', '#D97757'),
    'claude-code':     ('Claude Code', '#B4532A'),
    'codex':           ('GPT', '#10A37F'),
    'chatgpt':         ('GPT', '#10A37F'),
    'antigravity':     ('Antigravity', '#4285F4'),
    'cursor':          ('Cursor', '#7C3AED'),
    'github-copilot':  ('Copilot', '#24292F'),
    'windows-copilot': ('Copilot', '#0078D4'),
    'copilot-studio':  ('Copilot Studio', '#0F6CBD'),
    'm365-copilot':    ('M365 Copilot', '#0F6CBD'),
    'cli':             ('CLI', '#64748B'),
    't3lab-assistant': ('T3Lab Assistant', '#EA680C'),
    'mcp-client':      ('AI app', '#64748B'),      # no name sent at all
}
# MCP clientInfo names -> AGENTS key.
_ALIASES = {
    'claude-ai': 'claude-desktop', 'claude': 'claude-desktop',
    'codex-mcp-client': 'codex', 'openai-codex': 'codex',
    'gemini-cli-mcp-client': 'antigravity', 'gemini': 'antigravity',
    'cursor-vscode': 'cursor',
}
# Client names that carry a suffix: first matching prefix wins. Never map a
# name on a guess (2026-11-17: 'local-agent-mode-...' was mapped to Claude,
# then to Antigravity, both unverified). The bridge names the app from
# --agent or from the process that launched it (bridge.host_agent).
_ALIAS_PREFIXES = (
    ('claude-code', 'claude-code'),
    ('claude', 'claude-desktop'), ('codex', 'codex'), ('chatgpt', 'chatgpt'),
    ('openai', 'chatgpt'), ('gemini', 'antigravity'), ('antigravity', 'antigravity'),
    ('cursor', 'cursor'),
)
_AGENT_NOISE = re.compile(r'([-_ ./]+(mcp|client|server|app|bridge|stdio))+$', re.I)
_AGENT_VERSION = re.compile(r'[-_ /]+v?\d+(\.\d+)*$')
_ACRONYMS = ('ai', 'api', 'bim', 'cli', 'gpt', 'ide', 'llm', 'mcp', 'qa')
_SPARE = ('#E11D48', '#0EA5E9', '#22C55E', '#F59E0B', '#8B5CF6', '#14B8A6')
# Offered in Settings > Agent Cursors, then every other agent with a colour of its own.
_PICKABLE = ('claude-desktop', 'codex', 'antigravity', 'claude-code', 'cursor',
             't3lab-assistant')
_SAME_COLOR = {'chatgpt': 'codex'}      # both are shown as "GPT"


def agent_key(agent):
    key = (agent or '').strip().lower()
    if key in _ALIASES:
        return _ALIASES[key]
    if key in AGENTS or '/' in key:
        return key
    for prefix, name in _ALIAS_PREFIXES:
        if key == prefix or key.startswith(prefix + '-') or key.startswith(prefix + '_'):
            return name
    return key


def pretty_agent(name):
    """A raw MCP client id as a tag: 'acme-bot-mcp-client' -> 'Acme Bot'
    (noise and version dropped, title case, at most NAME_MAX characters)."""
    text = ' '.join('{}'.format(name or '').split())
    for _ in range(3):
        text = _AGENT_NOISE.sub('', _AGENT_VERSION.sub('', text))
    words = [w for w in re.split(r'[-_./\s]+', text) if w]
    if not words:
        return 'Agent'
    text = ' '.join(w.upper() if w.lower() in _ACRONYMS else w[0].upper() + w[1:]
                    for w in words)
    return text if len(text) <= NAME_MAX else text[:NAME_MAX - 1].rstrip() + '…'


def default_style(agent):
    """(tag, '#RRGGBB') before the user's colours. A member "claude-desktop/arch" (one
    chat of a client) is "Claude · arch" in a colour of its own."""
    key = agent_key(agent)
    if key in AGENTS:
        return AGENTS[key]
    if not key:
        return AGENTS['mcp-client']
    total = 0
    for ch in key:
        total = (total * 31 + ord(ch)) % 1000003
    color = _SPARE[total % len(_SPARE)]
    if '/' in key:
        base, alias = key.split('/', 1)
        base = agent_key(base)
        tag = AGENTS[base][0] if base in AGENTS else pretty_agent(base)
        return ('{} \u00b7 {}'.format(tag, alias[:10]), color)
    return (pretty_agent(agent), color)


def agent_style(agent):
    """(tag, '#RRGGBB') for a bridge agent id, MCP client name or bridge member."""
    tag, color = default_style(agent)
    return (tag, custom_colors().get(color_key(agent), color))


# ─── CLI or MCP ───────────────────────────────────────────────────────────────

_via = {}           # agent -> 'CLI' | 'MCP', its last call


def via_of(session):
    """'CLI' / 'MCP' from the bridge's session id (cli-…, stdio-…, http-…), else ''."""
    head = '{}'.format(session or '').split('-', 1)[0]
    return {'cli': 'CLI', 'stdio': 'MCP', 'http': 'MCP'}.get(head, '')


def note_via(agent, session):
    via = via_of(session)
    if via:
        _via[agent] = via


def agent_via(agent):
    return _via.get(agent, '')


def agent_title(agent):
    """'Claude Code · CLI': the tag plus how its last call came in, when known."""
    tag, via = agent_style(agent)[0], agent_via(agent)
    return u'{} \u00b7 {}'.format(tag, via) if via and tag != via else tag


# ─── Colours the user picked ─────────────────────────────────────────────────

_cache = {'stamp': None, 'data': {}}


def color_key(agent):
    key = agent_key(agent) or 'mcp-client'
    return _SAME_COLOR.get(key, key)


def colors_file():
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.path.join(base, 'T3LabAI', COLORS_FILE)


def _read(path):
    try:
        with io.open(path, 'rb') as f:
            data = json.loads(f.read().decode('utf-8-sig'))
    except Exception:
        return {}
    if not isinstance(data, dict):
        return {}
    return dict((k, v) for k, v in data.items()
                if '{}'.format(k) == k and '{}'.format(v) == v and COLOR_RE.match(v))


def custom_colors():
    """{agent: '#RRGGBB'}, read again only when the file changes."""
    path = colors_file()
    try:
        info = os.stat(path)
        stamp = (path, info.st_mtime, info.st_size)
    except OSError:
        return {}
    if stamp != _cache['stamp']:
        _cache['data'] = _read(path)
        # IronPython's mtime has whole seconds: a second pick in that second looks the same.
        _cache['stamp'] = stamp if abs(time.time() - info.st_mtime) > 2 else None
    return _cache['data']


def set_colors(changes):
    """Merge {agent: '#RRGGBB', or None for its default} into the file, which is read
    first so a colour picked on the other side stays. Raises when it cannot be written."""
    path = colors_file()
    data = _read(path)
    for agent, color in changes.items():
        key = color_key(agent)
        if color is None:
            data.pop(key, None)
        elif COLOR_RE.match('{}'.format(color)) and (key in data or len(data) < MAX_COLORS):
            data[key] = '{}'.format(color).upper()
    folder = os.path.dirname(path)
    if not os.path.isdir(folder):
        os.makedirs(folder)
    raw = json.dumps(data, indent=2, sort_keys=True, ensure_ascii=False).encode('utf-8')
    try:
        from core.paths import atomic_write
    except ImportError:             # next to the deployed bridge: CPython 3
        tmp = '{}.{}.tmp'.format(path, os.getpid())
        with io.open(tmp, 'wb') as f:
            f.write(raw)
        for wait in (0.05, 0.25, None):         # Revit may be reading it
            try:
                getattr(os, 'replace')(tmp, path)
                break
            except OSError:
                if wait is None:
                    raise
                time.sleep(wait)
    else:
        atomic_write(path, raw)
    _cache['stamp'] = None
    return data


def pickable():
    """[(agent, tag, colour, default colour)] for the Settings window."""
    names = list(_PICKABLE)
    names += sorted(k for k in custom_colors() if k not in names)
    return [(n,) + tuple(agent_style(n)) + (default_style(n)[1],) for n in names]
