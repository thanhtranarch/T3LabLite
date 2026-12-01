# -*- coding: utf-8 -*-
"""Words for the Assistant's Steps card: one row per tool call.

The chat shows these instead of a tool's JSON arguments and result
(owner's request 2026-12-01); the exact JSON stays in the row's tooltip.
Pure Python, IronPython-safe, never raises. Test: test_assistant_steps.py.
"""
from __future__ import unicode_literals

_LABEL_LIMIT = 24
_TEXT_LIMIT = 140
_RESULT_LIMIT = 120
_MAX_PARTS = 4

# Arguments that only tune the call; naming them is noise.
_QUIET = frozenset(['limit', 'page', 'page_size', 'verbose', 'show', 'format',
                    'include_details', 'max_results', 'offset_page'])
_QUOTED = ('query', 'search', 'text', 'name', 'new_name', 'view_name',
           'sheet_name', 'family_name', 'type_name', 'title', 'prompt')
_COUNT_FIELDS = (('total_count', 'matched'), ('count', 'found'),
                 ('row_count', 'rows'), ('modified_count', 'changed'),
                 ('created_count', 'created'), ('deleted_count', 'deleted'))


def _text(value):
    try:
        return u'{}'.format(value)
    except Exception:
        return u''


def _clip(text, limit):
    text = u' '.join(_text(text).split())
    return text if len(text) <= limit else text[:limit - 1].rstrip() + u'…'


def _num(value):
    """3.0 -> '3', 2.50 -> '2.5', anything else as text."""
    try:
        f = float(value)
    except Exception:
        return _clip(value, 24)
    if f == int(f):
        return u'{}'.format(int(f))
    return u'{0:.3f}'.format(f).rstrip(u'0').rstrip(u'.')


def _plural(n, word):
    return u'{} {}{}'.format(n, word, u'' if n == 1 else u's')


def _words(name):
    return _text(name).replace(u'_', u' ').strip()


def step_label(tool_name):
    """Chip text: 'place_wall' -> 'place wall'."""
    return _clip(_words(tool_name) or u'step', _LABEL_LIMIT)


def _point(args, prefix):
    """'(0, 10)' from <prefix>x / <prefix>y [/ <prefix>z], or None."""
    x, y = args.get(prefix + 'x'), args.get(prefix + 'y')
    if x is None or y is None:
        return None
    z = args.get(prefix + 'z')
    vals = [x, y] + ([z] if z not in (None, 0, 0.0) else [])
    return u'({})'.format(u', '.join(_num(v) for v in vals))


def _known_headline(tool_name, args):
    """core.call_summary's own sentence for the tools it knows (T3Lab Lite)."""
    try:
        from core import call_summary
        if tool_name in getattr(call_summary, '_DESCRIBERS', {}):
            return call_summary.summarize(tool_name, args)[0]
    except Exception:
        pass
    return None


def describe(tool_name, args):
    """One sentence for what the call does: 'Place wall from (0, 10) to
    (5, 10) on L1, height 3'. No JSON, ever."""
    try:
        title = _words(tool_name)
        title = (title[:1].upper() + title[1:]) or u'Step'
        if not isinstance(args, dict) or not args:
            return title
        known = _known_headline(tool_name, args)
        if known:
            return _clip(known, _TEXT_LIMIT)

        used = set(_QUIET)
        parts = []
        for key in _QUOTED:
            val = args.get(key)
            if isinstance(val, (str, type(u''))) and val.strip():
                parts.append(u'“{}”'.format(_clip(val, 40)))
                used.add(key)
                break

        start, end = _point(args, 'start_'), _point(args, 'end_')
        if start and end:
            parts.append(u'from {} to {}'.format(start, end))
            used.update(['start_x', 'start_y', 'start_z',
                         'end_x', 'end_y', 'end_z'])
        else:
            at = _point(args, '')
            if at:
                parts.append(u'at {}'.format(at))
                used.update(['x', 'y', 'z'])

        for key in ('level_name', 'level'):
            if args.get(key) not in (None, u''):
                parts.append(u'on {}'.format(_clip(args[key], 30)))
                used.add(key)
                break

        ids = args.get('element_ids')
        if isinstance(ids, (list, tuple)) and ids:
            parts.append(_plural(len(ids), u'element'))
            used.add('element_ids')
        elif args.get('element_id') not in (None, u''):
            parts.append(u'element #{}'.format(_text(args['element_id'])))
            used.add('element_id')

        if args.get('category') not in (None, u''):
            parts.append(_words(args['category']))
            used.add('category')

        for key in sorted(args):
            if len(parts) >= _MAX_PARTS:
                break
            val = args[key]
            if key in used or val is None or val == u'' or val == []:
                continue
            if isinstance(val, bool):
                if val:
                    parts.append(_words(key))
            elif isinstance(val, (int, float)):
                parts.append(u'{} {}'.format(_words(key), _num(val)))
            elif isinstance(val, (list, tuple)):
                parts.append(u'{} {}'.format(len(val), _words(key)))
            elif not isinstance(val, dict):
                parts.append(u'{} {}'.format(_words(key), _clip(val, 30)))

        if not parts:
            return title
        return _clip(u'{} {}'.format(title, u', '.join(parts))
                     .replace(u', from ', u' from ')
                     .replace(u', at ', u' at ')
                     .replace(u', on ', u' on '), _TEXT_LIMIT)
    except Exception:
        return _words(tool_name) or u'Step'


def _tool_refs(blocks):
    names = []
    for b in blocks if isinstance(blocks, (list, tuple)) else []:
        if isinstance(b, dict) and b.get('tool_name'):
            names.append(_words(b['tool_name']))
    return names


def result_text(result):
    """Short outcome for a finished row ('1 created', 'Found 5 tools: …'),
    or u'' when the result holds nothing a person needs to read."""
    try:
        if isinstance(result, (list, tuple)):
            return _plural(len(result), u'item')
        if not isinstance(result, dict):
            s = _text(result).strip()
            if not s or s[:1] in (u'{', u'[') or u'\n' in s:
                return u''
            return _clip(s, _RESULT_LIMIT)
        if result.get('error'):
            return _clip(u'Error: {}'.format(_text(result['error'])),
                         _RESULT_LIMIT)
        if result.get('cancelled'):
            return u'Not run — declined'
        names = _tool_refs(result.get('__blocks__'))
        if names:
            return _clip(u'Found {}: {}'.format(_plural(len(names), u'tool'),
                                                u', '.join(names)),
                         _RESULT_LIMIT)
        parts = []
        msg = result.get('message') or result.get('summary')
        if isinstance(msg, (str, type(u''))) and msg.strip():
            parts.append(_clip(msg, 80))
        for key, label in _COUNT_FIELDS:
            val = result.get(key)
            if isinstance(val, int) and not isinstance(val, bool):
                parts.append(u'{} {}'.format(val, label))
        counts = result.get('element_counts')
        if isinstance(counts, dict) and counts:
            top = sorted(counts.items(), key=lambda kv: kv[1], reverse=True)[:3]
            parts.append(u', '.join(u'{} {}'.format(v, _words(k))
                                    for k, v in top))
        if not parts and result.get('success') is True:
            return u'Done'
        return _clip(u' · '.join(parts), _RESULT_LIMIT)
    except Exception:
        return u''


def progress_title(done, total, failed=0):
    """'Steps 3 / 5' — plus how many failed."""
    head = u'Steps {} / {}'.format(done, total)
    if failed:
        head += u' · {} failed'.format(failed)
    return head
