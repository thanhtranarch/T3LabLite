# -*- coding: utf-8 -*-
"""
CPython 3 test: the Assistant's Steps card shows words, never JSON or code.

Run:  python3 lite_guard/test_assistant_steps.py
Exit 0 = all pass. Covers core/step_text.py (row text) and checks the chat
window wires it in: rows from describe/result_text, the colour ring avatar
read from the T3LabAssistant ribbon bundle, no "● ● ●" in the typing line.
"""
import io
import os
import sys

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

from core.step_text import (describe, progress_title, result_text,  # noqa: E402
                            step_label)

FAILURES = []


def check(name, cond, detail=''):
    print(('PASS ' if cond else 'FAIL ') + name + ('' if cond else ': ' + detail))
    if not cond:
        FAILURES.append(name)


def no_json(text):
    return '{' not in text and '}' not in text and '"' not in text


wall = describe('place_wall', {'start_x': 0, 'start_y': 10, 'end_x': 5,
                               'end_y': 10, 'level_name': 'L1', 'height': 3})
check('wall sentence', wall == 'Place wall from (0, 10) to (5, 10) on L1, height 3',
      wall)
find = describe('find_tools', {'query': 'create walls', 'limit': 5})
check('query quoted, limit dropped', find == 'Find tools “create walls”',
      find)
check('no args = title', describe('get_levels', {}) == 'Get levels')
check('bad args never raise', describe('x_y', None) == 'X y')
odd = describe('set_stuff', {'payload': {'a': 1}, 'mode': 'fast', 'n': 2.50})
check('nested dicts not printed', no_json(odd), odd)
check('chip label', step_label('place_wall') == 'place wall')

refs = result_text({'__blocks__': [
    {'type': 'tool_reference', 'tool_name': 'build_from_point_cloud'},
    {'type': 'tool_reference', 'tool_name': 'tag_all_walls'}]})
check('tool references in words',
      refs == 'Found 2 tools: build from point cloud, tag all walls', refs)
check('success = Done', result_text({'success': True, 'element_id': 7}) == 'Done')
check('counts', result_text({'created_count': 4}) == '4 created')
check('json string hidden', result_text('{"a": 1}') == '')
check('opaque dict hidden', result_text({'rows': [{'a': 1}]}) == '')
check('error kept, clipped', result_text({'error': 'x' * 500}).startswith('Error: ')
      and len(result_text({'error': 'x' * 500})) <= 120)
check('declined', result_text({'cancelled': True}).startswith('Not run'))
check('title', progress_title(3, 5) == 'Steps 3 / 5')
check('title failed', progress_title(3, 5, 1) == 'Steps 3 / 5 · 1 failed')

src = u''.join(io.open(os.path.join(LIB, 'GUI', *p), encoding='utf-8').read()
              for p in (('T3LabAssistantDialog.py',),
                        ('assistant', 'tool_cards.py'),
                        ('assistant', 'documents.py')))
check('rows use step_text', 'describe(name, args)' in src
      and 'result_text(result)' in src)
check('avatar = ribbon colour ring',
      "bundle_path('T3LabAssistant.pushbutton', 'icon.png')" in src)
check('typing line has no dots', '● ● ●' not in src)
check('progress is T3Lab orange', "_bind_bg(fill, 'Brand')" in src
      and "_bind_bg(fill, 'Accent')" not in src)

print('\n{} failure(s)'.format(len(FAILURES)))
sys.exit(1 if FAILURES else 0)
