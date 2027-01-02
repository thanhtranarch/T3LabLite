# -*- coding: utf-8 -*-
"""
CPython 3 test: agent cursor overlay helpers (lib/core/agent_cursors.py).

Run:  python3 lite_guard/test_agent_cursors.py      Exit 0 = all pass.

Covers the pure parts: element / view ids taken from tool arguments/results,
the action of a call, the orthographic view -> screen projection, which open
views are visible (tiled vs tabbed), agent colours, the setting and options,
and that server.py calls before() ahead of the tool and notify() only after
the caller got its result.
The WPF overlay itself needs Revit: NEEDS VERIFICATION there.
"""
import ast
import io
import os
import re
import shutil
import sys
import types
import tempfile

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

_TMP = tempfile.mkdtemp(prefix='t3cursors_')
os.environ['APPDATA'] = _TMP

import core.agent_cursors as AC   # noqa: E402

BUTTON = 'T3Lab.tab/Support.panel/Settings.pulldown/AgentCursors.pushbutton/script.py'
SERVER = 'lib/core/server.py'
FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok   ' + name)
    else:
        print('  FAIL ' + name + (' -- ' + str(detail) if detail else ''))
        FAILURES.append(name)


def test_extract_ids():
    print('[extract_ids]')
    ids = AC.extract_ids({'element_id': 12, 'value': 'x'}, {'created_ids': [13, '14', 12]})
    check('args + result, unique, ordered', ids == [12, 13, 14], ids)
    ids = AC.extract_ids({'view_id': 5, 'type_id': 6, 'level_id': 7, 'host_id': 8})
    check('view/type/level ids skipped, host kept', ids == [8], ids)
    ids = AC.extract_ids({'id': 99, 'elements': [{'id': 1}, {'id': 2, 'name': 'W'}]})
    check('bare id only inside an elements list', ids == [1, 2], ids)
    ids = AC.extract_ids({'element_ids': list(range(1, 50))})
    check('capped at MAX_TARGETS', len(ids) == AC.MAX_TARGETS, len(ids))
    ids = AC.extract_ids({'element_id': True, 'ElementId': '-1', 'elementIds': ['a', 3.0]})
    check('bools, negatives and text rejected', ids == [3], ids)
    check('None payloads are fine', AC.extract_ids(None, None) == [])


def test_view_ids():
    print('[extract_view_ids]')
    ids = AC.extract_view_ids({'view_id': 5, 'element_id': 9})
    check('view id from arguments', ids == [5], ids)
    ids = AC.extract_view_ids({'view_ids': [3, 4], 'sheet_id': '7'})
    check('view list + sheet', ids == [3, 4, 7], ids)
    ids = AC.extract_view_ids({}, {'view_id': 11}, 'create')
    check('created view from the result', ids == [11], ids)
    ids = AC.extract_view_ids({}, {'views': [{'id': 1}, {'id': 2}]}, 'read')
    check('a read result (list_views) is not followed', ids == [], ids)
    ids = AC.extract_view_ids({'view_ids': list(range(1, 20))})
    check('capped at MAX_FOLLOW_VIEWS', len(ids) == AC.MAX_FOLLOW_VIEWS, len(ids))
    check('view keys are not element ids', AC.extract_ids({'new_view_id': 5}) == [])


def test_actions():
    print('[classify_action]')
    cases = (
        ('revit_get_element_info', None, 'read'),
        ('list_levels', None, 'read'),
        ('create_level', None, 'create'),
        ('place_wall', None, 'create'),
        ('tag_all_walls', None, 'create'),
        ('famigen_create_family', None, 'create'),
        ('set_parameter', None, 'modify'),
        ('move_elements', None, 'modify'),
        ('delete_element', None, 'delete'),
        ('purge_unused', None, 'delete'),
        ('set_active_view', None, 'view'),
        ('select_elements', None, 'view'),
        ('revit_override_color', None, 'view'),
        ('export_sheets_pdf', None, 'export'),
        ('send_code_to_revit', {'code': 'x'}, 'code'),
        ('operate_element', {'operation': 'hide'}, 'view'),
        ('operate_element', {'operation': 'pin'}, 'modify'),
        ('manage_view', {'operation': 'get_properties'}, 'read'),
        ('manage_view', {'operation': 'set_scale'}, 'modify'),
        ('manage_document', {'operation': 'save'}, 'export'),
        ('edit_elements', {'operation': 'mirror'}, 'modify'),
        ('mystery_tool', None, 'modify'),
    )
    for tool, args, want in cases:
        got = AC.classify_action(tool, args)
        check('{} {} -> {}'.format(tool, (args or {}).get('operation', ''), want), got == want, got)
    check('created ids in the result -> create',
          AC.classify_action('mystery_tool', None, {'created_ids': [1]}) == 'create')
    keys = [a[0] for a in AC.ACTIONS]
    check('every action has a style', all(len(AC.action_style(k)) == 3 for k in keys))
    check('unknown action styled as modify', AC.action_style('x') == AC.action_style('modify'))
    check('counts text in ACTIONS order',
          AC.counts_text({'create': 3, 'read': 1}) == 'Read 1 · Create 3',
          AC.counts_text({'create': 3, 'read': 1}))


def test_captions_and_tour():
    print('[describe_call / badge_text / tour]')
    cases = (
        (('list_open_documents', None, 0, False), 'Listing open documents'),
        (('revit_get_element_info', {'element_id': 1}, 1, False), 'Reading element info · 1 element'),
        (('move_elements', {}, 3, False), 'Moving elements · 3 elements'),
        (('operate_element', {'operation': 'hide'}, 5, False), 'Hiding elements · 5 elements'),
        (('send_code_to_revit', {}, 0, False), 'Running code in Revit'),
        (('send_code_to_revit', {'description': ' Number the  stair risers ', 'code': 'x'}, 0, False),
         'Number the stair risers'),
        (('send_code_to_revit', {'code': '# check door marks\nresult = 1'}, 0, False),
         'Check door marks'),
        (('delete_element', {}, 2, True), 'Failed: Deleting element · 2 elements'),
        (('famigen_create_family', None, 0, False), 'Creating family'),
        (('frobnicate_walls', None, 0, False), 'Frobnicating walls'),
    )
    for args, want in cases:
        got = AC.describe_call(*args)
        check('caption ' + args[0], got == want, got)
    long = AC.describe_call('get_' + '_'.join(['parameter'] * 12))
    check('long caption cut with an ellipsis', len(long) <= 46 and long.endswith('…'), long)
    check('empty tool -> Working', AC.describe_call('') == 'Working')
    # Every registered tool reads as a verb: "Autoing dimension", "Cading imports",
    # "Hubing publish" came from names whose first word is no verb (2027-01-02).
    sys.path.insert(0, os.path.join(REPO, 'lite_guard'))
    import server_registry
    reg = server_registry.registry()
    names = [t['name'] for t in (reg.values() if isinstance(reg, dict) else reg)]
    regular = ('Ending', 'Marking', 'Training', 'Waiting', 'Validating', 'Patching',
               'Narrating', 'Reviewing', 'Tidying', 'Importing', 'Linking', 'Rehosting')
    known = set(v.split()[0] for v in list(AC._GERUNDS.values()) + list(AC._CAPTIONS.values()))
    odd = [(n, AC.describe_call(n, {})) for n in names
           if AC.describe_call(n, {}).split()[0] not in known.union(regular)]
    check('every tool caption starts with a verb ({} tools)'.format(len(names)),
          len(names) > 100 and not odd, odd)
    for name, want in (('auto_dimension', 'Placing dimensions'),
                       ('cad_to_elements', 'Building elements from CAD'),
                       ('hub_publish', 'Publishing model data'),
                       ('cut_wall_openings', 'Cutting wall openings'),
                       ('transfer_families', 'Transferring families'),
                       ('t3lab_training_status', 'Reading training status'),
                       ('revit_ai_element_filter', 'Filtering elements')):
        check('caption {}'.format(name), AC.describe_call(name, {}) == want,
              AC.describe_call(name, {}))
    check('an operation still names the call',
          AC.describe_call('cad_imports', {'operation': 'delete'}) == 'Deleting elements')
    check('auto_dimension creates, hub_publish exports, cad_to_elements creates',
          [AC.classify_action(n, {}) for n in ('auto_dimension', 'hub_publish', 'cad_to_elements')]
          == ['create', 'export', 'create'])
    code_cases = (
        ('# -*- coding: utf-8 -*-\n# Renumber the treads\nx = 1', 'Renumber the treads'),
        ('"""List rooms without area."""\nresult = 1', 'List rooms without area'),
        ('from Autodesk.Revit.DB import *\nt = Transaction(doc, "Renumber risers")\nt.Start()',
         'Renumber risers'),
        ('c = FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_StairsRailing)\n'
         'for r in c: r.LookupParameter("Mark").Set("R")', 'Editing stairs railing'),
        ('els = FilteredElementCollector(doc).OfClass(Level)\nresult = [e.Name for e in els]',
         'Reading levels'),
        ('result = 1 + 1', ''),
    )
    for code, want in code_cases:
        got = AC.summarize_code(code)
        check('code summary ' + (want or 'none'), got == want, got)
    check('badge with category', AC.badge_text('Walls', '1200 × 300') == 'Walls · 1200 × 300')
    check('badge without category', AC.badge_text('', '10 × 10') == '10 × 10')
    sched = AC.tour_schedule([(0, 0), (10, 5), (20, 20)], 300, 200)
    check('tour: arrive / leave in order',
          [s_[2:] for s_ in sched] == [(300, 500), (800, 1000), (1300, 1500)], sched)
    check('one stop glides MOVE_MS', AC.hop_ms(1) == AC.MOVE_MS)
    check('many stops glide faster, never under 260 ms',
          AC.hop_ms(4) < AC.hop_ms(1) and AC.hop_ms(50) == 260)
    rect = (100.0, 50.0, 900.0, 650.0)
    pts = AC.review_points(rect, 7, 3)
    check('review path: n points', len(pts) == 3)
    check('review path inside the view',
          all(rect[0] < x < rect[2] and rect[1] < y < rect[3] for x, y in pts), pts)
    check('review path stable per seed', pts == AC.review_points(rect, 7, 3))
    check('another seed, another path', pts != AC.review_points(rect, 8, 3))


def test_activity_helpers():
    print('[goal / changes / conflicts / off-screen / summary]')
    check('goal one line', AC.clean_goal('  Renumber\n  doors  ') == 'Renumber doors')
    long = AC.clean_goal('x' * 200)
    check('goal capped', len(long) == AC.NARRATE_MAX and long.endswith('…'))
    check('change text', AC.change_text('Comments', '', 'Checked') == 'Comments: "" → Checked',
          AC.change_text('Comments', '', 'Checked'))
    check('change text shortens long values',
          len(AC.change_text('Mark', 'a' * 50, 'b')) < 60)
    touched = {}
    check('first edit: no clash', AC.track_touches(touched, 'claude', [1, 2], 'modify') == [])
    check('same agent again: no clash', AC.track_touches(touched, 'claude', [1], 'modify') == [])
    check('reads never clash', AC.track_touches(touched, 'codex', [1], 'read') == [])
    clash = AC.track_touches(touched, 'codex', [1, 3], 'delete')
    check('another agent edits 1: clash with claude', clash == [(1, ['claude'])], clash)
    rect = (0.0, 0.0, 400.0, 300.0)
    x, y, ang = AC.edge_point(rect, (1000.0, 150.0))
    check('edge point on the right edge', abs(x - 382.0) < 1e-6 and abs(y - 150.0) < 1e-6
          and abs(ang) < 1e-6, (x, y, ang))
    marks = AC.offscreen_markers(rect, [(1000, 150), (900, 160), (-50, 150), (200, 100)])
    check('one marker per side, inside points ignored',
          sorted(m[3] for m in marks) == [1, 2], marks)
    check('markers sit inside the view', all(0 <= m[0] <= 400 and 0 <= m[1] <= 300 for m in marks))
    lines = AC.summary_lines({'claude-desktop': {'read': 2, 'create': 1}}, 3)
    check('summary lines', lines == ['Claude: Read 2 · Create 1', '3 elements changed'], lines)


def test_perspective():
    print('[perspective projection]')
    cam = {'eye': (0, 0, 0), 'forward': (0, 1, 0), 'up': (0, 0, 1), 'right': (1, 0, 0),
           'c0': (-10, 10, -5), 'c1': (10, 10, 5)}
    rect = (0.0, 0.0, 200.0, 100.0)
    x, y = AC.project_perspective((0, 10, 0), cam, rect)
    check('centre of view -> centre of screen', (x, y) == (100.0, 50.0), (x, y))
    x, y = AC.project_perspective((10, 20, 0), cam, rect)
    check('twice as far, half the offset', abs(x - 150.0) < 1e-9, x)
    check('behind the eye -> None', AC.project_perspective((0, -5, 0), cam, rect) is None)


def test_narrate_and_glow():
    print('[narrate / glow helpers]')
    check('narrate schema', AC.NARRATE_SCHEMA['name'] == AC.NARRATE_TOOL == 't3lab_narrate'
          and AC.NARRATE_SCHEMA['inputSchema']['required'] == []
          and set(AC.NARRATE_SCHEMA['inputSchema']['properties']) == {'message', 'tasks', 'step', 'done'})
    res = AC.narrate('claude-ai', '  Renumber doors on Level 2 ')
    check('narrate stores the goal', res['success'] and res['goal'] == 'Renumber doors on Level 2'
          and AC._session['goals'].get('claude-desktop') == res['goal'], res)
    res = AC.narrate('codex', 'Renumber stairs', ['Read the stairs', '  Number   risers ',
                                                  'x' * 80, ''], None)
    check('plan stored, step 1', res['tasks'][:2] == ['Read the stairs', 'Number risers']
          and len(res['tasks']) == 3 and len(res['tasks'][2]) == AC.TASK_MAX
          and res['current'] == 'Step 1/3 · Read the stairs', res)
    res = AC.narrate('codex', step=2)
    check('step advances, goal kept', res['goal'] == 'Renumber stairs'
          and res['current'] == 'Step 2/3 · Number risers', res)
    check('plan rows', [r[0] for r in AC.plan_rows(AC._plan_of('codex'))] ==
          ['done', 'current', 'todo'])
    res = AC.narrate('codex', done=True)
    check('done: every row done, no current task', res['current'] == 'all done'
          and AC.current_task(AC._plan_of('codex')) == ''
          and [r[0] for r in AC.plan_rows(AC._plan_of('codex'))] == ['done'] * 3, res)
    check('plans are per agent', AC.current_task(AC._plan_of('claude-ai')) == '')
    check('nothing to show is an error', AC.narrate('cursor')['error_code'] == 'bad_arguments')
    view = AC.plans_view()
    check('plans_view: every agent of this window, for the one board',
          view.get('codex', {}).get('goal') == 'Renumber stairs'
          and view['codex']['step'] == len(view['codex']['tasks']) + 1
          and view.get('claude-desktop', {}).get('tasks') == [] and 'cursor' not in view)
    check('too many tasks capped', len(AC.clean_tasks(['t'] * 20)) == AC.PLAN_MAX)
    AC.waiting('claude-ai', 'delete_element', {'element_ids': [1]}, True)   # no overlay: quiet
    check('waiting never raises without an overlay', True)
    import core.agent_cursors_glow as G
    check('glow: 8 corners', len(G.corners((0, 0, 0), (1, 2, 3))) == 8)
    idx = G.line_indices(2)
    check('glow: 12 edges per box, second box offset by 8',
          len(idx) == 24 and idx[12] == (8, 9) and max(max(p) for p in idx) == 15, idx[:3])
    check('select_touched quiet without Revit', AC.select_touched() is False)


def test_views():
    print('[visible_views / union_rect / moved]')
    a, b = (0, 0, 500, 400), (500, 0, 1000, 400)
    check('tabbed views: only the active one', AC.visible_views([a, a, a], 1) == [1])
    check('tiled views: all of them', AC.visible_views([a, b], 0) == [0, 1])
    check('no active view -> none', AC.visible_views([a, b], None) == [])
    tiny = (0, 0, 10, 10)
    check('tiny windows skipped', AC.visible_views([a, (600, 0, 610, 10)], 0) == [0])
    check('union', AC.union_rect([a, b]) == (0, 0, 1000, 400))
    check('moved', AC.moved((0, 0, 10, 10), (5, 0, 15, 10)))
    check('not moved within tolerance', not AC.moved((0, 0, 10, 10), (1, 1, 11, 11)))
    del tiny


def test_projection():
    print('[project]')
    rect = (100.0, 50.0, 500.0, 350.0)          # 400 x 300 px
    origin, right, up = (0, 0, 0), (1, 0, 0), (0, 1, 0)
    x, y = AC.project((0, 0, 0), origin, right, up, 40.0, 30.0, rect)
    check('model min -> bottom-left', (x, y) == (100.0, 350.0), (x, y))
    x, y = AC.project((40, 30, 9), origin, right, up, 40.0, 30.0, rect)
    check('model max -> top-right, z ignored in plan', (x, y) == (500.0, 50.0), (x, y))
    # Section: right = +X, up = +Z
    x, y = AC.project((20, 7, 15), origin, (1, 0, 0), (0, 0, 1), 40.0, 30.0, rect)
    check('section uses Z for up', (x, y) == (300.0, 200.0), (x, y))
    check('size label in mm', AC.size_label(1.0, 0.5) == '305 × 152', AC.size_label(1.0, 0.5))


def test_agent_style():
    print('[agent_style]')
    check('claude desktop', AC.agent_style('claude-desktop')[0] == 'Claude')
    check('codex shows as GPT', AC.agent_style('codex')[0] == 'GPT')
    check('missing agent -> "AI app", never a guessed app', AC.agent_style(None) == AC.AGENTS['mcp-client'])
    check('MCP client name claude-ai -> Claude', AC.agent_style('claude-ai')[0] == 'Claude')
    check('MCP client name codex-mcp-client -> GPT', AC.agent_style('codex-mcp-client')[0] == 'GPT')
    a, b = AC.agent_style('my-bot'), AC.agent_style('my-bot')
    check('unknown agent: stable colour', a == b and a[1] in AC._SPARE, a)
    for key, (_tag, color) in AC.AGENTS.items():
        if not (len(color) == 7 and color.startswith('#')):
            check('colour of ' + key, False, color)


def test_agent_names():
    print('[agent names: raw MCP client ids read as names]')
    st = AC.agent_style
    check('an unseen client id is never guessed as Claude (2026-11-17: Antigravity)',
          st('local-agent-mode-t3lab')[0] != 'Claude'
          and AC.agent_key('Local-Agent-Mode-T3Lab_Lite') != 'claude-desktop')
    check('Connect names the apps', st('antigravity')[0] == 'Antigravity'
          and st('codex')[0] == 'GPT' and st('claude-desktop')[0] == 'Claude')
    check('no name at all reads "AI app"', st('mcp-client')[0] == 'AI app')
    check('suffixed known clients', st('claude-code-cli')[0] == 'Claude Code'
          and st('gemini-cli')[0] == 'Antigravity' and st('codex_vscode')[0] == 'GPT'
          and st('cursor-agent')[0] == 'Cursor')
    check('a prefix needs a separator', AC.agent_key('cursorless') == 'cursorless'
          and AC.agent_key('claudette') == 'claudette')
    pa = AC.pretty_agent
    check('noise and version dropped, title case',
          pa('acme-bot-mcp-client') == 'Acme Bot' and pa('my_bot-mcp') == 'My Bot'
          and pa('revit.helper/1.2.0') == 'Revit Helper' and pa('console-qa') == 'Console QA',
          [pa('acme-bot-mcp-client'), pa('my_bot-mcp'), pa('revit.helper/1.2.0'), pa('console-qa')])
    check('capped at NAME_MAX', len(pa('a-very-long-agent-name-that-goes-on')) <= AC.NAME_MAX
          and pa('a-very-long-agent-name-that-goes-on').endswith(u'\u2026'))
    check('nothing left -> Agent', pa('') == 'Agent'
          and pa(None) == 'Agent')
    check('unknown agent shows prettified', st('acme-bot-mcp-client')[0] == 'Acme Bot'
          and st('acme-bot-mcp-client')[1] in AC._SPARE)


def test_visible_work():
    print('[visible work: one cursor, tags, scan, created label, change capture]')
    rect = (0, 0, 1000, 800)
    check('tag right-below by default', AC.place_tags([(100, 100, 200, 20)], rect) == [(12.0, 12.0)])
    dx, dy = AC.place_tags([(900, 100, 200, 20)], rect)[0]
    check('tag flips left at the right edge', dx == -204.0 and 900 + dx >= 0 and dy == 12.0, (dx, dy))
    dx, dy = AC.place_tags([(100, 790, 200, 20)], rect)[0]
    check('tag flips above at the bottom edge', dy == -24.0 and dx == 12.0, (dx, dy))
    dx, dy = AC.place_tags([(950, 790, 200, 20)], rect)[0]
    check('corner: left and above', (dx, dy) == (-204.0, -24.0), (dx, dy))
    items = [(300, 300, 220, 20), (310, 304, 220, 20), (305, 302, 220, 20)]
    out = AC.place_tags(items, rect)
    boxes = [(x + dx, y + dy, x + dx + w, y + dy + h) for (x, y, w, h), (dx, dy) in zip(items, out)]
    check('tags of cursors side by side never overlap',
          not any(AC._overlaps(a, b) for i, a in enumerate(boxes) for b in boxes[i + 1:]), boxes)
    check('the first (active) cursor keeps the default spot', out[0] == (12.0, 12.0))
    check('all inside the view', all(b[0] >= 0 and b[1] >= 0 and b[2] <= 1000 and b[3] <= 800
                                     for b in boxes))
    check('no view rect: default spot', AC.place_tags([(5000, 5000, 200, 20)]) == [(12.0, 12.0)])
    # scan near the last place
    pts = AC.scan_points((600, 400), rect, 7, 3)
    check('scan stays near where the cursor worked',
          len(pts) == 3 and all(abs(x - 600) <= AC.SCAN_RADIUS and abs(y - 400) <= AC.SCAN_RADIUS
                                for x, y in pts), pts)
    check('scan: same seed, same path; other seed, other path',
          pts == AC.scan_points((600, 400), rect, 7, 3) and pts != AC.scan_points((600, 400), rect, 8, 3))
    check('scan: one point = the anchor (Less motion)', AC.scan_points((600, 400), rect, 7, 1) == [(600, 400)])
    check('scan: kept inside the view',
          all(24 <= x <= 976 and 24 <= y <= 776 for x, y in AC.scan_points((2000, -50), rect, 3, 3)))
    check('scan: no anchor -> middle of the view', AC.scan_points(None, rect, 1, 1) == [(500.0, 400.0)])
    wl = AC.work_label
    check('created label', wl(['Walls', 'Walls', 'Walls'], 'create') == u'Walls \u00d73 created', wl(['Walls'] * 3, 'create'))
    check('two categories + the rest',
          wl(['Doors', 'Walls', 'Walls', 'Floors', 'Roofs', ''], 'modify')
          == u'Walls \u00d72 \u00b7 Doors \u00d71 \u00b7 +3 more changed',
          wl(['Doors', 'Walls', 'Walls', 'Floors', 'Roofs', ''], 'modify'))
    check('no elements -> no label', wl([], 'create') == '' and wl(None, 'create') == '')
    mt = AC.merge_targets
    check('named ids first, then added', mt([5, 6], [6, 7, 8], [99]) == [5, 6, 7, 8])
    check('modified only when nothing else', mt([], [], [3, 4]) == [3, 4] and mt([1], [], [3]) == [1])
    check('targets capped', len(mt([], list(range(100)))) == AC.MAX_TARGETS)
    ids = AC.extract_ids({}, {'created_elements': [{'id': 11}, {'id': 12}], 'results': [{'id': 13}]})
    check('ids inside created_elements / results lists', ids == [11, 12, 13], ids)
    # change capture
    class Args(object):
        def GetAddedElementIds(self):
            return [101, 102, 101]
        def GetModifiedElementIds(self):
            return list(range(1, 500))
    AC._session['call'] = None
    AC._on_changed(None, Args())
    check('no call running: nothing captured', AC._session['call'] is None)
    AC._session['call'] = call = {'added': [], 'modified': []}
    try:
        AC._on_changed(None, Args())
        AC._on_changed(None, Args())
    finally:
        AC._session['call'] = None
    check('added ids captured once each', call['added'] == [101, 102], call['added'])
    check('modified ids capped', len(call['modified']) == AC.MAX_CAPTURE)
    AC._on_changed(None, object())      # no call: quiet
    acsrc = open(os.path.join(LIB, 'core', 'agent_cursors.py'), encoding='utf-8').read()
    check('DocumentChanged hooked once, old delegate detached on reload',
          'application.DocumentChanged -= old' in acsrc
          and 'application.DocumentChanged += delegate' in acsrc and '_WATCH_KEY' in acsrc)
    before = acsrc.split('def before(app, task):', 1)[1].split('\ndef ', 1)[0]
    check('before(): capture starts, named elements go to working()',
          "_session['call'] = {'added': [], 'modified': []}" in before
          and 'targets=boxes[:MAX_STOPS]' in before)
    notify = acsrc.split('def notify(app, task):', 1)[1].split('\ndef ', 1)[0]
    check('notify(): capture ends, created label + fresh ids go to show()',
          "call, _session['call'] = _session.get('call'), None" in notify
          and 'created=label, fresh=fresh' in notify)
    check('notify(): a call that started always ends on the bar (show, else done)',
          'finally:\n        if started and not handed:\n            _done(' in notify
          and 'finally:\n                if not ended:\n                    _done(' in notify
          and notify.index('started = True') < notify.index("call, _session['call']")
          and notify.index("'show', agent") < notify.rindex('ended = True')
          and notify.index('handed = True') < notify.index('_when_settled(app, finish)'))
    check('before(): no view to draw in, the bar still says Working once it is up',
          "elif _state.get('overlay') is not None:" in before
          and "describe_call(tool, args, len(ids)), tool, None," in before)

    class Host(object):
        alive = True

        def __init__(self):
            self.calls = []

        def call(self, name, *args, **kwargs):
            if name != 'set_theme':     # notify() syncs the theme on every call
                self.calls.append((name, args, kwargs))

    class App(object):
        ActiveUIDocument = None         # no document: nothing to snapshot

    class Call(object):
        tool_name, arguments, result, exception, audit = 'list_open_documents', {}, {}, None, None
        agent = 'codex'
    was_on, host = AC.is_enabled(), Host()
    AC.set_enabled(True)
    AC._state['overlay'] = host
    try:
        AC.before(App(), Call())
        AC.notify(App(), Call())
        names = [c[0] for c in host.calls]
        check('no document: the bar is told the call started and ended',
              names == ['working', 'done'] and host.calls[0][1][0] == 'codex'
              and host.calls[0][1][4] is None and host.calls[1][1][:4]
              == ('codex', 'read', 'list_open_documents', False), host.calls)
        # A call with no document open switched Glow off for good: Glow
        # cannot draw without a document, so notify returns before it.
        from core import agent_cursors_glow as glow
        glow_calls = []
        real = (AC.options, glow.update, glow.stop)
        AC.options = lambda: dict(real[0](), model=True, glow=True)
        glow.update = lambda *a, **k: glow_calls.append('update') or False
        glow.stop = lambda *a, **k: glow_calls.append('stop')
        try:
            AC.notify(App(), Call())
        finally:
            AC.options, glow.update, glow.stop = real
        check('no document: Glow is not touched (and not switched off)',
              glow_calls == [] and AC.options().get('glow') is not False, glow_calls)
        del host.calls[:]
        bad = Call()
        bad.result = {'error': 'boom'}
        AC.notify(App(), bad)
        check('a failed call ends as failed', host.calls and host.calls[0][0] == 'done'
              and host.calls[0][1][3] is True, host.calls)
        del host.calls[:]
        real_options, AC.options = AC.options, lambda: 1 / 0
        try:
            AC.notify(App(), Call())
        finally:
            AC.options = real_options
        check('notify() failing half way still ends the call',
              [c[0] for c in host.calls] == ['done'], host.calls)
        del host.calls[:]
        real_snapshot, AC._snapshot = AC._snapshot, lambda *a, **k: 1 / 0
        try:
            AC.notify(App(), Call())
        finally:
            AC._snapshot = real_snapshot
        check('the deferred half failing still ends the call, once',
              [c[0] for c in host.calls] == ['done'], host.calls)
        del host.calls[:]
        held = Call()
        held.result = {'error_code': 'paused', 'error': 'Paused'}
        AC.notify(App(), held)
        check('a call held by Pause is reported as held, not as done',
              [c[0] for c in host.calls] == ['held'], host.calls)
    finally:
        AC._state['overlay'] = None
        AC.set_enabled(was_on)
    check('plan / section views are boxed (IsPerspective is View3D only)',
          "getattr(view, 'IsPerspective', False)" in acsrc and 'view.IsPerspective' not in acsrc)
    osrc = open(os.path.join(LIB, 'core', 'agent_cursors_overlay.py'), encoding='utf-8').read()
    check('one cursor per agent (no agent|action key)',
          "'{}|{}'.format(agent, action)" not in osrc and 'self._cursors[agent] = cur' in osrc
          and 'def _accent(self, cur, action):' in osrc)
    check('tags laid out after every move',
          osrc.count('self._layout_tags(agent)') >= 3 and 'place_tags(items, self._bounds(),' in osrc
          and 'avoid=self._hud_local()' in osrc)
    def body(name):
        return osrc.split('    def {}('.format(name), 1)[1].split('\n    def ', 1)[0]
    draw = body('_draw_step')
    check('_draw_step(): scan near the cursor, label + build trail for fresh elements',
          "scan_points((cur['x'], cur['y'])" in draw and 'review_points' not in osrc
          and 'self._draw_label(' in draw and 'self._build_trail(' in draw
          and 'self._clear_focus(agent)' in draw)
    trail = draw.split('self._draw_label(', 1)[1].split('self._tour(', 1)[0]
    check('Less motion: no build trail', 'if not reduce and' in trail)
    show = body('show')
    check('show(): the drawing on the model is guarded, the bar always gets the step',
          'elif agent not in self._hidden:\n            try:\n                self._draw_step(' in show
          and 'if not self._model():\n            self._bar_only()' in show
          and show.index('self._working.pop(agent, None)') < show.index('self._draw_step(')
          < show.index('self._log_step(') < show.index('self._show_hud('))
    working = body('working')
    check('working(): the bar says Working first, then the guarded drawing',
          working.index('self._working[agent] = ') < working.index('self._draw_working(')
          < working.index('self._show_hud(rect)') and 'elif rect is not None and agent not in self._hidden:' in working)
    check('_draw_working(): frames what the call names and goes there',
          'self._draw_focus(agent, item, acolor)' in body('_draw_working')
          and 'self._tour(cur,' in body('_draw_working'))
    check('caption capped on the tag', 'short_text(text, TAG_MAX)' in osrc and AC.TAG_MAX <= 40)


def test_setting():
    print('[setting]')
    check('off by default', AC.is_enabled() is False)
    AC.set_enabled(True)
    check('on after set_enabled(True)', AC.is_enabled() is True)
    AC.set_enabled(False)
    check('off again', AC.is_enabled() is False)
    opts = AC.options()
    osrc = open(os.path.join(LIB, 'core', 'agent_cursors_overlay.py'), encoding='utf-8').read()
    check('icon font falls back (no tofu on the bar)',
          "ICON_FONTS = 'Segoe Fluent Icons, Segoe MDL2 Assets'" in osrc
          and "FontFamily(ICON_FONTS if glyph else TEXT_FONTS)" in osrc
          and "FontFamily('Segoe MDL2 Assets'" not in osrc)
    import re as _re
    tsv = os.path.join(REPO, 'dev', 'icons', 'mdl2_codepoints.tsv')    # t3lab_dev only
    if os.path.exists(tsv):
        known = set(l.split('\t', 1)[0].strip().upper() for l in open(tsv, encoding='utf-8')
                    if l[:1] != '#')
        used = set(c.upper() for c in _re.findall(r'\\u(E[0-9A-Fa-f]{3})', osrc))
        check('every bar glyph is in Segoe MDL2', used <= known, sorted(used - known))
    check('options: On model off (owner, 2026-11-18: the bar only), the bar on',
          opts == {'model': False, 'bar': True, 'keep': True, 'studio': True}, opts)
    check('Less motion is no option any more: Animation Off replaced it',
          'reduce' not in opts and 'reduce' not in AC.OPTION_LABELS
          and 'agent_cursors_reduce_motion' not in [k for _n, k, _d in AC.OPTIONS])
    src = open(os.path.join(LIB, 'core', 'agent_cursors_overlay.py'), encoding='utf-8').read()
    tick = src.split('    def _on_tick(self, sender, e):', 1)[1].split('    def ', 1)[0]
    check('keep bar: never auto-hidden after the summary',
          'now - self._summary >= SUMMARY_S and not self._keep()' in tick)
    summary = src.split('    def _enter_summary(self, keep=False):', 1)[1].split('\n    def ', 1)[0]
    leave = src.split('    def _leave(self):', 1)[1].split('\n    def ', 1)[0]
    check('idle: cursors and boxes always leave (Keep bar keeps only the bar)',
          'if not keep:' not in summary and 'self._leave()' in summary
          and 'self._wipe()' in leave and 'self.win.Hide()' in leave)
    check('idle: Glow taken off the model through the main thread',
          ".get('idle')" in summary and "'idle': agents_idle" in open(
              os.path.join(LIB, 'core', 'agent_cursors.py'), encoding='utf-8').read())
    front = src.split('    def _on_front_tick(self, sender, e):', 1)[1].split('    def ', 1)[0]
    check('a resting bar never brings the cursor window back', 'self._resting' not in front)
    AC._session['select_event'] = None
    check('ui action without an event is a no-op', AC.agents_idle() is False)

    class _Event(object):
        raised = 0

        def Raise(self):
            _Event.raised += 1
    AC._session['select_event'] = _Event()
    try:
        AC.agents_idle()
        AC.select_touched()
        check('ui actions queue in order for the main thread',
              AC._session['ui_actions'] == ['idle', 'select'] and _Event.raised == 2)
    finally:
        AC._session['select_event'] = None
        AC._session['ui_actions'] = []
    check('an unverified client id is mapped to no app at all',
          AC.agent_style('local-agent-mode-t3lab')[0] not in ('Claude', 'Antigravity'))
    check('no name at all reads "AI app", not Claude',
          AC.agent_style('')[0] == 'AI app' and AC.agent_style(None)[0] == 'AI app')
    check('animation calm by default: the cursors move (owner, 2026-11-19)',
          AC.speed() == 'calm' and AC.speed_factor() > 1.0 and not AC.motion_off())
    AC._paths().set_setting('agent_cursors_reduce_motion', True)
    AC._cache['mtime'] = None
    check('the old Less motion key is ignored (the Settings dialog saved it for everyone)',
          AC.speed() == 'calm' and not AC.motion_off())
    AC.set_speed('fast')
    check('speed saved', AC.speed() == 'fast' and AC.speed_factor() < 1.0)
    AC.set_speed('off')
    check('Off: no motion, timings as Normal',
          AC.motion_off() and AC.speed_factor() == AC.speed_factor('normal') == 1.0)
    check('speed cycles through Off', AC.next_speed('calm') == 'normal'
          and AC.next_speed('fast') == 'off' and AC.next_speed('off') == 'calm')
    AC.set_speed('nonsense')
    check('unknown speed -> the default', AC.speed() == AC.SPEED_DEFAULT == 'calm')
    AC.set_option('keep', False)
    check('option saved', AC.options()['keep'] is False)
    check('options text', AC.options_text().startswith('On model off · Show bar on · Keep bar off'),
          AC.options_text())
    AC.set_option('keep', True)

    class Task(object):
        tool_name = 'set_parameter'
        arguments = {'element_id': 1}
        result = {'ok': True}
        exception = None
        audit = None
    AC.notify(None, Task())     # disabled: must return quietly without Revit
    AC.set_enabled(True)
    AC.notify(None, Task())     # enabled, no Revit app: swallowed, no raise
    AC.before(None, Task())
    check('notify never raises', True)
    AC.set_enabled(False)


def test_failed_save_is_reported():
    print('[setting: a locked mcp_paths.json raises, the button shows it]')
    from core import paths
    real = paths.save_settings
    paths.save_settings = lambda data: False
    try:
        for name, fn in (('set_enabled', lambda: AC.set_enabled(True)),
                         ('set_option', lambda: AC.set_option('model', not AC.options()['model']))):
            try:
                fn()
                check('{} raises'.format(name), False)
            except IOError:
                check('{} raises'.format(name), True)
    finally:
        paths.save_settings = real


def test_server_hook():
    print('[server hook]')
    src = open(os.path.join(LIB, 'core', 'server.py'), encoding='utf-8').read()
    tree = ast.parse(src)
    execute = None
    for node in ast.walk(tree):
        if isinstance(node, ast.ClassDef) and node.name == 'MCPExternalEventHandler':
            execute = next(n for n in node.body
                           if isinstance(n, ast.FunctionDef) and n.name == 'Execute')
    check('Execute found', execute is not None)
    if execute is None:
        return
    body = ast.get_source_segment(src, execute)
    done = body.find('task.done.set()')
    hook = body.find('agent_cursors.notify(app, task)')
    pre = body.find('agent_cursors.before(app, task)')
    run = body.find('_execute_tool_in_context(')
    check('notify is called', hook > 0)
    check('after task.done.set()', 0 < done < hook, (done, hook))
    check('before() is called ahead of the tool', 0 < pre < run, (pre, run))
    if 'def _external_policy_check(' not in src:        # dev server
        check('t3lab_narrate answered before the ExternalEvent queue',
              0 < src.find("if tool_name == 't3lab_narrate':") < src.find('task = _ToolTask(tool_name, arguments, expect_document'))
        check('waiting() around the approval request',
              src.find('agent_cursors.waiting(agent, tool_name, arguments, True)')
              < src.find('ok, how, wait_ms = broker.request(')
              < src.find('agent_cursors.waiting(agent, tool_name, arguments, False)'))
    check('narrate tool registered', 'NARRATE_SCHEMA' in src)
    if 'def _external_policy_check(' in src:            # Lite server
        check('t3lab_narrate answered before the ExternalEvent queue',
              0 < src.find('if tool_name == agent_cursors.NARRATE_TOOL:') < src.find('task = _ToolTask(tool_name, arguments'))
        check('narrate gets the plan arguments',
              "args.get('tasks')" in src and "bool(args.get('done'))" in src)
        check('waiting() around the confirm dialog',
              src.find('agent_cursors.waiting(task.agent, task.tool_name, task.arguments, True)')
              < src.find('refusal = _ask_user_to_confirm(task)')
              < src.find('agent_cursors.waiting(task.agent, task.tool_name, task.arguments, False)'))
    # IronPython 2.7 parses the module too: no f-strings / py3-only syntax.
    ac_src = ''.join(open(os.path.join(LIB, 'core', f), encoding='utf-8').read()
                     for f in ('agent_cursors.py', 'agent_cursors_overlay.py',
                               'agent_cursors_glow.py'))
    check('no f-strings (IronPython)', not re.search(r'(?<![\w])[fF][rR]?[\'"]', ac_src))
    check('no nonlocal (IronPython)', 'nonlocal' not in ac_src)


def test_agent_stamp():
    print('[bridge stamps the AI app, server keeps it on the task]')
    import core.bridge as B
    current = {'port': 48884}
    B._remember_client({'method': 'initialize',
                        'params': {'clientInfo': {'name': 'claude-ai', 'version': '1'}}}, current)
    req = {'jsonrpc': '2.0', 'id': 3, 'method': 'tools/call',
           'params': {'name': 'set_parameter', 'arguments': {}, '_meta': {'x': 1}}}
    out = B._stamp_agent(req, current)
    meta = out['params']['_meta']
    check('clientInfo name stamped', meta.get(B.AGENT_META) == 'claude-ai', meta)
    check('other _meta kept', meta.get('x') == 1, meta)
    check('request itself not changed', 't3lab/agent' not in req['params']['_meta'])
    check('no client -> request unchanged', B._stamp_agent(req, {}) is req)
    check('stamped name shows as Claude', AC.agent_style(meta[B.AGENT_META])[0] == 'Claude')
    src = open(os.path.join(LIB, 'core', 'server.py'), encoding='utf-8').read()
    check('server reads t3lab/agent', "meta.get('t3lab/agent')" in src)
    check('external call passes agent to the task',
          'confirm=confirm, agent=agent,\n                                            expect_document=' in src
          and '_ToolTask(tool_name, arguments, confirm=confirm, agent=agent,\n' in src)
    bsrc = open(os.path.join(LIB, 'core', 'bridge.py'), encoding='utf-8').read()
    check('bridge stamps every tools/call once, before its own handlers',
          'request = _stamp_agent(request, current)' in bsrc
          and bsrc.index('request = _stamp_agent(request, current)')
          < bsrc.index("if name == 'list_open_documents' and not pinned:"))
    check('bridge probes are plumbing: no cursor, no offer',
          AC._internal(type('T', (), {'agent': AC.BRIDGE_AGENT, 'tool_name': 'list_open_documents'})())
          and not AC._internal(type('T', (), {'agent': 'codex', 'tool_name': 'list_open_documents'})())
          and AC.offer(None, AC.BRIDGE_AGENT) is False)
    check('bridge names its own document probe',
          "'_meta': {'t3lab/agent': BRIDGE_AGENT}" in bsrc
          and "BRIDGE_AGENT = '{}'".format(AC.BRIDGE_AGENT) in bsrc)
    import importlib.util as _ilu
    _spec = _ilu.spec_from_file_location('t3_bridge', os.path.join(LIB, 'core', 'bridge.py'))
    BR = _ilu.module_from_spec(_spec)
    _spec.loader.exec_module(BR)
    home = 'C:\\Users\\claude'
    check('bridge: the launching app names the caller',
          BR.host_agent(['C:\\Python312\\python.exe',
                         home + '\\AppData\\Local\\Programs\\Antigravity\\Antigravity.exe'],
                        home) == 'antigravity'
          and BR.host_agent([home + '\\AppData\\Local\\AnthropicClaude\\app-1\\claude.exe'],
                            home) == 'claude-desktop'
          and BR.host_agent(['Codex.exe']) == 'codex' and BR.host_agent(['Cursor.exe']) == 'cursor')
    check('bridge: nearest ancestor wins, the user name names nobody',
          BR.host_agent(['Cursor.exe', 'Antigravity.exe']) == 'cursor'
          and BR.host_agent([home + '\\AppData\\Local\\Programs\\Python\\python.exe',
                             'C:\\Windows\\explorer.exe'], home) == '')
    BR._log_client = lambda current, name='': None      # no file / stderr in tests

    def named(info, **current):
        BR._remember_client({'params': {'clientInfo': {'name': info}}}, current)
        return current.get('client')
    check('bridge: --agent > known clientInfo > launching app > other clientInfo',
          named('claude-ai', client='antigravity', agent_explicit=True) == 'antigravity'
          and named('claude-code', host='antigravity', client='antigravity') == 'claude-code'
          and named('local-agent-mode-x', host='antigravity', client='antigravity') == 'antigravity'
          and named('some-app') == 'some-app' and named('') is None)
    check('bridge: ancestors off Windows are simply unknown',
          os.name == 'nt' or BR._ancestor_images() == [])
    check('server: a call with no name is "AI app", never claude-desktop',
          "or 'mcp-client'" in src and "or 'claude-desktop'" not in src)
    check('--agent from Connect wins over the self-declared clientInfo',
          "arg.startswith('--agent=')" in bsrc and "current['agent_explicit'] = True" in bsrc
          and "if current.get('agent_explicit'):" in bsrc)
def test_files_hud():
    """Several agents, several files."""
    import types
    print('[agents and files on the HUD]')

    tag, colour = AC.agent_style('claude-desktop/Arch')
    check('a chat of a client has its own tag', tag == 'Claude · arch', tag)
    check('and its own colour', colour != AC.agent_style('claude-desktop')[1]
          and colour != AC.agent_style('claude-desktop/mep')[1], colour)
    check('unknown platform member reads as a name',
          AC.agent_style('console-qa')[0] == 'Console QA')

    audit = types.SimpleNamespace(agent='claude-desktop', member='claude-desktop/arch',
                                  task='s1/a', task_title='Fix marks', source='external')
    task = types.SimpleNamespace(audit=audit, tool_name='set_parameter')
    check('cursor is the stamped member', AC._agent_of(task) == 'claude-desktop/arch')
    check('no plan step -> no task text', AC._task_text(task, 'claude-desktop/arch') == '')
    AC.narrate('claude-desktop/arch', 'goal', tasks=['one', 'two'])
    check('the agent\'s own plan step wins', AC._task_text(task, 'claude-desktop/arch')
          == 'Step 1/2 · one')
    plain = types.SimpleNamespace(audit=types.SimpleNamespace(agent='codex'), tool_name='x')
    check('no member, no task -> plain agent', AC._agent_of(plain) == 'codex'
          and AC._task_text(plain, 'codex') == '')

    files = {}
    AC.track_files(files, 'claude-desktop', 'A.rvt', False, 1000.0)
    AC.track_files(files, 'claude-desktop', 'A.rvt', False, 1010.0)
    AC.track_files(files, 'codex', 'A.rvt', False, 1020.0)
    AC.track_files(files, 'console-qa', 'B.rvt', True, 1030.0)
    AC.track_files(files, 'codex', '', False, 1040.0)
    rows = AC.files_rows(files, 1050.0)
    check('files: most recent first', [r['document'] for r in rows] == ['B.rvt', 'A.rvt'], rows)
    check('files: background flag', rows[0]['background'] and not rows[1]['background'])
    check('files: calls per agent', rows[1]['agents'] == [('claude-desktop', 2, True),
                                                          ('codex', 1, True)], rows[1])
    check('files: two agents in one file = shared', rows[1]['shared'] and not rows[0]['shared'])
    later = AC.files_rows(files, 1020.0 + AC.FILES_FRESH_S + 5)
    a_row = [r for r in later if r['document'] == 'A.rvt'][0]
    check('files: quiet agents are dimmed, not shared',
          not a_row['shared'] and [a[2] for a in a_row['agents']] == [False, False], a_row)
    check('files: old files leave', AC.files_rows(files, 1040.0 + AC.FILES_KEEP_S + 1) == [])
    check('files: capped', len(AC.files_rows(
        dict(('F{}.rvt'.format(i), {'background': False, 'agents': {'a': [1, 5.0]}})
             for i in range(AC.FILES_MAX + 5)), 6.0)) == AC.FILES_MAX)
    check('files: many open files fit (2026-12-02: 5 hid some), a few rows show, the rest scroll',
          AC.FILES_MAX >= 30 and AC.FILES_SHOWN == 5 and AC.FEED_SIZE >= 30
          and AC.FEED_SHOWN == 3)

    def read(*parts):
        with open(os.path.join(LIB, *parts), encoding='utf-8') as f:
            return f.read()
    src, osrc, ssrc = read('core', 'agent_cursors.py'), read('core', 'agent_cursors_overlay.py'), \
        read('core', 'server.py')
    check('a background-document call boxes nothing',
          "ids = [] if failed or background else extract_ids(args, result)" in src)
    check('notify sends the file rows', "call('files', files_rows(" in src)
    check('overlay draws files',
          all(part in osrc for part in ('def _refresh_files', 'def files(self, rows)')))
    for name in ('agent_cursors.py', 'agent_cursors_overlay.py'):
        text = read('core', name)
        check('{} stays IronPython 2.7 syntax (no f-strings)'.format(name),
              not re.search(r"""\bf['"]""", text))


def test_settings_dialog():
    print('[settings window: grouped rows, a switch per option]')
    sys.path.insert(0, os.path.join(REPO, 'lite_guard'))
    from tabdir import bundle_path  # the tab folder name changes
    btn = open(bundle_path('AgentCursors.pushbutton', 'script.py'), encoding='utf-8').read()
    check('the button opens the settings window and saves what it returns',
          'from GUI.AgentCursorsDialog import ask' in btn
          and 'ask(on, agent_cursors.options(), agent_cursors.usable, open_studio)' in btn
          and 'agent_cursors.set_options(values)' in btn)
    check('window cannot be built: the plain checkbox dialog, which says why',
          'confirm_options(' in btn and "'(settings window unavailable: {})'.format(ex)" in btn
          and 'for name, _key, _default in agent_cursors.OPTIONS' in btn
          and "('enabled', 'Show agent cursors'" in btn)
    check('no motion row: motion is not an option (owner, 2026-11-19)',
          'animate' not in btn.lower() and 'set_speed' not in btn and 'Less motion' not in btn)
    xaml = open(os.path.join(LIB, 'GUI', 'Tools', 'AgentCursorsSettings.xaml'),
                encoding='utf-8').read()
    body = xaml.split('</Window.Resources>', 1)[1]
    names = re.findall(r'x:Name="opt_(\w+)"', body)
    check('every option has its checkbox (a new option fails here until it gets one)',
          set(n for n, _k, _d in AC.OPTIONS) == set(names) and len(names) == len(set(names)),
          (sorted(names), [n for n, _k, _d in AC.OPTIONS]))
    import xml.etree.ElementTree as ET
    ui, xname = '{http://schemas.microsoft.com/winfx/2006/xaml/presentation}', \
        '{http://schemas.microsoft.com/winfx/2006/xaml}Name'
    root = ET.fromstring(xaml.encode('utf-8'))
    parent = dict((child, node) for node in root.iter() for child in node)
    switches = [n for n in root.iter(ui + 'CheckBox') if n.get(xname)]      # document order
    check('the on/off switch, then On model, then what belongs to the bar',
          [n.get(xname) for n in switches]
          == ['chk_enabled', 'opt_model', 'opt_bar', 'opt_keep', 'opt_studio'])
    check('one column of switches at the right of the rows (they line up: owner, 2026-11-19)',
          all(n.get('Style') == '{StaticResource T3.Toggle}' and not n.get('Margin')
              and int(n.get('Grid.Column')) == len(parent[n].find(ui + 'Grid.ColumnDefinitions')) - 1
              for n in switches))
    # T3.Toggle draws no Content: the name beside it is a TextBlock of the same row.
    boxes = dict((n.get(xname)[4:], (n.get('AutomationProperties.Name'), n.get('ToolTip'),
                                     [t.get('Text') for t in parent[n].iter(ui + 'TextBlock')][0]))
                 for n in switches if n.get(xname).startswith('opt_'))
    check('each checkbox is called what its switch is called on the bar',
          all(boxes[n][0] == boxes[n][2] == AC.OPTION_LABELS[n][0] for n in boxes), boxes)
    check('and says what it does: the same text as on the bar (tooltip)',
          all(boxes[n][1] == AC.OPTION_LABELS[n][1] for n in boxes))

    def title_bar(text):
        bar = text.split('<Border Grid.Row="0" Style="{StaticResource T3.TitleBar}">', 1)[1]
        bar = bar.split('<!-- ══════════════════ ROW 1', 1)[0]
        bar = re.sub(r'<TextBlock ((?:Margin="[^"]*" )?)Text="[^"]*" (Style="\{StaticResource T3\.(Title|Subtitle)\}")',
                     r'<TextBlock \1Text="…" \2', ' '.join(bar.split()))
        # The title is a <Run> beside the wordmark, in one T3.Title TextBlock.
        return re.sub(r'<Run((?: x:Name="[^"]*")?) Text="[^"]*"/>', r'<Run\1 Text="…"/>', bar)
    batchout = open(os.path.join(LIB, 'GUI', 'Tools', 'ExportManager.xaml'), encoding='utf-8').read()
    check("title bar = BatchOut's, letter for letter but for its two texts (owner, 2026-11-19)",
          title_bar(xaml) == title_bar(batchout) and title_bar(xaml).count('Text="…"') == 2)
    check('so: no logo (owner, 2026-12-18), minimize / maximize / close (X = Esc), the title area drags the window',
          'x:Name="logo_image"' not in body
          and all(t in body for t in ('Click="minimize_button_clicked"',
                                  'Click="maximize_button_clicked"', 'Click="close_button_clicked"'))
          and re.search(r'x:Name="btn_close"[^>]*IsCancel="True"', body) is not None
          and 'ResizeMode="CanResize"' in xaml and 'ShowInTaskbar="True"' in xaml)
    check('footer kept: copyright, Cancel + one primary with Enter',
          body.count('Style="{StaticResource T3.Copyright}"') == 1
          and 'Style="{StaticResource T3.FooterBar}"' in body
          and body.index('x:Name="btn_cancel"') < body.index('x:Name="btn_ok"')
          and body.count('T3.Button.Primary') == 1 and 'IsDefault="True" Click="ok_clicked"' in body)
    dsrc0 = open(os.path.join(LIB, 'GUI', 'WPF_Base.py'), encoding='utf-8').read()
    check('the three window buttons are handled by the base window',
          all('def {}(self, sender=None, e=None):'.format(h) in dsrc0 for h in (
              'minimize_button_clicked', 'maximize_button_clicked', 'close_button_clicked')))
    check('grouped rows on the shared styles, no card border (owner, 2026-12-24)',
          body.count('Style="{StaticResource T3.Group}"') == 2
          and body.count('Style="{StaticResource T3.Group.Row}"') == len(AC.OPTIONS)
          and 'BorderBrush="{StaticResource T3.Ink}"' not in body)
    check('nothing else to choose: no benefits card, colours or modes (owner, 2026-12-23)',
          not re.search(r'pnl_|mode_|details_', body) and 'x:Name="btn_studio"' in body)
    check('all user-facing text is ASCII English',
          all(ord(c) < 128 for t in re.findall(r'(?:Text|Content|ToolTip)="([^"&]*)"', body)
              for c in t))
    dsrc = open(os.path.join(LIB, 'GUI', 'AgentCursorsDialog.py'), encoding='utf-8').read()
    check('window class: one base, no settings I/O',
          'class AgentCursorsSettingsWindow(_Window):' in dsrc and 'from core' not in dsrc
          and 'import agent_cursors' not in dsrc and 'set_option' not in dsrc)
    tsrc = open(os.path.join(LIB, 'GUI', 'T3Dialog.py'), encoding='utf-8').read()
    check('the shared T3Dialog is left as it was (plain checkbox rows)',
          "FindResource('T3.CheckBox')" in tsrc and 'def confirm_options(' in tsrc
          and 'sections' not in tsrc)


def test_action_band():
    print('[action bands: colour rule, rows, fills]')
    acts = [a[0] for a in AC.ACTIONS]
    for theme in ('dark', 'light'):
        pal = AC.hud_palette(theme)
        wash = AC.band_wash(theme)
        worst = min(AC.contrast(AC.band_style(a, theme)[2],
                                AC.blend(AC.band_style(a, theme)[2], pal['bg'], wash))
                    for a in acts)
        check(theme + ': every action glyph reads 3:1 on its own wash', worst >= 3.0, worst)
        text = min(AC.contrast(pal['text'], AC.blend(AC.band_style(a, theme, s, f)[2], pal['bg'],
                                                     wash * 2))
                   for a in acts for s in ('done', 'waiting') for f in (False, True))
        check(theme + ': caption reads 4.5:1 even on a filled (replay) band', text >= 4.5, text)
        for state, failed in (('waiting', False), ('done', True)):
            color = AC.band_style('delete', theme, state, failed)[2]
            check('{}: {} band reads 3:1'.format(theme, 'failed' if failed else state),
                  AC.contrast(color, AC.blend(color, pal['bg'], wash)) >= 3.0)
    check('raw purple is too dim on the dark bar: the reason bar_tone exists',
          AC.contrast('#7C3AED', AC.blend('#7C3AED', AC.HUD_PALETTES['dark']['bg'],
                                          AC.BAND_WASH['dark'])) < 3.0
          and AC.bar_tone('#7C3AED', 'dark') != '#7C3AED')
    check('a colour that already reads is left alone',
          AC.bar_tone('#7C3AED', 'light') == '#7C3AED' and AC.bar_tone('#D97706', 'dark') == '#D97706')
    check('tone stays the same hue family (moved towards white, not replaced)',
          AC.contrast(AC.bar_tone('#2563EB', 'dark'), '#FFFFFF') < AC.contrast('#2563EB', '#FFFFFF'))
    check('blend', AC.blend('#FFFFFF', '#000000', 0) == '#000000'
          and AC.blend('#FFFFFF', '#000000', 255) == '#FFFFFF'
          and AC.blend('#FF0000', '#0000FF', 128) == '#80007F')
    check('contrast', round(AC.contrast('#000000', '#FFFFFF'), 1) == 21.0
          and AC.contrast('#777777', '#777777') == 1.0)

    label, glyph, color = AC.band_style('create', 'light')
    check('band = the action label, glyph and colour',
          (label, glyph) == AC.action_style('create')[:2]
          and color == AC.bar_tone(AC.action_style('create')[2], 'light'))
    flabel, fglyph, fcolor = AC.band_style('create', 'light', failed=True)
    check('failed: red and a cross, the label still names the action',
          flabel == 'Create' and fglyph != glyph
          and fcolor == AC.bar_tone(AC.HUD_PALETTES['light']['bad'], 'light'))
    check('waiting: amber', AC.band_style('create', 'dark', 'waiting')[2]
          == AC.bar_tone(AC.HUD_PALETTES['dark']['warn'], 'dark'))
    check('unknown action -> modify', AC.band_style(None, 'dark')[0] == 'Modify')

    br = AC.band_rows
    check('nothing yet: no band', br() == ([], 0))
    last = {'agent': 'codex', 'action': 'delete', 'caption': 'Failed: Deleting element',
            'failed': True, 't': 1.0}
    rows, more = br(last=last)
    check('idle: the last step', more == 0 and len(rows) == 1 and rows[0]['state'] == 'done'
          and rows[0]['failed'] and rows[0]['note'] == 'Delete' and rows[0]['progress'] is None,
          rows)
    rows, _more = br(last=last, replay=(3, 20))
    check('replay: the step, "Replay 3 / 20" and its progress',
          rows[0]['state'] == 'replay' and rows[0]['progress'] == (3, 20)
          and rows[0]['note'] == 'Replay 3 / 20' and rows[0]['caption'] == last['caption'])
    working = [('codex', 'delete', 'Deleting'), ('claude-desktop', 'read', 'Listing')]
    rows, more = br(working, last=last, replay=(3, 20))
    check('live calls win over the last step and a replay; one band per agent, agent order',
          more == 0 and [(r['agent'], r['state'], r['note']) for r in rows]
          == [('claude-desktop', 'running', 'Read'), ('codex', 'running', 'Delete')], rows)
    rows, _more = br(working, [('codex', 'delete', 'Deleting')])
    check('a call waiting for the OK: its band says Waiting',
          [(r['agent'], r['state'], r['note']) for r in rows]
          == [('claude-desktop', 'running', 'Read'), ('codex', 'waiting', 'Waiting')], rows)
    many = [('agent-{}'.format(k), 'read', 'x') for k in range(5)]
    rows, more = br(many)
    check('more agents than bands: the rest is counted', len(rows) == AC.BAND_MAX and more == 2)

    bm = AC.band_motion
    one = br([('claude-desktop', 'read', 'Listing')])[0]
    motions, seen = bm(one, {})
    check('motion: a band that was not there enters', motions == ['enter'])
    check('motion: a plain redraw moves nothing', bm(one, seen)[0] == [None])
    two = br([('claude-desktop', 'read', 'Listing'), ('codex', 'delete', 'Deleting')])[0]
    check('motion: only the new agent enters', bm(two, seen)[0] == [None, 'enter'])
    done = br(last={'agent': 'claude-desktop', 'action': 'read', 'caption': 'Listing'})[0]
    check('motion: running -> done pops', bm(done, seen)[0] == ['pop'])
    check('motion: a failed step shakes', bm(br(last=last)[0], {'codex': ('x',)})[0] == ['shake'])
    step3, step4 = br(last=last, replay=(3, 20))[0], br(last=last, replay=(4, 20))[0]
    check('motion: every replay step moves, even with the same caption',
          bm(step4, bm(step3, {})[1])[0] == ['shake'] and bm(step3, bm(step3, {})[1])[0] == [None])
    check('motion: only the agents on the bar are remembered',
          sorted(bm(two, {'gone': ('x',)})[1]) == ['claude-desktop', 'codex'])

    fw = AC.fill_width
    check('fill width', fw(1, 4) == AC.BAR_W / 4 and fw(20, 20) == AC.BAR_W
          and fw(0, 5) == 0.0 and fw(0, 5, minimum=4.0) == 4.0)
    check('fill width never leaves the bar', fw(9, 5) == AC.BAR_W and fw(-1, 5) == 0.0
          and fw(1, 0) == 0.0 and fw(None, 3) == 0.0)

    osrc = open(os.path.join(LIB, 'core', 'agent_cursors_overlay.py'), encoding='utf-8').read()
    check('the bar is built from these helpers (no second colour rule in the overlay)',
          'band_rows(working, waiting, last, replay)' in osrc and 'def _action_band(' in osrc
          and 'def _current_card(' not in osrc and '396.0' not in osrc
          and 'fill_width(done, total, BAR_W' in osrc)
    check('Animation Off = no motion', 'return motion_off()' in osrc
          and "options().get('reduce')" not in osrc)
    check('no motion control on the bar (owner, 2026-11-19): the key is the only switch',
          'set_speed' not in osrc and 'SPEEDS' not in osrc)
    check('bar motion is decoration: skipped when off, never fatal',
          'def _motion(self, fn, *args):' in osrc
          and 'if self._reduce():\n            return\n        try:\n            fn(*args)' in osrc)


def test_hud_redesign():
    print('[bar redesign: state, progress, fold, place, pause, minimal cursor]')
    hs = AC.hud_state
    check('state: question > pause > working > idle',
          hs({}, {}, [1], True) == 'waiting' and hs({}, {'k': 1}, [], False) == 'waiting'
          and hs({'k': 1}, {}, [], True) == 'paused' and hs({'k': 1}, {}, [], False) == 'working'
          and hs({}, {}, [], False) == 'idle')
    check('status text', AC.status_text('working', 8.6) == 'Working 8 s'
          and AC.status_text('working', 0.2) == 'Working' and AC.status_text('paused') == 'Paused')
    check('plan progress', AC.plan_progress({'tasks': list('abcde'), 'step': 4}) == (3, 5)
          and AC.plan_progress({'tasks': list('ab'), 'step': 9}) == (2, 2)
          and AC.plan_progress({}) is None and AC.plan_progress(None) is None)
    check('ago text', [AC.ago_text(x) for x in (0, 9, 125, 7300)] == ['now', '9 s', '2 min', '2 h'])
    check('one-line bar text', AC.compact_line('Moving 12 walls', (3, 5)) == u'Moving 12 walls \u00b7 4/5'
          and AC.compact_line('x' * 80).endswith(u'\u2026') and len(AC.compact_line('x' * 80)) == 36)
    check('footer', AC.footer_text(1, 0, 0) == '1 action'
          and AC.footer_text(12, 1, 2) == u'12 actions \u00b7 1 failed \u00b7 2 views')
    sc = AC.should_collapse
    check('fold: hover opens, user fold wins, idle folds, a question opens',
          not sc(True, 99, True, []) and sc(True, 0, False, [1])
          and sc(False, AC.COLLAPSE_S, False, []) and not sc(False, 1, False, [])
          and not sc(False, 99, False, [1]))
    check('offset parse', AC.parse_offset('12,-30') == (12.0, -30.0) and AC.parse_offset('') == (0, 0)
          and AC.parse_offset('bad') == (0, 0))
    view = (0, 0, 1000, 800)
    check('bar placed bottom centre', AC.hud_place(view, (420, 200)) == (290.0, 584.0))
    check('bar kept inside the view', AC.hud_place(view, (420, 200), (5000, 5000)) == (576, 596)
          and AC.hud_place(view, (420, 200), (-5000, -5000)) == (4, 4))
    check('cluster', AC.union_box([(1, 5, 3, 9), (0, 6, 8, 7)]) == (0, 5, 8, 9)
          and AC.cluster_stops(AC.MAX_STOPS + 1) and not AC.cluster_stops(AC.MAX_STOPS))
    for theme in ('dark', 'light'):
        pal = AC.hud_palette(theme)
        check('palette ' + theme + ' complete',
              set(pal) == set(AC.HUD_PALETTES['dark']) and all(pal[k] for k in AC.STATES.values()
                                                              for k in [k[1]]))
    AC.set_paused(False)
    check('not paused: nothing held', AC.paused_refusal('set_parameter', True) is None)
    AC.set_paused(True)
    try:
        held = AC.paused_refusal('set_parameter', True)
        check('paused: a write is held, nothing ran',
              held and held['error_code'] == 'paused' and held['nothing_ran'] and 'Resume' in held['error'])
        check('paused: reads and narrate still run',
              AC.paused_refusal('list_views', False) is None
              and AC.paused_refusal(AC.NARRATE_TOOL, True) is None)
    finally:
        AC.set_paused(False)
    osrc = open(os.path.join(LIB, 'core', 'agent_cursors_overlay.py'), encoding='utf-8').read()
    check('minimal cursor: bare tip + one tag (name · what it does)',
          'CURSOR_PATH' in osrc and "'tool_pill'" not in osrc and "cur['tool']" not in osrc
          and 'def _cursor_state(self, cur, state, caption=None):' in osrc)
    check('avatar on the bar is the cursor', 'def _mark(self, color, size=16):' in osrc
          and 'Geometry.Parse(CURSOR_PATH)' in osrc.split('def _mark(', 1)[1].split('    def ', 1)[0])
    check('options drawer replaces the chips', 'def _options_drawer(self):' in osrc
          and 'WrapPanel()\n        self._toggles' not in osrc)
    check('header: pause, options, fold, close', all(t in osrc for t in (
        "'Pause: hold model changes", "'Options'", "'Fold to one line", "'Turn agent cursors off")))
    cursor = osrc.split('    def _cursor(self, agent, action=None, style=None, at=None):',
                        1)[1].split('\n    def ', 1)[0]
    check('no white outline on the cursor, its avatar, box corners or edge arrows',
          'Stroke = self._brush(' not in cursor and "handle.Fill = self._brush(color)" in osrc
          and "arrow.Stroke = self._brush('#FFFFFF')" not in osrc)
    check('working: a pulsing dot, not a dashed ring', 'StrokeDashArray' not in cursor)
    check('drag to move, remembered', 'self.hud.DragMove()' in osrc and 'set_hud_offset(' in osrc
          and 'e.ClickCount == 2' in osrc)
    check('buttons never start a drag', osrc.count("'MouseLeftButtonDown', _swallow") >= 2)
    check('theme follows Revit', 'def set_theme(self, theme):' in osrc)
    acsrc = open(os.path.join(LIB, 'core', 'agent_cursors.py'), encoding='utf-8').read()
    check('glow switches itself off when Revit refuses it', "_session['refused'].add('glow')" in acsrc)
    ssrc = open(os.path.join(REPO, *SERVER.split('/')), encoding='utf-8').read()
    gate = ssrc.index('agent_cursors.paused_refusal(task.tool_name, is_write)')
    check('server holds writes before they run',
          gate < ssrc.index('self.server._write_in_progress = True', gate)
          and gate < ssrc.index('self.server._execute_tool_in_context(', gate))


class _FakeEvent(object):
    def __init__(self):
        self.handlers = []

    def __iadd__(self, fn):
        self.handlers.append(fn)
        return self

    def __isub__(self, fn):
        self.handlers = [h for h in self.handlers if h is not fn]
        return self


class _FakeArgs(object):
    def __init__(self):
        self.no_delay = 0

    def SetRaiseWithoutDelay(self):
        self.no_delay += 1


class _FakeApp(object):
    def __init__(self):
        self.Idling = _FakeEvent()

    def idle(self):
        args = _FakeArgs()
        for h in list(self.Idling.handlers):
            h(self, args)
        return args


def test_ui_route_and_motion():
    print('[UI route: the pane a person would use; human-like glide]')
    cases = (
        ('create_sheet', {}, 'Project Browser \u203a Sheets', 'before'),
        ('place_views_on_sheets', {}, 'Project Browser \u203a Sheets', 'before'),
        ('export_sheets_pdf', {}, 'Project Browser \u203a Sheets', 'before'),
        ('duplicate_view', {}, 'Project Browser \u203a Views', 'before'),
        ('create_schedule', {}, 'Project Browser \u203a Schedules/Quantities', 'before'),
        ('load_family', {}, 'Project Browser \u203a Families', 'before'),
        ('famigen_create_family', {}, 'Project Browser \u203a Families', 'before'),
        ('manage_links', {}, 'Project Browser \u203a Revit Links', 'before'),
        ('set_parameter', {'parameter_name': 'Comments'}, 'Properties \u203a Comments', 'after'),
        ('bulk_set_parameter', {}, 'Properties', 'after'),
        ('send_code_to_revit', {'code': 'ViewSheet.Create(doc, tb.Id)'},
         'Project Browser \u203a Sheets', 'before'),
    )
    for tool, args, label, when in cases:
        got = AC.ui_route(tool, args)
        check('route ' + tool, [(r['label'], r['when']) for r in got] == [(label, when)], got)
    for tool in ('place_wall', 'move_elements', 'get_current_view_elements',
                 'create_view_filter', 'famigen_get_schema', 'create_project_parameter'):
        check('no pane for ' + tool, AC.ui_route(tool, {}) == [], AC.ui_route(tool, {}))
    check('code with no API hint: none', AC.ui_route('send_code_to_revit', {'code': 'x = 1'}) == [])
    check('what the code made picks the pane',
          AC.ui_route('send_code_to_revit', {'code': 'x = 1'}, categories=['Sheets'])[0]['node']
          == 'Sheets')

    check('minimum-jerk: still at both ends, half way at the middle',
          AC.ease_human(0) == 0 and AC.ease_human(1) == 1 and abs(AC.ease_human(0.5) - 0.5) < 1e-9
          and AC.ease_human(0.1) < 0.1)
    path = AC.glide_path((0.0, 0.0), (400.0, 0.0))
    check('glide ends on the target', path[-1][:2] == (400.0, 0.0), path[-1])
    check('glide arcs sideways, never more than BEND_MAX',
          0 < max(abs(y) for _x, y, _t in path) <= AC.BEND_MAX / 2.0 + 1e-9)
    xs = [x for x, _y, _t in path]
    check('glide moves forward only', xs == sorted(xs))
    steps = [b - a for a, b in zip([0.0] + xs, xs)]
    check('slow off the mark, fast mid-way', steps[0] < steps[len(steps) // 2])
    check('a tiny hop is one step', AC.glide_path((0, 0), (1, 1)) == [(1, 1, 1.0)])
    frames = AC.motion_keyframes((0.0, 0.0), [(100.0, 0.0, 500, 700), (100.0, 100.0, 1200, 1200)])
    times = [t for _x, _y, t in frames]
    check('keyframe times never go back', times == sorted(times), times)
    check('at each stop on arrival and until it leaves',
          (100.0, 0.0, 500) in frames and (100.0, 0.0, 700) in frames
          and frames[-1] == (100.0, 100.0, 1200), frames[-3:])

    est = AC.dock_estimate((0, 0, 1920, 1080), (400, 150, 1900, 1000), ['browser', 'properties'])
    check('dock estimate: Properties above Project Browser, left of the views',
          est['properties'][1] < est['browser'][1] and est['browser'][2] < 400, est)
    check('no gap for a dock: no guess',
          AC.dock_estimate((0, 0, 1920, 1080), (20, 150, 1900, 1000), ['browser']) == {})
    check('a closed pane is not guessed',
          list(AC.dock_estimate((0, 0, 1920, 1080), (400, 150, 1900, 1000), ['browser'])) ==
          ['browser'])
    check('click on the row that was found',
          AC.pane_point((0, 100, 380, 1000), 'Sheets', (30, 400, 120, 418)) == (54, 409))
    x, y = AC.pane_point((0, 100, 380, 1000), 'Sheets')
    check('else where Sheets usually is', 0 < x < 380 and 100 < y < 1000)

    src = io.open(os.path.join(LIB, 'core', 'agent_cursors.py'), encoding='utf-8').read()
    before = src[src.index('def before('):src.index('def _changes(')]
    notify = src[src.index('def notify('):src.index('# \u2500\u2500\u2500 Narration')]
    check('before(): pane stops go to working() and the canvas covers them',
          "_ui_stops(app, tool, args, action, shown)" in before
          and "canvas=union_rect(shown + [st['rect'] for st in ui]), ui=ui" in before)
    check('notify(): reuses them, or asks what the code made',
          "getattr(task, '_cursor_ui', None)" in notify and 'sorted(set(made))' in notify
          and 'ui=stops or []' in notify)


def test_stability():
    print('[stability: front rule, settle before drawing, glow redraw]')
    view = (0, 0, 1000, 800)
    fh = AC.front_hides
    check('Revit in front: shown', not fh(True, False, None, view))
    check('AI app beside Revit / other screen: shown',
          not fh(False, False, (1000, 0, 1900, 800), view)
          and not fh(False, False, (2000, 0, 3000, 900), view))
    check('app over the views: hidden', fh(False, False, (200, 100, 900, 700), view))
    check('a sliver of overlap is not covering', not fh(False, False, (995, 0, 1900, 800), view))
    check('Revit minimized: hidden even if in front', fh(True, True, None, view))
    check('unknown front window or canvas: shown',
          not fh(False, False, None, view) and not fh(False, False, (0, 0, 9, 9), None))

    g1 = [{'id': 5, 'rect': (0, 0, 800, 600), 'origin': (1.0, 2.0, 0.0), 'w': 10.0, 'h': 8.0}]
    g2 = [dict(g1[0], rect=(0, 0, 400, 600))]
    check('layout key: same layout equal, tiled differs',
          AC.layout_key(g1, 0) == AC.layout_key([dict(g1[0])], 0)
          and AC.layout_key(g1, 0) != AC.layout_key(g2, 0)
          and AC.layout_key(g1, 0) != AC.layout_key(g1, None))

    layouts = [(None, [], None)]
    saved = AC._open_views
    AC._open_views = lambda app: layouts[-1]
    try:
        shown = []
        app = _FakeApp()
        layouts.append((None, g1, 0))
        check('deferred: hooked on Idling', AC._when_settled(app, lambda: shown.append('a')))
        args = app.idle()
        check('deferred: not drawn while the layout is new', shown == [] and args.no_delay == 1)
        layouts.append((None, g2, 0))           # Tile lands
        app.idle()
        check('deferred: not drawn while views still move', shown == [])
        app.idle()                              # same layout twice: settled
        check('deferred: drawn once settled, handler removed',
              shown == ['a'] and app.Idling.handlers == [])
        app2 = _FakeApp()
        AC._when_settled(app2, lambda: shown.append('b'))
        AC._flush_pending()                     # the next call starts
        check('next call flushes the pending show first',
              shown == ['a', 'b'] and app2.Idling.handlers == [])
        app3 = _FakeApp()
        AC._when_settled(app3, lambda: shown.append('c'))
        for _ in range(AC.SETTLE_MAX_TICKS):
            layouts.append((None, [dict(g1[0], w=float(len(layouts)))], 0))   # never settles
            app3.idle()
        check('never settles: drawn after SETTLE_MAX_TICKS', shown[-1] == 'c')
    finally:
        AC._open_views = saved
        AC._flush_pending()

    acsrc = open(os.path.join(LIB, 'core', 'agent_cursors.py'), encoding='utf-8').read()
    notify = acsrc.split('def notify(app, task):', 1)[1].split('\ndef ', 1)[0]
    check('notify: tile decided before measuring, show deferred after follow / tile',
          notify.index('tiled = _tile(app)') < notify.index('def finish():')
          and '(followed or tiled) and _when_settled(app, finish)' in notify)
    before = acsrc.split('def before(app, task):', 1)[1].split('\ndef ', 1)[0]
    check('before: flushes the previous show', '_flush_pending()' in before)
    osrc = open(os.path.join(LIB, 'core', 'agent_cursors_overlay.py'), encoding='utf-8').read()
    place = osrc.split('    def _place(self, rect):', 1)[1].split('\n    def ', 1)[0]
    check('overlay: no Show() while Revit is covered (no flash per call)',
          'if self._front_ok:' in place and 'self._clear_effects()' in place
          and 'x, y = self._at(cur)' in place)
    check('overlay: hides by covering, not by focus', 'front_hides(' in osrc
          and '_process_in_front' not in osrc and 'EnsureHandle()' in osrc)


def test_glow_skips_redraw():
    print('[glow: no full view redraw when nothing new is outlined]')
    import core.agent_cursors_glow as G
    import Snippets._compat as C

    class BB(object):
        def __init__(self, n):
            self.Min = type('P', (), {'X': n, 'Y': 0.0, 'Z': 0.0})()
            self.Max = type('P', (), {'X': n + 1.0, 'Y': 1.0, 'Z': 1.0})()

    class Elem(object):
        def __init__(self, n):
            self.n = n

        def get_BoundingBox(self, view):
            return BB(self.n)

    class Doc(object):
        Title = 'Model A'

        def GetElement(self, eid):
            return Elem(float(eid))

    class UIDoc(object):
        def __init__(self):
            self.Document = Doc()
            self.refreshed = 0

        def RefreshActiveView(self):
            self.refreshed += 1

    class App(object):
        def __init__(self):
            self.ActiveUIDocument = UIDoc()

    saved = (C.make_eid, G._register, dict(G._state))
    C.make_eid = lambda v: v
    G._register = lambda: G._state.__setitem__('server', object())
    G._state.update(server=None, boxes=[], doc=None)
    try:
        app = App()
        ui = app.ActiveUIDocument
        check('first outline: drawn', G.update(app, [1, 2]) and ui.refreshed == 1)
        check('same elements again (a read): no redraw',
              G.update(app, [1, 2]) and ui.refreshed == 1, ui.refreshed)
        check('a new element: redrawn', G.update(app, [1, 2, 3]) and ui.refreshed == 2)
        ui.Document.Title = 'Model B'
        check('another document, same ids: redrawn',
              G.update(app, [1, 2, 3]) and ui.refreshed == 3)
        G._state['server'] = None           # server gone (stop / Revit refused)
        check('boxes but no server yet: redrawn', G.update(app, [1, 2, 3])
              and ui.refreshed == 4)
    finally:
        C.make_eid, G._register = saved[0], saved[1]
        G._state.clear()
        G._state.update(saved[2])


def test_on_model_switch():
    print('[On model: one switch for everything drawn on the model]')
    check('On model is off by default in Lite', AC.options()['model'] is False)
    AC.set_option('model', True)
    opts = AC.options()
    eff = AC.effective(dict(opts, model=False))
    check('off: nothing touches the model', not any(eff.values()))
    check('on: everything acts, whatever an older Settings window saved',
          all(AC.effective(opts).values()) and set(AC.effective(opts)) == set(AC.ACTS) | {'model'})
    AC._session['refused'].add('glow')
    check('Glow refused by Revit: off for this session, nothing saved',
          AC.effective(opts)['glow'] is False and AC.options() == opts)
    AC._session['refused'].clear()
    check('Keep bar and Agent Studio need the bar',
          not AC.usable('keep', dict(opts, bar=False)) and not AC.usable('studio', dict(opts, bar=False))
          and AC.usable('model', dict(opts, bar=False)))
    acsrc = open(os.path.join(LIB, 'core', 'agent_cursors.py'), encoding='utf-8').read()
    notify = acsrc.split('def notify(app, task):', 1)[1].split('\ndef ', 1)[0]
    check('notify: options pass through effective()', 'opts = effective(options())' in notify
          and "_snapshot(app, ids if opts['model'] else [], pre)" in notify)
    before = acsrc.split('def before(app, task):', 1)[1].split('\ndef ', 1)[0]
    check('before: no boxes or pane walk measured without On model',
          'model and ids and action in' in before and 'elif model and ids:' in before
          and 'if model else []' in before)
    osrc = open(os.path.join(LIB, 'core', 'agent_cursors_overlay.py'), encoding='utf-8').read()

    def body(name):
        return osrc.split('    def {}('.format(name), 1)[1].split('\n    def ', 1)[0]
    working = body('working')
    check('working: no cursor or canvas without On model, the bar always',
          'if not self._model():\n            self._bar_only()' in working
          and 'self._show_hud(rect)' in working)
    check('ask: no canvas without On model',
          'if self._model():\n            self._place(rect)' in body('ask'))
    check('waiting: no cursor made without On model',
          'self.win.IsVisible and self._draws(agent)' in body('waiting'))
    check('bar only: canvas hidden, front tick never brings it back',
          'self.win.Hide()' in body('_bar_only')
          and 'if window is self.win and not model:' in body('_on_front_tick'))
    AC.set_option('model', False)


def test_task_text():
    """The cursor names the agent's own plan step (t3lab_narrate), nothing else."""
    import types
    print('[task text on the cursor]')
    task = types.SimpleNamespace(agent='claude-desktop', source='mcp', tool_name='set_parameter')
    check('cursor is the calling agent', AC._agent_of(task) == 'claude-desktop')
    check('no plan -> no task text', AC._task_text(task, 'claude-desktop') == '')
    AC.narrate('claude-desktop', 'goal', tasks=['one', 'two'])
    check('the agent\'s own plan step', AC._task_text(task, 'claude-desktop') == 'Step 1/2 · one')
    anon = types.SimpleNamespace(source='assistant', tool_name='x')
    check('no name: the Assistant, else "AI app"', AC._agent_of(anon) == 't3lab-assistant'
          and AC._agent_of(types.SimpleNamespace(tool_name='x')) == 'mcp-client')
    tag, colour = AC.agent_style('console-qa')
    check('unknown agent: its own name and a stable colour', tag == 'Console QA'
          and colour == AC.agent_style('console-qa')[1], (tag, colour))
    tag, colour = AC.agent_style('claude-desktop/Arch')
    check('a chat of a client has its own tag', tag == 'Claude · arch', tag)
    check('and its own colour', colour != AC.agent_style('claude-desktop')[1]
          and colour != AC.agent_style('claude-desktop/mep')[1], colour)


def test_options_written_once():
    print('[options: one write, only what changed]')
    AC.set_options(dict(model=False, bar=True, keep=True, studio=True))
    saved = AC.options()
    from core import paths
    writes, real = [], paths.save_settings
    paths.save_settings = lambda data: writes.append(dict(data)) or real(data)
    try:
        AC.set_options(dict(saved, keep=False, studio=False, enabled=True, unknown=1))
        check('two options, one write', len(writes) == 1 and AC.options()['keep'] is False
              and AC.options()['studio'] is False and 'agent_cursors_on_model' not in writes[0]
              and 'unknown' not in writes[0], writes)
        AC.set_options(AC.options())
        check('nothing changed: nothing written', len(writes) == 1)
    finally:
        paths.save_settings = real
        AC.set_options(saved)


def test_queue_and_go_to():
    print('[queued calls, go to]')
    rows = AC.queued({'waiting': [{'agent': 'codex', 'tool': 'create_wall', 'waiting_s': 4.2},
                                  {'agent': 'cursor', 'tool': 'tools/list', 'waiting_s': 1},
                                  {'tool': 'list_views'}]})
    check('tool calls only, in order', rows == [('codex', 'create_wall', 4), ('mcp-client', 'list_views', 0)], rows)
    check('text', AC.queue_text([('codex', 'x', 4)]) == 'GPT 4 s' and AC.queue_text([]) == ''
          and AC.queue_text([('codex', 'x', 4)] * 5).endswith('+2 more'))
    app = types.SimpleNamespace(ActiveUIDocument=None)
    check('go to: another file in front says which one', 'Tower.rvt' in AC._go_to(app, ('Tower.rvt', ''), 7, [1]))
    check('no call yet: no event to raise', AC.go_to((('a', 'b'), 7, [1])) is False)


def test_v3_helpers():
    print('[v3: pastel tags, object captions, home slots, spread, crew, thinking]')
    colours = sorted(set(c for _t, c in AC.AGENTS.values())) + list(AC._SPARE)
    worst = min(AC.contrast(ink, fill) for theme in ('light', 'dark')
                for state in ('idle', 'working', 'waiting', 'failed')
                for c in colours for fill, _e, ink in [AC.tag_style(c, state, theme)])
    check('P1: every agent / spare colour, every state, both themes: tag text >= 4.5:1',
          worst >= 4.5, round(worst, 2))
    odd = ('#FFFF00', '#FFFFFF', '#000000', '#00FF00', '#FF00FF')
    worst = min(AC.contrast(ink, fill) for theme in ('light', 'dark') for c in odd
                for fill, _e, ink in [AC.tag_style(c, 'idle', theme)])
    check('any colour the user picks: tag text >= 4.5:1', worst >= 4.5, round(worst, 2))
    check('pointer: no outline for the default colours on a light theme, one where it would vanish',
          not any(AC.pointer_edge(c) for c in colours) and AC.pointer_edge('#FFFF00')
          and AC.pointer_edge('#FFFFFF', 'dark') and AC.pointer_edge('#1E2430', 'dark')
          and not AC.pointer_edge('#4285F4', 'dark'))
    check('P1: the white-on-solid tag it replaces failed for most colours',
          sum(1 for c in colours if AC.contrast('#FFFFFF', c) < 4.5) >= 8)
    check('P1: border = the agent colour; waiting amber, failed red',
          AC.tag_style('#D97757')[1] == '#D97757'
          and AC.tag_style('#D97757', 'waiting')[1] == '#F59E0B'
          and AC.tag_style('#D97757', 'failed')[1] == '#DC2626')
    check('P2: singular of a category name',
          [AC.singular(c) for c in ('Walls', 'Structural Columns', 'Assemblies', 'Furniture',
                                    'Glass', '', 'Doors')]
          == ['Wall', 'Structural Column', 'Assembly', 'Furniture', 'Glass', '', 'Door'])
    check('P2: object caption: one element, several of one category, a mix',
          AC.object_caption([('Walls', '3450 \u00d7 200')]) == 'Wall 3450 \u00d7 200'
          and AC.object_caption([('Doors', 'a'), ('Doors', 'b')]) == 'Doors \u00d72'
          and AC.object_caption([('Walls', 'a'), ('Doors', 'b')]) == ''
          and AC.object_caption([('', 'a')]) == '' and AC.object_caption([]) == '')
    rect = (0.0, 0.0, 1000.0, 600.0)
    slots = [AC.home_slot(rect, k) for k in range(30)]
    check('P3: home slots sit inside the view, left edge first, never on each other',
          all(rect[0] <= x <= rect[2] and rect[1] <= y <= rect[3] for x, y in slots)
          and slots[0][0] < 100 and len(set(slots)) == len(slots))
    check('P4: bar state "thinking" between calls, after working / waiting / paused',
          AC.hud_state(False, {}, [], False, True) == 'thinking'
          and AC.hud_state(True, {}, [], False, True) == 'working'
          and AC.hud_state(False, {'a': 1}, [], False, True) == 'waiting'
          and AC.hud_state(False, {}, [], True, True) == 'paused'
          and AC.hud_state(False, {}, [], False) == 'idle'
          and AC.STATES['thinking'][0] == 'Waiting for the agent')
    frames = AC.motion_keyframes((0.0, 0.0), [(100.0, 0.0, 300, 400), (100.0, 200.0, 700, 800)],
                                 straight={1})
    second = [f for f in frames if f[2] > 400]
    check('P5: a straight hop stays on the line (draw-along), the other still arcs',
          all(abs(x - 100.0) < 1e-6 for x, _y, _t in second)
          and any(abs(y) > 1.0 for _x, y, t in frames if 0 < t < 300))
    import math
    p = AC.spread_point((50.0, 50.0), [(50.0, 50.0), (72.0, 50.0)])
    check('P6: spread_point keeps the gap from every other cursor',
          all(math.hypot(p[0] - o[0], p[1] - o[1]) >= AC.SPREAD_GAP - 1e-6
              for o in [(50.0, 50.0), (72.0, 50.0)])
          and AC.spread_point((1.0, 1.0), [(500.0, 500.0)]) == (1.0, 1.0))
    tags = AC.place_tags([(100.0, 100.0, 80.0, 20.0)], (0, 0, 1000, 600),
                         avoid=[(105.0, 105.0, 400.0, 140.0)])
    dx, dy = tags[0]
    check('P6: a tag never lands on the bar (avoid)',
          not AC._overlaps((100 + dx, 100 + dy, 180 + dx, 120 + dy), (105, 105, 400, 140)))
    check('P7: last step text, 5 s steps from 10 s',
          [AC.last_step_text(s) for s in (0, 7, 23, 59, 61, 7200)]
          == ['just now', '7 s ago', '20 s ago', '55 s ago', '1 min ago', '2 h ago'])
    items = [{'category': c} for c in ('Walls', 'Doors', 'Walls', 'Windows', 'Rooms', 'Grids')]
    groups = AC.crew_groups(items)
    check('P8: crew groups in order of first sight, at most CREW_MAX helpers, rest to the agent',
          [c for c, _i in groups] == ['Walls', 'Doors', 'Windows', 'Rooms']
          and len(groups[0][1]) == 3 and sum(len(i) for _c, i in groups) == len(items))
    tag, colour = AC.crew_style('claude-desktop', 'Doors', 1)
    check('P8: a helper is named after the work, never a person, in a shade of the agent',
          tag == 'Claude \u00b7 doors' and colour != AC.agent_style('claude-desktop')[1]
          and AC.crew_style('claude-desktop', 'Doors', 2)[1] != colour
          and AC.is_crew(AC.crew_key('claude-desktop', 'Doors'))
          and not AC.is_crew('claude-desktop'))
    src = open(os.path.join(LIB, 'core', 'agent_cursors.py'), encoding='utf-8').read()
    boxes = src.split('def _view_boxes(doc, geo, ids):', 1)[1].split('\ndef ', 1)[0]
    check('P2/P5: _boxes gives the category, the dimension value and the line ends',
          "'category': cat" in boxes and "'line': _line_ends(" in boxes
          and '_dimension_value(elem)' in boxes)


if __name__ == '__main__':
    try:
        test_extract_ids()
        test_view_ids()
        test_actions()
        test_captions_and_tour()
        test_activity_helpers()
        test_perspective()
        test_narrate_and_glow()
        test_views()
        test_projection()
        test_agent_style()
        test_agent_names()
        test_visible_work()
        test_setting()
        test_failed_save_is_reported()
        test_server_hook()
        test_agent_stamp()
        test_ui_route_and_motion()
        test_files_hud()
        test_settings_dialog()
        test_action_band()
        test_hud_redesign()
        test_stability()
        test_task_text()
        test_glow_skips_redraw()
        test_options_written_once()
        test_queue_and_go_to()
        test_on_model_switch()
        test_v3_helpers()
    finally:
        shutil.rmtree(_TMP, ignore_errors=True)
    print()
    if FAILURES:
        print('FAILED: {}'.format(', '.join(FAILURES)))
        sys.exit(1)
    print('All agent cursor tests passed.')
