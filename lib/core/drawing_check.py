# -*- coding: utf-8 -*-
"""Drawing review rules, pure Python: annotation clashes, text that is almost
aligned, what each dimension string is for, badly stacked strings, and what a
view still lacks. No Revit here: Snippets/_drawing_facts.py reads a view into
the plain dicts below and core/tools/drawing.py serves the result.

Lengths are PAPER millimetres (model length / view scale) unless a name ends in
`_model_mm`, so one tolerance fits every scale.

item  {'id', 'kind': text|tag|dim_text|symbol, 'box': (x0, y0, x1, y1)}
dim   {'id', 'axis': 'x'|'y' (the way it measures), 'offset': position across
       that axis, 'span': (lo, hi) along it, 'segments_model_mm': [...],
       'refs': [grid|level|wall|door|window|column|other, ...]}
facts {'view_kind': plan|section|elevation|detail|other, 'scale', 'on_sheet',
       'counts': {name: int}}                      names: COUNT_KEYS

Engine-agnostic (CPython 3 + IronPython 2.7).
Doc: docs/drawing-quality.md. Test: lite_guard/test_drawing_check.py.
"""
from __future__ import division, unicode_literals

CLEAR_MM = 0.5            # boxes closer than this read as touching
ALIGN_TOL_MM = 2.5        # edges this close were meant to be on one line
ALIGN_EPS_MM = 0.2        # ... and this close already are
STACK_MIN_MM = 6.0        # parallel strings closer than this: their texts collide
STACK_EVEN_MM = 2.0       # allowed difference between the gaps of one stack
SHORT_SEGMENT_MM = 4.0    # paper length below which a dimension text does not fit
MAX_FINDINGS = 60

COUNT_KEYS = ('grids', 'grids_dimensioned', 'levels', 'levels_dimensioned', 'doors',
              'doors_tagged', 'windows', 'windows_tagged', 'rooms', 'rooms_tagged', 'walls',
              'dims', 'text_notes', 'tags', 'spot_elevations')

# Why a dimension string exists, by what it measures. The order is outside-in on a plan.
PURPOSES = (
    ('overall', 'Overall size of the building: checks that the inner strings add up and '
                'gives the setting-out length.'),
    ('grid', 'Grid to grid: the structural module every trade sets out from.'),
    ('level', 'Level to level: storey heights for stairs, facade and structure.'),
    ('openings', 'Openings and wall pieces: where doors and windows sit in the wall, for the '
                 'builder on site.'),
    ('wall', 'Wall faces: room sizes and wall thickness.'),
    ('element', 'Position of an element from a fixed reference.'),
)
_RANK = dict((name, i) for i, (name, _) in enumerate(PURPOSES))
_WHY = dict(PURPOSES)

# (rule, view kinds, total key, done key, what to say, tool that fixes it). Coverage
# below the wanted share is a finding; the share comes from reference views when given.
COVERAGE_RULES = (
    ('grids_not_dimensioned', ('plan', 'section', 'elevation'), 'grids', 'grids_dimensioned',
     'grids have no dimension: nobody can set out from them', 'auto_dimension'),
    ('levels_not_dimensioned', ('section', 'elevation'), 'levels', 'levels_dimensioned',
     'levels have no dimension: storey heights cannot be read', 'auto_dimension'),
    ('doors_not_tagged', ('plan',), 'doors', 'doors_tagged',
     'doors have no tag: they cannot be found in the door schedule', 'tag_elements'),
    ('windows_not_tagged', ('plan', 'elevation'), 'windows', 'windows_tagged',
     'windows have no tag: they cannot be found in the window schedule', 'tag_elements'),
    ('rooms_not_tagged', ('plan',), 'rooms', 'rooms_tagged',
     'rooms have no tag: name, number and area are missing', 'tag_all_rooms'),
)
DEFAULT_SHARE = {'grids_not_dimensioned': 1.0, 'levels_not_dimensioned': 1.0,
                 'doors_not_tagged': 1.0, 'windows_not_tagged': 1.0, 'rooms_not_tagged': 1.0}
MIN_LEARNED_SHARE = 0.5   # below this the reference views do not do it either: no rule


def _box(item):
    x0, y0, x1, y1 = [float(v) for v in item['box']]
    return min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)


# ── clashes ──────────────────────────────────────────────────────────────

def overlaps(items, clear_mm=CLEAR_MM):
    """Pairs of annotation boxes that overlap or touch. `move_mm` is the shortest
    shift of `b` that clears `a` by clear_mm."""
    boxes = sorted(((_box(it), it) for it in items), key=lambda p: p[0][0])
    out = []
    for i, (a, ia) in enumerate(boxes):
        for b, ib in boxes[i + 1:]:
            if b[0] >= a[2] + clear_mm:
                break                           # sorted by x0: nothing further reaches a
            if b[1] >= a[3] + clear_mm or a[1] >= b[3] + clear_mm:
                continue
            if ia.get('id') == ib.get('id'):
                continue                        # the text boxes of one dimension string
            right, left = a[2] + clear_mm - b[0], a[0] - clear_mm - b[2]
            up, down = a[3] + clear_mm - b[1], a[1] - clear_mm - b[3]
            dx = right if abs(right) <= abs(left) else left
            dy = up if abs(up) <= abs(down) else down
            move = (round(dx, 1), 0.0) if abs(dx) <= abs(dy) else (0.0, round(dy, 1))
            out.append({'a': ia.get('id'), 'b': ib.get('id'),
                        'kinds': [ia.get('kind'), ib.get('kind')],
                        'overlap_mm': [round(min(a[2], b[2]) - max(a[0], b[0]), 1),
                                       round(min(a[3], b[3]) - max(a[1], b[1]), 1)],
                        'move_mm': list(move)})
    return out


# ── alignment ────────────────────────────────────────────────────────────

def _clusters(values, tol):
    """Runs of sorted (value, payload) whose neighbours are within tol."""
    runs, run = [], []
    for v in sorted(values, key=lambda p: p[0]):
        if run and v[0] - run[-1][0] > tol:
            runs.append(run)
            run = []
        run.append(v)
    if run:
        runs.append(run)
    return runs


def near_aligned(items, kinds=('text',), tol_mm=ALIGN_TOL_MM, eps_mm=ALIGN_EPS_MM):
    """Groups whose left (or bottom) edges are nearly on one line but not on it,
    with the move that puts each on the line most of the group already uses."""
    picked = [it for it in items if it.get('kind') in kinds]
    out = []
    for edge, index, axis in (('left', 0, 'dx_mm'), ('bottom', 1, 'dy_mm')):
        for run in _clusters([(_box(it)[index], it) for it in picked], tol_mm):
            if len(run) < 2 or run[-1][0] - run[0][0] <= eps_mm:
                continue
            target = _common_value([v for v, _ in run], eps_mm)
            moves = [{'id': it.get('id'), axis: round(target - v, 1)}
                     for v, it in run if abs(target - v) > eps_mm]
            out.append({'edge': edge, 'at_mm': round(target, 1),
                        'ids': [it.get('id') for _, it in run], 'moves': moves})
    return out


def _common_value(values, eps):
    """The value most of them share (within eps); the median when none is shared."""
    best, best_n = None, 1
    for v in values:
        n = len([w for w in values if abs(w - v) <= eps])
        if n > best_n:
            best, best_n = v, n
    if best is not None:
        return best
    ordered = sorted(values)
    return ordered[len(ordered) // 2]


# ── dimensions ───────────────────────────────────────────────────────────

def purpose(dim):
    """(name, why) of a dimension string, from what it references."""
    refs = [r for r in (dim.get('refs') or [])]
    kinds = set(refs)
    if not refs:
        return 'element', _WHY['element']
    if kinds == {'level'}:
        return 'level', _WHY['level']
    if kinds == {'grid'}:
        name = 'overall' if len(refs) == 2 and dim.get('outermost') else 'grid'
        return name, _WHY[name]
    if kinds & {'door', 'window'}:
        return 'openings', _WHY['openings']
    if kinds <= {'wall', 'grid'}:
        if len(refs) == 2 and dim.get('outermost'):
            return 'overall', _WHY['overall']
        return 'wall', _WHY['wall']
    return 'element', _WHY['element']


def _stacks(dims):
    """Parallel strings that share a side of the drawing: same axis, overlapping
    spans, each group sorted by offset."""
    groups = []
    for d in sorted(dims, key=lambda d: (d.get('axis'), d.get('offset', 0.0))):
        lo, hi = d.get('span') or (0.0, 0.0)
        for g in groups:
            glo, ghi = g['span']
            if g['axis'] == d.get('axis') and lo < ghi and glo < hi \
                    and abs(d.get('offset', 0.0) - g['dims'][-1].get('offset', 0.0)) <= 40.0:
                g['dims'].append(d)
                g['span'] = (min(glo, lo), max(ghi, hi))
                break
        else:
            groups.append({'axis': d.get('axis'), 'span': (lo, hi), 'dims': [d]})
    return [g for g in groups if len(g['dims']) > 1]


def mark_outermost(dims, centre):
    """Set dim['outermost'] on the string of each stack that is farthest from the
    drawing centre (x, y); a lone string is its own outermost."""
    for d in dims:
        d['outermost'] = True
    for g in _stacks(dims):
        c = centre[1] if g['axis'] == 'x' else centre[0]     # an x string is offset in y
        far = max(g['dims'], key=lambda d: abs(d.get('offset', 0.0) - c))
        for d in g['dims']:
            d['outermost'] = d is far
    return dims


def dimension_findings(dims, scale=100, centre=(0.0, 0.0)):
    """Problems of the strings themselves: zero and unreadable segments, a string
    drawn twice, stacks that are too tight, uneven or in the wrong order."""
    out = []
    scale = float(scale or 100)
    seen = {}
    for d in dims:
        segs = [float(s) for s in (d.get('segments_model_mm') or [])]
        zero = len([s for s in segs if abs(s) < 1.0])
        if zero:
            out.append({'rule': 'zero_segment', 'id': d.get('id'), 'count': zero,
                        'why': 'a 0 segment measures nothing; two references are on one line',
                        'fix': 'delete the string or drop one reference'})
        short = len([s for s in segs if 1.0 <= abs(s) and abs(s) / scale < SHORT_SEGMENT_MM])
        if short:
            out.append({'rule': 'segment_too_short_for_text', 'id': d.get('id'), 'count': short,
                        'why': 'the text is wider than the segment at 1:{:g}, so texts run '
                               'into each other'.format(scale),
                        'fix': 'move these texts out with a leader, or dimension the detail '
                               'in a larger-scale view'})
        key = (d.get('axis'), tuple(round(s) for s in segs),
               tuple(round(v) for v in (d.get('span') or ())))
        if segs and key in seen:
            out.append({'rule': 'duplicate_dimension', 'id': d.get('id'), 'same_as': seen[key],
                        'why': 'the same string is drawn twice', 'fix': 'delete one'})
        elif segs:
            seen[key] = d.get('id')
    for g in _stacks(dims):
        ds = g['dims']
        gaps = [ds[i + 1].get('offset', 0.0) - ds[i].get('offset', 0.0)
                for i in range(len(ds) - 1)]
        ids = [d.get('id') for d in ds]
        if min(gaps) < STACK_MIN_MM:
            out.append({'rule': 'strings_too_close', 'ids': ids,
                        'gap_mm': round(min(gaps), 1),
                        'why': 'parallel strings under {:g} mm apart on paper: their texts '
                               'collide'.format(STACK_MIN_MM),
                        'fix': 'space the strings 8 to 10 mm apart'})
        elif max(gaps) - min(gaps) > STACK_EVEN_MM:
            out.append({'rule': 'uneven_string_spacing', 'ids': ids,
                        'gaps_mm': [round(v, 1) for v in gaps],
                        'why': 'strings of one stack sit at different gaps; the drawing '
                               'reads as unfinished',
                        'fix': 'give every gap the same value'})
        c = centre[1] if g['axis'] == 'x' else centre[0]
        outward = sorted(ds, key=lambda d: abs(d.get('offset', 0.0) - c))
        ranks = [_RANK[purpose(d)[0]] for d in outward]
        # inside -> outside must go detail -> overall: the rank may only fall
        if any(ranks[i] < ranks[i + 1] for i in range(len(ranks) - 1)):
            out.append({'rule': 'string_order', 'ids': [d.get('id') for d in outward],
                        'order_now': [purpose(d)[0] for d in outward],
                        'why': 'from the building outward the strings go detail, grid, '
                               'overall, so no witness line crosses another string',
                        'fix': 'swap the strings'})
    return out[:MAX_FINDINGS]


# ── what the view lacks ──────────────────────────────────────────────────

def learn_profile(facts_list):
    """What finished views of each kind carry, as the share of elements covered
    per rule. Feed it views the office accepts; missing_info then asks for that."""
    by_kind = {}
    for facts in facts_list:
        by_kind.setdefault(facts.get('view_kind') or 'other', []).append(
            facts.get('counts') or {})
    profile = {}
    for kind, rows in by_kind.items():
        shares = {}
        for rule, kinds, total, done, _, _ in COVERAGE_RULES:
            if kind not in kinds:
                continue
            got = [min(1.0, c.get(done, 0) / c[total]) for c in rows if c.get(total)]
            if got:
                shares[rule] = round(sum(got) / len(got), 2)
        profile[kind] = {'views': len(rows), 'shares': shares}
    return profile


def missing_info(facts, profile=None):
    """What the view still lacks. With a profile the wanted share is what the
    reference views do; a rule they do not follow themselves is left out."""
    kind = facts.get('view_kind') or 'other'
    counts = facts.get('counts') or {}
    learned = ((profile or {}).get(kind) or {})
    out = []
    for rule, kinds, total, done, text, fix in COVERAGE_RULES:
        n = counts.get(total, 0)
        if kind not in kinds or not n:
            continue
        basis = 'default'
        want = DEFAULT_SHARE[rule]
        if rule in (learned.get('shares') or {}):
            want = learned['shares'][rule]
            basis = 'learned from {} reference view(s)'.format(learned.get('views', 0))
            if want < MIN_LEARNED_SHARE:
                continue
        have = min(n, counts.get(done, 0))
        if have >= n * want - 1e-9:
            continue
        missing = n - have
        out.append({'rule': rule, 'missing': missing, 'of': n, 'why': '{} of {} {}'.format(
            missing, n, text), 'fix': fix, 'basis': basis})
    if kind == 'plan' and counts.get('walls') and not counts.get('dims'):
        out.append({'rule': 'no_dimensions', 'why': 'a plan with walls and no dimension '
                    'cannot be built from', 'fix': 'auto_dimension', 'basis': 'default'})
    if kind == 'plan' and counts.get('walls') and not counts.get('grids'):
        out.append({'rule': 'no_grids', 'why': 'no grid is visible: dimensions have nothing '
                    'fixed to start from', 'fix': 'show or create grids', 'basis': 'default'})
    if facts.get('on_sheet') is False and kind != 'other':
        out.append({'rule': 'not_on_sheet', 'why': 'the view is on no sheet, so it is not '
                    'issued', 'fix': 'place it on a sheet', 'basis': 'default'})
    return out


# ── the moves that fix placement ─────────────────────────────────────────

MOVABLE = ('text', 'tag', 'symbol')     # a dimension string is never moved to clear a tag
FIXES = ('align', 'overlaps')
PASSES = 6
_MARGIN = 0.1                            # past the clearance, so rounding cannot leave a touch


def _shift(box, dx, dy):
    return (box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy)


def _clearing_move(fixed, moving, clear):
    """Shortest (dx, dy) that takes box `moving` clear of box `fixed`."""
    gap = clear + _MARGIN
    right, left = fixed[2] + gap - moving[0], fixed[0] - gap - moving[2]
    up, down = fixed[3] + gap - moving[1], fixed[1] - gap - moving[3]
    dx = right if abs(right) <= abs(left) else left
    dy = up if abs(up) <= abs(down) else down
    return (dx, 0.0) if abs(dx) <= abs(dy) else (0.0, dy)


def plan_moves(items, fixes=FIXES, clear_mm=CLEAR_MM):
    """Moves (paper mm) that align text and clear overlaps, for tidy_annotations.
    Alignment first, then overlaps in passes: a move may push a box into a third
    one, so the plan says how many overlaps it leaves and how many nothing
    movable can clear (two dimension texts)."""
    boxes = dict((it.get('id'), _box(it)) for it in items if it.get('kind') in MOVABLE)
    kinds = dict((it.get('id'), it.get('kind')) for it in items)
    fixed = [it for it in items if it.get('kind') not in MOVABLE]
    total = {}

    def current():
        return fixed + [{'id': i, 'kind': kinds[i], 'box': b} for i, b in boxes.items()]

    def move(i, dx, dy):
        boxes[i] = _shift(boxes[i], dx, dy)
        old = total.get(i, (0.0, 0.0))
        total[i] = (old[0] + dx, old[1] + dy)

    before = len(overlaps(items, clear_mm))
    if 'align' in fixes:
        for group in near_aligned(current()):
            for m in group['moves']:
                move(m['id'], m.get('dx_mm', 0.0), m.get('dy_mm', 0.0))
    stuck = 0
    if 'overlaps' in fixes:
        for _ in range(PASSES):
            pairs = overlaps(current(), clear_mm)
            moved, stuck = set(), 0
            for pair in pairs:
                a, b = pair['a'], pair['b']
                mover = b if b in boxes else (a if a in boxes else None)
                if mover is None:
                    stuck += 1
                    continue
                if mover in moved:
                    continue                    # one move per element and pass
                other = a if mover == b else b
                other_box = boxes.get(other) or [_box(it) for it in fixed
                                                 if it.get('id') == other][0]
                dx, dy = _clearing_move(other_box, boxes[mover], clear_mm)
                move(mover, dx, dy)
                moved.add(mover)
            if not moved:
                break
    left = len(overlaps(current(), clear_mm))
    moves = [{'id': i, 'kind': kinds[i], 'dx_mm': round(v[0], 2), 'dy_mm': round(v[1], 2)}
             for i, v in sorted(total.items(), key=lambda p: '{}'.format(p[0]))
             if abs(v[0]) > 0.01 or abs(v[1]) > 0.01]
    return {'moves': moves, 'overlaps_before': before, 'overlaps_after': left,
            'cannot_clear': stuck}


# ── one answer ───────────────────────────────────────────────────────────

def review(items, dims, facts, profile=None):
    """Everything above for one view. `findings` counts what is wrong; 0 on every
    line is the only state that may be reported as checked and clean."""
    box = _extent(items)
    centre = ((box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0) if box else (0.0, 0.0)
    if facts.get('centre'):
        centre = tuple(facts['centre'])
    mark_outermost(dims, centre)
    clash = overlaps(items)
    align = near_aligned(items)
    dim_problems = dimension_findings(dims, facts.get('scale') or 100, centre)
    missing = missing_info(facts, profile)
    strings = [{'id': d.get('id'), 'purpose': purpose(d)[0], 'why': purpose(d)[1],
                'segments': len(d.get('segments_model_mm') or [])} for d in dims]
    # Worst first, so the cap keeps what matters most: the largest overlaps.
    clash = sorted(clash, key=lambda c: -(c['overlap_mm'][0] * c['overlap_mm'][1]))
    return {
        'findings': {'overlaps': len(clash), 'near_aligned': len(align),
                     'dimension_problems': len(dim_problems), 'missing': len(missing)},
        'overlaps': clash[:MAX_FINDINGS], 'near_aligned': align[:MAX_FINDINGS],
        'dimension_problems': dim_problems, 'missing': missing,
        'dimension_strings': strings[:MAX_FINDINGS],
    }


def _extent(items):
    boxes = [_box(it) for it in items]
    if not boxes:
        return None
    return (min(b[0] for b in boxes), min(b[1] for b in boxes),
            max(b[2] for b in boxes), max(b[3] for b in boxes))
