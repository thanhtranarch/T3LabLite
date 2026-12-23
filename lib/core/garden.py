# -*- coding: utf-8 -*-
"""What stands in the Agent Studio garden (docs/agent-studio.md).

An object is data, never code: a kind = {title, parts}, a part = one simple solid with a
place, a size, a colour and a finish. Built-in furniture and what an AI designs use the same
format, so nothing an AI writes can do more than draw. clean_kind() is the only way in.

Used by the Studio (core/agent_studio.py) and the t3lab_garden tool of the bridge, which are
separate processes: every change is one IMMEDIATE SQLite transaction (as in task_board.py).
CPython 3, outside Revit. Test: lite_guard/test_garden.py.
"""
import contextlib
import io
import json
import math
import os
import re
import sqlite3

SHAPES = ('box', 'ball', 'cylinder', 'cone', 'ring', 'trunk', 'leaves', 'rock',
          'water')
FINISHES = ('matte', 'gloss', 'metal', 'glass', 'glow', 'wood', 'stone', 'fabric', 'tiles')
MAX_ITEMS, MAX_KINDS, MAX_PARTS = 90, 40, 60
EDGE = 15.0                     # nothing sticks out of the island, whose edge is at 15.5
REACH, HIGH, SMALL, BIG = 4.0, 9.0, 0.01, 8.0       # of one object, in metres
SIZE_RANGE = (0.4, 2.5)
# x, z, radius: the model with its hedge, data hub, task board, desk
PLACES = {'Studio': 2, 'Garden': 1}      # the scene of look.json -> its row here
HALF = 8.2                      # the room of the studio is a square
TAKEN = ((0, 0, 5.8), (-9.5, -2.5, 2.7), (9.2, -3.4, 2.3), (8.6, 6.2, 2.0),
         # where agents rest: HOMES of the page
         (-9.6, 7.6, 1.3), (-5, 10.6, 1.3), (-.4, 11.4, 1.3), (4.2, 10.2, 1.3),
         (-12.6, 3.4, 1.3), (-12.4, -1.6, 1.3), (11.8, 1.6, 1.3), (10.6, -8.2, 1.3))
# x, z, radius in the room: desk, whiteboard, safe, boards, gate, then where agents rest
TAKEN_ROOM = ((.5, 1.6, 3.2), (-6.8, 4.6, 2.2), (-6.6, -3.4, 2.4), (-2.9, -8, 2.4), (1.7, -7.8, 1.5),
              (5.6, -8, 2.5), (6.9, 4.2, 2.3), (-3.4, 6.7, 1.2), (-3.6, .2, 1.2), (4.3, -3.6, 1.2),
              (-.6, -3.4, 1.2), (1, 6.9, 1.2), (6.9, -.4, 1.2), (-6.4, .4, 1.2), (3.6, .2, 1.2))
BUSY_S = 10


class GardenError(Exception):
    def __init__(self, message, code='bad_arguments'):
        Exception.__init__(self, message)
        self.payload = {'error': message, 'error_code': code, 'retryable': False}


def _p(shape, at, size, color, finish='matte', turn=None):
    part = {'shape': shape, 'at': list(at), 'size': list(size), 'color': color, 'finish': finish}
    if turn:
        part['turn'] = list(turn)
    return part


def _legs(x, z, h, t, color, finish='wood'):
    return [_p('box', (i * x, h / 2.0, j * z), (t, h, t), color, finish)
            for i in (-1, 1) for j in (-1, 1)]


def _tree(leaf):
    return ([_p('trunk', (0, 1.1, 0), (1.5, 2.2, 1.5), '#7a5a3e', 'wood')]
            + [_p('leaves', at, (d, d * .9, d), leaf) for at, d in (
                ((0, 2.15, 0), 1.9), ((.6, 1.95, .2), 1.25), ((-.55, 1.9, .3), 1.25),
                ((.05, 1.9, -.62), 1.25), ((.1, 2.85, .05), 1.2))])


def _pine(lights=False):
    out = [_p('trunk', (0, .8, 0), (1.1, 1.6, 1.1), '#6f4b2e', 'wood')]
    for i in range(4):
        out.append(_p('leaves', (0, .95 + i * .52, 0), (1.7 - i * .36, .95, 1.7 - i * .36),
                      '#2f6b46'))
    if lights:
        colors = ('#ffd36b', '#ff5a4f', '#6fc3ff')
        for i in range(12):
            a, h = i * 2.4, .75 + i * .15
            r = .82 - i * .055
            out.append(_p('ball', (round(r * math.cos(a), 2), round(h, 2),
                                   round(r * math.sin(a), 2)), (.12, .12, .12),
                          colors[i % 3], 'glow'))
        out.append(_p('ball', (0, 3.05, 0), (.24, .24, .24), '#ffd36b', 'glow'))
    return out


def _house():
    wall, trim, roof = '#f1ebe0', '#ffffff', '#a8493a'
    out = [_p('box', (0, .1, 0), (3.2, .2, 2.6), '#bdb6a7', 'stone'),
           _p('box', (0, 1.0, 0), (2.8, 1.6, 2.2), wall),
           _p('box', (-.82, 2.2, 0), (2.02, .12, 2.7), roof, 'tiles', (0, 0, 33)),
           _p('box', (.82, 2.2, 0), (2.02, .12, 2.7), roof, 'tiles', (0, 0, -33)),
           _p('box', (0, 2.03, 0), (1.5, .5, 2.12), wall),
           _p('box', (0, 2.42, 0), (.62, .34, 2.1), wall),
           _p('box', (.85, 2.55, -.5), (.34, .9, .34), '#9c8f80', 'stone'),
           _p('box', (0, .8, 1.12), (.6, 1.2, .06), '#1c4954', 'wood'),
           _p('ball', (.2, .8, 1.17), (.07, .07, .07), '#d8b46a', 'metal')]
    for x in (-.9, .9):
        out += [_p('box', (x, 1.1, 1.1), (.62, .66, .06), trim),
                _p('box', (x, 1.1, 1.13), (.5, .54, .05), '#ffd98a', 'glow'),
                _p('box', (x, 1.1, 1.16), (.04, .54, .03), trim)]
    return out


def _flowers():
    out = [_p('box', (0, .14, 0), (1.5, .28, .6), '#8a5f3c', 'wood'),
           _p('leaves', (0, .36, 0), (1.35, .4, .55), '#5d9e4b')]
    for i in range(9):
        out.append(_p('ball', (round(-.6 + i * .15, 2), .52 + .06 * (i % 3),
                               (-.14, .1, 0)[i % 3]), (.15, .13, .15),
                      ('#e8637a', '#ffd36b', '#ffffff')[i % 3]))
    return out


def _lanterns():
    out = [_p('cylinder', (x, 1.15, 0), (.09, 2.3, .09), '#6f4b2e', 'wood') for x in (-1.6, 1.6)]
    for i in range(7):
        x = -1.5 + i * .5
        y = round(1.75 + .2 * (x / 1.5) ** 2, 2)
        out += [_p('ball', (x, y, 0), (.17, .2, .17), '#ffcf7a', 'glow'),
                _p('cylinder', (x, y + .2, 0), (.015, .24, .015), '#2b2f31')]
    for i in range(6):
        out.append(_p('box', (-1.25 + i * .5, round(2.08 + .2 * ((-1.25 + i * .5) / 1.5) ** 2, 2),
                              0), (.52, .02, .02), '#2b2f31',
                      'matte', (0, 0, (-14, -8, -3, 3, 8, 14)[i])))
    return out


def _plant():
    out = [_p('cylinder', (0, .28, 0), (.62, .56, .62), '#f4f2ee', 'gloss'),
           _p('cylinder', (0, .55, 0), (.52, .04, .52), '#4a3a2c')]
    for i in range(11):
        a, tilt, h = i * 137.5, 18 + (i % 4) * 11, .8 - (i % 3) * .12
        r = math.radians(a)
        out.append(_p('ball', (round(.24 * math.sin(r), 2), round(.62 + h / 2, 2),
                               round(.24 * math.cos(r), 2)), (.26, h, .07),
                      ('#3f7a4a', '#4c8d57', '#356a41')[i % 3], 'gloss', (tilt * math.cos(r), a, 0)))
    return out


KINDS = {
    'plant': ('Potted plant', _plant()),
    'sofa': ('Sofa', [_p('box', (0, .3, 0), (2.2, .3, .95), '#d8d3cb', 'fabric'),
                      _p('box', (0, .75, -.4), (2.2, .75, .2), '#d8d3cb', 'fabric', (-8, 0, 0))]
             + [_p('box', (x, .5, .05), (.98, .2, .8), '#e6e2db', 'fabric') for x in (-.5, .5)]
             + [_p('box', (x, .5, 0), (.2, .55, .95), '#d8d3cb', 'fabric') for x in (-1.1, 1.1)]
             + _legs(.95, .38, .16, .07, '#8a5f3c')),
    'table': ('Table', [_p('box', (0, .74, 0), (1.5, .08, .85), '#a9764a', 'wood')]
              + _legs(.65, .33, .7, .08, '#8a5f3c')),
    'chair': ('Chair', [_p('box', (0, .45, 0), (.5, .06, .5), '#a9764a', 'wood'),
                        _p('box', (0, .8, -.22), (.5, .5, .05), '#a9764a', 'wood')]
              + _legs(.21, .21, .43, .055, '#8a5f3c')),
    'bench': ('Bench', [_p('box', (0, .45, z), (1.7, .05, .13), '#a9764a', 'wood')
                        for z in (-.16, 0, .16)]
              + [_p('box', (0, y, -.27), (1.7, .13, .05), '#a9764a', 'wood', (-8, 0, 0))
                 for y in (.68, .86)]
              + [_p('box', (x, .3, -.06), (.07, .6, .5), '#23292b', 'metal')
                 for x in (-.7, .7)]),
    'parasol': ('Parasol table', [
        _p('cylinder', (0, .7, 0), (1.2, .06, 1.2), '#f4f2ec', 'gloss'),
        _p('cylinder', (0, 1.15, 0), (.07, 2.3, .07), '#9aa5aa', 'metal'),
        _p('cylinder', (0, .04, 0), (.6, .08, .6), '#6c7478', 'stone'),
        _p('cone', (0, 2.35, 0), (2.4, .5, 2.4), '#e8637a', 'fabric')]),
    'house': ('House', _house()),
    'lamp': ('Garden lamp', [
        _p('cylinder', (0, .05, 0), (.34, .1, .34), '#23292b', 'metal'),
        _p('cylinder', (0, .95, 0), (.08, 1.8, .08), '#23292b', 'metal'),
        _p('ball', (0, 1.98, 0), (.34, .34, .34), '#ffd98a', 'glow'),
        _p('cone', (0, 2.2, 0), (.46, .16, .46), '#23292b', 'metal')]),
    'lanterns': ('Lantern string', _lanterns()),
    'firepit': ('Fire pit', [_p('rock', (round(.55 * math.cos(i * .785), 2), .12,
                                         round(.55 * math.sin(i * .785), 2)),
                                (.36, .3, .36), '#8f8f88', 'stone') for i in range(8)]
                + [_p('cylinder', (0, .14, 0), (.1, .8, .1), '#6f4b2e', 'wood', (90, k, 0))
                   for k in (0, 60, 120)]
                + [_p('cone', (0, .42, 0), (.42, .7, .42), '#ff9a3d', 'glow'),
                   _p('cone', (.12, .34, .06), (.26, .46, .26), '#ffd36b', 'glow')]),
    'flowers': ('Flower box', _flowers()),
    'fence': ('Fence', [_p('box', (-.8 + i * .32, .36, 0), (.12, .72, .05), '#f6f4ee', 'wood')
                        for i in range(6)]
              + [_p('box', (0, y, -.04), (1.85, .08, .04), '#f6f4ee', 'wood')
                 for y in (.22, .52)]),
    'tree': ('Tree', _tree('#549746')),
    'blossom': ('Cherry blossom', _tree('#e79aa6')),
    'pine': ('Pine', _pine()),
    'xmas': ('Holiday tree', _pine(True)),
    'gifts': ('Gifts', [q for x, z, s, c, r in ((-.3, 0, .5, '#c8453b', '#f6e7b0'),
                                                (.28, .1, .38, '#2f7a5b', '#ffffff'),
                                                (0, .42, .28, '#3f6fb5', '#f6e7b0'))
                        for q in (_p('box', (x, s / 2, z), (s, s, s), c, 'gloss'),
                                  _p('box', (x, s / 2, z), (s * 1.02, s * 1.02, s * .16), r),
                                  _p('box', (x, s / 2, z), (s * .16, s * 1.02, s * 1.02), r),
                                  _p('ball', (x, s * 1.05, z), (s * .3, s * .2, s * .3), r))]),
    'stones': ('Stones', [_p('rock', at, s, c, 'stone') for at, s, c in (
        ((0, .3, 0), (1.1, .9, .9), '#a3a49c'), ((.7, .16, .25), (.6, .5, .55), '#b1b2aa'),
        ((-.55, .13, .4), (.5, .4, .45), '#96978f'))]),
    'pond': ('Pond', [_p('water', (0, .05, 0), (5.88, .02, 4.2), '#2f7f99')]
             + [_p('rock', (round(3.0 * math.cos(i * .483), 2), .1,
                            round(2.15 * math.sin(i * .483), 2)),
                   (.7 + .24 * (i % 3),) * 3, '#a9aaa2', 'stone') for i in range(13)]),
}
# kind, x, z, turn, size: what a new garden starts with; all of it can be moved
START = (
    # trees in groups at the back, so the view from the front stays open
    ('tree', -12.1, -6.4, 200, 1.2), ('tree', -10.2, -9.2, 90, .95), ('pine', -7.9, -11.2, 0, 1.2),
    ('tree', 1.6, -13, 300, 1.15), ('tree', 4.2, -12, 40, .9), ('pine', 7.2, -11.4, 0, 1.05),
    ('tree', 12.9, -4.8, 150, 1.05), ('tree', -12.9, .9, 40, .95), ('blossom', 12.4, 4.6, 0, 1.1),
    # a pond with a bench that looks at it
    ('pond', -3.4, -10.6, 0, 1), ('bench', -2.9, -7.3, 180, 1),
    # the way in
    ('lamp', 2.4, 7.4, 0, 1), ('lamp', -2.4, 7.4, 0, 1),
    ('flowers', 3.9, 6.7, 30, .9), ('flowers', -3.9, 6.7, 330, .9),
    # a table by the desk
    ('parasol', 8.2, 10.4, 0, 1), ('chair', 7.1, 10.4, 90, 1), ('chair', 9.3, 10.4, 270, 1))
START_ROOM = (('plant', -7.2, 7.3, 0, 1.1), ('plant', -7.4, -7.4, 80, 1), ('plant', 7.4, 7.4, 200, .9))


def footprint(parts):
    """[x0, x1, z0, z1] that the parts cover on the ground, each turned as the page
    turns it (Euler XYZ)."""
    xs, zs = [], []
    for p in parts:
        a, b, c = (math.radians(t) for t in p.get('turn') or (0, 0, 0))
        hx, hy, hz = (s / 2.0 for s in p['size'])
        rx = (math.cos(b) * math.cos(c), math.cos(b) * math.sin(c), math.sin(b))
        rz = (math.sin(a) * math.sin(c) - math.cos(a) * math.sin(b) * math.cos(c),
              math.sin(a) * math.cos(c) + math.cos(a) * math.sin(b) * math.sin(c),
              math.cos(a) * math.cos(b))
        for out, at, r in ((xs, p['at'][0], rx), (zs, p['at'][2], rz)):
            half = abs(r[0]) * hx + abs(r[1]) * hy + abs(r[2]) * hz
            out += [at - half, at + half]
    return [round(v, 3) for v in (min(xs), max(xs), min(zs), max(zs))]


def corners(item, foot):
    """The corners of the footprint of an item, from its own centre."""
    a, s = math.radians(item['turn']), item['size']
    c, n = math.cos(a) * s, math.sin(a) * s
    return [(x * c + z * n, z * c - x * n) for x in foot[:2] for z in foot[2:]]


def fit(item, foot, place='Garden'):
    """Move an item straight to the middle until all of it is on the island, or in the room. The page does
    the same while it is dragged (`fit` in agent_studio.html)."""
    ends = corners(item, foot)

    def inside(k):
        at = [(item['x'] * k + x, item['z'] * k + z) for x, z in ends]
        return all(max(abs(x), abs(z)) <= HALF if place == 'Studio' else
                   math.hypot(x, z) <= EDGE for x, z in at)
    if not inside(1):
        low, high = 0.0, 1.0
        for _ in range(20):
            mid = (low + high) / 2
            low, high = (mid, high) if inside(mid) else (low, mid)
        item['x'], item['z'] = round(item['x'] * low, 3), round(item['z'] * low, 3)
    return item


def _fit(data, item, place):
    kind = item['kind']
    return fit(item, footprint(KINDS[kind][1] if kind in KINDS else data['kinds'][kind]['parts']),
               place)


# What an AI is told; examples come from KINDS.
FORMAT = (
    'An object is JSON: {"name": "Swing", "parts": [...]}. A part: {"shape", "at": [x, y, z] of '
    'its centre, "size": [x, y, z] of its box, "color": "#rrggbb", "finish", "turn": [x, y, z] '
    'degrees (optional)}. Metres; y is up, the ground is y = 0, the front looks to +z. '
    'shape: %s. trunk = a tree trunk with branches, leaves = a ball of foliage, '
    'ring lies flat, cylinder and cone stand up. '
    'finish: %s; glow gives light. At most %d parts, within %d m of the middle and %d m high. '
    'Real proportions: a chair seat is 0.45 high, a robot here is 2 m tall.') % (
    ', '.join(SHAPES), ', '.join(FINISHES), MAX_PARTS, REACH, HIGH)


# ─── Checks ──────────────────────────────────────────────────────────────────

def _number(value, low, high, default=None):
    try:
        n = float(value)
    except (TypeError, ValueError):
        n = default
    if n is None or n != n:
        return None
    return round(max(low, min(high, n)), 3)


def _three(value, low, high, default=None):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        value = [value] * 3
    value = value if isinstance(value, (list, tuple)) else []
    out = [_number(value[i] if i < len(value) else None, low, high, default) for i in range(3)]
    return None if None in out else out


def clean_part(raw):
    """One part with known keys and values in range, or None."""
    if not isinstance(raw, dict) or raw.get('shape') not in SHAPES:
        return None
    at, size = _three(raw.get('at'), -REACH, REACH), _three(raw.get('size'), SMALL, BIG)
    if at is None or size is None:
        return None
    at[1] = _number(raw['at'][1], -.5, HIGH)
    color = '{}'.format(raw.get('color') or '').lower()
    part = {'shape': raw['shape'], 'at': at, 'size': size,
            'color': color if re.match(r'^#[0-9a-f]{6}$', color) else '#b8bdc0',
            'finish': raw.get('finish') if raw.get('finish') in FINISHES else 'matte'}
    turn = _three(raw.get('turn'), -360, 360, 0)
    if any(turn):
        part['turn'] = turn
    return part


def clean_kind(raw):
    """{title, parts} ready to draw; GardenError says what is missing."""
    raw = raw if isinstance(raw, dict) else {}
    parts = raw.get('parts') if isinstance(raw.get('parts'), list) else []
    parts = [p for p in (clean_part(x) for x in parts[:MAX_PARTS]) if p]
    if not parts:
        raise GardenError('The object has no part that can be drawn. ' + FORMAT)
    title = re.sub(r'\s+', ' ', '{}'.format(raw.get('name') or raw.get('title') or 'Object'))
    return {'title': title.strip()[:40] or 'Object', 'parts': parts}


def find_json(text):
    """The last {...} with "parts" in what an AI answered; {} when there is none."""
    found, decoder, at = {}, json.JSONDecoder(), 0
    text = text or ''
    while True:
        at = text.find('{', at)
        if at < 0:
            return found
        try:
            data, end = decoder.raw_decode(text, at)
        except ValueError:
            at += 1
            continue
        if isinstance(data, dict) and 'parts' in data:
            found = data
        at = max(end, at + 1)


def design_prompt(wish, base=None):
    """What the AI reads when the person asks for an object in the Studio."""
    example = json.dumps({'name': KINDS['lamp'][0], 'parts': KINDS['lamp'][1]})
    now = '' if base is None else (
        '\nChange this object and return all of it: ' + json.dumps(
            {'name': base['title'], 'parts': base['parts']}, ensure_ascii=False) + '\n')
    return ('You design one small object for a 3D garden. ' + FORMAT + '\nExample: ' + example + '\nMake it look real: 8 to 40 parts, parts touch, '
        'natural colours. Answer with the JSON only. Use no tool.\n' + now
        + '\nThe person asks for: ' + wish + '\n')


# ─── Storage ─────────────────────────────────────────────────────────────────

def studio_dir():               # = core/task_board.studio_dir
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.environ.get('T3LAB_STUDIO_DIR') or os.path.join(base, 'T3LabAI', 'studio')


def _new(place='Garden'):
    start = START_ROOM if place == 'Studio' else START
    return {'rev': 1, 'next': len(start) + 1, 'kinds': {},
            'items': [{'id': i + 1, 'kind': k, 'x': x, 'z': z, 'turn': t, 'size': s}
                      for i, (k, x, z, t, s) in enumerate(start)]}


class Garden(object):

    def __init__(self, folder=None):
        self.path = os.path.join(folder or studio_dir(), 'garden.db')

    def _open(self):
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        db = sqlite3.connect(self.path, timeout=BUSY_S, isolation_level=None)
        db.execute('CREATE TABLE IF NOT EXISTS garden (id INTEGER PRIMARY KEY, data TEXT)')
        return db

    def place(self):
        """The scene the person looks at (look.json of the Studio): each has its objects."""
        try:
            with io.open(os.path.join(os.path.dirname(self.path), 'look.json'),
                         encoding='utf-8') as f:
                scene = json.load(f).get('scene')
        except (IOError, OSError, ValueError, AttributeError):
            scene = None
        return scene if scene in PLACES else 'Studio'

    def _load(self, db):
        place, rows = self.place(), dict(db.execute('SELECT id, data FROM garden'))
        data = json.loads(rows[PLACES[place]]) if PLACES[place] in rows else _new(place)
        for item in data['items']:
            _fit(data, item, place)
        return data

    def read(self):
        with contextlib.closing(self._open()) as db:
            return self._load(db)

    @contextlib.contextmanager
    def _change(self):
        with contextlib.closing(self._open()) as db:
            db.execute('BEGIN IMMEDIATE')
            try:
                data = self._load(db)
                yield data
                data['rev'] += 1
                db.execute('INSERT OR REPLACE INTO garden VALUES (?, ?)',
                           (PLACES[self.place()], json.dumps(data, ensure_ascii=False),))
                db.execute('COMMIT')
            except BaseException:
                db.execute('ROLLBACK')
                raise

    def view(self):
        """All the page needs: items and every kind, built-in first."""
        data = self.read()
        kinds = [{'id': k, 'title': t, 'parts': p, 'own': False} for k, (t, p) in KINDS.items()]
        kinds += [dict(v, id=k, own=True) for k, v in data['kinds'].items()]
        for k in kinds:
            k['foot'] = footprint(k['parts'])
        place = self.place()
        return {'place': place, 'edge': HALF if place == 'Studio' else EDGE, 'rev': data['rev'], 'items': data['items'], 'kinds': kinds}

    # ── changes ─────────────────────────────────────────────────────────
    @staticmethod
    def _find(data, item):
        for it in data['items']:
            if '{}'.format(it['id']) == '{}'.format(item):
                return it
        raise GardenError('Object {} is not in the garden.'.format(item), 'item_not_found')

    def _put(self, data, item, x=None, z=None, turn=None, size=None):
        if x is not None or z is not None:
            item['x'] = _number(x, -EDGE, EDGE, item['x'])
            item['z'] = _number(z, -EDGE, EDGE, item['z'])
        if turn is not None:
            item['turn'] = _number(_number(turn, -1e6, 1e6, 0) % 360, 0, 360)
        if size is not None:
            item['size'] = _number(size, SIZE_RANGE[0], SIZE_RANGE[1], 1)
        return _fit(data, item, self.place())

    def _free(self, data):
        """The first open spot, nearest to the front of the garden."""
        room = self.place() == 'Studio'
        spots = ([(x * 1.3, z * 1.3) for z in range(5, -5, -1) for x in range(-5, 6)] if room else
                 [(r * math.sin(a * math.pi / 12), r * math.cos(a * math.pi / 12))
                 for r in (8.2, 10.4, 12.6) for a in sorted(range(-11, 13), key=abs)])
        full = [(i['x'], i['z'], 3.4 if i['kind'] == 'pond' else 1.7) for i in data['items']]
        for x, z in spots:
            if all(math.hypot(x - a, z - b) > r + .6 for a, b, r in (
                    TAKEN_ROOM if room else TAKEN)) and all(
                    math.hypot(x - a, z - b) > r for a, b, r in full):
                return round(x, 2), round(z, 2)
        return (6.9, -4) if room else (0, 12)

    def _add(self, data, kind, x, z, turn, size):
        if kind not in KINDS and kind not in data['kinds']:
            raise GardenError('No object is called {}. Known: {}.'.format(
                kind, ', '.join(list(KINDS) + list(data['kinds']))), 'kind_not_found')
        if len(data['items']) >= MAX_ITEMS:
            raise GardenError('The garden is full ({} objects). Remove some first.'.format(
                MAX_ITEMS), 'garden_full')
        if x is None or z is None:
            x, z = self._free(data)
        item = self._put(data, {'id': data['next'], 'kind': kind, 'x': 0, 'z': 0, 'turn': 0,
                          'size': 1}, x, z, turn or 0, size or 1)
        data['next'] += 1
        data['items'].append(item)
        return item

    def add(self, kind, x=None, z=None, turn=None, size=None):
        with self._change() as data:
            return self._add(data, '{}'.format(kind), x, z, turn, size)

    def move(self, item, x=None, z=None, turn=None, size=None):
        with self._change() as data:
            return self._put(data, self._find(data, item), x, z, turn, size)

    def remove(self, item):
        with self._change() as data:
            data['items'].remove(self._find(data, item))
        return {'removed': item}

    def make(self, spec, x=None, z=None, replace=None):
        """A new kind and one of it in the garden; replace = the item that becomes it."""
        kind = clean_kind(spec)
        with self._change() as data:
            used = set(i['kind'] for i in data['items'])
            if len(data['kinds']) >= MAX_KINDS:
                spare = [k for k in data['kinds'] if k not in used]
                if not spare:
                    raise GardenError('There are already {} own objects. Delete one first.'
                                      .format(MAX_KINDS), 'garden_full')
                del data['kinds'][spare[0]]
            slug = re.sub(r'[^a-z0-9]+', '-', kind['title'].lower()).strip('-') or 'object'
            name, n = slug, 2
            while name in KINDS or name in data['kinds']:
                name, n = '{}-{}'.format(slug, n), n + 1
            data['kinds'][name] = kind
            if replace is not None:
                item = self._find(data, replace)
                item['kind'] = name
                self._put(data, item)
            else:
                item = self._add(data, name, x, z, None, None)
            return dict(item, title=kind['title'])

    def forget(self, kind):
        """Delete an own kind and every one of it in the garden."""
        with self._change() as data:
            if kind not in data['kinds']:
                raise GardenError('Only your own objects can be deleted.', 'kind_not_found')
            del data['kinds'][kind]
            data['items'] = [i for i in data['items'] if i['kind'] != kind]
        return {'deleted': kind}

    def clear(self, start=False):
        """Empty, or as on the first day. Own kinds stay."""
        with self._change() as data:
            data['items'] = _new(self.place())['items'] if start else []
            data['next'] = max(data['next'], len(START) + 1)
        return {'items': len(data['items'])}

    def kind(self, name):
        if name in KINDS:
            return {'title': KINDS[name][0], 'parts': KINDS[name][1]}
        return self.read()['kinds'].get(name)


def tool(args, garden=None):
    """t3lab_garden: the same garden for an AI app the person chats with."""
    garden, action = garden or Garden(), '{}'.format(args.get('action') or 'list').lower()
    put = dict((k, args.get(k)) for k in ('x', 'z', 'turn', 'size'))
    try:
        if action == 'list':
            data = garden.read()
            return {'items': data['items'], 'kinds': list(KINDS) + list(data['kinds']),
                    'format': FORMAT,
                    'free': 'x and z from -8 to 8; without them a free spot is used'}
        if action == 'make':
            return garden.make(args.get('object') or args, put['x'], put['z'], args.get('item'))
        if action == 'add':
            return garden.add(args.get('kind'), **put)
        if action == 'move':
            return garden.move(args.get('item'), **put)
        if action == 'remove':
            return garden.remove(args.get('item'))
        raise GardenError('action is list, make, add, move or remove.')
    except GardenError as e:
        return e.payload
