# -*- coding: utf-8 -*-
"""The objects people and AI apps place in the office of Agent Studio (docs/agent-studio.md).

An object is data, never code: a kind = {title, parts}, a part = one simple solid with a
place, a size, a colour and a finish. Built-in furniture and what an AI designs use the same
format, so nothing an AI writes can do more than draw. clean_kind() is the only way in.

Used by the Studio (core/agent_studio.py) and the t3lab_garden tool of the bridge, which are
separate processes: every change is one IMMEDIATE SQLite transaction (as in task_board.py).
CPython 3, outside Revit. Test: lite_guard/test_garden.py.
"""
import contextlib
import json
import datetime
import math
import os
import re
import sqlite3

SHAPES = ('box', 'ball', 'cylinder', 'cone', 'ring', 'trunk', 'leaves', 'rock',
          'water')
FINISHES = ('matte', 'gloss', 'metal', 'glass', 'glow', 'wood', 'stone', 'fabric', 'tiles')
MAX_ITEMS, MAX_KINDS, MAX_PARTS = 90, 40, 60
REACH, HIGH, SMALL, BIG = 4.0, 9.0, 0.01, 8.0       # of one object, in metres
SIZE_RANGE = (0.4, 2.5)
ROW = 2                         # of garden.db; row 1 = the outdoor garden of before 2026-12-24, left as it was
HALF = 12.0                     # the room is a square; nothing sticks out of it
# x, z, radius of what stands in the office of the page (roomBuild): Revit desk, 8 desks with their
# seats, data room, library, sheets, pantry, meeting room, lounge, gate
TAKEN = ((.3, -2.6, 3.2),
              (-2.9, 5.4, 2.0), (1.3, 5.4, 2.0), (7.3, -3.5, 2.0), (10.6, -3.5, 2.0),
              (-2.9, 9.9, 2.0), (1.3, 9.9, 2.0), (7.3, .9, 2.0), (10.6, .9, 2.0),
              (-9.5, -9.4, 3.6), (-2.9, -9.6, 3.3), (1.4, -11.5, 2.4), (8.3, -9.8, 4.6),
              (-9.4, -2.6, 4.0), (-9.3, 7.6, 4.6), (8.65, 7.6, 3.0))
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


def _pine():
    out = [_p('trunk', (0, .8, 0), (1.1, 1.6, 1.1), '#6f4b2e', 'wood')]
    for i in range(4):
        out.append(_p('leaves', (0, .95 + i * .52, 0), (1.7 - i * .36, .95, 1.7 - i * .36),
                      '#2f6b46'))
    colors = ('#ffd36b', '#ff5a4f', '#6fc3ff')
    for i in range(12):
        a, h = i * 2.4, .75 + i * .15
        r = .82 - i * .055
        out.append(_p('ball', (round(r * math.cos(a), 2), round(h, 2),
                               round(r * math.sin(a), 2)), (.12, .12, .12),
                      colors[i % 3], 'glow'))
    out.append(_p('ball', (0, 3.05, 0), (.24, .24, .24), '#ffd36b', 'glow'))
    return out


def _flowers():
    out = [_p('box', (0, .14, 0), (1.5, .28, .6), '#8a5f3c', 'wood'),
           _p('leaves', (0, .36, 0), (1.35, .4, .55), '#5d9e4b')]
    for i in range(9):
        out.append(_p('ball', (round(-.6 + i * .15, 2), .52 + .06 * (i % 3),
                               (-.14, .1, 0)[i % 3]), (.15, .13, .15),
                      ('#e8637a', '#ffd36b', '#ffffff')[i % 3]))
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
    'flowers': ('Flower box', _flowers()),
    'xmas': ('Holiday tree', _pine()),
    'gifts': ('Gifts', [q for x, z, s, c, r in ((-.3, 0, .5, '#c8453b', '#f6e7b0'),
                                                (.28, .1, .38, '#2f7a5b', '#ffffff'),
                                                (0, .42, .28, '#3f6fb5', '#f6e7b0'))
                        for q in (_p('box', (x, s / 2, z), (s, s, s), c, 'gloss'),
                                  _p('box', (x, s / 2, z), (s * 1.02, s * 1.02, s * .16), r),
                                  _p('box', (x, s / 2, z), (s * .16, s * 1.02, s * 1.02), r),
                                  _p('ball', (x, s * 1.05, z), (s * .3, s * .2, s * .3), r))]),
}


def _snowman():
    out = [_p('ball', (0, y, 0), (d, d, d), '#f7f9fb') for y, d in ((.42, .9), (1.02, .66), (1.5, .46))]
    out += [_p('ball', (x, 1.56, .2), (.06, .06, .06), '#22262b') for x in (-.08, .08)]
    out += [_p('ball', (0, 1.02 + i * .16, .32 - abs(i) * .02), (.06, .06, .06), '#22262b')
            for i in (-1, 0, 1)]
    out += [_p('cone', (0, 1.48, .3), (.08, .26, .08), '#f08a3c', 'matte', (90, 0, 0)),
            _p('cylinder', (0, 1.28, 0), (.5, .1, .5), '#c8453b', 'fabric'),
            _p('cylinder', (0, 1.72, 0), (.5, .04, .5), '#22262b'),
            _p('cylinder', (0, 1.86, 0), (.32, .28, .32), '#22262b')]
    out += [_p('cylinder', (s * .5, 1.12, 0), (.04, .55, .04), '#6f4b2e', 'wood', (0, 0, s * -55))
            for s in (-1, 1)]
    return out


def _snowpine():
    out = [_p('trunk', (0, .7, 0), (.9, 1.4, .9), '#6f4b2e', 'wood')]
    for i in range(3):
        w = 1.6 - i * .42
        out += [_p('leaves', (0, .9 + i * .55, 0), (w, .95, w), '#2f6b46'),
                _p('cone', (0, 1.2 + i * .55, 0), (w * .62, .5, w * .62), '#f7f9fb')]
    return out


def _bookshelf():
    out = [_p('box', (0, .95, -.15), (1.3, 1.9, .04), '#8a5f3c', 'wood')]
    out += [_p('box', (x, .95, 0), (.05, 1.9, .34), '#a9764a', 'wood') for x in (-.63, .63)]
    out += [_p('box', (0, y, 0), (1.3, .05, .34), '#a9764a', 'wood') for y in (.03, .5, .97, 1.44, 1.88)]
    colors = ('#c8453b', '#3f6fb5', '#2f7a5b', '#f6c14f', '#7a5aa8', '#e6e2db')
    for row in range(4):
        for i in range(7):
            h = .3 + ((i * 3 + row) % 4) * .03
            out.append(_p('box', (round(-.48 + i * .16, 2), round(.055 + row * .47 + h / 2, 3), 0),
                          (.12, h, .24), colors[(i + row * 2) % 6]))
    return out


def _aquarium():
    out = [_p('box', (0, .4, 0), (1.3, .8, .5), '#4a3a2c', 'wood'),
           _p('box', (0, 1.12, 0), (1.2, .58, .44), '#3f9fc4', 'water'),
           _p('box', (0, 1.14, 0), (1.26, .66, .5), '#cfe9f2', 'glass'),
           _p('box', (0, .86, 0), (1.2, .06, .44), '#e8d9a8', 'stone'),
           _p('box', (0, 1.5, 0), (1.3, .06, .52), '#22262b')]
    out += [_p('ball', (x, y, z), (.16, .09, .05), c, 'gloss')
            for x, y, z, c in ((-.3, 1.1, .05, '#f08a3c'), (.2, 1.25, -.08, '#f6c14f'),
                               (.38, 1.02, .1, '#f08a3c'), (-.05, 1.3, .02, '#e8637a'))]
    out += [_p('leaves', (x, 1.02, -.1), (.12, .34, .12), '#3f7a4a') for x in (-.45, .05, .48)]
    return out


def _cactus():
    return [_p('cylinder', (0, .2, 0), (.5, .4, .5), '#c9836a', 'matte'),
            _p('cylinder', (0, .9, 0), (.26, 1.1, .26), '#4c8d57', 'gloss'),
            _p('ball', (0, 1.45, 0), (.26, .26, .26), '#4c8d57', 'gloss'),
            _p('cylinder', (.24, .95, 0), (.14, .4, .14), '#3f7a4a', 'gloss'),
            _p('cylinder', (-.22, 1.1, 0), (.14, .34, .14), '#3f7a4a', 'gloss'),
            _p('ball', (0, 1.6, 0), (.1, .1, .1), '#e8637a')]


def _ficus():
    out = [_p('cylinder', (0, .25, 0), (.56, .5, .56), '#3a3f45', 'matte'),
           _p('cylinder', (0, 1.0, 0), (.07, 1.1, .07), '#6f4b2e', 'wood')]
    out += [_p('ball', (x, y, z), (d, d * .9, d), c, 'gloss')
            for x, y, z, d, c in ((0, 1.75, 0, .8, '#3f7a4a'), (.28, 1.55, .1, .5, '#4c8d57'),
                                  (-.26, 1.6, -.12, .52, '#356a41'), (.05, 2.1, .05, .5, '#4c8d57'))]
    return out


def _fireplace():
    out = [_p('box', (0, .75, -.1), (1.7, 1.5, .5), '#b9b4a8', 'stone'),
           _p('box', (0, .5, .14), (.9, .8, .1), '#22262b'),
           _p('box', (0, 1.54, -.05), (1.9, .1, .7), '#8a5f3c', 'wood')]
    out += [_p('cylinder', (x, .16, .2), (.12, .5, .12), '#6f4b2e', 'wood', (0, 0, 90)) for x in (-.05, .05)]
    out += [_p('cone', (x, .42, .2), (.2, h, .16), c, 'glow')
            for x, h, c in ((-.14, .34, '#ff8a3c'), (.02, .46, '#ffd36b'), (.17, .3, '#ff5a4f'))]
    return out


def _igloo():
    return [_p('ball', (0, 0, 0), (2.2, 2.0, 2.2), '#f1f6fa'),
            _p('cylinder', (0, .42, 1.05), (.9, .84, .7), '#e3edf3', 'matte'),
            _p('cylinder', (0, .36, 1.3), (.6, .72, .3), '#2b3a48', 'matte')]


def _sled():
    out = [_p('box', (0, .3, 0), (.6, .05, 1.3), '#a9764a', 'wood')]
    out += [_p('box', (x, .08, 0), (.05, .05, 1.5), '#c8453b', 'gloss') for x in (-.26, .26)]
    out += [_p('box', (x, .19, z), (.05, .2, .05), '#c8453b', 'gloss')
            for x in (-.26, .26) for z in (-.45, .45)]
    return out


def _lantern():
    return [_p('box', (0, .03, 0), (.3, .06, .3), '#22262b', 'metal'),
            _p('box', (0, .28, 0), (.24, .42, .24), '#fff1c4', 'glass'),
            _p('cylinder', (0, .2, 0), (.08, .22, .08), '#ffd36b', 'glow'),
            _p('cone', (0, .57, 0), (.34, .16, .34), '#22262b', 'metal'),
            _p('ball', (0, .68, 0), (.08, .08, .08), '#22262b', 'metal')]


def _candy():
    out = []
    for i in range(8):
        out.append(_p('cylinder', (0, .09 + i * .18, 0), (.14, .18, .14),
                      '#c8453b' if i % 2 else '#ffffff', 'gloss'))
    out += [_p('ball', (.1, 1.5, 0), (.16, .16, .16), '#ffffff', 'gloss'),
            _p('ball', (.24, 1.5, 0), (.16, .16, .16), '#c8453b', 'gloss'),
            _p('ball', (.34, 1.4, 0), (.16, .16, .16), '#ffffff', 'gloss')]
    return out


KINDS.update({
    'armchair': ('Armchair', [_p('box', (0, .3, 0), (1.0, .3, .9), '#c9836a', 'fabric'),
                              _p('box', (0, .72, -.38), (1.0, .7, .18), '#c9836a', 'fabric', (-8, 0, 0)),
                              _p('box', (0, .5, .04), (.72, .18, .74), '#d99a82', 'fabric')]
                 + [_p('box', (x, .5, 0), (.16, .5, .9), '#c9836a', 'fabric') for x in (-.5, .5)]
                 + _legs(.4, .36, .16, .07, '#8a5f3c')),
    'beanbag': ('Bean bag', [_p('ball', (0, .28, 0), (1.1, .62, 1.1), '#3f6fb5', 'fabric'),
                             _p('ball', (0, .6, -.22), (.8, .6, .6), '#3f6fb5', 'fabric')]),
    'bench': ('Bench', [_p('box', (0, .45, 0), (1.6, .07, .42), '#a9764a', 'wood')]
              + _legs(.7, .15, .42, .07, '#22262b', 'metal')),
    'coffee': ('Coffee table', [_p('cylinder', (0, .42, 0), (1.0, .06, 1.0), '#a9764a', 'wood'),
                                _p('cylinder', (0, .2, 0), (.14, .4, .14), '#22262b', 'metal'),
                                _p('cylinder', (0, .02, 0), (.55, .04, .55), '#22262b', 'metal')]),
    'cabinet': ('Cabinet', [_p('box', (0, .5, 0), (1.1, .9, .45), '#e6e2db', 'matte'),
                            _p('box', (0, .97, 0), (1.16, .05, .5), '#a9764a', 'wood'),
                            _p('box', (0, .5, .23), (.02, .86, .01), '#b9b4a8')]
                + [_p('ball', (x, .55, .24), (.05, .05, .05), '#22262b', 'metal') for x in (-.08, .08)]
                + _legs(.48, .17, .06, .06, '#22262b', 'metal')),
    'bookshelf': ('Bookshelf', _bookshelf()),
    'lamp': ('Floor lamp', [_p('cylinder', (0, .03, 0), (.42, .06, .42), '#22262b', 'metal'),
                            _p('cylinder', (0, .8, 0), (.05, 1.5, .05), '#22262b', 'metal'),
                            _p('cylinder', (0, 1.68, 0), (.5, .36, .5), '#ffe9b8', 'glow')]),
    'rug': ('Round rug', [_p('cylinder', (0, .015, 0), (2.6, .03, 2.6), '#c9836a', 'fabric'),
                          _p('cylinder', (0, .02, 0), (2.0, .035, 2.0), '#f1e4d3', 'fabric'),
                          _p('cylinder', (0, .025, 0), (1.2, .04, 1.2), '#c9836a', 'fabric')]),
    'aquarium': ('Aquarium', _aquarium()),
    'ficus': ('Indoor tree', _ficus()),
    'cactus': ('Cactus', _cactus()),
    'snowman': ('Snowman', _snowman()),
    'snowpine': ('Snowy pine', _snowpine()),
    'snowpile': ('Snow pile', [_p('rock', (0, .22, 0), (1.5, .5, 1.3), '#f7f9fb'),
                               _p('rock', (.45, .2, .3), (.8, .4, .7), '#eef3f7'),
                               _p('ball', (-.5, .12, .45), (.3, .26, .3), '#f7f9fb')]),
    'igloo': ('Igloo', _igloo()),
    'sled': ('Sled', _sled()),
    'lantern': ('Lantern', _lantern()),
    'fireplace': ('Fireplace', _fireplace()),
    'candy': ('Candy cane', _candy()),
})
def _blossom(flower, heart, pot):
    """A Tet blossom tree in a pot: peach (pink) in the north, apricot (yellow) in the south."""
    out = [_p('cylinder', (0, .26, 0), (.7, .52, .7), pot, 'gloss'),
           _p('cylinder', (0, .53, 0), (.6, .04, .6), '#4a3a2c'),
           _p('cylinder', (0, 1.0, 0), (.09, 1.0, .09), '#5a3d28', 'wood')]
    for i in range(7):
        a, tilt, h = math.radians(i * 51.4), 38 + (i % 3) * 10, 1.25 + (i % 4) * .22
        r = .26 + (i % 3) * .1
        x, z = r * math.sin(a), r * math.cos(a)
        out.append(_p('cylinder', (round(x, 2), round(h, 2), round(z, 2)), (.045, .8, .045),
                      '#5a3d28', 'wood', (tilt * math.cos(a), 0, -tilt * math.sin(a))))
        for j in range(5):
            k = (j - 2) * .17
            out.append(_p('ball', (round(x * (1 + k * 1.5) + .05 * math.cos(j * 2.4), 2),
                                   round(h + k * 1.2 + .06, 2),
                                   round(z * (1 + k * 1.5) + .05 * math.sin(j * 2.4), 2)),
                          (.13, .11, .13), heart if (i + j) % 6 == 0 else flower))
    return out


def _kumquat():
    out = [_p('cylinder', (0, .28, 0), (.72, .56, .72), '#b4553e', 'gloss'),
           _p('cylinder', (0, .57, 0), (.62, .04, .62), '#4a3a2c'),
           _p('cylinder', (0, .8, 0), (.09, .5, .09), '#5a3d28', 'wood')]
    for i in range(4):
        w = 1.25 - i * .27
        out.append(_p('leaves', (0, 1.0 + i * .36, 0), (w, .62, w), '#2f6b46'))
    for i in range(24):
        a, h = i * 2.4, .86 + (i % 8) * .15
        r = .56 - (h - .86) * .34
        out.append(_p('ball', (round(r * math.cos(a), 2), round(h, 2), round(r * math.sin(a), 2)),
                      (.11, .11, .11), '#f59a23', 'gloss'))
    return out


def _chung():
    out = []
    for y, turn in ((.09, 0), (.27, 25)):
        out += [_p('box', (0, y, 0), (.6, .17, .6), '#4d7a3a', 'matte', (0, turn, 0)),
                _p('box', (0, y, 0), (.62, .18, .03), '#e6d7a6', 'matte', (0, turn, 0)),
                _p('box', (0, y, 0), (.03, .18, .62), '#e6d7a6', 'matte', (0, turn, 0))]
    return out


def _tet_lantern():
    out = [_p('cylinder', (0, .03, 0), (.5, .06, .5), '#22262b', 'metal'),
           _p('cylinder', (0, 1.0, 0), (.05, 1.95, .05), '#22262b', 'metal'),
           _p('cylinder', (.25, 1.95, 0), (.04, .5, .04), '#22262b', 'metal', (0, 0, 90))]
    for y, c, s in ((1.84, '#e0b23c', (.2, .05, .2)), (1.58, '#d2332b', (.5, .46, .5)),
                    (1.33, '#e0b23c', (.2, .05, .2)), (1.16, '#e0b23c', (.05, .3, .05))):
        out.append(_p('ball' if s[1] > .4 else 'cylinder', (.48, y, 0), s, c,
                      'glow' if s[1] > .4 else 'metal'))
    return out


def _firecrackers():
    out = [_p('cylinder', (0, .03, 0), (.44, .06, .44), '#22262b', 'metal'),
           _p('cylinder', (0, .95, 0), (.05, 1.85, .05), '#8a5f3c', 'wood'),
           _p('cylinder', (.2, 1.85, 0), (.04, .42, .04), '#8a5f3c', 'wood', (0, 0, 90)),
           _p('ball', (.38, 1.8, 0), (.16, .12, .16), '#e0b23c', 'metal')]
    for i in range(11):
        out.append(_p('cylinder', (.38 + (.07 if i % 2 else -.07), round(1.68 - i * .13, 2), 0),
                      (.08, .2, .08), '#d2332b', 'gloss', (0, 0, 35 if i % 2 else -35)))
    out.append(_p('cone', (.38, .2, 0), (.1, .16, .1), '#e0b23c', 'matte', (180, 0, 0)))
    return out


def _fruits():
    out = [_p('cylinder', (0, .5, 0), (.5, 1.0, .5), '#8a2f24', 'wood'),
           _p('cylinder', (0, 1.03, 0), (.8, .06, .8), '#c9302c', 'gloss'),
           _p('ball', (0, 1.3, 0), (.36, .36, .36), '#e6c94a', 'gloss')]
    out += [_p('ball', (round(.24 * math.cos(a), 2), 1.17, round(.24 * math.sin(a), 2)), (d, d, d), c,
               'gloss') for a, d, c in ((0, .2, '#f08a3c'), (1.26, .22, '#c8453b'), (2.51, .2, '#8fbf4a'),
                                        (3.77, .22, '#f59a23'), (5.03, .2, '#7a4a8c'))]
    out += [_p('cylinder', (round(.2 * math.cos(a), 2), 1.3, round(-.2 + .1 * math.sin(a), 2)),
               (.07, .44, .07), '#a9c43c', 'gloss', (0, 0, t)) for a, t in ((1.2, 35), (1.57, 50), (1.9, 65))]
    return out


def _couplets():
    out = [_p('box', (0, .03, 0), (1.3, .06, .3), '#5a3d28', 'wood'),
           _p('box', (0, 1.95, 0), (1.3, .08, .08), '#5a3d28', 'wood')]
    for x in (-.5, .5):
        out += [_p('box', (x, 1.0, 0), (.05, 1.9, .05), '#5a3d28', 'wood'),
                _p('box', (x * .56, 1.0, 0), (.3, 1.7, .03), '#d2332b')]
        out += [_p('box', (x * .56, 1.62 - i * .31, .02), (.16, .16, .01), '#e0b23c', 'metal',
                   (0, 0, 45)) for i in range(5)]
    out.append(_p('box', (0, 1.72, 0), (.24, .24, .03), '#d2332b', 'matte', (0, 0, 45)))
    return out


KINDS.update({
    'peach': ('Peach blossom', _blossom('#f3a6bd', '#e8637a', '#3f6fb5')),
    'apricot': ('Apricot blossom', _blossom('#f6d23c', '#f59a23', '#8a5f3c')),
    'kumquat': ('Kumquat tree', _kumquat()),
    'chung': ('Chung cake', _chung()),
    'envelopes': ('Red envelopes', [_p('box', (0, .02, 0), (.7, .04, .5), '#e0b23c', 'metal')]
                  + [q for i, t in enumerate((-24, -8, 8, 24))
                     for q in (_p('box', (-.2 + i * .13, .06 + i * .012, 0), (.2, .012, .34), '#d2332b',
                                  'gloss', (0, t, 0)),
                               _p('cylinder', (-.2 + i * .13, .07 + i * .012, 0), (.07, .012, .07),
                                  '#e0b23c', 'metal'))]),
    'tetlantern': ('Red lantern', _tet_lantern()),
    'firecrackers': ('Firecrackers', _firecrackers()),
    'fruits': ('Five-fruit tray', _fruits()),
    'watermelon': ('Watermelon', [_p('cylinder', (0, .04, 0), (.5, .08, .5), '#8a2f24', 'wood'),
                                  _p('ball', (0, .42, 0), (.62, .7, .62), '#2f7a3f', 'gloss'),
                                  _p('box', (0, .46, .3), (.2, .2, .02), '#d2332b', 'matte', (0, 0, 45)),
                                  _p('cylinder', (0, .8, 0), (.03, .1, .03), '#5a3d28', 'wood')]),
    'couplets': ('Couplets', _couplets()),
})
# Shelves of the Objects panel, in order. An event shelf comes first in its months
# (owner, 2026-12-25: "event objects, snow for now"); a kind not named here is Furniture.
GROUPS = (('tet', 'Tet', (1, 2)), ('winter', 'Winter', (12, 1, 2)), ('furniture', 'Furniture', None),
          ('plants', 'Plants', None), ('own', 'Made for you', None))
GROUP_OF = dict([(k, 'winter') for k in ('xmas', 'gifts', 'snowman', 'snowpine', 'snowpile', 'igloo',
                                         'sled', 'lantern', 'fireplace', 'candy')]
                + [(k, 'tet') for k in ('peach', 'apricot', 'kumquat', 'chung', 'envelopes',
                                        'tetlantern', 'firecrackers', 'fruits', 'watermelon',
                                        'couplets')]
                + [(k, 'plants') for k in ('plant', 'flowers', 'ficus', 'cactus')])


def groups(month):
    """[{id, title, event, now}]: the event of this month first, the other events last."""
    rows = [{'id': g, 'title': t, 'event': bool(m), 'now': bool(m) and month in m}
            for g, t, m in GROUPS]
    return sorted(rows, key=lambda r: 0 if r['now'] else 2 if r['event'] else 1)


# kind, x, z, turn, size: what a new office starts with; all of it can be moved
START = (('plant', 4.9, 11.3, 0, 1.1), ('plant', 4.4, 3.6, 80, .9), ('plant', -4.9, 1.6, 200, .9))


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


def fit(item, foot):
    """Move an item straight to the middle until all of it is in the room. The page does
    the same while it is dragged (`fit` in agent_studio.html)."""
    ends = corners(item, foot)

    def inside(k):
        return all(max(abs(item['x'] * k + x), abs(item['z'] * k + z)) <= HALF for x, z in ends)
    if not inside(1):
        low, high = 0.0, 1.0
        for _ in range(20):
            mid = (low + high) / 2
            low, high = (mid, high) if inside(mid) else (low, mid)
        item['x'], item['z'] = round(item['x'] * low, 3), round(item['z'] * low, 3)
    return item


def _fit(data, item):
    kind = item['kind']
    return fit(item, footprint(KINDS[kind][1] if kind in KINDS else data['kinds'][kind]['parts']))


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
    example = json.dumps({'name': KINDS['table'][0], 'parts': KINDS['table'][1]})
    now = '' if base is None else (
        '\nChange this object and return all of it: ' + json.dumps(
            {'name': base['title'], 'parts': base['parts']}, ensure_ascii=False) + '\n')
    return ('You design one small object for a 3D office. ' + FORMAT + '\nExample: ' + example + '\nMake it look real: 8 to 40 parts, parts touch, '
        'natural colours. Answer with the JSON only. Use no tool.\n' + now
        + '\nThe person asks for: ' + wish + '\n')


# ─── Storage ─────────────────────────────────────────────────────────────────

def studio_dir():               # = core/task_board.studio_dir
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.environ.get('T3LAB_STUDIO_DIR') or os.path.join(base, 'T3LabAI', 'studio')


def _new():
    return {'rev': 1, 'next': len(START) + 1, 'kinds': {}, 'office': 1,
            'items': [{'id': i + 1, 'kind': k, 'x': x, 'z': z, 'turn': t, 'size': s}
                      for i, (k, x, z, t, s) in enumerate(START)]}


class Garden(object):

    def __init__(self, folder=None):
        self.path = os.path.join(folder or studio_dir(), 'garden.db')

    def _open(self):
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        db = sqlite3.connect(self.path, timeout=BUSY_S, isolation_level=None)
        db.execute('CREATE TABLE IF NOT EXISTS garden (id INTEGER PRIMARY KEY, data TEXT)')
        return db

    def _load(self, db):
        row = db.execute('SELECT data FROM garden WHERE id = ?', (ROW,)).fetchone()
        data = json.loads(row[0]) if row else _new()
        # outdoor objects were built in until 2026-12-24
        data['items'] = [i for i in data['items'] if i['kind'] in KINDS or i['kind'] in data['kinds']]
        for item in data['items']:
            _fit(data, item)
        if not data.get('office'):
            data['office'] = 1      # saved in the small room of before 2026-12-24: off the new furniture
            for item in data['items']:
                if any(math.hypot(item['x'] - x, item['z'] - z) < r for x, z, r in TAKEN):
                    item['x'], item['z'] = self._free(dict(data, items=[i for i in data['items'] if i is not item]))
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
                           (ROW, json.dumps(data, ensure_ascii=False)))
                db.execute('COMMIT')
            except BaseException:
                db.execute('ROLLBACK')
                raise

    def view(self, month=None):
        """All the page needs: what stands in the office, what is in storage, every
        kind (built-in first) and the shelves they are shown on."""
        data = self.read()
        kinds = [{'id': k, 'title': t, 'parts': p, 'own': False,
                  'group': GROUP_OF.get(k, 'furniture')} for k, (t, p) in KINDS.items()]
        kinds += [dict(v, id=k, own=True, group='own') for k, v in data['kinds'].items()]
        for k in kinds:
            k['foot'] = footprint(k['parts'])
        return {'edge': HALF, 'rev': data['rev'], 'kinds': kinds,
                'items': [i for i in data['items'] if not i.get('stored')],
                'stored': [i for i in data['items'] if i.get('stored')],
                'groups': groups(month or datetime.date.today().month)}

    # ── changes ─────────────────────────────────────────────────────────
    @staticmethod
    def _find(data, item):
        for it in data['items']:
            if '{}'.format(it['id']) == '{}'.format(item):
                return it
        raise GardenError('Object {} is not in the office or in storage.'.format(item),
                          'item_not_found')

    def _put(self, data, item, x=None, z=None, turn=None, size=None):
        if x is not None or z is not None:
            item['x'] = _number(x, -HALF, HALF, item['x'])
            item['z'] = _number(z, -HALF, HALF, item['z'])
        if turn is not None:
            item['turn'] = _number(_number(turn, -1e6, 1e6, 0) % 360, 0, 360)
        if size is not None:
            item['size'] = _number(size, SIZE_RANGE[0], SIZE_RANGE[1], 1)
        return _fit(data, item)

    def _free(self, data):
        """The first open spot, nearest to the front."""
        spots = [(x * 1.2, z * 1.2) for z in range(9, -10, -1) for x in range(-9, 10)]
        full = [(i['x'], i['z'], 1.7) for i in data['items'] if not i.get('stored')]
        for x, z in spots:
            if all(math.hypot(x - a, z - b) > r + .6 for a, b, r in TAKEN) and all(
                    math.hypot(x - a, z - b) > r for a, b, r in full):
                return round(x, 2), round(z, 2)
        return 4.6, 3.4

    def _add(self, data, kind, x, z, turn, size):
        if kind not in KINDS and kind not in data['kinds']:
            raise GardenError('No object is called {}. Known: {}.'.format(
                kind, ', '.join(list(KINDS) + list(data['kinds']))), 'kind_not_found')
        if len(data['items']) >= MAX_ITEMS:
            raise GardenError('The office is full ({} objects). Remove some first.'.format(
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

    def store(self, item=None):
        """Into storage: out of the office, kept with its turn and size. No item = all."""
        with self._change() as data:
            found = [self._find(data, item)] if item is not None else data['items']
            for it in found:
                it['stored'] = True
        return {'stored': len(found)}

    def take(self, item, x=None, z=None):
        """Out of storage, to x, z or the first free spot."""
        with self._change() as data:
            it = self._find(data, item)
            it.pop('stored', None)
            if x is None or z is None:
                x, z = self._free(data)
            return self._put(data, it, x, z)

    def remove(self, item):
        with self._change() as data:
            data['items'].remove(self._find(data, item))
        return {'removed': item}

    def make(self, spec, x=None, z=None, replace=None):
        """A new kind and one of it in the office; replace = the item that becomes it."""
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
        """Delete an own kind and every one of it."""
        with self._change() as data:
            if kind not in data['kinds']:
                raise GardenError('Only your own objects can be deleted.', 'kind_not_found')
            del data['kinds'][kind]
            data['items'] = [i for i in data['items'] if i['kind'] != kind]
        return {'deleted': kind}

    def clear(self, start=False):
        """Empty, or as on the first day. Own kinds and what is in storage stay."""
        with self._change() as data:
            kept = [i for i in data['items'] if i.get('stored')]
            fresh = []
            for n, item in enumerate(_new()['items'] if start else []):
                fresh.append(dict(item, id=data['next'] + n))
            data['next'] += len(fresh)
            data['items'] = kept + fresh
        return {'items': len(fresh)}

    def kind(self, name):
        if name in KINDS:
            return {'title': KINDS[name][0], 'parts': KINDS[name][1]}
        return self.read()['kinds'].get(name)


def tool(args, garden=None):
    """t3lab_garden: the same objects for an AI app the person chats with."""
    garden, action = garden or Garden(), '{}'.format(args.get('action') or 'list').lower()
    put = dict((k, args.get(k)) for k in ('x', 'z', 'turn', 'size'))
    try:
        if action == 'list':
            data = garden.read()
            return {'items': data['items'], 'kinds': list(KINDS) + list(data['kinds']),
                    'format': FORMAT,
                    'free': 'x and z from -11 to 11; without them a free spot is used'}
        if action == 'make':
            return garden.make(args.get('object') or args, put['x'], put['z'], args.get('item'))
        if action == 'add':
            return garden.add(args.get('kind'), **put)
        if action == 'move':
            return garden.move(args.get('item'), **put)
        if action == 'remove':
            return garden.remove(args.get('item'))
        if action == 'store':
            return garden.store(args.get('item'))
        if action == 'take':
            return garden.take(args.get('item'), put['x'], put['z'])
        raise GardenError('action is list, make, add, move, store, take or remove.')
    except GardenError as e:
        return e.payload
