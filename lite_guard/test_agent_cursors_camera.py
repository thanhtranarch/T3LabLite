# -*- coding: utf-8 -*-
"""
CPython 3 test: Agent Cursors follow the view (core/agent_cursors_camera.py).

Run:  python3 lite_guard/test_agent_cursors_camera.py      Exit 0 = all pass.

camera_delta() is compared with agent_cursors.project(); the Tracker runs on a fake
Application.Idling. Whether Revit raises Idling while a view is dragged is NOT known
here: %APPDATA%/T3LabAI/camera_timing.on logs it (drag_report()).
"""
import math
import os
import random
import sys

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, 'lib'))

import core.agent_cursors as AC                 # noqa: E402
import core.agent_cursors_camera as CAM         # noqa: E402

FAILURES = []


def check(name, cond, detail=''):
    print(('  ok   ' if cond else '  FAIL ') + name + ('' if cond or not detail else ' -- %s' % (detail,)))
    if not cond:
        FAILURES.append(name)


def view(rnd, angle=0.0, elevation=False, vid=7):
    c, s = math.cos(angle), math.sin(angle)
    right = (c, s, 0.0)
    up = (0.0, 0.0, 1.0) if elevation else (-s, c, 0.0)
    left, top = rnd.uniform(-2000, 2000), rnd.uniform(-500, 500)
    w_px, h_px = rnd.uniform(200, 2500), rnd.uniform(200, 1500)
    w = rnd.uniform(5, 500)
    return {'id': vid, 'rect': (left, top, left + w_px, top + h_px), 'ortho': True,
            'origin': tuple(rnd.uniform(-300, 300) for _ in range(3)), 'right': right,
            'up': up, 'w': w, 'h': w * h_px / w_px}


def project(geo, p):
    return AC.project(p, geo['origin'], geo['right'], geo['up'], geo['w'], geo['h'], geo['rect'])


def test_delta():
    print('[camera_delta = projecting again]')
    rnd, worst = random.Random(1), 0.0
    for k in range(2000):
        angle, elevation = rnd.uniform(0, 6.3), k % 3 == 0
        old, new = view(rnd, angle, elevation), view(rnd, angle, elevation)
        d = CAM.camera_delta(old, new)
        p = tuple(rnd.uniform(-400, 400) for _ in range(3))
        a, b = CAM.move_point(d, project(old, p)), project(new, p)
        size = max(1.0, abs(b[0]), abs(b[1]), d[0] * abs(project(old, p)[0]))
        worst = max(worst, abs(a[0] - b[0]) / size, abs(a[1] - b[1]) / size)
    check('2000 random plans and elevations: pan, zoom, resize', worst < 1e-9, worst)
    a = view(rnd)
    check('same camera: nothing moves', CAM.camera_delta(a, dict(a)) == (1.0, 1.0, 0.0, 0.0))
    check('turned, perspective or another view: None',
          CAM.camera_delta(a, view(rnd, 0.5)) is None
          and CAM.camera_delta(a, dict(view(rnd), ortho=False)) is None
          and CAM.camera_delta(a, view(rnd, vid=8)) is None)
    b = view(rnd)
    d = CAM.camera_delta(a, b)
    origin, scale = (120.0, 40.0), 1.5
    m = CAM.local_matrix(d, origin, scale)
    px = (700.0, 300.0)
    dip = [(px[i] - origin[i]) / scale for i in (0, 1)]
    want = [(CAM.move_point(d, px)[i] - origin[i]) / scale for i in (0, 1)]
    got = [m[i] * dip[i] + m[2 + i] for i in (0, 1)]
    check('canvas units: monitor scaling and canvas origin counted once',
          max(abs(x - y) for x, y in zip(want, got)) < 1e-6)


def test_move():
    print('[recorded drawings in the camera of now]')
    old = {'id': 7, 'rect': (0.0, 0.0, 1000.0, 800.0), 'ortho': True, 'origin': (0.0, 0.0, 0.0),
           'right': (1.0, 0.0, 0.0), 'up': (0.0, 1.0, 0.0), 'w': 100.0, 'h': 80.0}
    now = dict(old, origin=(10.0, 0.0, 0.0))
    item = {'id': 1, 'box': (300.0, 200.0, 500.0, 300.0), 'aim': (400.0, 250.0),
            'outline': [(300.0, 200.0), (500.0, 300.0)], 'line': ((300.0, 200.0), (500.0, 300.0))}
    far = dict(item, id=2, box=(10.0, 10.0, 50.0, 50.0))
    geo = dict(old, boxes=[item, far], gone=[], ghosts=[(item, item), (far, item)], offscreen=[])
    out = CAM.move_geo(geo, now)
    check('box, aim, outline and line move by the pan; what left the view is dropped',
          len(out['boxes']) == 1 and out['boxes'][0]['box'] == (200.0, 200.0, 400.0, 300.0)
          and out['boxes'][0]['aim'] == (300.0, 250.0)
          and out['boxes'][0]['outline'][0] == (200.0, 200.0)
          and out['boxes'][0]['line'][1] == (400.0, 300.0) and len(out['ghosts']) == 1)
    half = {'box': (10, 10, 30, 30), 'clip': (10, 10, 50, 50), 'port': True}
    check('on a sheet the area of the placed view moves with the sheet, inside the window',
          CAM.move_item((2.0, 2.0, 0.0, 0.0), half, (0, 0, 80, 200))['clip'] == (20, 20, 80, 100))
    check('the record itself is not changed', geo['boxes'][0]['box'][0] == 300.0)
    check('view not on screen, or turned: nothing to draw',
          CAM.move_geo(geo, None)['boxes'] == []
          and CAM.move_geo(geo, dict(now, right=(0.0, 1.0, 0.0)))['boxes'] == [])


class _Event(object):
    def __init__(self):
        self.handlers = []

    def __iadd__(self, h):
        self.handlers.append(h)
        return self

    def __isub__(self, h):
        self.handlers.remove(h)
        return self


class _Args(object):
    fast = 0

    def SetRaiseWithoutDelay(self):
        self.fast += 1


class Rig(object):
    def __init__(self):
        self.app = type('App', (), {})()
        self.app.Idling = _Event()
        self.now, self.sent, self.up, self.measured = 100.0, [], True, []
        self.geo = {'id': 7, 'rect': (0, 0, 1000, 800), 'ortho': True, 'origin': (0.0, 0.0, 0.0),
                    'right': (1.0, 0.0, 0.0), 'up': (0.0, 1.0, 0.0), 'w': 100.0, 'h': 80.0}
        self.doc = 'A'
        self.t = CAM.Tracker(lambda app: (self.doc, [self.geo] if self.doc else []), self._measure,
                             lambda name, *a: self.sent.append((name,) + a), lambda: self.up,
                             clock=lambda: self.now)

    def _measure(self, app, ids):
        self.measured.append(list(ids))
        return [dict(self.geo, boxes=[{'id': i} for i in ids])]

    def idle(self, dt=0.1):
        self.now += dt
        args = _Args()
        for h in list(self.app.Idling.handlers):
            h(None, args)
        return args.fast

    def names(self):
        out, self.sent = [s[0] for s in self.sent], []
        return out


def test_tracker():
    print('[tracker on a fake Idling]')
    r = Rig()
    r.t.follow(r.app, 'A', [r.geo], 'codex', [1, 2])
    r.t.follow(r.app, 'A', [r.geo], 'claude', [3])
    check('hooked once', len(r.app.Idling.handlers) == 1)
    r.idle(2.0)
    check('nothing moves: nothing sent, normal rhythm', r.names() == [] and r.idle() == 0)
    r.geo = dict(r.geo, origin=(5.0, 0.0, 0.0))
    fast = r.idle()
    check('a pan: the camera is sent at once, Idling runs without delay',
          r.names() == ['camera'] and fast == 1)
    check('... it was the user', r.t.user_moved == r.now)
    r.idle()
    check('still moving a moment ago: not measured yet', r.measured == [])
    r.idle(CAM.REST_S)
    check('at rest: measured once, the newest agent first', r.measured == [[3, 1, 2]]
          and r.names() == ['redraw'])
    r.idle(CAM.FAST_S)
    check('then quiet again', r.idle() == 0 and r.names() == [])
    r.t.changed([99])
    check('a change elsewhere is ignored', r.idle() == 0)
    r.t.changed([2])
    r.idle(CAM.REST_S + 0.01)
    check('an element under a cursor changed: measured again', r.names() == ['redraw'])
    r.t.follow(r.app, 'A', [r.geo], 'codex', [1])
    moved = r.t.user_moved
    r.geo = dict(r.geo, w=50.0, h=40.0)
    r.idle()
    check("a zoom right after a call is the call's own, not the user's",
          r.names() == ['camera'] and r.t.user_moved == moved)
    check('user_busy holds for USER_BUSY_S', CAM.user_busy(100.0, 104.0)
          and not CAM.user_busy(100.0, 106.0) and not CAM.user_busy(None, 5.0))
    r.doc = 'B'
    r.idle()
    check('another file in front: drawings dropped, unhooked',
          r.names() == ['drop_views'] and r.app.Idling.handlers == [])
    r = Rig()
    r.t.follow(r.app, 'A', [r.geo], 'codex', [1])
    r.up = False
    r.idle(0.1)
    check('the overlay has not drawn yet: still hooked', r.t.watching())
    r.idle(CAM.OURS_S + 1)
    check('cursors gone: unhooked', not r.t.watching() and r.app.Idling.handlers == [])

    def broken(app):
        raise ValueError('no view')
    r = Rig()
    r.t.follow(r.app, 'A', [r.geo], 'codex', [1])
    r.t._read = broken
    r.idle()
    check('a failing read never repeats on every Idling', r.app.Idling.handlers == [])
    check('drag: hidden only when Revit said nothing since the button went down',
          CAM.hide_while_dragging(0.5, 2.0) and not CAM.hide_while_dragging(0.5, 0.1)
          and not CAM.hide_while_dragging(0.05, 9.0) and not CAM.hide_while_dragging(None, 9.0))


def test_report():
    print('[one line per drag for camera_times.log]')
    line = CAM.drag_report(10.0, 12.0, [10.1, 10.2, 11.0], 1.5)
    check('length, cameras while dragging, longest silence, scaling',
          line == 'drag 2.00 s, 3 camera updates, longest silence 1.00 s, scaling 1.5', line)
    check('Revit said nothing', 'NO camera update' in CAM.drag_report(10.0, 12.0, [], 1.0))


if __name__ == '__main__':
    test_delta()
    test_move()
    test_tracker()
    test_report()
    print('')
    print('%d FAILED' % len(FAILURES) if FAILURES else 'All agent cursor camera tests passed.')
    sys.exit(1 if FAILURES else 0)
