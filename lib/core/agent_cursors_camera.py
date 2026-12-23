# -*- coding: utf-8 -*-
"""Agent cursors follow the view: what is drawn stays on its element while the user pans,
zooms, orbits, switches view or resizes a window.

In a view without perspective a pan or zoom only scales and shifts the screen, so the
overlay moves one transform per view (camera_delta), not every frame. Orbiting or a
perspective view has no such transform: the drawing hides. Either way the elements are
measured again once the camera rests, so labels and lines get their own size back.

The cameras are read on Revit's main thread in an Idling handler that is hooked only
while something is drawn. If this Revit raises no Idling while the mouse drags the view,
the overlay hides the drawing until it does (agent_cursors_overlay._on_pan_tick).

IronPython 2.7 + CPython 3. Test: lite_guard/test_agent_cursors_camera.py.
"""

from __future__ import unicode_literals

import time

EPS = 1e-6
FAST_S = 1.0            # Idling without delay this long after the camera last moved
REST_S = 0.3            # a camera still this long is measured again (orbit, perspective)
OURS_S = 1.0            # a camera change this soon after a call is the call's, not the user's
DRAG_WAIT_S = 0.15      # the mouse drags the view and no camera arrives: hide after this
USER_BUSY_S = 5.0       # the user moved the view this recently: Follow and Zoom hold back


# ─── Pure ─────────────────────────────────────────────────────────────────────

def light(geo):
    """A view's geometry without Revit objects and boxes: safe on the overlay's thread."""
    return dict((k, geo[k]) for k in ('rect', 'id', 'name', 'ortho', 'origin', 'right', 'up',
                                      'w', 'h', 'persp') if k in geo)


def camera_key(geo):
    """Two geometries with the same key show the model at the same screen points."""
    def flat(value):
        if isinstance(value, dict):
            return tuple(flat(value[k]) for k in sorted(value))
        if isinstance(value, (tuple, list)):
            return tuple(flat(v) for v in value)
        return round(value, 6) if isinstance(value, float) else value
    return tuple(flat(geo.get(k)) for k in ('id', 'rect', 'origin', 'right', 'up', 'w', 'h',
                                            'persp'))


def _dot(a, b):
    return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]


def camera_delta(old, new):
    """(sx, sy, tx, ty): screen px of the old camera -> of the new one, x' = sx * x + tx.
    None when the direction changed or the view has perspective: points at different
    depths then move differently."""
    if old.get('id') != new.get('id'):
        return None
    if camera_key(old) == camera_key(new):
        return (1.0, 1.0, 0.0, 0.0)
    if not (old.get('ortho') and new.get('ortho')):
        return None
    for axis in ('right', 'up'):
        if max(abs(a - b) for a, b in zip(old[axis], new[axis])) > EPS:
            return None
    ol, ot, o_r, ob = old['rect']
    nl, nt, nr, nb = new['rect']
    ow, oh, nw, nh = o_r - ol, ob - ot, nr - nl, nb - nt
    if min(ow, oh, abs(old['w']), abs(old['h']), abs(new['w']), abs(new['h'])) <= 0:
        return None
    shift = [a - b for a, b in zip(old['origin'], new['origin'])]
    # px -> model along the view's axes (agent_cursors.project, backwards) -> new px
    sx = (old['w'] / ow) * (nw / new['w'])
    sy = (old['h'] / oh) * (nh / new['h'])
    tx = nl + _dot(shift, new['right']) * nw / new['w'] - sx * ol
    ty = nb - _dot(shift, new['up']) * nh / new['h'] - sy * ob
    return (sx, sy, tx, ty)


def local_matrix(delta, origin, scale):
    """camera_delta for canvas units (DIP): origin = screen px of the canvas's top left,
    scale = px per DIP."""
    sx, sy, tx, ty = delta
    ox, oy = origin
    return (sx, sy, (sx * ox + tx - ox) / scale, (sy * oy + ty - oy) / scale)


def move_point(delta, point):
    return (delta[0] * point[0] + delta[2], delta[1] * point[1] + delta[3])


def inside(point, rect):
    return rect[0] <= point[0] <= rect[2] and rect[1] <= point[1] <= rect[3]


def move_item(delta, item, rect):
    """An element's drawing (agent_cursors._boxes) in the new camera, or None off the view."""
    def pt(p):
        return move_point(delta, p)
    a, b = pt(item['box'][:2]), pt(item['box'][2:])
    if b[0] < rect[0] or a[0] > rect[2] or b[1] < rect[1] or a[1] > rect[3]:
        return None
    out = dict(item, box=(max(a[0], rect[0]), max(a[1], rect[1]),
                          min(b[0], rect[2]), min(b[1], rect[3])))
    if item.get('clip'):
        out['clip'] = rect
        if item.get('port'):            # a view on a sheet: its area moves with the sheet
            edge = move_point(delta, item['clip'][:2]) + move_point(delta, item['clip'][2:])
            out['clip'] = (max(edge[0], rect[0]), max(edge[1], rect[1]),
                           min(edge[2], rect[2]), min(edge[3], rect[3]))
    if item.get('outline'):
        out['outline'] = [pt(p) for p in item['outline']]
    if item.get('line'):
        out['line'] = tuple(pt(p) for p in item['line'])
    if item.get('aim'):
        aim = pt(item['aim'])
        out['aim'] = aim if inside(aim, rect) else None
    return out


def move_geo(geo, now):
    """A recorded view (Replay) as its camera is now. now None (the view is not on
    screen) or another direction: nothing to draw in it."""
    delta = camera_delta(geo, now) if now is not None else None
    if delta is None:
        return dict(geo, boxes=[], gone=[], ghosts=[], offscreen=[])
    rect = now['rect']
    out = dict(geo, **light(now))
    for key in ('boxes', 'gone'):
        moved = [move_item(delta, item, rect) for item in geo.get(key) or ()]
        out[key] = [m for m in moved if m is not None]
    pairs = [[move_item(delta, item, rect) for item in pair] for pair in geo.get('ghosts') or ()]
    out['ghosts'] = [tuple(p) for p in pairs if None not in p]
    out['offscreen'] = [move_point(delta, p) for p in geo.get('offscreen') or ()]
    return out


def user_busy(moved_at, now, hold=USER_BUSY_S):
    return moved_at is not None and 0 <= now - moved_at < hold


def hide_while_dragging(down_s, camera_s):
    """The mouse has held the view for `down_s` (None: it does not); the camera was last
    reported `camera_s` ago. True: Revit says nothing during this drag, hide the drawing."""
    return down_s is not None and down_s >= DRAG_WAIT_S and camera_s > down_s


def drag_report(down, up, cameras, scale):
    """One line of %APPDATA%/T3LabAI/camera_times.log (written while camera_timing.on
    exists there): does Revit report the camera while the mouse drags a view?"""
    marks = [down] + list(cameras) + [up]
    silence = max(b - a for a, b in zip(marks, marks[1:]))
    return 'drag {:.2f} s, {} camera update{}, longest silence {:.2f} s, scaling {}'.format(
        up - down, len(cameras) or 'NO', '' if len(cameras) < 2 else 's', silence, scale)


# ─── Revit's main thread ──────────────────────────────────────────────────────

class Tracker(object):
    """Reads the cameras on Idling and tells the overlay when one moved.

    read(app) -> (document key, [geo of each view on screen])
    measure(app, ids) -> [geo] with the elements boxed again, or None
    send(name, *args) -> the overlay's method; drawn() -> something is on the views."""

    def __init__(self, read, measure, send, drawn, clock=time.time):
        self._read, self._measure, self._send, self._drawn = read, measure, send, drawn
        self._clock = clock
        self._app = self._handler = self._doc = None
        self._keys = {}
        self._ids = {}              # agent -> what its cursor and boxes are on
        self._newest = []           # agents, the last to draw first
        self._moved_at = 0.0
        self._ours_until = 0.0
        self._stale = False         # to be measured again once the camera rests
        self.user_moved = None      # when the user last moved a view

    def watching(self):
        return self._handler is not None

    def ids(self):
        out = []
        for agent in self._newest:
            out.extend(i for i in self._ids.get(agent, ()) if i not in out)
        return out

    def follow(self, app, doc, geos, agent, ids):
        """`agent`'s call was just drawn on `ids` with these cameras."""
        if doc != self._doc:
            self._ids, self._newest = {}, []
        self._doc = doc
        self._ours_until = self._clock() + OURS_S
        self._stale = False
        self._keys = dict((g['id'], camera_key(g)) for g in geos)
        if ids:                     # a read moves no cursor: it stays on its last work
            self._ids[agent] = list(ids)
            self._newest = [agent] + [a for a in self._newest if a != agent]
        if self._handler is None:
            def on_idling(sender, args):
                try:
                    self.tick(args)
                except Exception:
                    self.stop()
            try:
                app.Idling += on_idling
                self._app, self._handler = app, on_idling
            except Exception:
                self._handler = None

    def stop(self):
        """Unhook. API context only (a tool call or the handler itself)."""
        handler, app = self._handler, self._app
        self._handler = self._app = None
        self._keys, self._ids, self._newest, self._stale = {}, {}, [], False
        if handler is not None:
            try:
                app.Idling -= handler
            except Exception:
                pass

    def changed(self, ids):
        """DocumentChanged outside a call: measure again when it touched what is drawn."""
        if self._handler is not None and not self._stale:
            mine = set(self.ids())
            if any(i in mine for i in ids):
                self._stale = True
                self._moved_at = self._clock()

    def tick(self, args=None):
        """One Idling."""
        now = self._clock()
        if not self._drawn() and now > self._ours_until:    # the overlay draws a moment later
            self.stop()
            return
        doc, geos = self._read(self._app)
        if doc != self._doc:            # another file came to the front, or none is open
            self._send('drop_views')
            self.stop()
            return
        keys = dict((g['id'], camera_key(g)) for g in geos)
        if keys != self._keys:
            self._keys = keys
            self._moved_at = now
            self._stale = True
            if now > self._ours_until:
                self.user_moved = now
            self._send('camera', [light(g) for g in geos])
        elif self._stale and now - self._moved_at >= REST_S:
            self._stale = False
            ids = self.ids()
            fresh = self._measure(self._app, ids) if ids else None
            if fresh is not None:
                self._send('redraw', [dict(light(g), boxes=g['boxes'],
                                           offscreen=list(g.get('offscreen') or ()))
                                      for g in fresh])
        if self._stale or now - self._moved_at < FAST_S:
            try:
                args.SetRaiseWithoutDelay()
            except Exception:
                pass
