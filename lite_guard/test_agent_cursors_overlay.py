# -*- coding: utf-8 -*-
"""
CPython 3 test: the Agent Cursors bar, driven for real on a fake WPF.

Run:  python3 lite_guard/test_agent_cursors_overlay.py      Exit 0 = all pass.

OverlayHost.call() swallows every exception, so a NameError in the bar would
only show as "the bar did not update" in Revit. Here core/agent_cursors_overlay
runs against a stand-in `System.Windows` that records the tree it builds:
bands (one colour block per agent, replay fill, sweep), feed, counts, legend,
the cursor tag and what moves on a redraw are read back from that tree. The
Settings window's logic (GUI/AgentCursorsDialog.py) runs on stand-in controls.
The stand-in accepts any member name, so real WPF names, layout and pixels
are NOT checked: NEEDS VERIFICATION in Revit.
"""
import ast
import ctypes
import os
import shutil
import sys
import tempfile
import types

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

_TMP = tempfile.mkdtemp(prefix='t3overlay_')
os.environ['APPDATA'] = _TMP

FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok   ' + name)
    else:
        print('  FAIL ' + name + (' -- ' + str(detail) if detail else ''))
        FAILURES.append(name)


# ─── fake WPF ────────────────────────────────────────────────────────────────

CALLS = []          # (static member, args): Grid.SetColumn(text, 1) leaves no other trace


class _Static(object):
    """A static member (enum value, dependency property, factory method)."""

    def __init__(self, name):
        self.name = name

    def __call__(self, *args, **kwargs):
        CALLS.append((self.name, args))
        made = Fake()
        made.__dict__['_made_by'] = (self.name, args)
        return made

    def __repr__(self):
        return self.name


class _Meta(type):
    def __getattr__(cls, name):
        if name.startswith('__'):
            raise AttributeError(name)
        value = _Static('{}.{}'.format(cls.__name__, name))
        setattr(cls, name, value)
        return value


class Fake(metaclass=_Meta):
    """Any .NET object: unknown members appear on first use, a member used as
    a collection is one, `+=` keeps event handlers."""

    def __init__(self, *args, **kwargs):
        self.__dict__['_args'] = args
        self.__dict__['_items'] = []
        self.__dict__['_handlers'] = []
        self.__dict__['_animations'] = {}

    def __getattr__(self, name):
        if name.startswith('__'):
            raise AttributeError(name)
        value = Fake()
        self.__dict__[name] = value
        return value

    def __call__(self, *args, **kwargs):
        return Fake()

    def __iadd__(self, handler):
        self._handlers.append(handler)
        return self

    def __iter__(self):
        return iter(list(self._items))

    def Add(self, item):
        self._items.append(item)

    def Insert(self, index, item):
        self._items.insert(index, item)

    def Remove(self, item):
        if item in self._items:
            self._items.remove(item)

    def Clear(self):
        del self._items[:]

    def BeginAnimation(self, prop, animation):
        self._animations[repr(prop)] = animation


class _Window(Fake):
    def __init__(self, *args, **kwargs):
        Fake.__init__(self, *args, **kwargs)
        self.IsVisible = False
        self.IsMouseOver = False
        self.ActualWidth = self.ActualHeight = 0.0

    def Show(self):
        self.IsVisible = True

    def Hide(self):
        self.IsVisible = False


class _Net(types.ModuleType):
    """A System.* namespace: every name is a class."""

    def __getattr__(self, name):
        if name.startswith('__'):
            raise AttributeError(name)
        cls = _Window if name == 'Window' else _Meta(str(name), (Fake,), {})
        setattr(self, name, cls)
        return cls


class _Finder(object):
    def find_module(self, name, path=None):
        return self if name == 'clr' or name.split('.')[0] == 'System' else None

    def find_spec(self, name, path=None, target=None):
        if name == 'clr' or name.split('.')[0] == 'System':
            from importlib.machinery import ModuleSpec
            return ModuleSpec(name, self, is_package=True)
        return None

    def create_module(self, spec):
        module = _Net(spec.name)
        module.__path__ = []
        return module

    def exec_module(self, module):
        pass


sys.meta_path.insert(0, _Finder())

import core.agent_cursors as AC                 # noqa: E402
import core.agent_cursors_overlay as OV         # noqa: E402

AC.set_option('model', True)    # Lite: cursor and boxes are behind "On model" (test_bar_only)


# ─── reading the tree back ───────────────────────────────────────────────────

def kind(node):
    return type(node).__name__


def walk(node):
    """`node` and everything under it (Child, Content, Children)."""
    seen, todo = [], [node]
    while todo:
        cur = todo.pop(0)
        if not isinstance(cur, Fake) or any(cur is s for s in seen):
            continue
        seen.append(cur)
        data = cur.__dict__
        todo.extend(data.get(k) for k in ('Child', 'Content') if k in data)
        if 'Children' in data:
            todo.extend(data['Children']._items)
    return seen


def texts(node):
    return [n.__dict__['Text'] for n in walk(node) if isinstance(n.__dict__.get('Text'), str)]


def brush(value):
    """('#RRGGBB', alpha) of a SolidColorBrush the overlay made."""
    name, args = value._args[0].__dict__['_made_by']
    assert name == 'Color.FromArgb', name
    return '#{:02X}{:02X}{:02X}'.format(*args[1:]), args[0]


def bands(ov):
    """The colour blocks on the open bar, top to bottom."""
    return [n for n in ov._full.Children._items
            if kind(n) == 'Border' and n.__dict__.get('ClipToBounds') is True]


def layers(band):
    return band.Child.Children._items


def stripe_of(band):
    return [n for n in layers(band) if n.__dict__.get('Width') == AC.BAND_STRIPE][0]


def sweeps_of(band):
    return [n for n in layers(band) if 'RenderTransform' in n.__dict__]


def moves(node, prop=None):
    """Animations started on `node` (its own and its RenderTransform's) and
    still running: {property: animation}."""
    found = dict((k, v) for k, v in node._animations.items() if v is not None)
    transform = node.__dict__.get('RenderTransform')
    if isinstance(transform, Fake):
        found.update((k, v) for k, v in transform._animations.items() if v is not None)
    return found if prop is None else found.get(prop)


def glyph_of(band, action):
    return [n for n in walk(band) if n.__dict__.get('Text') == AC.action_style(action)[1]][0]


def frames(anim):
    """[value] of a keyframe animation the overlay built."""
    return [f._args[0] for f in anim.KeyFrames._items]


OPACITY, WIDTH = 'UIElement.OpacityProperty', 'FrameworkElement.WidthProperty'
MOVE_X, MOVE_Y = 'TranslateTransform.XProperty', 'TranslateTransform.YProperty'
SCALE_X = 'ScaleTransform.ScaleXProperty'


def fills_of(band):
    return [n for n in layers(band) if kind(n) == 'Border' and 'Width' in n.__dict__
            and n.__dict__['Width'] != AC.BAND_STRIPE and 'RenderTransform' not in n.__dict__]


RECT = (100.0, 50.0, 1100.0, 850.0)


def snap(boxes=()):
    geo = {'id': 7, 'name': 'Level 1', 'rect': RECT, 'boxes': list(boxes), 'gone': [],
           'ghosts': []}
    return {'rect': RECT, 'views': [geo], 'active': geo, 'view': 'Level 1', 'offscreen': []}


def new_overlay():
    ov = OV._Overlay(1)
    ov._place(RECT)
    return ov


def finish(ov, agent, action, tool, failed=False, **kw):
    ov.show(agent, action, tool, failed, snap(), **kw)


# ─── tests ───────────────────────────────────────────────────────────────────

def drawn(ov):
    """Everything on the views: in each view's layer (_layer) and straight on the canvas."""
    holders = [layer['holder'] for layer in ov._layers.values()]
    return ([n for layer in ov._layers.values() for n in layer['canvas'].Children._items]
            + [n for n in ov.canvas.Children._items if not any(n is h for h in holders)])


def test_running_band():
    print('[a running call: one block of its action colour]')
    AC.set_speed('calm')
    ov = new_overlay()
    ov.working('claude-desktop', 'create', 'Creating wall', 'create_wall', RECT, canvas=RECT)
    check('bar is on screen', ov.hud.IsVisible is True)
    found = bands(ov)
    check('one band', len(found) == 1, len(found))
    band = found[0]
    tone = AC.bar_tone(AC.action_style('create')[2], 'dark')
    check('band = the action colour as a wash',
          brush(band.Background) == (tone, AC.BAND_WASH['dark']), brush(band.Background))
    check('solid stripe on the left', brush(stripe_of(band).Background) == (tone, 255))
    words = texts(band)
    check('glyph, caption and the action name on it',
          AC.action_style('create')[1] in words and 'Creating wall' in words and 'Create' in words,
          words)
    check('caption keeps the bar text colour, not the action colour',
          [brush(n.Foreground)[0] for n in walk(band) if n.__dict__.get('Text') == 'Creating wall']
          == [ov._c('text')])
    check('running: one sweep crosses the band', len(sweeps_of(band)) == 1)
    sweep = sweeps_of(band)[0]
    anim = moves(sweep, MOVE_X)
    check('sweep repeats for ever', anim is not None
          and repr(anim.__dict__.get('RepeatBehavior')) == 'RepeatBehavior.Forever')
    check('running: the stripe breathes',
          repr(moves(stripe_of(band), OPACITY).__dict__.get('RepeatBehavior'))
          == 'RepeatBehavior.Forever')
    check('one agent: no agent mark on its band',
          not any(kind(n) == 'Path' for n in walk(band)))
    cur = ov._cursors['claude-desktop']
    fill, edge, ink = AC.tag_style(AC.agent_style('claude-desktop')[1], 'working', ov._theme)
    check('cursor tag: the action icon only, in the tag\'s ink (no block, no colour)',
          cur['glyph'].Text == AC.action_style('create')[1]
          and brush(cur['glyph'].Foreground)[0] == ink
          and repr(cur['glyph'].Visibility) == 'Visibility.Visible'
          and 'chip' not in cur and cur['glyph'] in cur['pill'].Child.Children._items)
    check('tag (v3 P1): pastel wash of the agent colour, 1 px border in it, dark ink',
          brush(cur['pill'].Background) == (fill, 255) and brush(cur['pill'].BorderBrush)
          == (AC.agent_style('claude-desktop')[1], 255)
          and all(brush(cur[k].Foreground)[0] == ink for k in ('name', 'state')))
    check('a new cursor fades in and its tag grows out of the tip',
          frames(moves(cur['group'], OPACITY)) == [0.0, 1.0]
          and frames(moves(cur['pill'], SCALE_X)) == [0.6, 1.0] and 'new' not in cur)

    old_loops = list(ov._loops)
    ov._refresh_hud()
    check('rebuilding the bar stops every endless animation of the old one',
          old_loops and all(t._animations[repr(p)] is None for t, p in old_loops)
          and moves(sweep, MOVE_X) is None)
    ov._folded = True
    ov._refresh_hud()
    check('folded bar: no sweep, only its status dot pulses',
          len(ov._loops) == 1 and kind(ov._loops[0][0]) == 'Ellipse')
    ov._folded = False

    AC.set_speed('off')
    try:
        ov._drawn = {}
        ov._full._animations.clear()        # the stand-in never ends an animation
        ov._refresh_hud()
        check('Animation Off (hidden setting): nothing on the bar moves',
              len(bands(ov)) == 1 and sweeps_of(bands(ov)[0]) == [] and ov._loops == []
              and not any(moves(n) for n in walk(ov._full)))
    finally:
        AC.set_speed('calm')


def test_motion_on_change_only():
    print('[motion: a band moves when its step changes, never on a plain redraw]')
    AC.set_speed('calm')
    ov = new_overlay()
    ov.working('claude-desktop', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    band = bands(ov)[0]
    check('first band slides in and fades in',
          frames(moves(band, MOVE_Y)) == [6.0, 0.0] and frames(moves(band, OPACITY)) == [0.0, 1.0])
    check('the bar itself fades in when it first shows',
          frames(moves(ov._full, OPACITY)) == [0.0, 1.0])
    ov._full._animations.clear()            # the stand-in never ends an animation
    ov._refresh_hud()
    band = bands(ov)[0]
    check('plain redraw (hover): the band does not move again',
          moves(band, MOVE_Y) is None and moves(band, OPACITY) is None
          and moves(glyph_of(band, 'read'), SCALE_X) is None and not moves(ov._full))

    finish(ov, 'claude-desktop', 'read', 'list_views')
    band = bands(ov)[0]
    check('step done: its icon pops, the band stays put',
          frames(moves(glyph_of(band, 'read'), SCALE_X)) == [1.45, 1.0]
          and moves(band, MOVE_Y) is None and moves(band, MOVE_X) is None)

    ov.working('claude-desktop', 'delete', 'Deleting element', 'delete_element', RECT, canvas=RECT)
    rows = [n for n in walk(ov._full) if kind(n) == 'Grid' and 'Listing views' in texts(n)
            and n not in walk(bands(ov)[0])]
    check('the finished step drops from the band into the feed',
          rows and frames(moves(rows[-1], MOVE_Y)) == [-6.0, 0.0], len(rows))
    cur = ov._cursors['claude-desktop']
    check('cursor tag: the icon pops when the action changes',
          cur['glyph'].Text == AC.action_style('delete')[1]
          and frames(moves(cur['glyph'], SCALE_X)) == [1.6, 1.0])
    finish(ov, 'claude-desktop', 'delete', 'delete_element', failed=True)
    band = bands(ov)[0]
    check('failed step: the band shakes', frames(moves(band, MOVE_X)) == [0.0, -6.0, 6.0, -4.0, 0.0])
    ov._refresh_hud()
    check('and not again on a redraw', moves(bands(ov)[0], MOVE_X) is None)

    ov.working('codex', 'create', 'Creating wall', 'create_wall', RECT, canvas=RECT)
    live = bands(ov)
    check('a second agent: only its band slides in',
          len(live) == 1 and frames(moves(live[0], MOVE_Y)) == [6.0, 0.0])
    finish(ov, 'codex', 'create', 'create_wall')

    def segments():
        return [n for n in walk(ov._full) if kind(n) == 'Border' and n.__dict__.get('Height') == 6]
    parts = segments()      # claude: read, delete (drawn before) · codex: create (new)
    check('counts bar: a new part grows from nothing, the others stay still',
          [bool(moves(n, WIDTH)) for n in parts] == [False, False, True]
          and frames(moves(parts[2], WIDTH)) == [0.0, AC.COUNT_BAR_W],
          [moves(n, WIDTH) for n in parts])
    half = parts[0].Width
    ov.working('claude-desktop', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    finish(ov, 'claude-desktop', 'read', 'list_views')
    parts = segments()
    check('counts changed: each part grows or shrinks from the width it had',
          frames(moves(parts[0], WIDTH)) == [half, parts[0].Width] and parts[0].Width > half
          and frames(moves(parts[1], WIDTH)) == [half, parts[1].Width] and parts[1].Width < half)
    ov._refresh_hud()
    check('and stays still on a plain redraw', not any(moves(n, WIDTH) for n in segments()))

    ov.replay()
    n = len(ov._history)
    fill = fills_of(bands(ov)[0])[0]
    check('replay: the fill grows from 0 to step 1',
          frames(moves(fill, WIDTH)) == [0.0, AC.BAR_W / n])
    ov._on_replay_tick(None, None)
    fill = fills_of(bands(ov)[0])[0]
    check('then from step 1 to step 2',
          frames(moves(fill, WIDTH)) == [AC.BAR_W / n, 2 * AC.BAR_W / n])
    ov.hide()

    ov = new_overlay()
    ov.working('claude-desktop', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    finish(ov, 'claude-desktop', 'read', 'list_views')
    callbacks = []
    ov.host = types.SimpleNamespace(callbacks={'idle': lambda: callbacks.append('idle')})
    ov._enter_summary()
    cur = ov._cursors['claude-desktop']
    others = [n for n in ov.canvas.Children._items if n is not cur['group']]
    check('agents idle (v3 P3): the cursor parks dimmed, its name only; Glow off at once',
          frames(moves(cur['group'], OPACITY)) == [1.0, AC.PARK_DIM] and callbacks == ['idle']
          and cur['state'].Text == '' and repr(cur['glyph'].Visibility) == 'Visibility.Collapsed'
          and ov.win.IsVisible is True and moves(ov.canvas, OPACITY) is None)
    check('and everything else on the views fades out',
          all(frames(moves(n, OPACITY))[-1] == 0.0 for n in others))
    ov._summary -= AC.PARK_S
    ov._on_tick(None, None)
    fade = moves(ov.canvas, OPACITY)
    check('parked PARK_S: the cursors fade out (owner, 2026-11-17: they never stay)',
          frames(fade) == [1.0, 0.0] and ov._leaving is not None)
    ov.working('claude-desktop', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    check('a call during the fade keeps its cursor, at full opacity',
          ov._leaving is None and moves(ov.canvas, OPACITY) is None and ov.canvas.Opacity == 1.0
          and 'claude-desktop' in ov._cursors and cur['group'].Opacity == 1.0)
    for handler in fade.Completed._handlers:
        handler(None, None)
    check('the stale fade does not clear the views afterwards',
          'claude-desktop' in ov._cursors and ov.win.IsVisible is True)
    finish(ov, 'claude-desktop', 'read', 'list_views')
    ov._enter_summary()
    ov._fade_out()
    for handler in moves(ov.canvas, OPACITY).Completed._handlers:
        handler(None, None)
    check('fade finished: cursors and boxes gone, canvas window hidden',
          ov._cursors == {} and ov.canvas.Children._items == [] and ov.win.IsVisible is False
          and ov._leaving is None and ov.canvas.Opacity == 1.0)


def test_several_agents():
    print('[several agents: a block each, in agent order]')
    ov = new_overlay()
    ov.working('codex', 'delete', 'Deleting element', 'delete_element', RECT, canvas=RECT)
    ov.working('claude-desktop', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    found = bands(ov)
    check('two bands', len(found) == 2, len(found))
    check('agent order, whoever started first',
          ['Listing views' in texts(found[0]), 'Deleting element' in texts(found[1])] == [True, True],
          [texts(b) for b in found])
    check('each in its own action colour',
          [brush(b.Background)[0] for b in found]
          == [AC.bar_tone(AC.action_style(a)[2], 'dark') for a in ('read', 'delete')])
    check('2+ agents: each band carries its agent mark',
          all(any(kind(n) == 'Path' for n in walk(b)) for b in found))
    for k, name in enumerate(('a-bot', 'b-bot', 'c-bot')):
        ov.working(name, 'modify', 'Moving {}'.format(k), 'move_elements', RECT, canvas=RECT)
    check('at most BAND_MAX bands, the rest is counted',
          len(bands(ov)) == AC.BAND_MAX and '+2 more' in texts(ov._full),
          texts(ov._full))

    finish(ov, 'claude-desktop', 'read', 'list_views')
    check('a finished call leaves its band to the calls still running',
          'Listing views' not in [t for b in bands(ov) for t in texts(b)]
          and 'Listing views' in texts(ov._full))


def test_last_step_and_feed():
    print('[idle: the last step is the band, the feed lists the ones before]')
    ov = new_overlay()
    for tool in ('list_views', 'create_wall', 'set_parameter'):
        action = AC.classify_action(tool)
        ov.working('claude-desktop', action, AC.describe_call(tool), tool, RECT, canvas=RECT)
        finish(ov, 'claude-desktop', action, tool, changes=[(1, 'Mark: A → B')]
               if tool == 'set_parameter' else ())
    found = bands(ov)
    check('one band: the newest step', len(found) == 1 and 'Setting parameter' in texts(found[0]),
          [texts(b) for b in found])
    check('done: no sweep, no fill, nothing loops but the status dot',
          sweeps_of(found[0]) == [] and fills_of(found[0]) == []
          and [kind(t) for t, _p in ov._loops] == ['Ellipse'])
    check('before → after chips sit on the band', 'Mark: A → B' in texts(found[0]))
    feed = [t for t in texts(ov._full) if t in ('Listing views', 'Creating wall', 'Setting parameter')]
    check('the feed does not repeat the step on the band',
          feed.count('Setting parameter') == 1 and 'Creating wall' in feed and 'Listing views' in feed,
          feed)
    stripes = [n for n in walk(ov._full) if kind(n) == 'Border' and n.__dict__.get('Width') == 3
               and n.__dict__.get('Height') == 12]
    check('feed rows carry a stripe in their action colour',
          [brush(n.Background)[0] for n in stripes]
          == [AC.bar_tone(AC.action_style(a)[2], 'dark') for a in ('create', 'read')],
          [brush(n.Background)[0] for n in stripes])

    ov.working('claude-desktop', 'delete', 'Deleting element', 'delete_element', RECT, canvas=RECT)
    finish(ov, 'claude-desktop', 'delete', 'delete_element', failed=True)
    band = bands(ov)[0]
    bad = AC.bar_tone(ov._c('bad'), 'dark')
    check('failed step: red block with a cross, still named Delete',
          brush(band.Background)[0] == bad and '' in texts(band) and 'Delete' in texts(band)
          and any(t.startswith('Failed: ') for t in texts(band)), texts(band))

    ov.set_theme('light')
    band = bands(ov)[0]
    check('light theme: lighter wash, tone made for the light bar',
          brush(band.Background) == (AC.bar_tone(AC.HUD_PALETTES['light']['bad'], 'light'),
                                     AC.BAND_WASH['light']), brush(band.Background))


class _Ev(object):
    def __init__(self, offset, extent=0, viewport=0):
        self.VerticalOffset, self.ExtentHeightChange, self.ViewportHeightChange = (
            offset, extent, viewport)


def scrollers(node):
    return [n for n in walk(node) if kind(n) == 'ScrollViewer']


def test_bar_only():
    print('[bar only (On model off, the default): bands and motion on the bar, nothing on the views]')
    AC.set_option('model', False)
    try:
        ov = new_overlay()
        ov.working('claude-desktop', 'create', 'Creating wall', 'create_wall', RECT, canvas=RECT)
        band = bands(ov)[0]
        check('running: a block of the action colour, with its sweep',
              brush(band.Background)[0] == AC.bar_tone(AC.action_style('create')[2], 'dark')
              and 'Creating wall' in texts(band) and 'Create' in texts(band)
              and len(sweeps_of(band)) == 1)
        check('no cursor, canvas window hidden', ov._cursors == {} and ov.win.IsVisible is False)
        finish(ov, 'claude-desktop', 'create', 'create_wall', failed=True)
        band = bands(ov)[0]
        check('failed step: red block that shakes',
              brush(band.Background)[0] == AC.bar_tone(ov._c('bad'), 'dark')
              and frames(moves(band, MOVE_X)) == [0.0, -6.0, 6.0, -4.0, 0.0])
        check('still no cursor', ov._cursors == {} and ov._acting == {})
        ov.waiting('codex', 'delete_element', 'Deleting element', True)
        check('waiting: an amber block, no cursor made',
              'Waiting' in texts(bands(ov)[0]) and ov._cursors == {})
        ov.waiting('codex', 'delete_element', 'Deleting element', False)
        ov.replay()
        check('replay still fills its block', len(fills_of(bands(ov)[0])) == 1
              and ov._cursors == {})
        ov.hide()
    finally:
        AC.set_option('model', True)



def test_scroll_history():
    print('[history: every step and file stays reachable, a few rows show, the rest scroll]')
    ov = new_overlay()
    tools = ['list_views', 'create_wall', 'set_parameter', 'list_levels', 'move_element',
             'tag_all_rooms', 'export_image', 'list_sheets']
    for tool in tools:
        action = AC.classify_action(tool)
        ov.working('claude-desktop', action, AC.describe_call(tool), tool, RECT, canvas=RECT)
        finish(ov, 'claude-desktop', action, tool)
    found = scrollers(ov._full)
    check('8 steps: the feed is one scroller as tall as FEED_SHOWN rows',
          len(found) == 1 and found[0].MaxHeight == AC.FEED_SHOWN * OV.FEED_ROW_H, found)
    rows = found[0].Content.Children._items if found else []
    check('it holds every earlier step (not only 3)', len(rows) == len(tools) - 1, len(rows))
    sv = found[0]
    sv.ScrollChanged._handlers[-1](sv, _Ev(40.0))
    check('scrolling back is remembered', ov._scroll.get('feed') == 40.0, ov._scroll)
    sv.ScrollChanged._handlers[-1](sv, _Ev(0.0, extent=19.0))
    check('a layout pass (extent change) does not reset it', ov._scroll.get('feed') == 40.0)
    ov._refresh_hud()
    check('a redraw keeps the offset', ov._scroll.get('feed') == 40.0)
    ov.working('claude-desktop', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    finish(ov, 'claude-desktop', 'read', 'list_views')
    check('a new step on top shifts the offset one row: the same rows stay in view',
          ov._scroll.get('feed') == 40.0 + OV.FEED_ROW_H, ov._scroll)
    for i in range(AC.FEED_SIZE + 10):
        finish(ov, 'claude-desktop', 'read', 'list_views')
    check('history is capped at FEED_SIZE', len(ov._feed) == AC.FEED_SIZE, len(ov._feed))

    files = [{'document': 'MBSIR2_L{:02d}.rvt'.format(i), 'background': i > 0,
              'agents': [('claude-desktop', 3, True)], 'shared': False} for i in range(12)]
    ov.files(files)
    ov._refresh_files()
    check('12 files: a count line and a scroller with all 12',
          '12 files · scroll for more' in texts(ov._files_panel)
          and [len(s.Content.Children._items) for s in scrollers(ov._files_panel)] == [12],
          texts(ov._files_panel))
    ov.files(files[:3])
    ov._refresh_files()
    check('3 files: plain rows, no scroller', scrollers(ov._files_panel) == []
          and len(ov._files_panel.Children._items) == 3)
    ov.hide()
    check('hide() forgets the scroll offsets', ov._scroll == {})


def test_waiting():
    print('[waiting for the user: amber block, unless a card already asks]')
    ov = new_overlay()
    ov.working('claude-desktop', 'delete', 'Deleting element', 'delete_element', RECT, canvas=RECT)
    ov.waiting('claude-desktop', 'delete_element', 'Deleting element', True)
    band = bands(ov)[0]
    check('amber, says Waiting',
          brush(band.Background)[0] == AC.bar_tone(ov._c('warn'), 'dark')
          and 'Waiting' in texts(band) and sweeps_of(band) == [], texts(band))
    ov.waiting('claude-desktop', 'delete_element', 'Deleting element', False)
    check('OK given: back to the running block',
          brush(bands(ov)[0].Background)[0] == AC.bar_tone(AC.action_style('delete')[2], 'dark'))
    finish(ov, 'claude-desktop', 'delete', 'delete_element')
    check('call over: nothing kept for that agent', ov._acting == {} and ov._working == {})

    ov.ask('r1', 'codex', 'delete_element', 'Deleting element', 'Delete 3 walls?', '', '', '', RECT)
    check('a call with an Allow / Deny card gets no second block',
          not any('Waiting' in texts(b) for b in bands(ov)), [texts(b) for b in bands(ov)])


def test_replay():
    print('[replay: the band fills to k / n, the feed is left alone]')
    ov = new_overlay()
    tools = ('list_views', 'create_wall', 'delete_element')
    for tool in tools:
        action = AC.classify_action(tool)
        ov.working('claude-desktop', action, AC.describe_call(tool), tool, RECT, canvas=RECT)
        finish(ov, 'claude-desktop', action, tool)
    feed_before = [(s['caption'], s['t']) for s in ov._feed]
    counts_before = dict(ov._counts['claude-desktop'])

    ov.working('codex', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    ov.replay()
    check('no replay while a call runs, and the footer says why',
          ov._replay is None and 'Replay' in ov._note, ov._note)
    finish(ov, 'codex', 'read', 'list_views')
    feed_before = [(s['caption'], s['t']) for s in ov._feed]

    ov.replay()
    n = len(ov._history)
    band = bands(ov)[0]
    check('step 1: its own caption and colour, "Replay 1 / n" on the right',
          'Listing views' in texts(band) and 'Replay 1 / {}'.format(n) in texts(band)
          and brush(band.Background)[0] == AC.bar_tone(AC.action_style('read')[2], 'dark'),
          texts(band))
    fill = fills_of(band)
    check('the block is filled to 1 / n', len(fill) == 1
          and abs(fill[0].Width - AC.BAR_W / n) < 1e-6, [f.__dict__.get('Width') for f in fill])
    check('replay: no sweep', sweeps_of(band) == [])
    ov._on_replay_tick(None, None)
    band = bands(ov)[0]
    check('step 2 fills further and changes colour',
          abs(fills_of(band)[0].Width - 2 * AC.BAR_W / n) < 1e-6
          and brush(band.Background)[0] == AC.bar_tone(AC.action_style('create')[2], 'dark'))
    check('the feed keeps its real steps and times (2026-11-19: every row said "now")',
          [(s['caption'], s['t']) for s in ov._feed] == feed_before)
    check('a replay counts nothing twice', ov._counts['claude-desktop'] == counts_before)
    for _ in range(n):
        ov._on_replay_tick(None, None)
    check('done: footer note, band back on the last real step',
          ov._replay is None and ov._replay_step is None
          and ov._note == 'Replay done · {} steps'.format(n)
          and fills_of(bands(ov)[0]) == [], ov._note)

    ov.replay()
    ov.working('codex', 'modify', 'Moving elements', 'move_elements', RECT, canvas=RECT)
    check('a live call ends a replay', ov._replay is None and ov._replay_step is None
          and 'Moving elements' in texts(bands(ov)[0]) and fills_of(bands(ov)[0]) == [])


def test_counts_drawer_and_folded():
    print('[counts bar, colour legend, animation control, one-line bar]')
    ov = new_overlay()
    for agent, tool in (('claude-desktop', 'list_views'), ('claude-desktop', 'list_views'),
                        ('claude-desktop', 'create_wall'), ('codex', 'delete_element')):
        action = AC.classify_action(tool)
        ov.working(agent, action, AC.describe_call(tool), tool, RECT, canvas=RECT)
        finish(ov, agent, action, tool)
    segments = [n for n in walk(ov._full) if kind(n) == 'Border' and n.__dict__.get('Height') == 6]
    check('each agent: its counts as one stacked bar (2 actions + 1 action)',
          len(segments) == 3, len(segments))
    claude = segments[:2]
    check('segments in the action colours, read twice as wide as create',
          [brush(n.Background)[0] for n in claude]
          == [AC.bar_tone(AC.action_style(a)[2], 'dark') for a in ('read', 'create')]
          and abs(claude[0].Width - 2 * claude[1].Width) < 1e-6,
          [n.__dict__.get('Width') for n in claude])
    check('bar width = COUNT_BAR_W, gap included',
          abs(sum(n.Width for n in claude) + 1.0 - AC.COUNT_BAR_W) < 1e-6)

    ov._toggle_drawer()                 # ⚙: the options float above the bar
    ov._refresh_hud()
    words = texts(ov._options_holder)
    check('options panel is a popup above the bar, not inside it',
          ov._options_pop.IsOpen is True and ov._drawer
          and 'SHOW' not in texts(ov._full) and 'ACTIONS' not in texts(ov._full),
          texts(ov._full))
    check('drawer: no motion control at all (owner, 2026-11-19: motion is not an option)',
          not any(w in words for w in ('Animation', 'Speed', 'Less motion', 'Calm', 'Fast')), words)
    labels = [AC.OPTION_LABELS[n][0] for n, _k, _d in AC.OPTIONS]
    check('drawer: the options of Settings, same names and order, nothing else on top',
          [w for w in words if w in labels] == labels
          and 'MODE' not in words, words)

    def switches():
        return [n for n in walk(ov._options_holder) if kind(n) == 'Border'
                and n.__dict__.get('Width') == 28]

    def flip(name):
        k = [n for n, _k, _d in AC.OPTIONS].index(name)
        switches()[k].MouseLeftButtonUp._handlers[-1](None, None)
    flip('model')
    check('a click on a switch saves it', AC.options()['model'] is False)
    flip('model')
    bar, ov = ov, new_overlay()
    ov.working('codex', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    ov._toggle_drawer()
    ov._refresh_hud()
    flip('bar')
    check('Show bar off: the bar hides at once, its panel with it',
          AC.options()['bar'] is False and ov.hud.IsVisible is False and ov._drawer is False)
    ov.working('codex', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    check('and a new call leaves it hidden', ov.hud.IsVisible is False)
    ov.ask('r1', 'codex', 'delete_element', 'Deleting', 'Delete 3 walls?', '', '', '', RECT)
    check('a question for the user still brings it up', ov.hud.IsVisible is True)
    ov._answer('r1', True)
    ov._on_tick(None, None)
    check('answered: hidden again', ov.hud.IsVisible is False)
    AC.set_option('bar', True)              # in Settings, by the other engine
    ov._on_tick(None, None)
    check('Show bar on in Settings: back within a tick', ov.hud.IsVisible is True)
    ov = bar
    ov._fill_options()
    words = texts(ov._options_holder)
    legend = [n for n in walk(ov._options_holder) if kind(n) == 'WrapPanel'][-1]
    check('drawer: legend = icon + name per action, no colour swatch',
          'ACTIONS' in words and all(label in texts(legend) and glyph in texts(legend)
                                     for _k, label, glyph, _c in AC.ACTIONS)
          and not any(kind(n) == 'Border' for n in walk(legend)), texts(legend))
    check('legend icons carry the action colour as drawn on this bar',
          [brush(n.Foreground)[0] for n in walk(legend)
           if n.__dict__.get('Text') in [a[2] for a in AC.ACTIONS]]
          == [AC.bar_tone(a[3], 'dark') for a in AC.ACTIONS])

    def fade_out():
        """Run the fade's Completed handlers (the fake has no clock)."""
        anim = ov._options_holder._animations.get(repr(OV._opacity_property()))
        done = anim.__dict__.get('Completed') if anim is not None else None
        for fn in list(done._handlers if done is not None else ()):
            fn(None, None)

    ov._options_holder.IsMouseOver = True
    ov._options_due()
    check('1.5 s up with the mouse on the panel: it stays',
          ov._options_pop.IsOpen is True and ov._drawer)
    ov._options_holder.IsMouseOver = False
    ov._options_hover(False)            # mouse leaves: the wait starts again
    ov._options_due()
    ov._options_hover(True)             # back on it during the fade: cancelled
    fade_out()
    check('mouse back on the panel while it fades: it stays',
          ov._options_pop.IsOpen is True and ov._options_holder.Opacity == 1.0)
    ov._options_hover(False)
    ov._options_due()
    fade_out()
    check('1.5 s without the mouse on it: faded out and closed',
          ov._options_pop.IsOpen is False and not ov._drawer)
    check('linger is 1.5 s', OV.OPTIONS_LINGER_MS == 1500)

    ov._view_dip = (0, 0, 1000, 800)
    ov.hud.ActualWidth, ov.hud.ActualHeight = 420, 300
    tall = ov._held_size()
    ov.hud.ActualHeight = 180           # fewer feed rows
    check('a shorter bar keeps its header where it was', ov._held_size() == tall == (420, 300))
    ov._drawn['folded'] = True
    check('folding starts a new height', ov._held_size() == (420, 180))

    ov._folded = True
    ov._refresh_hud()
    check('one-line bar shows the last step', 'Deleting element' in texts(ov._compact),
          texts(ov._compact))
    ov._folded = False
    ov.replay()
    ov._folded = True
    ov._refresh_hud()
    check('one-line bar during a replay: "Replay k / n · step"',
          any(t.startswith('Replay 1 / 4 ·') for t in texts(ov._compact)), texts(ov._compact))
    ov.hide()
    check('hide(): nothing left over', ov._loops == [] and ov._acting == {} and ov._drawn == {}
          and ov._replay is None and ov._replay_step is None and ov.hud.IsVisible is False)


def test_call_always_ends():
    print('[flow: a call that started always ends on the bar]')
    AC.set_speed('calm')
    ov = new_overlay()
    ov.working('claude-desktop', 'view', 'Closing document', 'close_document', RECT, canvas=RECT)
    check('running: Working, with its block', ov._state() == 'working' and len(bands(ov)) == 1
          and len(sweeps_of(bands(ov)[0])) == 1)
    ov.done('claude-desktop', 'view', 'close_document', False)
    band = bands(ov)[0]
    check('done() with no view left: the step is on the bar, nothing keeps running',
          ov._working == {} and ov._acting == {} and 'Closing document' in texts(band)
          and sweeps_of(band) == [] and ov._actions == 1
          and ov._counts == {'claude-desktop': {'view': 1}} and ov._history == [])
    ov._feed[0]['t'] -= 60
    check('so the bar goes idle and Replay is not refused', ov._state() == 'idle')
    cur = ov._cursors['claude-desktop']
    check('its cursor stops spinning', repr(cur['spin'].Visibility) == 'Visibility.Collapsed')

    ov.working('codex', 'read', 'Listing open documents', 'list_open_documents', None)
    check('working() with no view: the bar it already has says Working, no cursor is made',
          ov._state() == 'working' and 'codex' not in ov._cursors
          and 'Listing open documents' in texts(bands(ov)[0]))
    ov.done('codex', 'read', 'list_open_documents', True)
    check('and done() marks a failed call as failed',
          ov._working == {} and ov._failed == 1 and '\uE711' in texts(bands(ov)[0]))

    fresh = OV._Overlay(1)
    fresh.working('codex', 'read', 'Listing open documents', 'list_open_documents', None)
    fresh.done('codex', 'read', 'list_open_documents', False)
    check('a bar that never had a view to sit in stays away',
          fresh.hud.IsVisible is False and fresh._working == {} and fresh._actions == 1)

    ov = new_overlay()
    ov.working('claude-desktop', 'create', 'Creating wall', 'create_wall', RECT, canvas=RECT,
               targets=[{'box': (300.0, 200.0, 500.0, 300.0)}])
    frames_before = len(ov._focus.get('claude-desktop', []))

    def broken(*args, **kwargs):
        raise RuntimeError('a WPF call failed')
    ov._draw_step = broken
    finish(ov, 'claude-desktop', 'create', 'create_wall')
    check('drawing on the model fails: the bar still gets the step and stops saying Working',
          frames_before == 1 and ov._working == {} and ov._focus == {} and ov._actions == 1
          and 'Creating wall' in texts(bands(ov)[0]) and sweeps_of(bands(ov)[0]) == [])
    ov._draw_working = broken
    ov.working('claude-desktop', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    check('drawing the running call fails: the bar still says Working',
          'Listing views' in texts(bands(ov)[0]) and len(sweeps_of(bands(ov)[0])) == 1)


def test_effects():
    print('[a create: path, click, frame, labels - always on with On model]')
    AC.set_speed('calm')
    wall = (300.0, 200.0, 500.0, 300.0)
    ov = new_overlay()
    ov.working('claude-desktop', 'create', 'Creating wall', 'create_wall', RECT, canvas=RECT,
               targets=[{'box': wall}])
    box = {'id': 1, 'box': wall, 'size': '1200 x 300', 'label': 'Walls \u00b7 1200 x 300'}
    ov.show('claude-desktop', 'create', 'create_wall', False, snap([box]),
            changes=[(1, 'Mark: A \u2192 B')], created='Walls \u00d71 created', fresh=[1])
    top = drawn(ov)
    cur = ov._cursors['claude-desktop']
    groups = [n for n in top if kind(n) == 'Canvas' and n is not cur['group']]
    words = [t for n in top for t in texts(n)]
    kinds = [kind(n) for n in top]
    check('path to the target, click ring and squeeze, badge, created label, change',
          ('Line' in kinds or 'Polyline' in kinds) and 'Ellipse' in kinds
          and moves(cur['press'], SCALE_X) is not None
          and [c for g in groups for c in g.Children._items if kind(c) == 'Border']
          and 'Walls \u00d71 created' in words and 'Mark: A \u2192 B' in words
          and 'Walls \u00b7 1200 x 300' in words, (kinds, words))


def test_studio_button():
    print('[Agent Studio button on the bar]')
    called = []

    def bar():
        ov = new_overlay()
        ov.host = types.SimpleNamespace(callbacks={'studio': lambda: called.append(1)})
        ov.working('codex', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
        finish(ov, 'codex', 'read', 'list_views')
        return ov
    ov = bar()
    button = [n for n in walk(ov._full) if kind(n) == 'Border' and 'Agent Studio' in texts(n)
              and n.__dict__.get('ToolTip') == AC.OPTION_LABELS['studio'][1]]
    check('there, with its name', len(button) == 1)
    button[0].MouseLeftButtonUp._handlers[-1](None, Fake())
    check('a click asks agent_cursors to open it', called == [1])
    AC.set_option('studio', False)
    try:
        check('switched off: gone', 'Agent Studio' not in texts(bar()._full))
    finally:
        AC.set_option('studio', True)
    ov = new_overlay()
    ov.host = types.SimpleNamespace(callbacks={'queue': lambda: [('codex', 'create_wall', 4)]})
    ov.working('claude-desktop', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    check('calls that wait for Revit are named', 'Queued \u00b7 GPT 4 s' in texts(ov._full),
          texts(ov._full))
    ov.host = types.SimpleNamespace(callbacks={'queue': lambda: [('codex', 'create_wall', 6)]})
    ov._on_tick(None, None)
    check('the seconds run', 'Queued \u00b7 GPT 6 s' in texts(ov._full))
    ov.host = types.SimpleNamespace(callbacks={'queue': lambda: []})
    ov._on_tick(None, None)
    check('nobody waits: gone', not any('Queued' in t for t in texts(ov._full)))


def test_go_to_and_eye():
    print('[a step goes to its elements; one agent hidden]')
    ov, went = new_overlay(), []
    ov.host = types.SimpleNamespace(callbacks={'goto': went.append})
    target = (('A', 'a.rvt'), 7, [1])
    box = {'id': 1, 'box': (300.0, 200.0, 500.0, 300.0), 'size': 'x', 'label': 'Walls'}
    ov.show('codex', 'read', 'get_element', False, snap([box]), goto=target)
    ov.show('claude-desktop', 'read', 'get_element', False, snap([box]))
    links = [n for n in walk(ov._full) if n.__dict__.get('ToolTip') == 'Click to go to it in the model']
    check('the step and its agent are links; a step without elements is not', len(links) == 2, len(links))
    links[0].MouseLeftButtonUp._handlers[-1](None, None)
    check('a click hands the target over', went == [target])
    ov._toggle_agent('codex')
    check('hidden: its cursor leaves, the other stays', list(ov._cursors) == ['claude-desktop'])
    ov.working('codex', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    ov.show('codex', 'read', 'get_element', False, snap([box]))
    check('its calls draw nothing, the bar still lists them',
          list(ov._cursors) == ['claude-desktop'] and ov._feed[0]['agent'] == 'codex')
    ov._toggle_agent('codex')
    ov.show('codex', 'read', 'get_element', False, snap([box]))
    check('shown again: back with its next call', 'codex' in ov._cursors)


def geo_at(x0=0.0, y0=0.0, w=100.0, boxes=(), rect=RECT, vid=7, **more):
    """A plan view with a camera (feet) on RECT (px)."""
    h = w * (rect[3] - rect[1]) / (rect[2] - rect[0])
    geo = {'id': vid, 'rect': rect, 'origin': (x0, y0, 0.0), 'right': (1.0, 0.0, 0.0),
           'up': (0.0, 1.0, 0.0), 'dir': (0.0, 0.0, 1.0), 'w': w, 'h': h, 'boxes': list(boxes),
           'gone': [], 'ghosts': [], 'offscreen': [], 'name': 'Level 1', 'ortho': True}
    geo.update(more)
    return geo


def snap_at(geo):
    return dict(snap(), views=[geo], active=geo, rect=geo['rect'])


def test_follows_the_view():
    print('[pan, zoom, another view: the drawing follows]')
    box = {'id': 1, 'box': (300.0, 200.0, 500.0, 300.0), 'size': 'x', 'label': 'Walls'}

    def step():
        ov = new_overlay()
        ov.show('codex', 'modify', 'move_element', False, snap_at(geo_at(boxes=[box])))
        return ov, ov._cursors['codex'], ov._layers[7]
    ov, cur, layer = step()
    check('the boxes are in the layer of their view, the cursor above it',
          any('Walls' in texts(n) for n in layer['canvas'].Children._items)
          and cur['group'] in ov.canvas.Children._items)
    x, y = cur['x'], cur['y']
    px = (RECT[2] - RECT[0]) / 100.0            # px per foot; the fake runs at 100 %
    ov.camera([geo_at(x0=10.0)])                # pan right by 10 ft
    check('pan: layer and cursor move by the same px',
          layer['canvas'].RenderTransform._args[:4] == (1.0, 0.0, 0.0, 1.0)
          and abs(layer['canvas'].RenderTransform._args[4] + 10 * px) < 1e-6
          and abs(cur['x'] - (x - 10 * px)) < 1e-6 and abs(cur['y'] - y) < 1e-6,
          (layer['canvas'].RenderTransform._args, cur['x'], x))
    ov.camera([geo_at(w=50.0)])
    check('zoom in: scaled by 2, from where it was first drawn',
          abs(layer['canvas'].RenderTransform._args[0] - 2.0) < 1e-9)
    ov.camera([geo_at(x0=90.0)])
    check('out of the view: the cursor hides', repr(cur['group'].Visibility) == 'Visibility.Hidden')
    ov.camera([geo_at(vid=8)])
    check('another view tab in front: the layer hides',
          repr(layer['holder'].Visibility) == 'Visibility.Hidden')
    ov.camera([geo_at()])
    check('back: all as it was', repr(layer['holder'].Visibility) == 'Visibility.Visible'
          and repr(cur['group'].Visibility) == 'Visibility.Visible' and abs(cur['x'] - x) < 1e-6)
    turned = geo_at(right=(0.0, 1.0, 0.0), up=(-1.0, 0.0, 0.0))
    ov.camera([turned])
    check('orbit: hidden, never in the wrong place',
          repr(layer['holder'].Visibility) == 'Visibility.Hidden'
          and repr(cur['group'].Visibility) == 'Visibility.Hidden')
    moved = dict(box, box=(400.0, 300.0, 600.0, 400.0))
    ov.redraw([dict(turned, boxes=[moved])])
    check('at rest: measured again, box and cursor back on the element',
          any('Walls' in texts(n) for n in ov._layers[7]['canvas'].Children._items)
          and repr(cur['group'].Visibility) == 'Visibility.Visible'
          and (cur['x'], cur['y']) == (400.0, 300.0), (cur['x'], cur['y']))
    ov._held['until'] = 0
    ov.redraw([dict(turned, boxes=[moved])])
    check('a box whose time is over does not come back', ov._layers == {})
    ov.drop_views()
    check('another file: nothing of this one stays', ov._cursors == {} and drawn(ov) == [])

    ov, cur, layer = step()
    ov.camera([geo_at(x0=10.0)])
    ov.replay([geo_at(x0=10.0)])
    cur = ov._cursors['codex']
    check('Replay: at the element as the view is now', abs(cur['x'] - (x - 10 * px)) < 1e-6,
          (cur['x'], x))
    ov._stop_replay()
    ov.replay([geo_at(vid=8)])
    check('Replay in a view without them: no box', not any('Walls' in texts(n) for n in drawn(ov)))

    ov, cur, layer = step()
    real, down, now = OV._middle_button, [True], [OV.time.time()]
    clock, OV.time = OV.time, types.SimpleNamespace(time=lambda: now[0])
    OV._middle_button = lambda: down[0]
    try:
        ov._camera_at = 0.0
        ov._on_pan_tick(None, None)
        now[0] += 1.0
        ov._on_pan_tick(None, None)
        check('a drag Revit says nothing about: hidden', ov._dragged is True)
        os.makedirs(os.path.join(_TMP, 'T3LabAI'), exist_ok=True)
        open(os.path.join(_TMP, 'T3LabAI', 'camera_timing.on'), 'w').close()
        down[0] = False
        ov._on_pan_tick(None, None)
        log = open(os.path.join(_TMP, 'T3LabAI', 'camera_times.log'), encoding='utf-8').read()
        check('the drag is logged when asked for', 'NO camera update' in log, log)
        ov.camera([geo_at(x0=10.0)])
        check('the camera arrives: shown in place', ov._dragged is False
              and repr(ov.canvas.Visibility) == 'Visibility.Visible')
        down[0] = True
        ov._on_pan_tick(None, None)
        now[0] += 1.0
        ov._camera_at = now[0] - 0.05
        ov._on_pan_tick(None, None)
        check('a drag that reports its camera stays in sight', ov._dragged is False)
    finally:
        OV._middle_button, OV.time = real, clock


def settings_window(options, enabled=False, studio=lambda: None):
    """The window class on stand-in controls (the XAML itself needs WPF)."""
    import GUI.AgentCursorsDialog as SD
    win = SD.AgentCursorsSettingsWindow.__new__(SD.AgentCursorsSettingsWindow)
    for name in ['chk_enabled', 'btn_ok', 'card_options', 'studio_status'] + [
            'opt_' + n for n, _k, _d in AC.OPTIONS]:
        setattr(win, name, Fake())
    win.opt_future = None
    win.Close = lambda: None
    win.FindResource = lambda key: key
    win._setup(enabled, options, AC.usable, studio)
    return SD, win


def test_live_colour():
    print('[a colour picked while Revit runs]')
    ov = new_overlay()
    cur = ov._cursor('codex')
    AC.set_colors({'codex': '#FFFF00'})
    try:
        again = ov._cursor('codex')
        check('the cursor on screen takes it on the next call, with an outline',
              again is cur and cur['color'] == '#FFFF00' and cur['arrow'].StrokeThickness == 1.0)
    finally:
        AC.set_colors({'codex': None})
    check('and goes back', ov._cursor('codex')['color'] == '#10A37F'
          and cur['arrow'].StrokeThickness == 0.0)


def test_settings_window():
    print('[settings window: ticks in and out, what greys out, Agent Studio]')
    options = dict((n, d) for n, _k, d in AC.OPTIONS)
    options['keep'] = False
    SD, win = settings_window(options)
    check('opened to turn it on: ticked, button says Turn On',
          win.chk_enabled.IsChecked is True and win.btn_ok.Content == 'Turn On')
    check('each option ticked as saved',
          dict((n, b.IsChecked) for n, b in win._boxes.items()) == options
          and all(b.IsEnabled is True for b in win._boxes.values()))
    check('the card of a ticked feature is inked, like a ticked format in BatchOut',
          win.card_options.BorderBrush == 'T3.Ink')
    win.opt_bar.IsChecked = False
    win.option_clicked(None, None)
    check('Show bar unticked: what is on the bar greys out and keeps its tick',
          [n for n in sorted(win._boxes) if not win._boxes[n].IsEnabled] == ['keep', 'studio']
          and win.opt_studio.IsChecked is True)
    win.ok_clicked(None, None)
    want = dict(options, bar=False, enabled=True)
    check('Turn On returns every option and the switch', win.result == want, win.result)
    win.chk_enabled.IsChecked = False
    win.option_clicked(None, None)
    check('feature unticked: every option greys out and keeps its tick, the card loses its ink',
          all(b.IsEnabled is False for b in win._boxes.values())
          and win.opt_model.IsChecked is options['model'] and win.card_options.BorderBrush == 'T3.Border')
    check('saving it unticked turns the feature off, options as they were',
          win.values() == dict(want, enabled=False))
    win.cancel_clicked(None, None)
    check('Cancel returns nothing', win.result is None)

    opened = []
    SD, win = settings_window(options, True, lambda: opened.append(1))
    check('already on: the button says Save', win.btn_ok.Content == 'Save')
    win.open_studio_clicked(None, None)
    check('Open Agent Studio starts it and says so', opened == [1]
          and win.studio_status.Text.startswith('Agent Studio opens'))

    def broken():
        raise IOError('no Python')
    SD, win = settings_window(options, True, broken)
    win.open_studio_clicked(None, None)
    check('it cannot start: the reason and what to do', 'no Python' in win.studio_status.Text
          and 'MCP Control' in win.studio_status.Text)
    check('an option the XAML has no checkbox for is passed through untouched',
          settings_window(dict(options, future=True))[1].values()['future'] is True)
    try:
        SD.ask(False, options, AC.usable, broken)
        built = True
    except Exception:
        built = False
    check('no WPF: ask() raises, so the button falls back to the plain dialog',
          built is False or SD._Window is not object)


def test_ironpython_syntax():
    print('[the modules stay IronPython 2.7 syntax]')
    for name in ('agent_cursors.py', 'agent_cursors_overlay.py', 'agent_cursors_camera.py'):
        with open(os.path.join(LIB, 'core', name), encoding='utf-8') as f:
            tree = ast.parse(f.read())
        bad = []
        for node in ast.walk(tree):
            label = None
            if isinstance(node, (ast.JoinedStr, ast.AnnAssign, ast.Nonlocal, ast.NamedExpr,
                                 ast.AsyncFunctionDef, ast.Await, ast.YieldFrom, ast.MatMult)):
                label = type(node).__name__
            elif isinstance(node, (ast.FunctionDef, ast.Lambda)):
                args = node.args
                if args.kwonlyargs or args.posonlyargs or getattr(node, 'returns', None) or any(
                        a.annotation for a in args.args):
                    label = 'py3-only signature'
            elif isinstance(node, ast.Raise) and node.cause is not None:
                label = 'raise ... from'
            elif isinstance(node, ast.Starred) and not isinstance(
                    getattr(node, 'ctx', None), ast.Load):
                label = 'starred assignment'
            elif isinstance(node, (ast.List, ast.Tuple, ast.Set)) and any(
                    isinstance(e, ast.Starred) for e in node.elts):
                label = 'unpacking in a literal'
            elif isinstance(node, ast.Dict) and None in node.keys:
                label = '** in a dict literal'
            elif isinstance(node, ast.ClassDef) and node.keywords:
                label = 'class keywords'
            elif (isinstance(node, ast.Call) and isinstance(node.func, ast.Name)
                  and node.func.id == 'super' and not node.args):
                label = 'super() without arguments'
            if label:
                bad.append('{} line {}'.format(label, getattr(node, 'lineno', '?')))
        check(name + ': no py3-only syntax', not bad, bad[:5])
        with open(os.path.join(LIB, 'core', name), encoding='utf-8') as f:
            head = f.read(2000)
        check(name + ': unicode_literals (glyph and "·" literals are text under 2.7)',
              'from __future__ import unicode_literals' in head)


def test_ui_route_sheets():
    print('[create sheets: Project Browser > Sheets, then into the new sheet]')
    AC.set_speed('calm')
    ov = new_overlay()
    pane = {'pane': 'browser', 'title': 'Project Browser', 'node': 'Sheets',
            'label': 'Project Browser \u203a Sheets', 'when': 'before',
            'rect': (0.0, 50.0, 95.0, 850.0), 'point': (40.0, 370.0), 'estimated': False}
    ov.working('claude-desktop', 'create', 'Creating sheet', 'create_sheet', RECT,
               canvas=AC.union_rect([RECT, pane['rect']]), ui=[pane])
    cur = ov._cursors['claude-desktop']
    (px, py), _b = ov._ui_local(pane)
    held = ov._focus.get('claude-desktop') or []
    check('while it runs the pane is marked "Project Browser > Sheets"',
          any('Project Browser \u203a Sheets' in texts(g) for g in held), len(held))
    xs, ys = frames(moves(cur['tx'], MOVE_X)), frames(moves(cur['tx'], MOVE_Y))
    check('the cursor goes to the Sheets row', abs(xs[-1] - px) < 1e-6 and abs(ys[-1] - py) < 1e-6,
          (xs[-1], ys[-1], px, py))
    sx, sy = xs[0], ys[0]
    mid = len(xs) // 2
    # distance of the middle frame from the straight line start -> end
    dx, dy = px - sx, py - sy
    off = abs(dy * (xs[mid] - sx) - dx * (ys[mid] - sy)) / max(1e-9, (dx * dx + dy * dy) ** 0.5)
    check('on an arc, not a straight line', len(xs) > 8 and off > 2.0, (len(xs), off))
    check('and clicks there', moves(cur['press'], SCALE_X) is not None)

    cur['tx'].X, cur['tx'].Y = px, py        # the glide arrived (the stand-in never animates)
    ov.show('claude-desktop', 'create', 'create_sheet', False, snap(),
            followed=[(9, 'A101 - Plan', True)], created='Sheets \u00d71 created', fresh=[555],
            ui=[pane])
    top = drawn(ov)
    check('"Sheets x1 created" is named at the browser row',
          any('Sheets \u00d71 created' in texts(n) for n in top))
    a = ov._local(RECT)
    xs = frames(moves(cur['tx'], MOVE_X))
    check('then into the sheet it opened', abs(xs[-1] - (a[0] + a[2]) / 2.0) < 1e-6
          and abs(xs[0] - px) < 1e-6, (xs[0], xs[-1]))
    check('the step keeps its route for Replay', ov._history[-1][15] == [pane])

    ov.working('claude-desktop', 'read', 'Listing sheets', 'revit_list_sheets', RECT,
               canvas=AC.union_rect([RECT, pane['rect']]), ui=[pane])
    cur['tx'].X, cur['tx'].Y = px, py
    ov.show('claude-desktop', 'read', 'revit_list_sheets', False, snap(), ui=[pane])
    xs = frames(moves(cur['tx'], MOVE_X))
    check('nothing to open: it stays on the browser and clicks again', abs(xs[-1] - px) < 1e-6)

    props = dict(pane, pane='properties', node='Comments', label='Properties \u203a Comments',
                 when='after', point=(40.0, 200.0))
    box = {'id': 5, 'box': (500.0, 400.0, 560.0, 440.0), 'size': '1200 x 300', 'label': ''}
    ov.working('codex', 'modify', 'Setting Comments', 'set_parameter', RECT,
               canvas=AC.union_rect([RECT, props['rect']]), targets=[box], ui=[props])
    xs = frames(moves(ov._cursors['codex']['tx'], MOVE_X))
    (qx, _qy), _b = ov._ui_local(props)
    b = ov._local(box['box'])
    check('an edit: the element first, then Properties',
          abs(xs[-1] - qx) < 1e-6 and any(abs(x - (b[0] + b[2]) / 2.0) < 1e-6 for x in xs))
    ov.show('claude-desktop', 'create', 'create_sheet', True, snap(), ui=[pane])
    check('a failed call with a route still ends on the bar', 'claude-desktop' not in ov._working)


def test_v3_cursors():
    print('[v3: home slot, object tag, stay put, thinking, draw-along, spread, last step, crew]')
    AC.set_speed('calm')
    ov = new_overlay()
    ov.working('claude-desktop', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    cur = ov._cursors['claude-desktop']
    check('P3: a new cursor waits in its home slot on the left edge, not mid-view',
          (cur['tx'].X, cur['tx'].Y) == AC.home_slot(ov._bounds(), 0))
    start = (cur['x'], cur['y'])
    finish(ov, 'claude-desktop', 'read', 'list_views')
    check('P4/B2: a call with nothing to point at: the cursor stays where it is',
          (cur['x'], cur['y']) == start)
    check('P4: right after the call the tag says what it did, no "thinking" yet',
          cur['thinking'] is False and 'thinking' not in cur['state'].Text)
    cur['shown_at'] -= AC.THINK_AFTER_S
    ov._on_tick(None, None)
    check('P4: a while after the call: "thinking", pulsing',
          cur['thinking'] is True and cur['state'].Text.endswith('thinking\u2026')
          and frames(moves(cur['state'], OPACITY)) == [1.0, 0.35, 1.0])
    ov._feed[0]['t'] -= OV.BUSY_GAP_S + 1
    check('P4: the bar says "Waiting for the agent" between calls, then Idle',
          ov._state() == 'thinking')
    ov._feed[0]['t'] -= AC.IDLE_HIDE_S
    check('P4: ... and Idle once the agents count as idle', ov._state() == 'idle')
    ov.working('claude-desktop', 'create', 'Creating wall', 'create_wall', RECT, canvas=RECT)
    check('P4: the next call ends "thinking"',
          cur['thinking'] is False and moves(cur['state'], OPACITY) is None)

    wall = {'id': 1, 'box': (300.0, 200.0, 700.0, 220.0), 'size': '4000 \u00d7 200',
            'label': 'Walls \u00b7 4000 \u00d7 200', 'category': 'Walls',
            'line': ((300.0, 210.0), (700.0, 210.0))}
    ov.show('claude-desktop', 'create', 'create_wall', False, snap([wall]),
            created='Walls \u00d71 created', fresh=[1])
    check('P2: the tag names the thing it made, as Mila\'s do',
          cur['state'].Text == ' \u00b7 Wall 4000 \u00d7 200', cur['state'].Text)
    along = [n for n in drawn(ov) if kind(n) == 'Line']
    check('P5: a new wall is drawn along: a line from its start grows to its end',
          len(along) == 1 and (along[0].X1, along[0].Y1, along[0].X2, along[0].Y2)
          == (200.0, 160.0, 600.0, 160.0)
          and frames(moves(along[0], SCALE_X))[-1] == 1.0)
    xs = frames(moves(cur['tx'], MOVE_X))
    ys = frames(moves(cur['tx'], MOVE_Y))
    check('P5: the cursor visits start then end and rests on the end (straight, no arc)',
          xs[-1] == 600.0 and 200.0 in xs and all(abs(y - 160.0) < 1e-6 for y in ys[-12:]),
          (xs[-12:], ys[-12:]))
    ov.working('codex', 'modify', 'Moving wall', 'move_element', RECT, canvas=RECT)
    ov.show('codex', 'modify', 'move_element', False, snap([dict(wall, line=None)]))
    other = ov._cursors['codex']
    import math
    check('P6: a second agent on the same element sits beside the first, not on it',
          math.hypot(other['x'] - cur['x'], other['y'] - cur['y']) >= AC.SPREAD_GAP - 1e-6)

    ov._goals['claude-desktop'] = 'Draw the plan'
    ov._feed = [st for st in ov._feed if st['agent'] == 'claude-desktop']
    ov._feed[0]['t'] = OV.time.time() - 23
    ov._refresh_hud()
    check('P7: the goal row says when the agent last did something',
          any('last step 20 s ago' in t for t in texts(ov._full)), texts(ov._full))
    check('P7: the bar redraws once that text would change',
          not ov._stale_hud() and (ov._feed[0].__setitem__('t', ov._feed[0]['t'] - 10)
                                   or ov._stale_hud()))

    ov = new_overlay()
    door = {'id': 2, 'box': (800.0, 400.0, 840.0, 440.0), 'size': '900 \u00d7 2100',
            'label': 'Doors \u00b7 900 \u00d7 2100', 'category': 'Doors', 'line': None}
    ov.show('claude-desktop', 'create', 'send_code_to_revit', False, snap([wall, door]))
    helpers = [k for k in ov._cursors if AC.is_crew(k)]
    check('P8: a call on two categories: one helper cursor for the second',
          helpers == [AC.crew_key('claude-desktop', 'Doors')], list(ov._cursors))
    helper = ov._cursors[helpers[0]] if helpers else {}
    check('P8: the helper is named after the work, tours its own element, then fades',
          helper and helper['name'].Text == 'Claude \u00b7 doors'
          and helper['x'] == 720.0 and frames(moves(helper['group'], OPACITY))[-1] == 0.0)
    check('P8: the agent keeps the first category and says so',
          ov._cursors['claude-desktop']['state'].Text == ' \u00b7 Wall 4000 \u00d7 200')
    ov.working('claude-desktop', 'read', 'Listing views', 'list_views', RECT, canvas=RECT)
    check('P8: the next call of the agent takes its helpers away',
          not [k for k in ov._cursors if AC.is_crew(k)])


def test_outlines_and_dpi():
    print('[v4: real outlines, aim points, monitor scaling]')
    AC.set_speed('calm')
    skew = {'id': 1, 'box': (300.0, 200.0, 500.0, 400.0), 'size': '5000 \u00d7 200',
            'label': 'Walls', 'category': 'Walls', 'line': None, 'clip': RECT,
            'aim': (420.0, 280.0),
            'outline': [(300.0, 390.0), (490.0, 200.0), (500.0, 210.0), (310.0, 400.0)]}

    def polygons(ov):
        return [n for n in walk(ov.canvas) if kind(n) == 'Polygon']
    ov = new_overlay()
    ov.working('codex', 'modify', 'Moving', 'move_element', RECT, canvas=RECT, targets=[skew])
    cur = ov._cursors['codex']
    check('a running call frames the real outline and goes to the aim point',
          len(polygons(ov)) == 1 and (cur['x'], cur['y']) == (320.0, 230.0), (cur['x'], cur['y']))
    ov.show('codex', 'modify', 'move_element', False, snap([skew]))
    shape = polygons(ov)[0]
    check('the step draws it too, clipped to its view, with no box round it',
          [p._args for p in shape.Points._items][0] == (200.0, 340.0)
          and shape.Clip._args[0]._args == (0.0, 0.0, 1000.0, 800.0)
          and not [n for n in walk(ov.canvas) if kind(n) == 'Rectangle'
                   and n.__dict__.get('Width') == 200.0])
    for action, geo in (('delete', {'gone': [skew]}),
                        ('modify', {'ghosts': [(skew, dict(skew, aim=(700.0, 280.0)))]})):
        ov = new_overlay()
        s = snap()
        s['views'][0].update(geo)
        ov.show('codex', action, action + '_element', False, s)
        check('{}: the old place keeps the real outline'.format(action), len(polygons(ov)) == 1)
    ov = new_overlay()
    ov.show('codex', 'read', 'get_element', False, snap([dict(skew, outline=None)]))
    check('no outline: a plain box as before', polygons(ov) == [])

    # Revit goes from a 100 % to a 150 % monitor between two calls.
    ov = new_overlay()
    ov.show('codex', 'read', 'get_element', False, snap([skew]))
    cur = ov._cursors['codex']
    cur['tx'].X, cur['tx'].Y = cur['x'], cur['y']
    scale = [1.0]

    def dpi():
        if not ov._scale:
            ov._scale = scale[0]
        return ov._scale
    ov._dpi = dpi
    import System
    System.Object.ReferenceEquals = staticmethod(lambda a, b: a is b)
    ov._scale, scale[0] = 1.0, 1.5
    ov._place(RECT)
    check('another scaling is noticed: the canvas covers the same px',
          abs(ov.win.Width - 1000 / 1.5) < 1e-6 and abs(ov.win.Left - 100 / 1.5) < 1e-6)
    check('... the cursor stays on the same px and old boxes go',
          abs(cur['x'] * 1.5 + RECT[0] - 420.0) < 1e-6 and polygons(ov) == [], cur['x'])


def test_capture():
    print('[the marks stay out of screenshots, the bar does not]')
    asked, build = [], [22631]

    class Helper(object):
        def __init__(self, window):
            self.Handle = type(str('H'), (), {'ToInt64': lambda s: 77})()
    names = ('System', 'System.Windows', 'System.Windows.Interop')
    modules = dict((n, sys.modules.get(n)) for n in names)
    interop = types.ModuleType(names[2])
    sys.modules.update(dict((n, types.ModuleType(n)) for n in names[:2]))
    sys.modules[names[2]] = interop
    user32 = type(str('U'), (), {'SetWindowDisplayAffinity': staticmethod(
        lambda hwnd, flag: asked.append((hwnd.value, flag)) or 1)})()
    saved = modules, getattr(ctypes, 'windll', None), os.environ.get('APPDATA')
    folder = os.path.join(_TMP, 'capture')
    os.makedirs(os.path.join(folder, 'T3LabAI'))
    interop.WindowInteropHelper = Helper
    ctypes.windll = type(str('W'), (), {'user32': user32})()
    sys.getwindowsversion = lambda: (10, 0, build[0], 2, '')
    os.environ['APPDATA'] = folder
    try:
        check('Windows 10 2004 and later: excluded', OV._hide_from_capture(None)
              and asked == [(77, 0x11)], asked)
        build[0] = 18363
        check('older Windows: not asked for (it would capture a black window)',
              not OV._hide_from_capture(None) and len(asked) == 1)
        build[0] = 22631
        open(os.path.join(folder, 'T3LabAI', 'capture_cursors.on'), 'w').close()
        check('capture_cursors.on: captured again', not OV._hide_from_capture(None)
              and len(asked) == 1)
        src = open(OV.__file__, encoding='utf-8').read()
        check('only the window with the marks', src.count('_hide_from_capture(self.win)') == 1
              and '_hide_from_capture(self.hud)' not in src)
    finally:
        for name, module in modules.items():
            if module is None:
                sys.modules.pop(name, None)
            else:
                sys.modules[name] = module
        del sys.getwindowsversion
        if saved[1] is None:
            del ctypes.windll
        else:
            ctypes.windll = saved[1]
        if saved[2] is None:
            os.environ.pop('APPDATA', None)
        else:
            os.environ['APPDATA'] = saved[2]


if __name__ == '__main__':
    try:
        test_capture()
        test_running_band()
        test_bar_only()
        test_motion_on_change_only()
        test_several_agents()
        test_last_step_and_feed()
        test_scroll_history()
        test_waiting()
        test_replay()
        test_counts_drawer_and_folded()
        test_call_always_ends()
        test_effects()
        test_studio_button()
        test_go_to_and_eye()
        test_follows_the_view()
        test_ui_route_sheets()
        test_settings_window()
        test_live_colour()
        test_ironpython_syntax()
        test_v3_cursors()
        test_outlines_and_dpi()
    finally:
        shutil.rmtree(_TMP, ignore_errors=True)
    print()
    if FAILURES:
        print('FAILED: {}'.format(', '.join(FAILURES)))
        sys.exit(1)
    print('All agent cursor overlay tests passed.')
