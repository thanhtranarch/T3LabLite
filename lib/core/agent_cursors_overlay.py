# -*- coding: utf-8 -*-
"""Agent cursors overlay: the WPF windows that draw what core/agent_cursors.py
reports. Two owned, non-activating windows: a click-through canvas over the
visible views and a HUD bar. Engine-agnostic (IronPython 2.7 + CPython 3).
"""

from __future__ import unicode_literals

import io
import os
import sys
import time

from core.agent_cursors import (
    ACTIONS, BAND_PAD, BAR_W, BEND, BOX_HOLD_S, DWELL_MS, FEED_SHOWN, FEED_SIZE,
    FILES_SHOWN,
    FRESH_HOLD_S, IDLE_HIDE_S, MAX_STOPS, MOVE_MS, NEEDS, OPTIONS, OPTION_LABELS, REPLAY_SIZE,
    STATES, SUMMARY_S, SWEEP_W, TAG_MAX, action_style, agent_style, agent_title, ago_text,
    band_motion, band_rows, band_style, band_wash, bar_tone, classify_action,
    cluster_stops, compact_line, count_items, describe_call, fill_width,
    footer_text, front_hides, glide_path, hop_ms, hud_offset, hud_palette, hud_place, hud_state,
    motion_off, motion_keyframes, offscreen_markers, on_model, options, place_tags, plan_progress,
    scan_points,
    set_enabled, set_hud_offset, set_option, short_text, should_collapse, speed_factor,
    status_text, tour_schedule, union_box, union_rect,
    PARK_DIM, PARK_S, THINK_AFTER_S, crew_groups, crew_key, crew_style, home_slot,
    is_crew, last_step_text, object_caption, pointer_edge, spread_point, tag_style,
    queue_text, usable)
from core.agent_cursors_camera import (
    camera_delta, camera_key, drag_report, hide_while_dragging, inside, light, local_matrix, move_geo,
    move_point)


OPTIONS_LINGER_MS = 1500   # ⚙ panel stays this long without the mouse on it
FEED_ROW_H = 19.0          # px of one feed row (_feed_row): FEED_SHOWN of them show, the rest scroll
FILE_ROW_H = 20.0          # px of one file row (_refresh_files)
OPTIONS_FADE_MS = 300


class OverlayHost(object):
    """Owns the overlay. Under IronPython it lives on its own STA thread with
    its own Dispatcher, so cursors keep moving ("Working 8 s") while Revit's
    main thread runs a long tool call. Under CPython a thread of ours would
    freeze whenever Revit is idle (CLAUDE.md rule 8), so it stays on the
    calling thread. call() is safe from any thread. Env
    T3LAB_CURSORS_MAIN_THREAD=1 forces the calling thread."""

    def __init__(self, owner_hwnd, callbacks=None):
        self.callbacks = callbacks or {}
        self.revit_hwnd = owner_hwnd    # Revit's main window, also on our own thread
        self.threaded = False
        self._ov = None
        self._dispatcher = None
        if sys.platform == 'cli' and os.environ.get('T3LAB_CURSORS_MAIN_THREAD') != '1':
            try:
                self._start_thread()
            except Exception:
                self._ov = None
        if self._ov is None:
            self._ov = _Overlay(owner_hwnd, self)
            self._dispatcher = self._ov.win.Dispatcher

    @property
    def alive(self):
        return self._ov is not None and self._ov.alive

    @property
    def drawn(self):
        """Cursors are on the views. Any thread."""
        return self._ov is not None and bool(self._ov._cursors)

    def _start_thread(self):
        import threading
        from System.Threading import Thread, ThreadStart, ApartmentState
        ready = threading.Event()
        box = {}

        def run():
            try:
                from System.Windows.Threading import Dispatcher
                box['ov'] = _Overlay(None, self)
                box['disp'] = Dispatcher.CurrentDispatcher
            except Exception as ex:
                box['error'] = ex
            finally:
                ready.set()
            if 'ov' in box:
                Dispatcher.Run()

        thread = Thread(ThreadStart(run))
        thread.SetApartmentState(ApartmentState.STA)
        thread.IsBackground = True
        thread.Name = 'T3Lab Agent Cursors'
        thread.Start()
        ready.wait(5.0)
        if 'ov' not in box:
            raise RuntimeError(box.get('error') or 'overlay thread did not start')
        self._ov, self._dispatcher, self.threaded = box['ov'], box['disp'], True

    def call(self, name, *args, **kwargs):
        """Run overlay.<name>(...) on the overlay's thread. Never raises."""
        ov = self._ov

        def run():
            try:
                getattr(ov, name)(*args, **kwargs)
            except Exception:
                pass
        try:
            if self._dispatcher.CheckAccess():
                run()
            else:
                from System import Action
                self._dispatcher.BeginInvoke(Action(run))
        except Exception:
            pass


def _NO_STYLE(enum):
    # `WindowStyle.None` is a syntax error in Python.
    return getattr(enum, 'None')


_GWL_EXSTYLE = -20
_WS_EX_TRANSPARENT = 0x20
_WS_EX_TOOLWINDOW = 0x80
_WS_EX_NOACTIVATE = 0x08000000
_MAX_TRANSIENT = 400        # animation handlers kept alive (see _hook)
BUSY_GAP_S = 4              # a gap this short between calls still reads "Working"
# Glyph font with fallback: Windows 11 ships Segoe Fluent Icons (a superset);
# a codepoint missing in the first font is taken from the next, never tofu
# (owner, 2026-11-17: a broken icon on the bar).
ICON_FONTS = 'Segoe Fluent Icons, Segoe MDL2 Assets'
# characters t3_code_ui.MDL2_GLYPHS does not map
T3_ICONS = {u'\uE8B3': 'element', u'\uE890': 'eye', u'\uE8A5': 'project'}
TEXT_FONTS = 'Inter, Segoe UI Variable Text, Segoe UI'      # = T3.Font
# The agent's pointer: a bare tip, no tail (owner, 2026-11-17: minimal cursor,
# the caption stays). The bar draws it small as the agent's avatar.
CURSOR_PATH = 'M1,1 L1,14 L5,10.2 L12,9.8 Z'


_EXCLUDE_FROM_CAPTURE = 0x11
_CAPTURE_BUILD = 19041      # Windows 10 2004; before it the same flag captures a black window


def _hide_from_capture(window):
    """Keep the marks on the model out of screenshots, recordings and shared screens; the
    bar stays in them. %APPDATA%/T3LabAI/capture_cursors.on (read at Revit start) puts the
    marks back. Best effort: refused, they are captured as before."""
    try:
        import ctypes
        import os
        import sys
        from System.Windows.Interop import WindowInteropHelper
        if (sys.getwindowsversion()[2] < _CAPTURE_BUILD or os.path.exists(os.path.join(
                os.environ.get('APPDATA', ''), 'T3LabAI', 'capture_cursors.on'))):
            return False
        hwnd = WindowInteropHelper(window).Handle.ToInt64()
        return bool(ctypes.windll.user32.SetWindowDisplayAffinity(
            ctypes.c_void_p(hwnd), _EXCLUDE_FROM_CAPTURE))
    except Exception:
        return False


def _set_exstyle(window, bits):
    """Add extended window styles (click-through / no focus); best effort."""
    try:
        import ctypes
        from System.Windows.Interop import WindowInteropHelper
        hwnd = WindowInteropHelper(window).Handle.ToInt64()
        user32 = ctypes.windll.user32
        style = user32.GetWindowLongW(ctypes.c_void_p(hwnd), _GWL_EXSTYLE)
        user32.SetWindowLongW(ctypes.c_void_p(hwnd), _GWL_EXSTYLE, style | bits)
    except Exception:
        pass


def _opacity_property():
    from System.Windows import UIElement
    return UIElement.OpacityProperty


class _Overlay(object):
    """Two owned, non-activating windows: a click-through canvas over the
    visible views for cursors, boxes and effects, and a small HUD with the
    agents, their action counts, the views they opened and live toggles."""

    def __init__(self, owner_hwnd, host=None):
        import clr
        for ref in ('PresentationCore', 'PresentationFramework', 'WindowsBase'):
            try:
                clr.AddReference(ref)
            except Exception:
                pass
        from System.Windows import Window, WindowStyle, ResizeMode, SizeToContent
        from System.Windows.Controls import Canvas
        from System.Windows.Media import Brushes

        self.alive = True
        self.host = host
        self._owner = owner_hwnd
        self._goals = {}            # agent -> goal banner text
        self._plans = {}            # agent -> {'tasks': [...], 'step': n} (t3lab_narrate)
        self._files = []            # agent_cursors.files_rows: who works in which file
        self._asks = []             # consent questions on the bar: dicts, oldest first
        self._working = {}          # agent -> (started, caption)
        self._waiting = {}          # agent -> caption
        self._acting = {}           # agent -> action of its running / waiting call
        self._replay_step = None    # the step a replay shows now (band_rows `last`)
        self._loops = []            # (target, property) of the bar's endless animations
        self._drawn = {}            # what the bar last showed: only a change moves (_motion)
        self._leaving = None        # token while the cursors fade out (_enter_summary)
        self._focus = {}            # agent -> frames round what its running call names
        self._history = []          # replayable show() records, oldest first
        self._replay = None         # [records, index] while replaying
        self._summary = None        # time the idle summary card appeared
        self._touched = 0
        self._layers = {}           # view id -> {'holder', 'canvas', 'geo'}: what is drawn in it
        self._into = None           # the canvas _put draws into; None = straight on the canvas
        self._home = {}             # id(item) -> the view geometry it belongs to (_draw_step)
        self._now = {}              # view id -> its camera now (camera)
        self._held = None           # the last step, to draw its boxes again (redraw)
        self._camera_at = 0.0       # when a camera last arrived
        self._down_at = None        # the middle button is down since (_on_pan_tick)
        self._seen = []             # cameras that arrived during this drag
        self._dragged = False       # the canvas is hidden for the drag
        self._hidden = set()        # agents whose cursor the user hid
        self._queue_label = None
        self._cursors = {}          # agent -> dict(group, tx, ...): one cursor per agent
        self._counts = {}           # agent -> {action: n}
        self._views = []            # [(view id, name)] the agents worked in
        self._feed = []             # last steps, newest first (HUD)
        self._scroll = {}           # 'feed' / 'files' -> offset the person scrolled to
        self._actions = 0
        self._last = 0.0
        self._scale = None
        self._origin = (0.0, 0.0)   # screen px of the canvas top-left
        self._handlers = []         # strong refs: delegates must outlive the GC
        self._transient = []

        self.win = Window()
        self.win.WindowStyle = _NO_STYLE(WindowStyle)
        self.win.AllowsTransparency = True
        self.win.Background = Brushes.Transparent
        self.win.ResizeMode = ResizeMode.NoResize
        self.win.ShowInTaskbar = False
        self.win.ShowActivated = False
        self.win.Focusable = False
        self.win.IsHitTestVisible = False
        self.win.Title = 'T3Lab Agent Cursors'
        self.canvas = Canvas()
        self.canvas.IsHitTestVisible = False
        self.win.Content = self.canvas
        self._own(self.win)
        self._hook(self.win, 'SourceInitialized',
                   lambda s, e: (_set_exstyle(self.win, _WS_EX_TRANSPARENT |
                                              _WS_EX_TOOLWINDOW | _WS_EX_NOACTIVATE),
                                 _hide_from_capture(self.win)))
        self._hook(self.win, 'Closed', lambda s, e: setattr(self, 'alive', False))

        self._theme = 'dark'                # set_theme() follows Revit
        self._pal = hud_palette('dark')
        self._paused = False        # Pause on the bar (agent_cursors.set_paused)
        self._folded = False        # the user folded the bar to one line
        self._hover = False
        self._drawer = False        # options panel (⚙) open, floating above the bar
        self._options_token = 0     # bumps on open: a stale fade-out never closes a new one
        self._hold = (None, 0.0)    # (view, folded) -> tallest bar height: the header stays put
        self._note = ''             # replaces the footer text (replay progress)
        self._failed = 0
        self._last_changes = []     # 'Mark: A-101 → A-102' of the last step
        self._view_dip = None       # active view (DIP) the bar sits in
        self._status_label = None

        self.hud = Window()
        self.hud.WindowStyle = _NO_STYLE(WindowStyle)
        self.hud.AllowsTransparency = True
        self.hud.Background = Brushes.Transparent
        self.hud.ResizeMode = ResizeMode.NoResize
        self.hud.ShowInTaskbar = False
        self.hud.ShowActivated = False
        self.hud.SizeToContent = SizeToContent.WidthAndHeight
        self.hud.Title = 'T3Lab Agent Cursors'
        self._own(self.hud)
        self._hook(self.hud, 'SourceInitialized',
                   lambda s, e: _set_exstyle(self.hud, _WS_EX_TOOLWINDOW | _WS_EX_NOACTIVATE))
        self._build_hud()

        from System import TimeSpan
        from System.Windows.Threading import DispatcherTimer
        self._timer = DispatcherTimer()
        self._timer.Interval = TimeSpan.FromSeconds(1)
        self._hook(self._timer, 'Tick', self._on_tick)
        self._replay_timer = DispatcherTimer()
        self._hook(self._replay_timer, 'Tick', self._on_replay_tick)
        self._pan_timer = DispatcherTimer()
        self._pan_timer.Interval = TimeSpan.FromMilliseconds(60)
        self._hook(self._pan_timer, 'Tick', self._on_pan_tick)
        if not owner_hwnd:
            # Own thread: no Win32 owner (a cross-thread owner ties input
            # queues to Revit's busy thread), so stay on top while Revit is
            # in front and hide while another app is.
            self.win.Topmost = self.hud.Topmost = True
            self._front_timer = DispatcherTimer()
            self._front_timer.Interval = TimeSpan.FromMilliseconds(400)
            self._hook(self._front_timer, 'Tick', self._on_front_tick)
            self._front_timer.Start()
        self._wanted = False        # overlay should be visible when Revit is in front
        self._front_ok = True       # nothing covers Revit's views (_on_front_tick)
        self._canvas_px = None      # screen px rect the canvas covers (_place)
        self._resting = False       # idle with Keep bar on: summary shown, nothing hidden

    # ── plumbing ──────────────────────────────────────────────────────────────

    def _hook(self, source, event, fn, transient=False):
        keep = self._transient if transient else self._handlers
        keep.append(fn)
        if transient and len(keep) > _MAX_TRANSIENT:
            del keep[:len(keep) - _MAX_TRANSIENT]
        handler = getattr(source, event)
        handler += fn
        setattr(source, event, handler)

    def _own(self, window):
        if not self._owner:
            return
        try:
            from System.Windows.Interop import WindowInteropHelper
            WindowInteropHelper(window).Owner = self._owner
        except Exception:
            pass

    @staticmethod
    def _brush(hex_color, alpha=255):
        from System.Windows.Media import SolidColorBrush, Color
        h = hex_color.lstrip('#')
        return SolidColorBrush(Color.FromArgb(alpha, int(h[0:2], 16),
                                              int(h[2:4], 16), int(h[4:6], 16)))

    def _dpi(self):
        """Screen px per DIP; read again by _place, since Revit can move to a
        monitor with another scaling."""
        if self._scale:
            return self._scale
        try:
            from System.Windows import PresentationSource
            from System.Windows.Interop import WindowInteropHelper
            # Not shown yet (Revit covered): create the handle so the scale
            # is real, not the 1.0 fallback.
            WindowInteropHelper(self.win).EnsureHandle()
            src = PresentationSource.FromVisual(self.win)
            self._scale = float(src.CompositionTarget.TransformToDevice.M11) or 1.0
        except Exception:
            return 1.0
        return self._scale

    def _local(self, box):
        """Screen px box -> canvas DIP (x0, y0, x1, y1)."""
        s = self._dpi()
        ox, oy = self._origin
        return ((box[0] - ox) / s, (box[1] - oy) / s, (box[2] - ox) / s, (box[3] - oy) / s)

    def _aim(self, item):
        """Canvas DIP point the cursor goes to on an element: its aim point,
        else the middle of its box."""
        aim = item.get('aim')
        b = self._local((aim[0], aim[1], aim[0], aim[1]) if aim else item['box'])
        return ((b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0)

    @staticmethod
    def _text(text, size=11, bold=True, color='#FFFFFF', glyph=False):
        from System.Windows import FontWeights
        from System.Windows.Controls import TextBlock
        from System.Windows.Media import FontFamily
        tb = TextBlock()
        tb.Text = text
        tb.FontFamily = FontFamily(ICON_FONTS if glyph else TEXT_FONTS)
        tb.FontSize = size
        tb.FontWeight = FontWeights.SemiBold if bold and not glyph else FontWeights.Normal
        tb.Foreground = _Overlay._brush(color)
        return tb

    @staticmethod
    def _pill(child, color, radius=4, alpha=255):
        from System.Windows import Thickness, CornerRadius
        from System.Windows.Controls import Border
        b = Border()
        b.Background = _Overlay._brush(color, alpha)
        b.CornerRadius = CornerRadius(radius)
        b.Padding = Thickness(6, 2, 6, 2)
        b.Child = child
        return b

    def _row(self, *children):
        from System.Windows import VerticalAlignment
        from System.Windows.Controls import StackPanel, Orientation
        row = StackPanel()
        row.Orientation = Orientation.Horizontal
        for child in children:
            child.VerticalAlignment = VerticalAlignment.Center
            row.Children.Add(child)
        return row

    def _glyph_label(self, glyph, label, color, size=10):
        from System.Windows import Thickness
        icon = self._text(glyph, size, color=color, glyph=True)
        icon.Margin = Thickness(0, 0, 4, 0)
        return self._row(icon, self._text(label, size, color=color))

    def _anim(self, frames, done=None, ease=False):
        """DoubleAnimationUsingKeyFrames from [(value, ms)]; ease = slow down
        into each frame instead of a straight line."""
        from System import TimeSpan
        from System.Windows.Media.Animation import (
            DoubleAnimationUsingKeyFrames, LinearDoubleKeyFrame, KeyTime)
        curve = None
        if ease:
            from System.Windows.Media.Animation import CubicEase, EasingMode
            curve = CubicEase()
            curve.EasingMode = EasingMode.EaseOut
        anim = DoubleAnimationUsingKeyFrames()
        for k, (value, ms) in enumerate(frames):
            at = KeyTime.FromTimeSpan(TimeSpan.FromMilliseconds(ms))
            if curve is not None and k:
                from System.Windows.Media.Animation import EasingDoubleKeyFrame
                anim.KeyFrames.Add(EasingDoubleKeyFrame(value, at, curve))
            else:
                anim.KeyFrames.Add(LinearDoubleKeyFrame(value, at))
        if done is not None:
            self._hook(anim, 'Completed', done, transient=True)
        return anim

    # Motion on the bar. It is decoration: Animation Off skips it and a failure
    # never costs the bar (_motion). The bar is rebuilt on every refresh, so
    # only what changed since the last draw moves (self._drawn, band_motion).

    def _motion(self, fn, *args):
        if self._reduce():
            return
        try:
            fn(*args)
        except Exception:
            pass

    def _loop(self, target, prop, frames):
        """An endless animation, remembered so a rebuild can stop it."""
        from System.Windows.Media.Animation import RepeatBehavior
        anim = self._anim(frames)
        anim.RepeatBehavior = RepeatBehavior.Forever
        target.BeginAnimation(prop, anim)
        self._loops.append((target, prop))

    def _stop_loops(self):
        for target, prop in self._loops:
            try:
                target.BeginAnimation(prop, None)
            except Exception:
                pass
        self._loops = []

    def _fade_in(self, element, ms=180):
        element.BeginAnimation(_opacity_property(), self._anim(((0.0, 0), (1.0, ms))))

    def _slide_in(self, element, dy=6.0, ms=240):
        """Fade in while moving `dy` px into place."""
        from System.Windows.Media import TranslateTransform
        tt = TranslateTransform()
        element.RenderTransform = tt
        tt.BeginAnimation(_translate_y(), self._anim(((dy, 0), (0.0, ms)), ease=True))
        self._fade_in(element, ms)

    def _pop(self, element, cx, cy, scale=1.45, ms=260):
        """Swell and settle: something on it just changed."""
        self._scale_anim(element, cx, cy, ((scale, 0), (1.0, ms)))

    def _shake(self, element):
        from System.Windows.Media import TranslateTransform
        tt = TranslateTransform()
        element.RenderTransform = tt
        tt.BeginAnimation(_translate_x(), self._anim(
            ((0.0, 0), (-6.0, 60), (6.0, 120), (-4.0, 180), (0.0, 240))))

    def _grow(self, element, start, end, ms=320):
        """Width from `start` to `end` (the element already has `end`)."""
        from System.Windows import FrameworkElement
        if abs(end - start) >= 1.0:
            element.BeginAnimation(FrameworkElement.WidthProperty,
                                   self._anim(((start, 0), (end, ms)), ease=True))

    def _breathe(self, element, low=0.45, ms=1400):
        self._loop(element, _opacity_property(), ((1.0, 0), (low, ms // 2), (1.0, ms)))

    def _pulse(self, element, delay_ms, hold_ms, done=None):
        """Fade in at delay, hold, fade out — one animation: a second
        BeginAnimation on Opacity would replace the first."""
        element.BeginAnimation(_opacity_property(), self._anim(
            ((0.0, delay_ms), (1.0, delay_ms + 180), (1.0, delay_ms + 180 + hold_ms),
             (0.0, delay_ms + 780 + hold_ms)), done))

    def _put(self, element, over=False):
        """Draw `element` in the current view's layer, under what is there or over it."""
        children = (self._into or self.canvas).Children
        if over:
            children.Add(element)
        else:
            children.Insert(0, element)

    def _remover(self, element):
        parent = self._into or self.canvas

        def remove(s, e):
            try:
                parent.Children.Remove(element)
            except Exception:
                pass
        return remove

    def _scale_anim(self, element, cx, cy, frames):
        """Scale `element` around its own (cx, cy)."""
        from System.Windows.Media import ScaleTransform
        st = ScaleTransform()
        st.CenterX, st.CenterY = cx, cy
        element.RenderTransform = st
        for prop in (ScaleTransform.ScaleXProperty, ScaleTransform.ScaleYProperty):
            st.BeginAnimation(prop, self._anim(frames))

    # ── HUD ───────────────────────────────────────────────────────────────────
    # One bar at the bottom of the view (owner, 2026-11-17 redesign):
    #   header   cursor-mark avatars · title · status pill · ⏸ ⚙ — ✕ (drag to move)
    #   drawer   options (⚙), the switches and what each icon means
    #   goal     goal + "Step k/n" + progress bar per agent with a plan
    #   bands    what runs now, one colour block per agent (band_rows), else the
    #            last step + before→after chips; a replay fills its block to k / n
    #   feed     last FEED_SIZE steps, FEED_SHOWN visible, the rest scroll: ✓ / ✕, how long ago
    #   agents   one row per agent with its counts, glyph + number (2+ agents, or idle)
    #   footer   "12 actions · 1 failed · 2 views" · Select · Replay · Agent Studio
    # Folded (— or idle COLLAPSE_S): one line, mouse over opens it again.

    def _c(self, key):
        return self._pal[key]

    def _build_hud(self):
        from System.Windows import Thickness, CornerRadius
        from System.Windows.Controls import Border, StackPanel
        self._bar = Border()
        self._bar.CornerRadius = CornerRadius(14)
        self._bar.Padding = Thickness(12, 10, 12, 10)
        col = StackPanel()
        self._bar.Child = col
        self._ask_panel = StackPanel()          # Allow / Deny cards (ask())
        col.Children.Add(self._ask_panel)
        self._full = StackPanel()
        col.Children.Add(self._full)
        self._compact = StackPanel()
        col.Children.Add(self._compact)
        self._files_panel = StackPanel()        # file -> agents working in it
        self._files_panel.Margin = Thickness(0, 6, 0, 0)
        self.hud.Content = self._bar
        self._hook(self.hud, 'MouseEnter', lambda s, e: self._set_hover(True))
        self._hook(self.hud, 'MouseLeave', lambda s, e: self._set_hover(False))
        self._build_options()
        self._apply_theme()

    def _build_options(self):
        """⚙ options float above the bar instead of opening inside it, so the
        bar never grows and its buttons stay where they are (owner, 2026-12-01)."""
        from System import TimeSpan
        from System.Windows import Thickness, CornerRadius
        from System.Windows.Controls import Border
        from System.Windows.Controls.Primitives import Popup, PlacementMode
        from System.Windows.Threading import DispatcherTimer
        self._options_holder = Border()
        self._options_holder.CornerRadius = CornerRadius(14)
        self._options_holder.Padding = Thickness(12, 4, 12, 10)
        self._options_pop = Popup()
        self._options_pop.AllowsTransparency = True
        self._options_pop.StaysOpen = True
        self._options_pop.Placement = PlacementMode.Top
        self._options_pop.PlacementTarget = self._bar
        self._options_pop.VerticalOffset = -6
        self._options_pop.Child = self._options_holder
        self._hook(self._options_holder, 'MouseEnter', lambda s, e: self._options_hover(True))
        self._hook(self._options_holder, 'MouseLeave', lambda s, e: self._options_hover(False))
        self._options_timer = DispatcherTimer()
        self._options_timer.Interval = TimeSpan.FromMilliseconds(OPTIONS_LINGER_MS)
        self._hook(self._options_timer, 'Tick', self._options_due)

    def _apply_theme(self):
        self._bar.Background = self._brush(self._c('bg'))
        self._bar.BorderBrush = self._brush(self._c('line'))
        self._bar.BorderThickness = _thickness(1)
        holder = getattr(self, '_options_holder', None)
        if holder is not None:
            holder.Background = self._brush(self._c('bg'))
            holder.BorderBrush = self._brush(self._c('line'))
            holder.BorderThickness = _thickness(1)

    def set_theme(self, theme):
        """Revit switched light / dark (agent_cursors._sync_theme)."""
        self._theme = 'light' if theme == 'light' else 'dark'
        self._pal = hud_palette(theme)
        self._apply_theme()
        if self.hud.IsVisible:
            self._refresh_hud()

    def set_paused(self, on):
        self._paused = bool(on)
        if self.hud.IsVisible:
            self._refresh_hud()

    def _set_hover(self, on):
        self._hover = on
        if on:
            self._last_hover = time.time()
        if self.hud.IsVisible:
            self._refresh_hud()

    # small parts

    def _mark(self, color, size=16):
        """The agent's cursor, small: its avatar on the bar."""
        from System.Windows.Controls import Canvas
        from System.Windows.Media import Geometry, ScaleTransform
        from System.Windows.Shapes import Path
        holder = Canvas()
        holder.Width = size * 0.8
        holder.Height = size
        arrow = Path()
        arrow.Data = Geometry.Parse(CURSOR_PATH)
        self._paint_pointer(arrow, color)
        arrow.RenderTransform = ScaleTransform(size / 15.0, size / 15.0)
        holder.Children.Add(arrow)
        return holder

    def _paint_pointer(self, arrow, color):
        arrow.Fill = self._brush(color)
        edge = pointer_edge(color, self._theme)
        arrow.Stroke = self._brush(edge) if edge else None
        arrow.StrokeThickness = 1.0 if edge else 0.0

    def _icon(self, glyph, size, color):
        """The T3 Space Solid icon of an MDL2 character; the character itself when T3 has none.
        Its own geometry: the bar's thread cannot use one another thread made."""
        try:
            from GUI import t3_code_ui
            from System.Windows.Media import Geometry, ScaleTransform
            from System.Windows.Shapes import Path
            data = t3_code_ui.glyph_data(T3_ICONS.get(glyph, glyph))
            if data:
                icon = Path()
                icon.Data = Geometry.Parse(data)
                icon.Fill = self._brush(color)
                icon.Width = icon.Height = 24
                icon.LayoutTransform = ScaleTransform(size / 24.0, size / 24.0)
                icon.Tag = glyph
                return icon
        except Exception:
            pass
        return self._text(glyph, size - 2, color=color, glyph=True)

    def _icon_label(self, glyph, label, color):
        from System.Windows import Thickness
        icon = self._icon(glyph, 14, color)
        icon.Margin = Thickness(0, 0, 6, 0)
        return self._row(icon, self._text(label, 12, color=color))

    def _icon_button(self, glyph, tip, action, active=False):
        from System.Windows import Thickness, CornerRadius, HorizontalAlignment, VerticalAlignment
        from System.Windows.Controls import Border
        from System.Windows.Input import Cursors
        icon = self._icon(glyph, 14, self._c('text2'))
        icon.HorizontalAlignment = HorizontalAlignment.Center
        icon.VerticalAlignment = VerticalAlignment.Center
        btn = Border()
        btn.Width = btn.Height = 24
        btn.CornerRadius = CornerRadius(12)
        btn.Background = self._brush(self._c('chip') if active else self._c('bg'), 255 if active else 1)
        btn.Child = icon
        btn.Margin = Thickness(2, 0, 0, 0)
        btn.Cursor = Cursors.Hand
        btn.ToolTip = tip
        self._hook(btn, 'MouseEnter', lambda s, e: setattr(btn, 'Background', self._brush(self._c('chip'))),
                   transient=True)
        self._hook(btn, 'MouseLeave', lambda s, e: setattr(btn, 'Background', self._brush(
            self._c('chip') if active else self._c('bg'), 255 if active else 1)), transient=True)

        def click(s, e):
            try:
                e.Handled = True
                action()
                self._refresh_hud()
            except Exception:
                pass
        self._hook(btn, 'MouseLeftButtonDown', _swallow, transient=True)
        self._hook(btn, 'MouseLeftButtonUp', click, transient=True)
        return btn

    def _button(self, glyph, label, tip, action, primary=False):
        """A text button on the bar; refreshes the bar after `action`."""
        from System.Windows import Thickness, CornerRadius, VerticalAlignment
        from System.Windows.Controls import Border
        from System.Windows.Input import Cursors
        fg = self._c('on_accent') if primary else self._c('text')
        btn = Border()
        # T3.Button.Primary / Secondary: a 30 px pill, ink or an outline
        btn.Height = 30
        btn.CornerRadius = CornerRadius(15)
        btn.Padding = Thickness(10, 0, 12, 0)
        btn.BorderThickness = Thickness(1)
        btn.BorderBrush = self._brush(self._c('accent' if primary else 'edge'))
        btn.Background = self._brush(self._c('accent' if primary else 'bg'))
        btn.Child = self._icon_label(glyph, label, fg)
        btn.Child.VerticalAlignment = VerticalAlignment.Center
        btn.Margin = Thickness(6, 0, 0, 0)
        btn.Cursor = Cursors.Hand
        btn.ToolTip = tip
        if not primary:
            self._hook(btn, 'MouseEnter', lambda s, e: setattr(btn, 'Background', self._brush(self._c('chip'))),
                       transient=True)
            self._hook(btn, 'MouseLeave', lambda s, e: setattr(btn, 'Background', self._brush(self._c('bg'))),
                       transient=True)

        def click(s, e):
            try:
                e.Handled = True
                action()
                self._refresh_hud()
            except Exception:
                pass
        self._hook(btn, 'MouseLeftButtonDown', _swallow, transient=True)
        self._hook(btn, 'MouseLeftButtonUp', click, transient=True)
        return btn

    def _status_pill(self, state, seconds=None):
        from System.Windows import Thickness, CornerRadius
        from System.Windows.Controls import Border
        from System.Windows.Shapes import Ellipse
        color = self._c(STATES[state][1])
        dot = Ellipse()
        dot.Width = dot.Height = 7
        dot.Fill = self._brush(color)
        dot.Margin = Thickness(0, 0, 6, 0)
        pill = Border()
        pill.CornerRadius = CornerRadius(10)
        pill.Padding = Thickness(7, 1, 9, 2)
        pill.Background = self._brush(color, 40)
        label = self._text(status_text(state, seconds), 12, bold=False, color=color)
        self._status_label = label if state == 'working' else None
        if state in ('working', 'waiting'):
            self._motion(self._breathe, dot, 0.3, 1100)
        pill.Child = self._row(dot, label)
        pill.Margin = Thickness(8, 0, 0, 0)
        return pill

    def _switch(self, on, flip):
        from System.Windows import Thickness, CornerRadius, HorizontalAlignment
        from System.Windows.Controls import Border
        from System.Windows.Input import Cursors
        from System.Windows.Shapes import Ellipse
        knob = Ellipse()
        knob.Width = knob.Height = 14
        knob.Fill = self._brush('#FFFFFF')
        knob.HorizontalAlignment = HorizontalAlignment.Right if on else HorizontalAlignment.Left
        track = Border()
        track.Width, track.Height = 32, 18
        track.CornerRadius = CornerRadius(9)
        track.Padding = Thickness(2)
        track.Background = self._brush(self._c('toggle') if on else self._c('track'))
        track.Child = knob
        if flip is not None:
            track.Cursor = Cursors.Hand
            self._hook(track, 'MouseLeftButtonUp', flip, transient=True)
        return track

    def _line_row(self, left, right=None, margin_top=0):
        """Grid: `left` stretches, `right` hugs the right edge."""
        from System.Windows import Thickness, GridLength, GridUnitType, VerticalAlignment
        from System.Windows.Controls import Grid, ColumnDefinition
        grid = Grid()
        for width in (GridLength(1, GridUnitType.Star), GridLength.Auto):
            cd = ColumnDefinition()
            cd.Width = width
            grid.ColumnDefinitions.Add(cd)
        left.VerticalAlignment = VerticalAlignment.Center
        grid.Children.Add(left)
        if right is not None:
            right.VerticalAlignment = VerticalAlignment.Center
            Grid.SetColumn(right, 1)
            grid.Children.Add(right)
        grid.Margin = Thickness(0, margin_top, 0, 0)
        return grid

    def _scroller(self, content, max_height, key):
        """`content` in a vertical scroller of at most `max_height` px that keeps the
        offset the person scrolled to (self._scroll[key]) across HUD rebuilds."""
        from System.Windows.Controls import ScrollViewer, ScrollBarVisibility
        sv = ScrollViewer()
        sv.MaxHeight = max_height
        sv.VerticalScrollBarVisibility = ScrollBarVisibility.Auto
        sv.HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled
        sv.Content = content

        def changed(s, e, key=key):
            # Only the person's scrolling counts; a rebuild's layout pass reports
            # extent / viewport changes and would reset the offset to 0.
            if e.ExtentHeightChange == 0 and e.ViewportHeightChange == 0:
                self._scroll[key] = e.VerticalOffset
        self._hook(sv, 'ScrollChanged', changed, transient=True)
        if self._scroll.get(key):
            sv.ScrollToVerticalOffset(self._scroll[key])
        return sv

    def _tone(self, action):
        """The action's colour as this bar draws it (agent_cursors.bar_tone)."""
        return bar_tone(action_style(action)[2], self._theme)

    def _counts_row(self, counts):
        """An agent's counts: glyph + number per action."""
        from System.Windows import Thickness
        parts = []
        for action, n in count_items(counts):
            label, glyph, _color = action_style(action)
            icon = self._icon(glyph, 14, self._tone(action))
            icon.Margin = Thickness(6, 0, 3, 0)
            icon.ToolTip = u'{} {}'.format(label, n)
            parts.append(icon)
            parts.append(self._text('{}'.format(n), 11, color=self._c('muted')))
        return self._row(*parts)

    # the bar

    def _state(self):
        # A run of calls stays "Working" in the gaps between them.
        recent = [st['t'] for st in self._feed[:1] if not st.get('kind')]
        quiet = time.time() - recent[0] if recent else None
        busy = self._working or bool(quiet is not None and quiet < BUSY_GAP_S)
        # Then, until the agents count as idle: the agent's model is deciding (P4).
        thinking = (quiet is not None and quiet < IDLE_HIDE_S and self._summary is None
                    and self._replay is None)
        return hud_state(busy, self._waiting, self._asks, self._paused, thinking)

    def _refresh_hud(self):
        from System.Windows import Visibility
        state = self._state()
        self._drawn['state'] = state
        self._drawn['ago'] = self._ago_texts()
        idle_s = time.time() - self._last if state == 'idle' else 0
        folded = should_collapse(self._folded, idle_s, self._hover, self._asks)
        if folded and self._drawer:
            self._close_options(fade=False, refresh=False)
        self._full.Visibility = Visibility.Collapsed if folded else Visibility.Visible
        self._compact.Visibility = Visibility.Visible if folded else Visibility.Collapsed
        self._ask_panel.Visibility = (Visibility.Collapsed if folded else Visibility.Visible)
        self._stop_loops()
        if folded:
            self._fill_compact(state)
        else:
            self._fill_full(state)
        if self._drawn.get('folded') != folded:     # opened, folded or first shown
            self._drawn['folded'] = folded
            self._motion(self._fade_in, self._compact if folded else self._full)
        self._place_hud()

    def _seconds(self):
        if not self._working:
            return None
        return time.time() - min(started for started, _c in self._working.values())

    def _agents(self):
        return sorted(set(self._counts) | set(self._goals) | set(self._plans) |
                      set(self._working))

    def _fill_compact(self, state):
        from System.Windows import Thickness
        from System.Windows.Input import Cursors
        from System.Windows.Shapes import Ellipse
        self._compact.Children.Clear()
        agents = self._agents()
        parts = []
        for agent in agents[:3]:
            mark = self._mark(agent_style(agent)[1], 14)
            mark.Margin = Thickness(0, 0, 4, 0)
            parts.append(mark)
        dot = Ellipse()
        dot.Width = dot.Height = 7
        dot.Fill = self._brush(self._c(STATES[state][1]))
        dot.Margin = Thickness(4, 0, 8, 0)
        if state in ('working', 'waiting'):
            self._motion(self._breathe, dot, 0.3, 1100)
        parts.append(dot)
        caption, progress = self._now_caption()
        if self._asks:
            item = self._asks[0]
            caption = u'{} waits for your OK'.format(agent_style(item['agent'])[0])
        text = self._text(compact_line(caption or status_text(state), progress), 13, bold=False,
                          color=self._c('text'))
        parts.append(text)
        if self._asks:
            item = self._asks[0]
            parts.append(self._button(u'', 'Allow', 'Run it',
                                      lambda rid=item['rid']: self._answer(rid, True), primary=True))
            parts.append(self._button(u'', 'Deny', 'Do not run it',
                                      lambda rid=item['rid']: self._answer(rid, False)))
        expand = self._icon_button(u'', 'Open the bar', self._unfold)
        expand.Margin = Thickness(8, 0, 0, 0)
        parts.append(expand)
        row = self._row(*parts)
        row.Cursor = Cursors.SizeAll
        self._hook(row, 'MouseLeftButtonDown', self._drag, transient=True)
        self._compact.Children.Add(row)

    def _unfold(self):
        self._folded = False
        self._last = time.time()

    def _toggle_fold(self):
        self._folded = not self._folded
        if not self._folded:
            self._last = time.time()

    def _now_caption(self):
        """(caption, plan progress) for the one-line bar: the newest running
        call, else the step a replay shows, else the last step."""
        progress = None
        for agent in self._agents():
            progress = plan_progress(self._plans.get(agent))
            if progress:
                break
        if self._working:
            key = max(self._working, key=lambda k: self._working[k][0])
            return self._working[key][1], progress
        rows = self._bands()[0]
        if not rows:
            return '', progress
        if rows[0]['state'] == 'replay':
            return u'{} \u00b7 {}'.format(rows[0]['note'], rows[0]['caption']), progress
        return rows[0]['caption'], progress

    def _last_step(self):
        for step in self._feed:
            if not step.get('kind'):
                return step
        return None

    def _bands(self):
        """(rows, agents left out, the feed step a band already shows) for
        band_rows. An agent with an Allow / Deny card gets no band: the card
        says it."""
        asked = set(item['agent'] for item in self._asks)
        working = [(agent, self._acting.get(agent), work[1])
                   for agent, work in self._working.items() if agent not in self._waiting]
        waiting = [(agent, self._acting.get(agent), caption)
                   for agent, caption in self._waiting.items() if agent not in asked]
        last, replay = self._last_step(), None
        if self._replay is not None and self._replay_step is not None:
            last, replay = self._replay_step, (self._replay[1], len(self._replay[0]))
        rows, more = band_rows(working, waiting, last, replay)
        on_band = last if rows and rows[0]['state'] == 'done' else None
        return rows, more, on_band

    def _fill_full(self, state):
        from System.Windows import Thickness
        from System.Windows.Controls import StackPanel
        full = self._full
        full.Children.Clear()
        full.Width = BAR_W
        agents = self._agents()
        drawn = self._drawn
        drawn['plan_now'] = {}

        # header
        left = []
        for agent in agents[:4]:
            mark = self._mark(agent_style(agent)[1], 16)
            mark.Margin = Thickness(0, 0, 4, 0)
            mark.ToolTip = agent_title(agent)
            left.append(mark)
        title = (agent_title(agents[0]) if len(agents) == 1 else
                 '{} agents'.format(len(agents)) if agents else 'Agent Cursors')
        name = self._text(title, 15, color=self._c('text'))
        name.Margin = Thickness(4, 0, 0, 0)
        left.append(name)
        left.append(self._status_pill(state, self._seconds()))
        buttons = self._row(
            self._icon_button(u'' if self._paused else u'',
                              'Resume: let the agents change the model again' if self._paused else
                              'Pause: hold model changes (read-only tools still run)',
                              self._toggle_pause, active=self._paused),
            self._icon_button(u'', 'Options', self._toggle_drawer, active=self._drawer),
            self._icon_button(u'', 'Fold to one line (mouse over opens it)',
                              self._toggle_fold),
            self._icon_button(u'', 'Turn agent cursors off (Settings > Agent Cursors '
                              'turns them back on)', lambda: set_enabled(False)))
        head = self._line_row(self._row(*left), buttons)
        head.Background = self._brush(self._c('bg'), 1)     # hit-testable: drag to move
        head.ToolTip = 'Drag to move the bar · double-click to put it back'
        self._hook(head, 'MouseLeftButtonDown', self._drag, transient=True)
        full.Children.Add(head)

        # goal + progress, per agent with a goal or a plan
        for agent in agents:
            goal = self._goals.get(agent, '')
            progress = plan_progress(self._plans.get(agent))
            if not goal and not progress:
                continue
            label = goal or 'Plan'
            if len(agents) > 1:
                label = u'{} · {}'.format(agent_style(agent)[0], label)
            right = None
            parts = []
            if progress:
                parts.append(u'Step {}/{}'.format(min(progress[0] + 1, progress[1]),
                                                  progress[1]))
            ago = self._drawn.get('ago', {}).get(agent)
            if ago:
                parts.append(ago)               # P7: "last step 7 s ago"
            if parts:
                right = self._text(u' \u00b7 '.join(parts), 12, bold=False,
                                   color=self._c('text2'))
            line = self._text(u'Goal · ' + short_text(label, 52), 12, bold=False,
                              color=self._c('text2'))
            full.Children.Add(self._line_row(line, right, 10))
            if progress:
                full.Children.Add(self._progress_bar(progress, agent))

        # bands: what runs now, one colour block per agent, else the last step
        rows, more, on_band = self._bands()
        motions, drawn['bands'] = band_motion(rows, drawn.get('bands') or {})
        fill_from = drawn.get('fill', 0.0)
        drawn['fill'] = 0.0
        for k, row in enumerate(rows):
            try:
                band = self._action_band(row, len(agents) > 1, 4 if k else 10, motions[k],
                                         fill_from)
            except Exception:       # one block must never cost the feed and the footer
                band = self._text(row['caption'], 13, color=self._c('text'))
                band.Margin = Thickness(0, 10, 0, 0)
            if row['state'] == 'done' and on_band:
                self._goes_to(band, on_band.get('goto'))
            full.Children.Add(band)
        if more:
            extra = self._text(u'+{} more'.format(more), 11, bold=False,
                               color=self._c('muted'))
            extra.Margin = Thickness(BAND_PAD, 3, 0, 0)
            full.Children.Add(extra)

        # calls that wait for Revit's one slot (core/conductor.py)
        drawn['queue'] = self._queue()
        self._queue_label = None
        if drawn['queue']:
            self._queue_label = self._text(drawn['queue'], 12, bold=False, color=self._c('text2'))
            self._queue_label.Margin = Thickness(BAND_PAD, 4, 0, 0)
            self._queue_label.ToolTip = 'Revit runs one call at a time; these start next'
            full.Children.Add(self._queue_label)

        # feed (without the step a band already shows)
        shown = [s for s in self._feed
                 if s.get('kind') != 'goal' and s is not on_band]
        top = (shown[0].get('t'), shown[0]['caption']) if shown else None
        if shown:
            feed = StackPanel()
            for k, step in enumerate(shown):
                row = self._feed_row(step, len(agents) > 1)
                if k == 0 and top != drawn.get('feed'):     # it drops in from the band
                    self._motion(self._slide_in, row, -6.0)
                feed.Children.Add(row)
            if len(shown) > FEED_SHOWN:
                if top != drawn.get('feed') and self._scroll.get('feed'):
                    # A new step on top: the rows the person scrolled back to stay in view.
                    self._scroll['feed'] += FEED_ROW_H
                feed = self._scroller(feed, FEED_SHOWN * FEED_ROW_H, 'feed')
            feed.Margin = Thickness(0, 6, 0, 0)
            full.Children.Add(feed)
        drawn['feed'] = top

        # agents with their counts (several agents, or a summary when idle)
        if len(agents) > 1 or (state == 'idle' and self._counts):
            for agent in agents:
                tag, color = agent_style(agent)
                mark = self._mark(color, 14)
                mark.Margin = Thickness(0, 0, 8, 0)
                name = self._row(mark, self._text(tag, 13, bold=False, color=self._c('text')))
                self._goes_to(name, next((st['goto'] for st in self._feed if st.get('goto')
                                          and st['agent'] == agent), None))
                if len(agents) > 1 and self._model():
                    off = agent in self._hidden
                    eye = self._icon_button(
                        u'\uE7B3', 'Show its cursor on the next call' if off else
                        'Hide its cursor on the model; its steps stay on the bar',
                        lambda agent=agent: self._toggle_agent(agent))
                    eye.Opacity = 0.45 if off else 1.0
                    name = self._row(name, eye)
                row = self._line_row(name,
                                     self._counts_row(self._counts.get(agent, {})), 6)
                full.Children.Add(row)

        drawn['plan'] = drawn.pop('plan_now')

        # files (2+ files / shared / background)
        self._refresh_files()
        full.Children.Add(self._files_panel)

        # footer
        from System.Windows import TextTrimming
        from System.Windows.Controls import Border
        rule = Border()
        rule.Height = 1
        rule.Background = self._brush(self._c('line'))
        rule.Margin = Thickness(0, 10, 0, 8)
        full.Children.Add(rule)
        note = self._note if self._note else footer_text(self._actions, self._failed,
                                                         len(self._views))
        if self._views and not self._note:
            names = [v[1] for v in self._views[-3:]]
            note_tip = u'Views: ' + u' · '.join(names)
        else:
            note_tip = None
        foot_text = self._text(note, 12, bold=False, color=self._c('muted'))
        foot_text.TextTrimming = TextTrimming.CharacterEllipsis      # never under the buttons
        if note_tip:
            foot_text.ToolTip = note_tip
        parts = [
            self._button(u'', 'Select',
                         'Select every element the agents changed (no model change)',
                         self._select_touched),
            self._button(u'', 'Replay', 'Replay the last {} steps'.format(REPLAY_SIZE),
                         self._replay_clicked)]
        if self._option('studio'):
            parts.append(self._button(u'\uE774', 'Agent Studio', OPTION_LABELS['studio'][1],
                                      lambda: self._host('studio')))
        actions = self._row(*parts)
        full.Children.Add(self._line_row(foot_text, actions))

    def _progress_bar(self, progress, agent=''):
        from System.Windows import Thickness, CornerRadius, HorizontalAlignment
        from System.Windows.Controls import Border
        done, total = progress
        track = Border()
        track.Height = 4
        track.CornerRadius = CornerRadius(2)
        track.Background = self._brush(self._c('track'))
        track.Margin = Thickness(0, 4, 0, 0)
        fill = Border()
        fill.Height = 4
        fill.CornerRadius = CornerRadius(2)
        fill.Background = self._brush(self._c('accent'))
        fill.HorizontalAlignment = HorizontalAlignment.Left
        fill.Width = fill_width(done, total, BAR_W, 4.0)
        self._motion(self._grow, fill, (self._drawn.get('plan') or {}).get(agent, 0.0), fill.Width)
        self._drawn.setdefault('plan_now', {})[agent] = fill.Width
        track.Child = fill
        return track

    def _action_band(self, row, with_agent, margin_top=10, motion=None, fill_from=0.0):
        """One band_rows row as a block of its action's colour (band_style):
        a wash of the colour with its glyph, caption in the bar's
        own text colour, the action's name on the right. Running: a soft
        block crosses it and the glyph breathes; replay: it fills to k / n
        from `fill_from`. motion (band_motion): the band slides in, its glyph
        pops, or it shakes."""
        from System.Windows import (Thickness, CornerRadius, TextWrapping, GridLength,
                                    GridUnitType, HorizontalAlignment, VerticalAlignment)
        from System.Windows.Controls import Border, Grid, ColumnDefinition, StackPanel
        label, glyph, color = band_style(row['action'], self._theme, row['state'], row['failed'])
        wash = band_wash(self._theme)
        band = Border()
        band.CornerRadius = CornerRadius(10)
        band.Background = self._brush(color, wash)
        band.ClipToBounds = True
        band.Margin = Thickness(0, margin_top, 0, 0)
        layers = Grid()
        band.Child = layers
        if row['progress']:
            done, total = row['progress']
            fill = Border()
            fill.HorizontalAlignment = HorizontalAlignment.Left
            fill.Width = fill_width(done, total, BAR_W)
            fill.CornerRadius = CornerRadius(10) if done >= total else CornerRadius(10, 0, 0, 10)
            fill.Background = self._brush(color, wash)
            self._motion(self._grow, fill, fill_from, fill.Width)
            self._drawn['fill'] = fill.Width
            layers.Children.Add(fill)
        elif row['state'] == 'running':
            self._motion(self._sweep, layers, color, wash)
        body = StackPanel()
        body.Margin = Thickness(BAND_PAD, 8, BAND_PAD, 8)
        layers.Children.Add(body)
        head = Grid()
        for width in (GridLength.Auto, GridLength(1, GridUnitType.Star), GridLength.Auto):
            cd = ColumnDefinition()
            cd.Width = width
            head.ColumnDefinitions.Add(cd)
        lead = []
        if with_agent and row['agent']:
            mark = self._mark(agent_style(row['agent'])[1], 13)
            mark.Margin = Thickness(0, 0, 6, 0)
            mark.ToolTip = agent_style(row['agent'])[0]
            lead.append(mark)
        icon = self._icon(glyph, 16, color)
        if row['state'] in ('running', 'waiting'):
            self._motion(self._breathe, icon)
        icon.Margin = Thickness(0, 0, 8, 0)
        lead.append(icon)
        left = self._row(*lead)
        left.VerticalAlignment = VerticalAlignment.Top
        left.Margin = Thickness(0, 2, 0, 0)
        head.Children.Add(left)
        text = self._text(row['caption'], 13, color=self._c('text'))
        text.TextWrapping = TextWrapping.Wrap
        Grid.SetColumn(text, 1)
        head.Children.Add(text)
        note = self._text(row['note'], 11, bold=False, color=self._c('text2'))
        note.Margin = Thickness(10, 1, 0, 0)
        note.VerticalAlignment = VerticalAlignment.Top
        Grid.SetColumn(note, 2)
        head.Children.Add(note)
        body.Children.Add(head)
        if row['state'] in ('done', 'replay') and self._last_changes:
            from System.Windows.Controls import WrapPanel
            from System.Windows.Media import FontFamily
            chips = WrapPanel()
            chips.Margin = Thickness(0, 4, 0, 0)
            for change in self._last_changes[:3]:
                chip = self._pill(self._text(short_text(change, 40), 11, bold=False,
                                             color=self._c('text')), self._c('chip'))
                chip.Child.FontFamily = FontFamily('Consolas')
                chip.Margin = Thickness(0, 0, 6, 2)
                chips.Children.Add(chip)
            body.Children.Add(chips)
        if motion == 'enter':
            self._motion(self._slide_in, band)
        elif motion == 'shake':
            self._motion(self._shake, band)
        elif motion == 'pop':
            self._motion(self._pop, icon, 6.0, 6.0)
        return band

    def _sweep(self, layers, color, wash):
        """A soft block of the band's colour that crosses it while the call
        runs; one pass takes 1.4 s at Normal."""
        from System.Windows import HorizontalAlignment, Point
        from System.Windows.Controls import Border
        from System.Windows.Media import (TranslateTransform, LinearGradientBrush, GradientStop,
                                          Color)
        block = Border()
        block.Width = SWEEP_W
        block.HorizontalAlignment = HorizontalAlignment.Left
        block.IsHitTestVisible = False
        try:
            h = color.lstrip('#')
            r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
            soft = LinearGradientBrush()
            soft.StartPoint, soft.EndPoint = Point(0.0, 0.5), Point(1.0, 0.5)
            for alpha, offset in ((0, 0.0), (min(255, wash * 2), 0.5), (0, 1.0)):
                soft.GradientStops.Add(GradientStop(Color.FromArgb(alpha, r, g, b), offset))
            block.Background = soft
        except Exception:
            block.Background = self._brush(color, wash)     # a plain block still reads
        tt = TranslateTransform()
        tt.X = -SWEEP_W
        block.RenderTransform = tt
        layers.Children.Add(block)
        self._loop(tt, _translate_x(), ((-SWEEP_W, 0), (BAR_W, int(1400 * speed_factor()))))

    def _feed_row(self, step, with_agent):
        """✓ / ✕ / ⚠ · [agent] caption · how long ago; lines up under the band's glyph."""
        from System.Windows import Thickness
        if step.get('kind') in ('warn', 'note'):
            glyph, tint = u'', self._c('warn')
        elif step['failed']:
            glyph, tint = u'', self._c('bad')
        else:
            glyph, tint = u'', self._c('ok')
        icon = self._icon(glyph, 14, tint)
        icon.Margin = Thickness(BAND_PAD, 0, 8, 0)
        if not step.get('kind'):
            icon.ToolTip = action_style(step.get('action'))[0]
        parts = [icon]
        if with_agent:
            mark = self._mark(agent_style(step['agent'])[1], 12)
            mark.Margin = Thickness(0, 0, 6, 0)
            parts.append(mark)
        parts.append(self._text(short_text(step['caption'], 50), 12, bold=False,
                                color=self._c('text2')))
        ago = self._text(ago_text(time.time() - step.get('t', time.time())), 11, bold=False,
                         color=self._c('faint'))
        row = self._line_row(self._row(*parts), ago, 3)
        row.ToolTip = step.get('tool') or ''
        self._goes_to(row, step.get('goto'))
        return row

    def _goes_to(self, element, target):
        """A click zooms to the elements of that step (agent_cursors.go_to)."""
        if not target:
            return
        from System.Windows.Input import Cursors
        element.Cursor = Cursors.Hand
        element.ToolTip = u'Click to go to it in the model'
        if element.Background is None:
            element.Background = self._brush(self._c('bg'), 1)      # hit-testable
        self._hook(element, 'MouseLeftButtonUp', lambda s, e: self._host('goto', target),
                   transient=True)

    def _options_drawer(self):
        """⚙: the options as switches, the same as in Settings, and what each icon means."""
        from System.Windows import Thickness, CornerRadius
        from System.Windows.Controls import Border, StackPanel
        box = Border()
        box.Background = self._brush(self._c('card'))
        box.CornerRadius = CornerRadius(10)
        box.Padding = Thickness(10, 4, 10, 8)
        box.Margin = Thickness(0, 6, 0, 0)
        col = StackPanel()
        box.Child = col
        opts = options()
        for name, _key, _default in OPTIONS:
            label, tip = OPTION_LABELS[name][:2]

            def flip(s, e, name=name):
                try:
                    set_option(name, not options()[name])
                    self._fill_options()
                    self._refresh_hud()
                    self._sync_bar()
                except Exception:
                    pass
            text = self._text(label, 13, bold=False, color=self._c('text'))
            text.ToolTip = tip
            live = usable(name, opts)
            line = self._line_row(text, self._switch(opts[name], flip if live else None), 3)
            line.Opacity = 1.0 if live else 0.45
            if name in NEEDS:
                text.Margin = Thickness(16, 0, 0, 0)
            col.Children.Add(line)
        head = self._text('ACTIONS', 11, bold=False, color=self._c('faint'))
        head.Margin = Thickness(0, 6, 0, 2)
        col.Children.Add(head)
        col.Children.Add(self._legend())
        return box

    def _legend(self):
        """What each action's icon and colour mean: icon + name, no swatch
        (owner, 2026-11-19)."""
        from System.Windows import Thickness
        from System.Windows.Controls import WrapPanel
        wrap = WrapPanel()
        for key, label, glyph, _color in ACTIONS:
            icon = self._icon(glyph, 14, self._tone(key))
            icon.Margin = Thickness(0, 0, 4, 0)
            item = self._row(icon, self._text(label, 12, bold=False, color=self._c('text2')))
            item.Margin = Thickness(0, 2, 12, 0)
            wrap.Children.Add(item)
        return wrap

    def _toggle_drawer(self):
        if self._drawer:
            self._close_options()
        else:
            self._open_options()

    def _fill_options(self):
        holder = self._options_holder
        holder.Child = self._options_drawer()
        width = self._bar.ActualWidth
        if isinstance(width, (int, float)) and width > 0:
            holder.Width = width            # the bar's width, left edges aligned

    def _open_options(self):
        """Show the panel; it fades out OPTIONS_LINGER_MS later unless the mouse
        is on it, and that long after the mouse leaves it."""
        self._options_token += 1
        self._fill_options()
        self._options_holder.BeginAnimation(_opacity_property(), None)
        self._options_holder.Opacity = 1.0
        self._options_pop.IsOpen = True
        self._drawer = True
        self._options_timer.Stop()
        self._options_timer.Start()

    def _options_hover(self, on):
        if not self._drawer:
            return
        self._options_timer.Stop()
        if on:
            self._options_token += 1        # cancels a fade under way
            self._options_holder.BeginAnimation(_opacity_property(), None)
            self._options_holder.Opacity = 1.0
        else:
            self._options_timer.Start()

    def _options_due(self, sender=None, e=None):
        self._options_timer.Stop()
        if self._options_holder.IsMouseOver is True:
            return                          # MouseLeave starts the wait again
        self._close_options()

    def _close_options(self, fade=True, refresh=True):
        self._options_timer.Stop()
        if not self._drawer:
            return
        self._options_token += 1
        token = self._options_token

        def closed(s=None, e=None):
            if token != self._options_token:
                return                      # opened or hovered again meanwhile
            self._options_pop.IsOpen = False
            self._drawer = False
            if refresh and self.hud.IsVisible:
                self._refresh_hud()         # ⚙ no longer highlighted
        if not fade or self._reduce():
            closed()
            return
        try:
            self._options_holder.BeginAnimation(_opacity_property(), self._anim(
                ((1.0, 0), (0.0, OPTIONS_FADE_MS)), closed))
        except Exception:
            closed()

    def _toggle_pause(self):
        fn = (self.host.callbacks if self.host is not None else {}).get('pause')
        if fn is not None:
            fn(not self._paused)        # agent_cursors.set_paused -> set_paused() here
        else:
            self._paused = not self._paused

    # position: bottom centre of the active view, moved by the user's drag

    def _place_hud(self):
        if self._view_dip is None or not self.hud.IsVisible:
            return
        self.hud.UpdateLayout()
        try:
            offset = hud_offset()
        except Exception:
            offset = (0.0, 0.0)
        self.hud.Left, self.hud.Top = hud_place(self._view_dip, self._held_size(), offset)

    def _held_size(self):
        """(width, height) to place the bar by: the tallest it has been for this
        view and fold state, so a shorter feed leaves the header where it was
        instead of making the bar jump down and up (owner, 2026-12-01)."""
        w, h = self.hud.ActualWidth or 420, self.hud.ActualHeight or 120
        key = (tuple(self._view_dip or ()), bool(self._drawn.get('folded')))
        held = self._hold[1] if self._hold[0] == key else 0.0
        self._hold = (key, max(held, h))
        return w, self._hold[1]

    def _drag(self, sender, e):
        try:
            if e.ClickCount == 2:
                set_hud_offset(0, 0)
                self._place_hud()
                return
            self.hud.DragMove()
            if self._view_dip is None:
                return
            home = hud_place(self._view_dip, self._held_size(), (0.0, 0.0))
            set_hud_offset(self.hud.Left - home[0], self.hud.Top - home[1])
        except Exception:
            pass

    def held(self, agent, caption):
        """A change refused while paused (agent_cursors.paused_refusal)."""
        self._feed.insert(0, {'agent': agent, 'action': 'modify', 'tool': '', 'failed': True,
                              'kind': 'warn', 't': time.time(),
                              'caption': u'Held while paused: {}'.format(caption)})
        del self._feed[FEED_SIZE:]
        self._last = time.time()
        if self.hud.IsVisible:
            self._refresh_hud()

    def _refresh_files(self):
        """One row per file: name, (background), a chip per agent with its
        call count (dim once it has been quiet), 'shared' when two are in it."""
        from System.Windows import Thickness
        from System.Windows.Controls import StackPanel
        self._files_panel.Children.Clear()
        rows = []
        # One agent in the active file is the normal case: nothing to say.
        if len(self._files) < 2 and not any(
                f['shared'] or f['background'] or len(f['agents']) > 1 for f in self._files):
            return
        for item in self._files:
            parts = [self._icon_label(u'\uE8A5', item['document'], self._c('text'))]
            if item['background']:
                note = self._text(u'  background', 11, bold=False, color=self._c('muted'))
                note.ToolTip = 'Open in Revit but not the active document'
                parts.append(note)
            for agent, calls, active in item['agents']:
                tag, color = agent_style(agent)
                chip = self._pill(self._text(u'{} {}'.format(tag, calls), 11), color, radius=4,
                                  alpha=255 if active else 110)
                chip.Margin = Thickness(6, 0, 0, 0)
                chip.ToolTip = u'{}: {} call{} in this file{}'.format(
                    tag, calls, '' if calls == 1 else 's', '' if active else ' (quiet now)')
                parts.append(chip)
            if item['shared']:
                shared = self._pill(self._text('shared', 11, color=self._c('warn')), self._c('warn'), alpha=40)
                shared.Margin = Thickness(6, 0, 0, 0)
                shared.ToolTip = 'Two or more agents are working in this file right now'
                parts.append(shared)
            row = self._row(*parts)
            row.Margin = Thickness(0, 1, 0, 1)
            rows.append(row)
        if len(rows) <= FILES_SHOWN:
            for row in rows:
                self._files_panel.Children.Add(row)
            return
        head = self._text(u'{} files · scroll for more'.format(len(rows)), 11, bold=False,
                          color=self._c('muted'))
        head.Margin = Thickness(0, 0, 0, 2)
        self._files_panel.Children.Add(head)
        inner = StackPanel()
        for row in rows:
            inner.Children.Add(row)
        self._files_panel.Children.Add(self._scroller(inner, FILES_SHOWN * FILE_ROW_H, 'files'))

    def files(self, rows):
        """agent_cursors.notify: who is working in which file."""
        self._files = list(rows or ())
        if self.hud.IsVisible:
            self._refresh_files()

    def notice(self, text):
        self._feed.insert(0, {'agent': '', 'action': 'read', 'tool': '', 'failed': False,
                              'kind': 'note', 't': time.time(), 'caption': text})
        del self._feed[FEED_SIZE:]
        if self.hud.IsVisible:
            self._refresh_hud()

    # ── cursors ──────────────────────────────────────────────────────────────

    def _cursor(self, agent, action=None, style=None, at=None):
        """Minimal cursor (owner, 2026-11-17): a bare pointer tip in the
        agent's colour and one tag, "Claude · Wall 3450 × 200". One per
        agent: the action only changes the icon at the head of the tag (two
        cursors of one agent sat on top of each other, 2026-11-17).
        style = (tag, colour) for a crew cursor; at = where it starts."""
        cur = self._cursors.get(agent)
        if cur is not None:
            color = (style or agent_style(agent))[1]
            if color != cur['color']:           # picked meanwhile (Settings, Agent Studio)
                cur['color'] = color
                self._paint_pointer(cur['arrow'], color)
            if action:
                self._accent(cur, action)
            return cur
        from System.Windows import Thickness, CornerRadius, Visibility
        from System.Windows.Controls import Canvas, Border
        from System.Windows.Media import TranslateTransform, ScaleTransform, Geometry
        from System.Windows.Media.Effects import DropShadowEffect
        from System.Windows.Shapes import Path, Ellipse
        tag, color = style or agent_style(agent)
        fill, edge, ink = tag_style(color, 'idle', self._theme)

        group = Canvas()
        arrow = Path()
        arrow.Data = Geometry.Parse(CURSOR_PATH)
        self._paint_pointer(arrow, color)
        shadow = DropShadowEffect()
        shadow.BlurRadius, shadow.ShadowDepth, shadow.Opacity = 2, 0.5, 0.3
        arrow.Effect = shadow
        press = ScaleTransform()            # a "click" squeezes the arrow to its tip
        arrow.RenderTransform = press
        group.Children.Add(arrow)

        spin = Ellipse()                    # pulses in the tag while the call runs
        spin.Width = spin.Height = 6
        spin.Fill = self._brush(ink)
        spin.Margin = Thickness(0, 0, 5, 0)
        spin.Visibility = Visibility.Collapsed
        glyph = self._text('', 10, color=ink, glyph=True)     # the action (_accent)
        glyph.Margin = Thickness(0, 0, 5, 0)
        glyph.Visibility = Visibility.Collapsed
        name = self._text(tag, 11, color=ink)
        state = self._text('', 11, bold=False, color=ink)     # " · what it does"
        pill = Border()
        pill.CornerRadius = CornerRadius(6)
        pill.Padding = Thickness(6, 0, 6, 1)
        # Pastel wash + 1 px border in the agent colour + dark ink (tag_style):
        # white on the solid colour failed 4.5:1 for 9 of 16 colours.
        pill.Background = self._brush(fill)
        pill.BorderBrush = self._brush(edge)
        pill.BorderThickness = Thickness(1)
        pill.Child = self._row(spin, glyph, name, state)
        Canvas.SetLeft(pill, 12)
        Canvas.SetTop(pill, 12)
        group.Children.Add(pill)

        tx = TranslateTransform()
        group.RenderTransform = tx
        self.canvas.Children.Add(group)
        # A new cursor waits in a slot down the left edge (home_slot), not
        # mid-view on top of the work (B3); a crew cursor starts at its agent.
        slot = len([k for k in self._cursors if not is_crew(k)])
        x, y = 40.0, 80.0 + 44 * slot
        bounds = self._bounds()
        if at is not None:
            x, y = at
        elif bounds is not None:
            x, y = home_slot(bounds, slot)
        cur = {'group': group, 'tx': tx, 'press': press, 'spin': spin, 'pill': pill,
               'arrow': arrow,
               'glyph': glyph, 'name': name, 'state': state, 'color': color, 'tag': tag,
               'caption': '', 'x': x, 'y': y, 'action': None, 'new': True,
               'shown_at': None, 'thinking': False}
        tx.X, tx.Y = cur['x'], cur['y']
        self._cursors[agent] = cur
        if action:
            self._accent(cur, action)
        return cur

    def _wake(self, cur):
        """In sight at full opacity; a cursor shown for the first time fades in and its
        tag grows out of the tip."""
        cur['group'].Visibility = _visibility('Visible')
        cur['group'].BeginAnimation(_opacity_property(), None)
        cur['group'].Opacity = 1.0
        if cur.pop('new', False):
            self._motion(self._fade_in, cur['group'], 220)
            self._motion(self._pop, cur['pill'], 0.0, 0.0, 0.6, 240)

    def _accent(self, cur, action):
        """The action shows as its icon at the head of the agent's tag, in
        the tag's own ink: no block, no colour (owner, 2026-11-19). The old
        coloured edge did not read (amber on Claude's terracotta). The icon
        pops when the action changes."""
        from System.Windows import Visibility
        if cur.get('action') == action:
            return
        changed = cur.get('action') is not None
        cur['action'] = action
        cur['glyph'].Text = action_style(action)[1]
        cur['glyph'].Visibility = Visibility.Visible
        if changed:
            self._motion(self._pop, cur['glyph'], 5.0, 6.0, 1.6, 240)

    def _bounds(self):
        """The canvas in its own DIP (l, t, r, b), or None before it is placed."""
        try:
            w, h = float(self.win.Width), float(self.win.Height)
        except Exception:
            return None
        if not (w > 80 and h > 80):         # also False for NaN
            return None
        return (0.0, 0.0, w, h)

    def _layout_tags(self, lead=None):
        """Put every tag where it is readable: inside the view (flipped left
        of / above its pointer near an edge) and never over another tag. The
        `lead` agent (the one that just moved) picks first."""
        from System.Windows import Size
        from System.Windows.Controls import Canvas
        keys = sorted(self._cursors, key=lambda k: (k != lead, k))
        inf = float('inf')
        items = []
        for key in keys:
            cur = self._cursors[key]
            try:
                cur['pill'].Measure(Size(inf, inf))
                size = cur['pill'].DesiredSize
                w, h = float(size.Width), float(size.Height)
            except Exception:
                w, h = 160.0, 20.0
            items.append((cur['x'], cur['y'], w, h))
        for key, (dx, dy) in zip(keys, place_tags(items, self._bounds(),
                                                   avoid=self._hud_local())):
            Canvas.SetLeft(self._cursors[key]['pill'], dx)
            Canvas.SetTop(self._cursors[key]['pill'], dy)

    def _others(self, agent):
        """Where the other agents' cursors stand (B4: spread_point)."""
        return [self._at(c) for k, c in self._cursors.items()
                if k != agent and not is_crew(k)]

    def _hud_local(self):
        """[the bar's box in canvas DIP] while it is on screen, else [] (B6:
        a tag never lands behind the bar)."""
        try:
            if not self.hud.IsVisible:
                return []
            x = float(self.hud.Left) - float(self.win.Left)
            y = float(self.hud.Top) - float(self.win.Top)
            w, h = float(self.hud.ActualWidth), float(self.hud.ActualHeight)
            if not (w > 0 and h > 0):
                return []
            return [(x, y, x + w, y + h)]
        except Exception:
            return []

    def _think(self, cur):
        """Between two calls: the cursor stays where it is and its tag says
        "thinking" with a soft pulse (B2: it used to scan random points).
        Mila's "waiting for the model"."""
        if cur.get('thinking'):
            return
        cur['thinking'] = True
        cur['state'].Text = u' \u00b7 thinking\u2026'
        if not self._reduce():
            from System.Windows.Media.Animation import RepeatBehavior
            anim = self._anim(((1.0, 0), (0.35, 600), (1.0, 1200)))
            anim.RepeatBehavior = RepeatBehavior.Forever
            cur['state'].BeginAnimation(_opacity_property(), anim)

    def _park(self, cur):
        """Agents idle: the cursor stays beside its last work, dimmed, the tag
        its name only (Mila's authorship map); it leaves after PARK_S."""
        from System.Windows import Visibility
        self._cursor_state(cur, 'idle', '')
        cur['shown_at'] = None
        cur['state'].Text = ''
        cur['glyph'].Visibility = Visibility.Collapsed
        cur['action'] = None
        group = cur['group']
        group.BeginAnimation(_opacity_property(), None)
        if self._reduce():
            group.Opacity = PARK_DIM
        else:
            group.BeginAnimation(_opacity_property(),
                                 self._anim(((1.0, 0), (PARK_DIM, 420))))

    def _drop_crew(self, agent=None):
        """Take the crew cursors of `agent` (None: all) off the canvas."""
        for key in [k for k in self._cursors if is_crew(k)
                    and (agent is None or k.startswith(u'{}~crew~'.format(agent)))]:
            cur = self._cursors.pop(key)
            cur['group'].BeginAnimation(_opacity_property(), None)
            self.canvas.Children.Remove(cur['group'])

    def _draw_along(self, p0, p1, color, start_ms, ms, hold_ms):
        """A line that grows from p0 to p1 behind the cursor while it glides
        along a new wall / beam / grid (Mila: the wall grows from the cursor)."""
        from System.Windows.Shapes import Line
        line = Line()
        line.X1, line.Y1, line.X2, line.Y2 = p0[0], p0[1], p1[0], p1[1]
        line.Stroke = self._brush(color, 220)
        line.StrokeThickness = 3
        self._put(line)
        ms = max(1, int(ms))
        self._scale_anim(line, p0[0], p0[1], ((0.0, 0), (0.0, start_ms), (1.0, start_ms + ms)))
        end = start_ms + ms + hold_ms
        line.BeginAnimation(_opacity_property(), self._anim(
            ((1.0, 0), (1.0, end), (0.0, end + 600)), self._remover(line)))

    def _crew(self, agent, action, groups, here, hold, failed):
        """Crew (P8): each further category of one call gets a helper cursor
        in a shade of the agent colour, named after the work, that tours its
        own boxes at the same time and leaves after the step. Revit ran the
        call as one; the helpers only split what it touched."""
        acolor = action_style(action)[2]
        reduce = self._reduce()
        for k, (cat, items) in enumerate(groups, 1):
            key = crew_key(agent, cat)
            cur = self._cursor(key, action, style=crew_style(agent, cat, k), at=here)
            self._cursor_state(cur, 'failed' if failed else 'idle', object_caption(
                [(i.get('category'), i['size']) for i in items]))
            cur['shown_at'] = None          # helpers never "think"
            boxes = [self._local(i['box']) for i in items[:MAX_STOPS]]
            pts = [self._aim(i) for i in items[:MAX_STOPS]]
            sched = self._ui_schedule(['box'] * len(pts), pts)
            for b, item, st in zip(boxes, items, sched):
                self._enter(item)
                self._draw_box(b[0], b[1], b[2], b[3], item.get('label') or item['size'],
                               action, st[2], fresh=True, item=item)
            if not reduce:
                self._trail(here[0], here[1], pts[0][0], pts[0][1], acolor, -BEND)
            self._tour(cur, sched, seed=k)
            self._anchor(cur, items[len(sched) - 1])
            if not reduce:
                for x, y, arrive, _leave in sched:
                    self._ripple(x, y, acolor, arrive)
                self._press(cur, [st[2] for st in sched])
            self._wake(cur)
            end = sched[-1][3] + hold
            cur['group'].BeginAnimation(_opacity_property(), self._anim(
                ((1.0, 0), (1.0, end), (0.0, end + 500))))

    def _cursor_state(self, cur, state, caption=None):
        """idle | working (spinner) | waiting (amber, pulsing) | failed (red);
        `caption` (what it does) follows the name, None keeps the current one."""
        from System.Windows import Visibility
        pill, spin = cur['pill'], cur['spin']
        pill.BeginAnimation(_opacity_property(), None)
        pill.Opacity = 1.0
        spin.BeginAnimation(_opacity_property(), None)
        spin.Visibility = Visibility.Collapsed
        cur['state'].BeginAnimation(_opacity_property(), None)
        cur['state'].Opacity = 1.0
        cur['thinking'] = False
        cur['shown_at'] = time.time() if state in ('idle', 'failed') else None
        fill, edge, ink = tag_style(cur['color'], state, self._theme)
        pill.Background = self._brush(fill)
        pill.BorderBrush = self._brush(edge)
        spin.Fill = self._brush(ink)
        for part in ('glyph', 'name', 'state'):
            cur[part].Foreground = self._brush(ink)
        if state == 'waiting':
            caption = u'Waiting for your OK'
        if caption is not None:
            cur['caption'] = caption
        text = cur.get('caption') or ''
        cur['state'].Text = u' \u00b7 ' + short_text(text, TAG_MAX) if text else ''
        if state == 'working':
            spin.Visibility = Visibility.Visible
            if not self._reduce():
                from System.Windows.Media.Animation import RepeatBehavior
                anim = self._anim(((1.0, 0), (0.25, 450), (1.0, 900)))
                anim.RepeatBehavior = RepeatBehavior.Forever
                spin.BeginAnimation(_opacity_property(), anim)
        elif state == 'waiting' and not self._reduce():
            from System.Windows.Media.Animation import RepeatBehavior
            anim = self._anim(((1.0, 0), (0.5, 500), (1.0, 1000)))
            anim.RepeatBehavior = RepeatBehavior.Forever
            pill.BeginAnimation(_opacity_property(), anim)

    def _tour(self, cur, sched, shake=False, seed=0, straight=()):
        """Glide through sched [(x, y, arrive_ms, leave_ms)] like a hand on a
        mouse: each hop a gentle arc on a minimum-jerk profile
        (motion_keyframes), one keyframe path per axis (a second
        BeginAnimation would cancel the first); a failed call ends with a shake."""
        from System import TimeSpan
        from System.Windows.Media import TranslateTransform
        from System.Windows.Media.Animation import (
            DoubleAnimationUsingKeyFrames, LinearDoubleKeyFrame, KeyTime)

        def at(ms):
            return KeyTime.FromTimeSpan(TimeSpan.FromMilliseconds(ms))
        start = self._at(cur)
        path = motion_keyframes(start, sched, seed, straight)
        for axis, prop in ((0, TranslateTransform.XProperty), (1, TranslateTransform.YProperty)):
            anim = DoubleAnimationUsingKeyFrames()
            for frame in path:
                anim.KeyFrames.Add(LinearDoubleKeyFrame(frame[axis], at(frame[2])))
            if shake and axis == 0:
                end, t = sched[-1][0], sched[-1][3]
                for dx, dt in ((-6, 60), (6, 120), (-4, 180), (0, 240)):
                    anim.KeyFrames.Add(LinearDoubleKeyFrame(end + dx, at(t + dt)))
            cur['tx'].BeginAnimation(prop, anim)
        cur['x'], cur['y'] = sched[-1][0], sched[-1][1]

    @staticmethod
    def _at(cur):
        """Where the cursor is now, mid-glide included."""
        try:
            return (float(cur['tx'].X), float(cur['tx'].Y))
        except Exception:
            return (cur['x'], cur['y'])

    def _press(self, cur, times):
        """Squeeze the arrow at each arrival: the agent clicks."""
        from System.Windows.Media import ScaleTransform
        frames = [(1.0, 0)]
        for t in times:
            frames += [(1.0, max(t - 1, frames[-1][1] + 1)), (0.78, t + 70), (1.0, t + 170)]
        for prop in (ScaleTransform.ScaleXProperty, ScaleTransform.ScaleYProperty):
            cur['press'].BeginAnimation(prop, self._anim(frames))

    # ── effects ──────────────────────────────────────────────────────────────

    def _trail(self, x0, y0, x1, y1, color, bend=BEND):
        """Dashed path from where the cursor was to where it goes, on the
        same arc the cursor takes (glide_path)."""
        from System.Windows import Point
        from System.Windows.Media import DoubleCollection, PointCollection
        from System.Windows.Shapes import Polyline
        if abs(x1 - x0) + abs(y1 - y0) < 24:
            return
        line = Polyline()
        pts = PointCollection()
        pts.Add(Point(x0, y0))
        for x, y, _tau in glide_path((x0, y0), (x1, y1), bend):
            pts.Add(Point(x, y))
        line.Points = pts
        line.Stroke = self._brush(color, 170)
        line.StrokeThickness = 1.5
        dash = DoubleCollection()
        dash.Add(3)
        dash.Add(3)
        line.StrokeDashArray = dash
        line.Opacity = 0
        self._put(line)
        line.BeginAnimation(_opacity_property(), self._anim(
            ((0.0, 0), (0.9, 120), (0.9, MOVE_MS), (0.0, MOVE_MS + 700)),
            self._remover(line)))

    def _ripple(self, x, y, color, delay_ms, size=36):
        """Click ring where the cursor lands."""
        from System.Windows.Controls import Canvas
        from System.Windows.Shapes import Ellipse
        ring = Ellipse()
        ring.Width = ring.Height = size
        ring.Stroke = self._brush(color)
        ring.StrokeThickness = 2
        ring.Fill = self._brush(color, 40)
        ring.Opacity = 0
        Canvas.SetLeft(ring, x - size / 2.0)
        Canvas.SetTop(ring, y - size / 2.0)
        self._put(ring, True)
        self._scale_anim(ring, size / 2.0, size / 2.0,
                         ((0.1, delay_ms), (0.1, delay_ms), (1.0, delay_ms + 520)))
        ring.BeginAnimation(_opacity_property(), self._anim(
            ((0.0, delay_ms), (0.9, delay_ms + 40), (0.0, delay_ms + 560)),
            self._remover(ring)))

    def _frame(self, x0, y0, x1, y1, color, dashed=False, thickness=1.0, fill_alpha=18):
        from System.Windows.Controls import Canvas
        from System.Windows.Media import DoubleCollection
        from System.Windows.Shapes import Rectangle
        frame = Rectangle()
        frame.Width = max(x1 - x0, 2)
        frame.Height = max(y1 - y0, 2)
        frame.Stroke = self._brush(color)
        frame.StrokeThickness = thickness
        frame.Fill = self._brush(color, fill_alpha)
        if dashed:
            dash = DoubleCollection()
            dash.Add(4)
            dash.Add(3)
            frame.StrokeDashArray = dash
        Canvas.SetLeft(frame, x0)
        Canvas.SetTop(frame, y0)
        return frame

    def _shape(self, item, b, color, dashed=False, thickness=1.0, fill_alpha=18):
        """(frame, corners) of one element: its real outline when it has one,
        cut at the edge of its view (that side stays open), else its box `b`."""
        outline = (item or {}).get('outline')
        if not outline:
            frame = self._frame(b[0], b[1], b[2], b[3], color, dashed, thickness, fill_alpha)
            return frame, [(b[0], b[1]), (b[2], b[1]), (b[0], b[3]), (b[2], b[3])]
        from System.Windows import Point, Rect
        from System.Windows.Media import DoubleCollection, PointCollection, RectangleGeometry
        from System.Windows.Shapes import Polygon
        pts = [self._local((x, y, x, y))[:2] for x, y in outline]
        c = self._local(item['clip'])
        frame = Polygon()
        points = PointCollection()
        for x, y in pts:
            points.Add(Point(x, y))
        frame.Points = points
        frame.Stroke = self._brush(color)
        frame.StrokeThickness = thickness
        frame.Fill = self._brush(color, fill_alpha)
        if dashed:
            dash = DoubleCollection()
            dash.Add(4)
            dash.Add(3)
            frame.StrokeDashArray = dash
        frame.Clip = RectangleGeometry(Rect(c[0], c[1], c[2] - c[0], c[3] - c[1]))
        inside = [p for p in pts if c[0] <= p[0] <= c[2] and c[1] <= p[1] <= c[3]]
        return frame, inside if len(pts) <= 8 else []       # a curve has no corners

    def _clip_to(self, element, item):
        """Show `element` only inside the item's outline (no outline: all of it)."""
        outline = (item or {}).get('outline')
        if not outline:
            return
        from System.Windows import Point
        from System.Windows.Media import LineSegment, PathFigure, PathGeometry
        pts = [self._local((x, y, x, y))[:2] for x, y in outline]
        figure = PathFigure()
        figure.StartPoint = Point(pts[0][0], pts[0][1])
        figure.IsClosed = True
        for x, y in pts[1:]:
            figure.Segments.Add(LineSegment(Point(x, y), False))
        shape = PathGeometry()
        shape.Figures.Add(figure)
        element.Clip = shape

    def _draw_focus(self, agent, item, color):
        """What a running call names: a soft frame that breathes until the
        call ends (_clear_focus), so the work shows on the model meanwhile."""
        b = self._local(item['box'])
        frame, _corners = self._shape(item, (b[0] - 2, b[1] - 2, b[2] + 2, b[3] + 2), color,
                                      thickness=1.5, fill_alpha=28)
        self._put(frame)
        self._focus.setdefault(agent, []).append(frame)
        if not self._reduce():
            from System.Windows.Media.Animation import RepeatBehavior
            anim = self._anim(((1.0, 0), (0.45, 700), (1.0, 1400)))
            anim.RepeatBehavior = RepeatBehavior.Forever
            frame.BeginAnimation(_opacity_property(), anim)

    def _clear_focus(self, agent):
        for frame in self._focus.pop(agent, ()):
            try:
                frame.BeginAnimation(_opacity_property(), None)
                self.canvas.Children.Remove(frame)
            except Exception:
                pass

    def _draw_label(self, b, text, action, delay_ms, hold_ms):
        """'Walls ×3 created' above what the call made or changed."""
        from System.Windows import Thickness
        from System.Windows.Controls import Canvas
        _label, glyph, color = action_style(action)
        chip = self._pill(self._glyph_label(glyph, text, '#FFFFFF', 11), color)
        chip.Padding = Thickness(8, 3, 8, 3)
        chip.Opacity = 0
        Canvas.SetLeft(chip, max(b[0], 4))
        Canvas.SetTop(chip, b[1] - 26 if b[1] >= 30 else b[3] + 26)
        self._put(chip, True)
        self._pulse(chip, delay_ms, hold_ms, self._remover(chip))

    def _build_trail(self, sched, color, hold_ms):
        """Several new elements in a row: a dotted line joins them in the
        order they were made, one segment per arrival."""
        from System.Windows.Media import DoubleCollection
        from System.Windows.Shapes import Line
        end = sched[-1][2]
        for k in range(1, len(sched)):
            (x0, y0), (x1, y1), at = sched[k - 1][:2], sched[k][:2], sched[k][2]
            if abs(x1 - x0) + abs(y1 - y0) < 12:
                continue
            line = Line()
            line.X1, line.Y1, line.X2, line.Y2 = x0, y0, x1, y1
            line.Stroke = self._brush(color, 200)
            line.StrokeThickness = 2
            dash = DoubleCollection()
            dash.Add(1)
            dash.Add(3)
            line.StrokeDashArray = dash
            line.Opacity = 0
            self._put(line)
            line.BeginAnimation(_opacity_property(), self._anim(
                ((0.0, at - 120), (1.0, at), (1.0, end + hold_ms), (0.0, end + hold_ms + 600)),
                self._remover(line)))

    _PANE_GLYPH = {'browser': '\uE8FD', 'properties': '\uE713'}    # BulletedList, Setting

    def _ui_local(self, stop):
        """(click point, pane rect) of a UI stop in canvas DIP."""
        s, (ox, oy) = self._dpi(), self._origin
        px, py = stop['point']
        return ((px - ox) / s, (py - oy) / s), self._local(stop['rect'])

    def _pane_mark(self, stop, color):
        """A pane the agent works through: dashed frame, its name and node
        ("Project Browser > Sheets") and the row it clicks, in one group."""
        from System.Windows import Thickness
        from System.Windows.Controls import Canvas
        (px, py), b = self._ui_local(stop)
        group = Canvas()
        group.Opacity = 0
        group.Children.Add(self._frame(b[0] + 1, b[1] + 1, b[2] - 1, b[3] - 1, color,
                                       dashed=True, thickness=1.5, fill_alpha=10))
        if stop['pane'] == 'browser' or stop.get('node'):
            group.Children.Add(self._frame(b[0] + 4, py - 10, b[2] - 4, py + 10, color,
                                           thickness=0, fill_alpha=46))
        chip = self._pill(self._glyph_label(self._PANE_GLYPH.get(stop['pane'], '\uE8FD'),
                                            stop['label'], '#FFFFFF', 10), color)
        chip.Padding = Thickness(6, 2, 6, 2)
        Canvas.SetLeft(chip, b[0] + 6)
        Canvas.SetTop(chip, b[1] + 6)
        group.Children.Add(chip)
        self._put(group)
        return group

    def _hold_pane(self, agent, stop, color, delay_ms):
        """The pane stays marked while the call runs (cleared by _clear_focus)."""
        group = self._pane_mark(stop, color)
        group.BeginAnimation(_opacity_property(), self._anim(
            ((0.0, delay_ms), (1.0, delay_ms + 180))))
        self._focus.setdefault(agent, []).append(group)

    def _draw_pane(self, stop, color, delay_ms, hold_ms):
        group = self._pane_mark(stop, color)
        self._pulse(group, delay_ms, hold_ms, self._remover(group))

    def _ui_schedule(self, kinds, points):
        """tour_schedule with a longer stop on a pane (a person reads the
        browser before clicking) than on an element."""
        f, reduce = speed_factor(), self._reduce()
        hop = 1 if reduce else int(hop_ms(len(points)) * f)
        out, t = [], 0
        for kind, (x, y) in zip(kinds, points):
            dwell = 0 if reduce else int((DWELL_MS * 2 if kind == 'ui' else DWELL_MS) * f)
            arrive = t + hop
            out.append((x, y, arrive, arrive + dwell))
            t = arrive + dwell
        return out

    def _draw_box(self, x0, y0, x1, y1, size, action, delay_ms, fresh=False, item=None,
                  still_s=None):
        """One target box with the action's effect; `size` is the badge text
        (category · size). fresh = just created / changed: a soft highlight
        that stays FRESH_HOLD_S. still_s = drawn again after the view moved: no
        effect, and gone after that long."""
        from System.Windows import Thickness
        from System.Windows.Controls import Canvas
        from System.Windows.Shapes import Rectangle, Shape
        from System.Windows.Media import TranslateTransform
        label, glyph, color = action_style(action)
        group = Canvas()
        group.Opacity = 0
        frame, corners = self._shape(item, (x0, y0, x1, y1), color,
                                     dashed=(action == 'code' and not fresh),
                                     thickness=1.5 if fresh else 1.0,
                                     fill_alpha=52 if fresh else 18)
        group.Children.Add(frame)
        for hx, hy in corners:
            handle = Rectangle()
            handle.Width = handle.Height = 4
            handle.Fill = self._brush(color)       # solid corner, no white (owner)
            Canvas.SetLeft(handle, hx - 2)
            Canvas.SetTop(handle, hy - 2)
            group.Children.Add(handle)
        badge = self._pill(self._glyph_label(glyph, size, '#FFFFFF'), color, radius=2)
        badge.Padding = Thickness(4, 1, 4, 1)
        Canvas.SetLeft(badge, max(x0, (x0 + x1) / 2.0 - 60))
        Canvas.SetTop(badge, y1 + 4)
        group.Children.Add(badge)
        self._put(group)    # under the cursors
        hold = int((FRESH_HOLD_S if fresh else BOX_HOLD_S) * 1000 * speed_factor())
        if still_s is not None:
            hold = int(still_s * 1000)
        fx = None if still_s is not None or self._reduce() else ('create' if fresh and action == 'code' else action)
        start = delay_ms + 180

        if fx == 'create':
            # Grows out of its centre.
            self._scale_anim(group, (x0 + x1) / 2.0, (y0 + y1) / 2.0,
                             ((0.4, delay_ms), (0.4, delay_ms),
                              (1.08, start + 160), (1.0, start + 260)))
        elif fx == 'modify':
            frame.BeginAnimation(Shape.StrokeThicknessProperty, self._anim(
                ((1.0, start), (3.0, start + 200), (1.0, start + 400),
                 (3.0, start + 600), (1.0, start + 800))))
        elif fx == 'read':
            line = Rectangle()
            line.Width = max(x1 - x0, 2)
            line.Height = 2
            line.Fill = self._brush(color, 200)
            Canvas.SetLeft(line, x0)
            Canvas.SetTop(line, y0)
            tt = TranslateTransform()
            line.RenderTransform = tt
            holder = Canvas()               # still, so the outline can clip the moving line
            holder.Children.Add(line)
            self._clip_to(holder, item)
            group.Children.Add(holder)
            h = max(y1 - y0 - 2, 0)
            tt.BeginAnimation(TranslateTransform.YProperty, self._anim(
                ((0.0, start), (h, start + 700), (0.0, start + 1400))))
        elif fx == 'code':
            frame.BeginAnimation(Shape.StrokeDashOffsetProperty, self._anim(
                ((0.0, start), (-42.0, start + hold))))
        elif fx == 'export':
            up = self._pill(self._text('', 11, glyph=True), color, radius=9)
            Canvas.SetLeft(up, x1 - 10)
            Canvas.SetTop(up, y0 - 10)
            tt = TranslateTransform()
            up.RenderTransform = tt
            group.Children.Add(up)
            tt.BeginAnimation(TranslateTransform.YProperty, self._anim(
                ((0.0, start), (-28.0, start + 900))))
        self._pulse(group, delay_ms, hold, self._remover(group))

    def _draw_gone(self, x0, y0, x1, y1, delay_ms, item=None):
        """A deleted element: red frame with a cross that shrinks away."""
        from System.Windows.Controls import Canvas
        from System.Windows.Shapes import Line
        _l, _g, color = action_style('delete')
        group = Canvas()
        group.Opacity = 0
        group.Children.Add(self._shape(item, (x0, y0, x1, y1), color, dashed=True,
                                       fill_alpha=40)[0])
        if (item or {}).get('outline'):     # a small cross on it, not across its box
            cx, cy = self._aim(item)
            x0, y0, x1, y1 = cx - 8, cy - 8, cx + 8, cy + 8
        for ax, ay, bx, by in ((x0, y0, x1, y1), (x0, y1, x1, y0)):
            line = Line()
            line.X1, line.Y1, line.X2, line.Y2 = ax, ay, bx, by
            line.Stroke = self._brush(color, 200)
            line.StrokeThickness = 1.5
            group.Children.Add(line)
        self._put(group)
        hold = 900
        self._scale_anim(group, (x0 + x1) / 2.0, (y0 + y1) / 2.0,
                         ((1.0, delay_ms + 180 + hold), (0.15, delay_ms + 780 + hold)))
        self._pulse(group, delay_ms, hold, self._remover(group))

    def _draw_ghost(self, old, new, color, delay_ms):
        """Where a moved element was, with an arrow to where it is now.
        old / new = the element's items (_boxes)."""
        from System.Windows.Controls import Canvas
        from System.Windows.Shapes import Line
        group = Canvas()
        group.Opacity = 0
        group.Children.Add(self._shape(old, self._local(old['box']), color,
                                       dashed=True, fill_alpha=0)[0])
        line = Line()
        line.X1, line.Y1 = self._aim(old)
        line.X2, line.Y2 = self._aim(new)
        line.Stroke = self._brush(color, 190)
        line.StrokeThickness = 1.5
        group.Children.Add(line)
        head = self._ripple_dot(line.X2, line.Y2, color)
        group.Children.Add(head)
        self._put(group)
        self._pulse(group, delay_ms, int(BOX_HOLD_S * 1000), self._remover(group))

    def _ripple_dot(self, x, y, color):
        from System.Windows.Controls import Canvas
        from System.Windows.Shapes import Ellipse
        dot = Ellipse()
        dot.Width = dot.Height = 7
        dot.Fill = self._brush(color)
        Canvas.SetLeft(dot, x - 3.5)
        Canvas.SetTop(dot, y - 3.5)
        return dot

    def _flash_view(self, geo, text, color):
        """Frame the whole view and name it: the agent opened / switched to it."""
        from System.Windows import Thickness
        from System.Windows.Controls import Canvas
        x0, y0, x1, y1 = self._local(geo['rect'])
        group = Canvas()
        group.Opacity = 0
        group.Children.Add(self._frame(x0 + 2, y0 + 2, x1 - 2, y1 - 2, color,
                                       thickness=3, fill_alpha=0))
        chip = self._pill(self._glyph_label('', text, '#FFFFFF', 11), color)
        chip.Padding = Thickness(8, 4, 8, 4)
        Canvas.SetLeft(chip, x0 + 12)
        Canvas.SetTop(chip, y0 + 12)
        group.Children.Add(chip)
        self._put(group)
        self._pulse(group, 0, 1600, self._remover(group))

    # ── public ────────────────────────────────────────────────────────────────

    # ── states other than a finished call ─────────────────────────────────────

    def _place(self, rect):
        """Cover `rect` (screen px) with the canvas; shift cursors to match."""
        left, top, right, bottom = rect
        self._canvas_px = (left, top, right, bottom)
        if not self.win.IsVisible:
            self._wanted = True
            # Shown only when nothing covers Revit: showing it anyway let it
            # flash up on every call until the next front tick hid it again.
            if self._front_ok:
                self.win.Width = self.win.Height = 1
                self.win.Show()
        # Put the window on the monitor first: its scale is known only there.
        was = self._dpi()
        self.win.Left, self.win.Top = left / was, top / was
        self._scale = None
        scale = self._dpi()
        if self._origin != (left, top) or scale != was:
            self._clear_effects()
            for cur in self._cursors.values():
                # From where it is now (mid-glide too), not where its last
                # tour ends: that made the cursor jump ahead.
                x, y = self._at(cur)
                cur['x'] = (x * was + self._origin[0] - left) / scale
                cur['y'] = (y * was + self._origin[1] - top) / scale
                cur['tx'].BeginAnimation(_translate_x(), None)
                cur['tx'].BeginAnimation(_translate_y(), None)
                cur['tx'].X, cur['tx'].Y = cur['x'], cur['y']
        self._origin = (left, top)
        self.win.Left, self.win.Top = left / scale, top / scale
        self.win.Width = (right - left) / scale
        self.win.Height = (bottom - top) / scale

    def _clear_effects(self):
        """The views moved (tile, follow, resize): boxes, frames, trails and
        arrows were drawn for the old layout and would sit beside their
        elements. Drop them; the cursors stay (_place shifts them)."""
        try:
            from System import Object
            groups = [cur['group'] for cur in self._cursors.values()]
            for child in list(self.canvas.Children):
                if not any(Object.ReferenceEquals(child, g) for g in groups):
                    self.canvas.Children.Remove(child)
        except Exception:
            pass
        self._focus = {}
        self._layers = {}
        self._into = None

    def _wipe(self):
        """Nothing left on the views."""
        self.canvas.Children.Clear()
        self._cursors = {}
        self._focus = {}
        self._layers = {}
        self._into = self._held = None

    # ── following the view (core/agent_cursors_camera.py) ─────────────────────

    def _enter(self, item=None, geo=None):
        """Draw in the layer of the view `item` is in, or of `geo`. Neither: straight on
        the canvas, for what belongs to no view (panes, edge arrows)."""
        geo = geo or self._home.get(id(item))
        self._into = self._layer(geo) if geo is not None else None

    def _layer(self, geo):
        layer = self._layers.get(geo['id'])
        if layer is not None and camera_key(layer['geo']) == camera_key(geo):
            return layer['canvas']
        self._drop_layer(geo['id'])
        from System.Windows.Controls import Canvas
        holder, canvas = Canvas(), Canvas()     # the holder clips, the canvas moves
        holder.Children.Add(canvas)
        self.canvas.Children.Insert(0, holder)
        self._layers[geo['id']] = {'holder': holder, 'canvas': canvas, 'geo': light(geo)}
        return canvas

    def _drop_layer(self, view_id):
        layer = self._layers.pop(view_id, None)
        if layer is not None:
            self.canvas.Children.Remove(layer['holder'])

    def _anchor(self, cur, item, geo=None):
        """The cursor stands on `item` (None: on that spot of `geo`) from now on."""
        geo = geo or self._home.get(id(item))
        s, (ox, oy) = self._dpi(), self._origin
        cur['at'] = {'geo': light(geo), 'item': (item or {}).get('id'),
                     'px': (cur['x'] * s + ox, cur['y'] * s + oy)} if geo is not None else None

    def camera(self, geos):
        """A view was panned, zoomed, turned, resized, opened or covered: move what is
        drawn. geos = the views on screen now."""
        self._camera_at = time.time()
        if self._down_at is not None:
            self._seen.append(self._camera_at)
        self._now = dict((g['id'], g) for g in geos)
        self._undrag()
        if not self._cursors:
            return
        self._into = None
        holders = [layer['holder'] for layer in self._layers.values()]
        groups = [cur['group'] for cur in self._cursors.values()]
        for child in list(self.canvas.Children):        # edge arrows, pane marks
            if not any(child is k or child == k for k in holders + groups):
                self.canvas.Children.Remove(child)
        if geos:
            rect, c = union_rect([g['rect'] for g in geos]), self._canvas_px
            if c is None or not (inside(rect[:2], c) and inside(rect[2:], c)):
                self._place(rect)
        for view_id, layer in self._layers.items():
            self._move_layer(layer, self._now.get(view_id))
        for cur in self._cursors.values():
            self._move_cursor(cur)
        self._layout_tags()

    def _move_layer(self, layer, now):
        from System.Windows import Rect
        from System.Windows.Media import MatrixTransform, RectangleGeometry
        delta = camera_delta(layer['geo'], now) if now is not None else None
        layer['holder'].Visibility = _visibility('Hidden' if delta is None else 'Visible')
        if delta is None:
            return
        sx, sy, dx, dy = local_matrix(delta, self._origin, self._dpi())
        layer['canvas'].RenderTransform = MatrixTransform(sx, 0.0, 0.0, sy, dx, dy)
        b = self._local(now['rect'])
        layer['holder'].Clip = RectangleGeometry(Rect(b[0], b[1], b[2] - b[0], b[3] - b[1]))

    def _move_cursor(self, cur):
        at = cur.get('at')
        if at is None:                      # on a pane, or never sent anywhere
            return
        now = self._now.get(at['geo']['id'])
        delta = camera_delta(at['geo'], now) if now is not None else None
        point = move_point(delta, at['px']) if delta is not None else None
        shown = point is not None and inside(point, now['rect'])
        cur['group'].Visibility = _visibility('Visible' if shown else 'Hidden')
        if shown:
            self._put_cursor(cur, self._local(point + point)[:2])

    def _put_cursor(self, cur, point):
        cur['x'], cur['y'] = point
        cur['tx'].BeginAnimation(_translate_x(), None)      # a glide ends here
        cur['tx'].BeginAnimation(_translate_y(), None)
        cur['tx'].X, cur['tx'].Y = point

    def redraw(self, geos):
        """The camera rests: the elements measured again (agent_cursors._measure). Boxes
        come back at their own line width and text size for the time they had left."""
        if not self._cursors:
            return
        self._now = dict((g['id'], g) for g in geos)
        self._into = None
        for view_id in list(self._layers):
            self._drop_layer(view_id)
        held = self._held
        left = held['until'] - time.time() if held is not None else 0
        if left > 0.3:
            color = action_style(held['action'])[2]
            for geo in geos:
                items = [i for i in geo['boxes'] if i['id'] in held['ids']]
                if not items:
                    continue
                self._enter(geo=geo)
                boxes = [self._local(i['box']) for i in items]
                if cluster_stops(len(items)):
                    text = u'\u00d7{} \u00b7 {}'.format(len(items), action_style(held['action'])[0])
                    boxes, items = [union_box(boxes)], [{'label': text, 'fresh': any(
                        i['id'] in held['fresh'] for i in items)}]
                for b, item in zip(boxes, items):
                    self._draw_box(b[0], b[1], b[2], b[3], item['label'], held['action'], 0,
                                   fresh=item.get('fresh') or item.get('id') in held['fresh'],
                                   item=item, still_s=left)
            self._into = None
            if geos:
                self._draw_offscreen(self._local(geos[0]['rect']), geos[0].get('offscreen') or (),
                                     color)
        for agent, cur in self._cursors.items():
            at = cur.get('at')
            if at is None or at['item'] is None:
                continue
            own = [g for g in geos if g['id'] == at['geo']['id']]
            found = [(g, i) for g in own + [g for g in geos if g not in own]
                     for i in g['boxes'] if i['id'] == at['item']]
            if not found:
                continue                    # camera() has placed or hidden it
            geo, item = found[0]
            self._put_cursor(cur, spread_point(self._aim(item), self._others(agent)))
            self._anchor(cur, item, geo)
            cur['group'].Visibility = _visibility('Visible')
        self._layout_tags()

    def drop_views(self):
        """Another file came to the front: these drawings are not about it."""
        self._wipe()

    def _on_pan_tick(self, sender, e):
        """Revit may raise no Idling while the mouse drags a view (not known, 2026-12-23):
        then hide the drawing until the camera arrives, never show it in the wrong place."""
        try:
            if not self._cursors:
                self._pan_timer.Stop()
                self._down_at = None
                self._undrag()
                return
            now = time.time()
            if _middle_button():
                if self._down_at is None:
                    self._down_at, self._seen = now, []
                if hide_while_dragging(now - self._down_at, now - self._camera_at):
                    self._dragged = True
                    self.canvas.Visibility = _visibility('Hidden')
            elif self._down_at is not None:
                self._log_drag(self._down_at, now)
                self._down_at, self._up_at = None, now
            elif self._dragged and now - self._up_at >= 0.5:    # it never moved
                self._undrag()
        except Exception:
            pass

    def _log_drag(self, down, up):
        """Off unless %APPDATA%/T3LabAI/camera_timing.on exists. Never raises."""
        try:
            folder = os.path.join(os.environ.get('APPDATA', ''), 'T3LabAI')
            if up - down < 0.3 or not os.path.exists(os.path.join(folder, 'camera_timing.on')):
                return
            line = drag_report(down, up, self._seen, self._dpi())
            with io.open(os.path.join(folder, 'camera_times.log'), 'a', encoding='utf-8') as f:
                f.write(line + u'\n')
        except Exception:
            pass

    def _undrag(self):
        if self._dragged:
            self._dragged = False
            self.canvas.Visibility = _visibility('Visible')

    # ── one agent's cursor, hidden or shown ───────────────────────────────────

    def _toggle_agent(self, agent):
        if agent in self._hidden:
            self._hidden.discard(agent)     # back with its next call
            return
        self._hidden.add(agent)
        self._drop_crew(agent)
        self._clear_focus(agent)
        cur = self._cursors.pop(agent, None)
        if cur is not None:
            cur['group'].BeginAnimation(_opacity_property(), None)
            self.canvas.Children.Remove(cur['group'])
        if self._held is not None and self._held['agent'] == agent:
            self._held = None
            for view_id in list(self._layers):
                self._drop_layer(view_id)

    def _draws(self, agent):
        return self._model() and agent not in self._hidden

    def _show_hud(self, rect):
        """rect = the active view (screen px); None = a call with no view to
        draw in: the bar stays where it last was, or stays away if it never
        had a place."""
        if rect is not None:
            scale = self._dpi()
            self._view_dip = (rect[0] / scale, rect[1] / scale, rect[2] / scale, rect[3] / scale)
            if self._canvas_px is None or not self.win.IsVisible:
                self._canvas_px = tuple(rect)   # bar only: the view the bar sits in
        if self._view_dip is None:
            return
        self._wanted = True
        if not self.hud.IsVisible and self._bar_on() and (self._front_ok or self._asks):
            self.hud.Show()
        self._refresh_hud()             # places it too (_place_hud)
        self._timer.Start()

    def working(self, agent, action, caption, tool_name, rect, task_text='',
                targets=(), canvas=None, ui=(), subject=''):
        """A call has started: spin, say "Working", count the seconds. With a
        plan, the cursor names the current task and the call goes underneath.
        targets = _boxes() items of the elements the call names: framed until
        it ends, the cursor goes to the first. None: the cursor stays where
        it last worked. rect None = no view to draw in: the bar only.
        subject = what the targets are ("Wall 3450 × 200", object_caption):
        the cursor tag says it, the bar keeps the call caption."""
        self._end_summary()
        self._stop_replay()             # a live call wins over a replay
        if task_text:
            caption, tool_name = task_text, u'{} · {}'.format(caption, tool_name)
        self._working[agent] = (time.time(), caption)
        self._acting[agent] = action
        if not self._model():
            self._bar_only()            # On model off: the bar, nothing on the model
        elif rect is not None and agent not in self._hidden:
            try:
                self._draw_working(agent, action, subject or caption, rect, targets, canvas,
                                   ui)
            except Exception:
                pass            # the drawing is decoration: the bar still says Working
        self._last = time.time()
        self._show_hud(rect)

    def _draw_working(self, agent, action, caption, rect, targets, canvas, ui=()):
        """The running call: its cursor, then the way a person would do it:
        the pane first (Project Browser > Sheets), the first element it names
        (framed until it ends), then Properties for an edit."""
        if canvas or not self.win.IsVisible or self._origin == (0.0, 0.0):
            self._place(canvas or rect)
        self._drop_crew(agent)
        self._into = None
        self._pan_timer.Start()
        cur = self._cursor(agent, action)
        self._cursor_state(cur, 'working', caption)
        self._wake(cur)
        self._clear_focus(agent)
        acolor = action_style(action)[2]
        kinds, points, panes = [], [], []
        for st in ui:
            if st.get('when') == 'before':
                kinds.append('ui')
                points.append(self._ui_local(st)[0])
                panes.append((len(points) - 1, st))
        if targets:
            self._into = None               # no camera moves while Revit runs the call
            for item in targets:
                self._draw_focus(agent, item, acolor)
            kinds.append('box')
            points.append(self._aim(targets[0]))
        for st in ui:
            if st.get('when') == 'after':
                kinds.append('ui')
                points.append(self._ui_local(st)[0])
                panes.append((len(points) - 1, st))
        if points:
            points[-1] = spread_point(points[-1], self._others(agent))
            reduce = self._reduce()
            sched = self._ui_schedule(kinds, points)
            seed = self._actions
            for k, st in panes:
                self._hold_pane(agent, st, acolor, sched[k][2])
            start = self._at(cur)
            if not reduce:
                self._trail(start[0], start[1], points[0][0], points[0][1], acolor,
                            BEND if seed % 2 == 0 else -BEND)
            self._tour(cur, sched, seed=seed)
            clicks = [sched[k][2] for k, _st in panes]
            if clicks and not reduce:
                self._press(cur, clicks)
                for k, _st in panes:
                    self._ripple(sched[k][0], sched[k][1], acolor, sched[k][2], size=28)
        self._layout_tags(agent)

    def waiting(self, agent, tool_name, caption, on, rect=None):
        """The call waits for the user's OK: an amber, pulsing pill. rect = where the bar
        goes when it was never up (agent_cursors.waiting)."""
        cur = self._cursors.get(agent)
        if on:
            self._waiting[agent] = caption
            self._acting.setdefault(agent, classify_action(tool_name))
            if cur is None and self.win.IsVisible and self._draws(agent):
                cur = self._cursor(agent, classify_action(tool_name))
                self._wake(cur)
            if cur is not None:
                self._cursor_state(cur, 'waiting')
        else:
            self._waiting.pop(agent, None)
            if agent not in self._working:
                self._acting.pop(agent, None)
            if cur is not None:
                work = self._working.get(agent)
                self._cursor_state(cur, 'working' if work else 'idle', work[1] if work else None)
        if cur is not None:
            self._layout_tags(agent)
        self._last = time.time()
        if on and not self.hud.IsVisible:
            self._show_hud(rect if self._view_dip is None else None)
        elif self.hud.IsVisible:
            self._refresh_hud()

    def narrate(self, agent, goal, plan=None):
        """t3lab_narrate: the agent's goal and task list on the HUD + a feed line
        when the goal changes."""
        changed = goal != self._goals.get(agent)
        self._goals[agent] = goal
        if plan and plan.get('tasks'):
            self._plans[agent] = plan
        if goal and changed:
            self._feed.insert(0, {'agent': agent, 'action': 'read', 'caption': u'Goal: ' + goal,
                                  'tool': 't3lab_narrate', 'failed': False, 'kind': 'goal',
                                  't': time.time()})
            del self._feed[FEED_SIZE:]
        self._last = time.time()
        if self.hud.IsVisible:
            self._refresh_hud()

    # ── consent on the bar (agent_cursors.ask) ───────────────────────────────

    def ask(self, rid, agent, tool_name, caption, main, content, expanded, always_text, rect):
        """A call waits for the user's OK: a card with Allow / Deny on the bar
        and the cursor pulsing, instead of a modal Revit dialog."""
        self._end_summary()
        if self._model():
            self._place(rect)
        else:
            self._bar_only()
        self._asks.append({'rid': rid, 'agent': agent, 'tool': tool_name, 'caption': caption,
                           'main': main, 'content': content, 'expanded': expanded,
                           'always_text': always_text})
        self.waiting(agent, tool_name, caption, True)
        self._render_asks()
        self._show_hud(rect)
        try:
            self.hud.Topmost = True         # seen even while the AI app is in front
        except Exception:
            pass

    def _answer(self, rid, approved, always=False):
        item = next((a for a in self._asks if a['rid'] == rid), None)
        if item is None:
            return
        self._asks.remove(item)
        self.waiting(item['agent'], item['tool'], item['caption'], False)
        self._render_asks()
        fn = (self.host.callbacks if self.host is not None else {}).get('answer')
        if fn is not None:
            fn(rid, approved, always)
        self._last = time.time()

    def cancel_ask(self, rid):
        item = next((a for a in self._asks if a['rid'] == rid), None)
        if item is not None:
            self._asks.remove(item)
            self.waiting(item['agent'], item['tool'], item['caption'], False)
            self._render_asks()

    def _render_asks(self):
        from System.Windows import (Thickness, CornerRadius, TextWrapping, Visibility,
                                    HorizontalAlignment)
        from System.Windows.Controls import Border, StackPanel, CheckBox, ScrollViewer
        from System.Windows.Input import Cursors
        from System.Windows.Media import FontFamily
        self._ask_panel.Children.Clear()
        for item in self._asks:
            tag, color = agent_style(item['agent'])
            card = Border()
            card.Background = self._brush(self._c('warn'), 36)
            card.CornerRadius = CornerRadius(10)
            card.Padding = Thickness(12, 10, 12, 12)
            card.Margin = Thickness(0, 0, 0, 8)
            card.Width = BAR_W
            body = StackPanel()
            card.Child = body
            head = self._icon_label('\uE7BA', u'{} asks for your OK'.format(tag), self._c('warn'))
            body.Children.Add(head)
            title = self._text(item['main'] or item['caption'], 13, color=self._c('text'))
            title.TextWrapping = TextWrapping.Wrap
            title.Margin = Thickness(0, 4, 0, 0)
            body.Children.Add(title)
            if item['content']:
                text = self._text(item['content'][:900], 12, bold=False, color=self._c('text2'))
                text.TextWrapping = TextWrapping.Wrap
                text.Margin = Thickness(0, 4, 0, 0)
                body.Children.Add(text)
            if item['expanded']:
                code = self._text(item['expanded'][:6000], 11, bold=False, color=self._c('text2'))
                code.FontFamily = FontFamily('Consolas')
                scroll = ScrollViewer()
                scroll.MaxHeight = 180
                scroll.Content = code
                scroll.Visibility = Visibility.Collapsed
                scroll.Margin = Thickness(0, 4, 0, 0)
                toggle = self._pill(self._icon_label('\uE70D', 'Details', self._c('text2')), self._c('chip'))
                toggle.Cursor = Cursors.Hand
                toggle.ToolTip = 'Show what will run'

                def flip(s, e, scroll=scroll):
                    scroll.Visibility = (Visibility.Collapsed if scroll.Visibility ==
                                         Visibility.Visible else Visibility.Visible)
                self._hook(toggle, 'MouseLeftButtonUp', flip, transient=True)
                toggle.Margin = Thickness(0, 6, 0, 0)
                toggle.HorizontalAlignment = HorizontalAlignment.Left
                body.Children.Add(toggle)
                body.Children.Add(scroll)
            always = None
            if item['always_text']:
                always = CheckBox()
                always.Content = self._text(item['always_text'], 12, bold=False, color=self._c('text2'))
                always.Margin = Thickness(0, 6, 0, 0)
                body.Children.Add(always)
            allow = self._pill(self._icon_label('\uE73E', 'Allow', self._c('on_accent')), self._c('accent'), radius=15)
            deny = self._pill(self._icon_label('\uE711', 'Deny', self._c('text')), self._c('bg'), radius=15)
            for chip, ok in ((allow, True), (deny, False)):
                chip.Cursor = Cursors.Hand
                chip.Padding = Thickness(12, 6, 12, 6)
                chip.Margin = Thickness(0, 0, 8, 0)

                def click(s, e, rid=item['rid'], ok=ok, always=always):
                    self._answer(rid, ok, bool(always is not None and always.IsChecked))
                self._hook(chip, 'MouseLeftButtonUp', click, transient=True)
            buttons = self._row(allow, deny)
            buttons.Margin = Thickness(0, 8, 0, 0)
            body.Children.Add(buttons)
            self._ask_panel.Children.Add(card)
        if not self._asks:
            try:
                self.hud.Topmost = False
            except Exception:
                pass

    def _reduce(self):
        """Animation is Off (agent_cursors.motion_off)."""
        try:
            return motion_off()
        except Exception:
            return False

    # ── a finished call ──────────────────────────────────────────────────────

    def show(self, agent, action, tool_name, failed, snap, followed=(),
             args=None, n_targets=0, changes=(), clashes=(), touched=0, goal='',
             record=True, task_text='', document='', created='', fresh=(), ui=(), goto=None):
        """created = 'Walls ×3 created' (agent_cursors.work_label), fresh =
        the ids it is about: those boxes stay highlighted longer. record =
        False is a replayed step: it is drawn, not counted or listed again. goto =
        (document, view id, ids) a click on the step goes to."""
        self._end_summary()
        if record:
            self._stop_replay()         # a live call wins over a replay
            self._history.append((agent, action, tool_name, failed, _light(snap), list(followed),
                                  args, n_targets, list(changes), list(clashes), touched, goal,
                                  task_text, created, list(fresh), list(ui)))
            del self._history[:-REPLAY_SIZE]
        self._touched = touched or self._touched
        if goal and agent not in self._goals:
            self._goals[agent] = goal
        label, _glyph, acolor = action_style(action)
        caption, detail = self._step_text(tool_name, args, n_targets, failed, task_text, document)
        self._working.pop(agent, None)
        self._waiting.pop(agent, None)
        self._acting.pop(agent, None)
        for vid, name, is_new in followed:
            if vid not in [v[0] for v in self._views]:
                self._views.append((vid, name))
        if record:
            self._now = dict((g['id'], light(g)) for g in snap['views'])
        if not self._model():
            self._bar_only()            # On model off: the bar, nothing on the model
        elif agent not in self._hidden:
            try:
                self._draw_step(agent, action, failed, snap, followed, n_targets, changes,
                                clashes, created, fresh, caption, label, acolor, ui)
            except Exception:
                self._clear_focus(agent)    # decoration: the bar still gets the step
            self._into = None
        self._log_step(agent, action, tool_name, failed, caption, detail, changes, clashes,
                       record, goto)
        self._show_hud(snap['active']['rect'])

    @staticmethod
    def _step_text(tool_name, args, n_targets, failed, task_text='', document=''):
        """(caption, detail) of a finished call: with a plan the task leads
        and what the call did goes underneath."""
        caption = describe_call(tool_name, args, n_targets, failed)
        detail = tool_name
        if task_text:
            detail = u'{} · {}'.format(caption, tool_name)
            caption = (u'Failed: ' if failed else u'') + task_text
        if document:            # a file that is open but not on screen
            caption = u'{} · in {}'.format(caption, document)
        return caption, detail

    def done(self, agent, action, tool_name, failed, args=None, n_targets=0, goal='',
             task_text=''):
        """A call ended with nothing to draw (no document or view left, or
        notify() failed half way): the bar gets the step and stops saying
        Working. Before 2026-11-19 such a call never ended on the bar."""
        self._end_summary()
        self._stop_replay()
        if goal and agent not in self._goals:
            self._goals[agent] = goal
        caption, detail = self._step_text(tool_name, args, n_targets, failed, task_text)
        self._working.pop(agent, None)
        self._waiting.pop(agent, None)
        self._acting.pop(agent, None)
        self._clear_focus(agent)
        cur = self._cursors.get(agent)
        if cur is not None:
            self._cursor_state(cur, 'failed' if failed else 'idle', caption)
        self._log_step(agent, action, tool_name, failed, caption, detail, (), (), True)
        self._show_hud(None)

    def _bar_only(self):
        """Bar only (On model off): the bar may show, the canvas never does;
        a cursor left from before the switch goes."""
        self._wanted = True
        if self._cursors or self.canvas.Children.Count:
            for cur in self._cursors.values():
                cur['group'].BeginAnimation(_opacity_property(), None)
            self._wipe()
        if self.win.IsVisible:
            self.win.Hide()

    def _option(self, name):
        try:
            return bool(options().get(name, True))
        except Exception:
            return name != 'keep'

    def _bar_on(self):
        """The bar may show: Show bar is on, or a question needs its Allow / Deny."""
        return bool(self._asks) or self._option('bar')

    def _sync_bar(self):
        """Show bar was switched (here, or in Settings by another engine)."""
        if not self._bar_on():
            if self.hud.IsVisible:
                self._close_options(fade=False, refresh=False)
                self.hud.Hide()
        elif (not self.hud.IsVisible and self._wanted and self._front_ok
                and self._view_dip is not None):
            self.hud.Show()
            self._refresh_hud()

    def _model(self):
        try:
            return on_model()
        except Exception:
            return False

    def _draw_step(self, agent, action, failed, snap, followed, n_targets, changes,
                   clashes, created, fresh, caption, label, acolor, ui=()):
        """The step: cursor tour (through the pane a person would use first,
        then the model), boxes, effects."""
        self._place(union_rect([snap['rect']] + [st['rect'] for st in ui]) if ui
                    else snap['rect'])
        f = speed_factor()
        reduce = self._reduce()
        active = snap['active']
        self._home = {}
        self._into = None
        self._pan_timer.Start()
        self._drop_crew(agent)
        cur = self._cursor(agent, action)
        self._clear_focus(agent)
        self._cursor_state(cur, 'failed' if failed else 'idle', caption)
        if followed:
            first = followed[0]
            self._enter(geo=active)
            self._flash_view(snap['active'], '{} · {}'.format(
                'Opened' if first[2] else 'Switched to', first[1]), action_style('view')[2])

        # Stops: every box / deleted box, visited in order (move, click, next).
        stops, ghosts = [], []
        for geo in snap['views']:
            for item in geo['boxes'] + geo['gone'] + [new for _old, new in geo['ghosts']]:
                self._home[id(item)] = geo
            for item in geo['boxes']:
                b = self._local(item['box'])
                stops.append((self._aim(item), 'box', b, item))   # the tip lands on the element
            for item in geo['gone']:
                b = self._local(item['box'])
                stops.append((self._aim(item), 'gone', b, item))
            ghosts.extend(geo['ghosts'])
        # Crew (P8): a call on several categories sends a helper per further
        # category; this cursor keeps the first.
        crew = []
        if not failed and action in ('create', 'modify', 'delete'):
            groups = crew_groups([st[3] for st in stops if st[1] == 'box'])
            if len(groups) > 1:
                mine = set(id(i) for i in groups[0][1])
                crew = groups[1:]
                stops = [st for st in stops if st[1] != 'box' or id(st[3]) in mine]
        # The tag names the thing, as Mila's do: "Wall 3450 × 200" (P2).
        if not failed and action in ('create', 'modify', 'delete'):
            subject = object_caption([(st[3].get('category'), st[3]['size'])
                                      for st in stops if st[1] == 'box'])
            if subject:
                self._cursor_state(cur, 'idle', subject)
        boxes = [st for st in stops if st[1] == 'box']
        fresh_ids = set(fresh)
        self._held = {'agent': agent, 'action': action, 'fresh': fresh_ids,
                      'ids': set(st[3].get('id') for st in boxes), 'until': 0}
        fresh_boxes = [st[2] for st in boxes if st[3].get('id') in fresh_ids]
        if cluster_stops(len(boxes)):
            # Many targets: one frame round them all and one stop, not a box each.
            u = union_box([st[2] for st in boxes])
            text = u'\u00d7{} · {}'.format(max(n_targets, len(boxes)), label)
            stops = [(((u[0] + u[2]) / 2.0, (u[1] + u[3]) / 2.0), 'box', u,
                      {'label': text, 'size': text, 'fresh': bool(fresh_boxes)})] + [
                st for st in stops if st[1] != 'box']
        active_local = self._local(snap['active']['rect'])
        # The pane the call goes through (Project Browser > Sheets), unless
        # the cursor already stands there from working().
        here = self._at(cur)
        head = [st for st in ui if st.get('when') == 'before']
        head_pts = [self._ui_local(st)[0] for st in head]
        if head_pts and abs(head_pts[0][0] - here[0]) + abs(head_pts[0][1] - here[1]) < 30:
            head, head_pts = head[1:], head_pts[1:]
        # Draw-along (P5): a new wall / beam / grid is visited start then end,
        # straight, with a line growing behind the cursor.
        along = action == 'create' and not failed and not reduce
        lines, arrive_at = [], []
        if stops:
            points = []
            for st in stops[:MAX_STOPS]:
                ends = st[3].get('line') if along and st[1] == 'box' else None
                if ends:
                    a = self._local((ends[0][0], ends[0][1], ends[0][0], ends[0][1]))[:2]
                    b = self._local((ends[1][0], ends[1][1], ends[1][0], ends[1][1]))[:2]
                    points.extend([a, b])
                    lines.append((len(points) - 2, a, b))
                else:
                    points.append(st[0])
                arrive_at.append(len(points) - 1)
        elif ui and followed:
            # The view it opened (a new sheet): into it, as a double-click would.
            points = [((active_local[0] + active_local[2]) / 2.0,
                       (active_local[1] + active_local[3]) / 2.0)]
        elif ui:
            points = []
            if not head_pts:        # already there: it clicks again as the call lands
                head, head_pts = [ui[0]], [self._ui_local(ui[0])[0]]
        else:
            # Nothing to point at (a read, a list, a review): the cursor stays
            # where it last worked and clicks once (B2: no random hops).
            points = scan_points((cur['x'], cur['y']), active_local, 0, 1)
        if points:
            points[-1] = spread_point(points[-1], self._others(agent))     # B4
        all_pts = head_pts + points
        sched = self._ui_schedule(['ui'] * len(head_pts) + ['box'] * len(points), all_pts)
        ui_sched, sched_all = sched[:len(head_pts)], sched
        sched = sched[len(head_pts):] or sched_all[-1:]     # the model part of the tour
        hold = int(FRESH_HOLD_S * 1000 * f)
        self._held['until'] = (time.time() + sched[-1][2] / 1000.0 +
                               (FRESH_HOLD_S if fresh_ids else BOX_HOLD_S) * f)
        self._into = None
        for (x, y, arrive, _leave), st in zip(ui_sched, head):
            self._draw_pane(st, acolor, arrive, hold)
        change_by_id = dict(changes)
        clash_ids = dict(clashes)
        for k, (_pt, kind, b, item) in enumerate(stops):
            at = arrive_at[k] if k < len(arrive_at) else len(sched) - 1
            arrive = sched[min(at, len(sched) - 1)][2]
            self._enter(item, None if id(item) in self._home else active)
            if kind == 'box':
                self._draw_box(b[0], b[1], b[2], b[3], item.get('label') or item['size'],
                               action, arrive,
                               fresh=item.get('fresh') or item.get('id') in fresh_ids,
                               item=item)
                if item.get('id') in change_by_id:
                    self._draw_chip(b[0], b[3] + 24, change_by_id[item['id']], acolor, arrive)
                if item.get('id') in clash_ids:
                    self._flash_clash(b, arrive, item)
            else:
                self._draw_gone(b[0], b[1], b[2], b[3], arrive, item)
        for old, new in ghosts:
            self._enter(new)
            self._draw_ghost(old, new, acolor, sched[0][2])
        self._into = None
        self._draw_offscreen(active_local, snap.get('offscreen') or (), acolor)
        if created and ui and not fresh_boxes and not failed:
            # Sheets / views have no box in the model: name them at the row
            # of the browser they were made in ("Sheets ×3 created").
            (px, py), b = self._ui_local(ui[0])
            arrive = (ui_sched[0] if ui_sched else sched_all[-1])[2]
            self._draw_label((b[0] + 4, py - 10, b[2] - 4, py + 10), created, action,
                             arrive, hold)
        self._enter(geo=active)
        if created and fresh_boxes and not failed:
            # What the call made or changed, named once above it; it stays.
            self._draw_label(union_box(fresh_boxes), created, action, sched[-1][2], hold)
            if not reduce and len(fresh_boxes) > 1 and len(stops) == len(boxes) > 1:
                self._build_trail(sched, acolor, hold)
        seed = self._actions
        if not reduce:
            self._trail(here[0], here[1], all_pts[0][0], all_pts[0][1], acolor,
                        BEND if seed % 2 == 0 else -BEND)
        for ia, a, b in lines:
            if ia + 1 < len(sched):
                start = sched[ia][3]
                self._draw_along(a, b, acolor, start, sched[ia + 1][2] - start, hold)
        straight = set(len(head_pts) + ia + 1 for ia, _a, _b in lines)
        self._tour(cur, sched_all, shake=failed and not reduce, seed=seed, straight=straight)
        if stops:
            last = stops[min(len(stops), MAX_STOPS) - 1][3]
            geo = self._home.get(id(last), active)
            self._anchor(cur, last if last.get('id') is not None else (boxes or stops)[0][3], geo)
        elif points and ui:
            self._anchor(cur, None, active)     # in the view it opened
        elif ui:
            cur['at'] = None                    # on a pane
        if not reduce:
            ring = '#DC2626' if failed else acolor
            for x, y, arrive, _leave in sched_all:
                self._ripple(x, y, ring, arrive)
            self._press(cur, [st[2] for st in sched_all])
        self._wake(cur)
        if crew:
            self._crew(agent, action, crew, here, hold, failed)
        self._layout_tags(agent)

    def _log_step(self, agent, action, tool_name, failed, caption, detail, changes, clashes,
                  record, goto=None):
        """The step on the bar: feed row, counts, changed values."""
        step = {'agent': agent, 'action': action, 'caption': caption, 'tool': detail,
                'failed': failed, 't': time.time(), 'goto': goto}
        self._last_changes = [text for _i, text in changes]
        if record:                  # a replay neither counts nor lists a step twice
            self._feed.insert(0, step)
            for elem_id, others in clashes:
                self._feed.insert(0, {
                    'agent': agent, 'action': action, 'tool': tool_name, 'failed': True,
                    'kind': 'warn', 't': time.time(),
                    'caption': u'{} and {} both edited element {}'.format(
                        agent_style(agent)[0], ', '.join(agent_style(o)[0] for o in others),
                        elem_id)})
            del self._feed[FEED_SIZE:]
            counts = self._counts.setdefault(agent, {})
            counts[action] = counts.get(action, 0) + 1
            self._actions += 1
            self._failed += 1 if failed else 0
            self._note = ''
        else:
            self._replay_step = step    # the band fills to k / n with this step on it
        self._last = time.time()

    # ── chips, conflicts, off-screen arrows ──────────────────────────────────

    def _draw_chip(self, x, y, text, color, delay_ms):
        """'Comments: "" → Checked' under a box."""
        from System.Windows import Thickness
        from System.Windows.Controls import Canvas
        chip = self._pill(self._glyph_label('\uE70F', text, '#111827', 10), '#FEF3C7', radius=2)
        chip.BorderBrush = self._brush(color)
        chip.BorderThickness = Thickness(1)
        chip.Opacity = 0
        Canvas.SetLeft(chip, x)
        Canvas.SetTop(chip, y)
        self._put(chip, True)
        self._pulse(chip, delay_ms, int(BOX_HOLD_S * 1000 * speed_factor()) + 1500,
                    self._remover(chip))

    def _flash_clash(self, b, delay_ms, item=None):
        """Two agents edited this element: a thick red frame flashes."""
        from System.Windows.Controls import Canvas
        group = Canvas()
        group.Opacity = 0
        group.Children.Add(self._shape(item, (b[0] - 4, b[1] - 4, b[2] + 4, b[3] + 4),
                                       '#DC2626', thickness=3, fill_alpha=30)[0])
        self._put(group)
        frames = [(0.0, delay_ms)]
        for k in range(3):
            frames += [(1.0, delay_ms + 150 + 400 * k), (0.2, delay_ms + 350 + 400 * k)]
        frames += [(1.0, delay_ms + 1400), (1.0, delay_ms + 3000), (0.0, delay_ms + 3600)]
        group.BeginAnimation(_opacity_property(), self._anim(frames, self._remover(group)))

    def _draw_offscreen(self, rect, points, color):
        """Edge arrows (with a count) toward targets outside the view."""
        from System.Windows import Thickness
        from System.Windows.Controls import Canvas
        from System.Windows.Media import Geometry, RotateTransform
        from System.Windows.Shapes import Path
        local = [((px - self._origin[0]) / self._dpi(), (py - self._origin[1]) / self._dpi())
                 for px, py in points]
        for x, y, angle, count in offscreen_markers(rect, local):
            group = Canvas()
            group.Opacity = 0
            arrow = Path()
            arrow.Data = Geometry.Parse('M0,-9 L16,0 L0,9 L4,0 Z')
            arrow.Fill = self._brush(color)
            arrow.RenderTransform = RotateTransform(angle)
            Canvas.SetLeft(arrow, x)
            Canvas.SetTop(arrow, y)
            group.Children.Add(arrow)
            badge = self._pill(self._text('{}'.format(count), 10), color, radius=8)
            badge.Padding = Thickness(5, 0, 5, 0)
            Canvas.SetLeft(badge, x - 22)
            Canvas.SetTop(badge, y - 22)
            group.Children.Add(badge)
            group.ToolTip = '{} target{} off screen'.format(count, '' if count == 1 else 's')
            self._put(group, True)
            self._pulse(group, 200, int(BOX_HOLD_S * 1000), self._remover(group))

    # ── replay and the idle summary ─────────────────────────────────────────

    def _replay_clicked(self):
        if not self._host('replay'):        # it comes back as replay() with the cameras
            self.replay()

    def replay(self, now=None):
        """Play the last steps again, where their elements are on screen now (now = the
        views' geometry). Not while a call runs: it would clear that call's cursor."""
        if not self._history or self._replay is not None:
            return
        if self._working:
            self._note = u'Replay waits until the running call ends'
            return
        from System import TimeSpan
        if now is not None:
            self._now = dict((g['id'], g) for g in now)
        self._end_summary()
        self._note = ''
        for cur in self._cursors.values():
            cur['group'].BeginAnimation(_opacity_property(), None)
        self._wipe()
        self._replay = [list(self._history), 0]
        self._replay_timer.Interval = TimeSpan.FromMilliseconds(int(1500 * speed_factor()))
        self._replay_timer.Start()
        self._on_replay_tick(None, None)

    def _on_replay_tick(self, sender, e):
        try:
            if self._replay is None:
                self._replay_timer.Stop()
                return
            records, k = self._replay
            if k >= len(records):
                self._stop_replay(u'Replay done · {} steps'.format(len(records)))
                self._refresh_hud()
                return
            rec = records[k]
            self._replay[1] = k + 1
            # show() redraws the bar: its band carries the step and fills to k / n.
            self.show(rec[0], rec[1], rec[2], rec[3], self._snap_now(rec[4]), rec[5], args=rec[6],
                      n_targets=rec[7], changes=rec[8], clashes=rec[9], touched=rec[10],
                      goal=rec[11], record=False, task_text=rec[12], created=rec[13],
                      fresh=rec[14], ui=rec[15])
        except Exception:
            self._stop_replay()

    def _snap_now(self, snap):
        """A recorded snapshot with the cameras of now; views not on screen are left out."""
        views = [move_geo(g, self._now[g['id']]) for g in snap['views'] if g['id'] in self._now]
        if not views:
            views = [move_geo(snap['active'], None)]
            if self._now:
                views = [dict(views[0], **list(self._now.values())[0])]
        return dict(snap, views=views, active=views[0], rect=union_rect([g['rect'] for g in views]),
                    offscreen=views[0].get('offscreen') or [])

    def _stop_replay(self, note=''):
        """End a replay (done, failed, or a live call arrived); `note` goes
        to the footer."""
        if self._replay is None:
            return
        self._replay = None
        self._replay_step = None
        self._replay_timer.Stop()
        self._note = note

    def _keep(self):
        return self._option('keep')

    def _enter_summary(self, keep=False):
        """Agents idle: boxes, effects and Glow leave at once; each cursor
        parks beside its last work, dimmed, its name only, for PARK_S, then
        leaves too (owner, 2026-11-17: they must not stay after the agent
        stopped; v3 P3: a short authorship map first). The bar lists each
        agent's counts and Keep bar keeps only the bar (folded). A call that
        arrives meanwhile keeps them (_end_summary)."""
        self._summary = time.time()
        self._resting = keep
        fn = (self.host.callbacks if self.host is not None else {}).get('idle')
        if fn is not None:
            fn()                        # Glow off the model (main thread)
        self._drop_crew()
        self._into = None
        if not self._cursors:
            self._leave()
            return
        groups = [c['group'] for c in self._cursors.values()]
        reduce = self._reduce()
        for child in list(self.canvas.Children):
            if any(child is g for g in groups):
                continue
            if reduce:
                self.canvas.Children.Remove(child)
            else:
                child.BeginAnimation(_opacity_property(), self._anim(
                    ((1.0, 0), (0.0, 420)), self._remover(child)))
        self._layers = {}
        self._held = None
        for cur in self._cursors.values():
            self._park(cur)

    def _fade_out(self):
        """Parked long enough: the cursors fade, then the canvas goes."""
        if self._leaving is not None:
            return
        if self._reduce() or not self._cursors:
            self._leave()
            return
        token = self._leaving = object()

        def gone(s, e):
            if self._leaving is token:      # nothing came back meanwhile
                self._leave()
        try:
            self.canvas.BeginAnimation(_opacity_property(),
                                       self._anim(((1.0, 0), (0.0, 420)), gone))
        except Exception:
            self._leave()

    def _leave(self):
        """Take cursors and boxes off the views and hide the canvas window."""
        self._leaving = None
        for cur in self._cursors.values():
            cur['group'].BeginAnimation(_opacity_property(), None)
        self._wipe()
        self.win.Hide()
        self.canvas.BeginAnimation(_opacity_property(), None)
        self.canvas.Opacity = 1.0

    def _end_summary(self):
        if self._leaving is not None:       # back before the cursors had gone
            self._leaving = None
            self.canvas.BeginAnimation(_opacity_property(), None)
            self.canvas.Opacity = 1.0
        if self._summary is not None:
            self._summary = None
            self._resting = False

    def _host(self, name, *args):
        """Call back into agent_cursors (it moves to Revit's thread itself)."""
        fn = (self.host.callbacks if self.host is not None else {}).get(name)
        return fn(*args) if fn is not None else None

    def _select_touched(self):
        self._host('select_touched')

    def hide(self):
        for item in list(self._asks):          # closing the bar answers No
            self._answer(item['rid'], False)
        self._timer.Stop()
        for cur in self._cursors.values():
            cur['group'].BeginAnimation(_opacity_property(), None)
        self._wipe()
        self._counts = {}
        self._views = []
        self._feed = []
        self._scroll = {}
        self._actions = 0
        self._transient = []
        self._working = {}
        self._waiting = {}
        self._acting = {}
        self._goals = {}
        self._plans = {}
        self._files = []
        self._failed = 0
        self._last_changes = []
        self._note = ''
        self._hidden = set()
        self._close_options(fade=False, refresh=False)
        self._folded = False
        self._replay = None
        self._replay_step = None
        self._replay_timer.Stop()
        self._stop_loops()
        self._drawn = {}
        self._end_summary()
        self._wanted = False
        self.win.Hide()
        self.hud.Hide()

    def _on_tick(self, sender, e):
        try:
            now = time.time()
            self._sync_bar()
            queue = self._queue()
            if bool(queue) != bool(self._drawn.get('queue')) and self.hud.IsVisible:
                self._refresh_hud()
            elif queue and self._queue_label is not None:
                self._queue_label.Text = queue
            if self._working and self._status_label is not None:
                self._status_label.Text = status_text('working', self._seconds())
            if self._working or self._waiting or self._asks or self._replay is not None:
                self._last = now
                return
            for key, cur in list(self._cursors.items()):
                # A call ended a while ago and no next one yet: "thinking" (P4).
                if (self._summary is None and not cur.get('thinking') and cur.get('shown_at')
                        and now - cur['shown_at'] >= THINK_AFTER_S and not is_crew(key)):
                    self._think(cur)
            if self.hud.IsVisible and (self._fold_due() or self._stale_hud()):
                self._refresh_hud()             # folded / status or "ago" text moved on
            if self.hud.IsMouseOver:
                self._last = now            # reading the HUD / toggling
                if self._summary is not None:
                    self._summary = now
            elif self._summary is not None:
                if now - self._summary >= SUMMARY_S and not self._keep():
                    self.hide()
                elif self._cursors and now - self._summary >= PARK_S:
                    self._fade_out()            # parked long enough (P3)
            elif now - self._last >= IDLE_HIDE_S:
                keep = self._keep()
                if self._actions or keep:
                    self._enter_summary(keep)
                    self._refresh_hud()
                else:
                    self.hide()
        except Exception:
            pass

    def _queue(self):
        """'Queued · GPT 4 s' for the calls that wait for Revit, or ''."""
        text = queue_text(self._host('queue') or ())
        return u'Queued \u00b7 ' + text if text else ''

    def _stale_hud(self):
        """The status pill or a "last step … ago" text would read differently
        now than when the bar was drawn."""
        return (self._drawn.get('state') != self._state()
                or self._drawn.get('ago') != self._ago_texts())

    def _ago_texts(self):
        """{agent: 'last step 7 s ago'} for the agents with a goal or a plan (P7)."""
        out = {}
        now = time.time()
        for agent in self._agents():
            if not (self._goals.get(agent) or plan_progress(self._plans.get(agent))):
                continue
            last = [st['t'] for st in self._feed if st.get('agent') == agent and not st.get('kind')]
            if last:
                out[agent] = u'last step ' + last_step_text(now - last[0])
        return out

    def _fold_due(self):
        from System.Windows import Visibility
        folded = self._compact.Visibility == Visibility.Visible
        want = should_collapse(self._folded, time.time() - self._last, self._hover, self._asks)
        return want != folded

    def _on_front_tick(self, sender, e):
        """Own thread only (the windows are Topmost): hide while Revit is
        minimized or another app's window covers its views; stay visible
        while the AI app sits beside Revit or on another screen."""
        try:
            front, minimized, rect = _front_info(self.host.revit_hwnd if self.host else None)
            self._front_ok = ok = not front_hides(front, minimized, rect, self._canvas_px)
            model = self._model()
            for window in (self.win, self.hud):
                if window is self.win and not model:
                    continue                # bar only: the canvas stays hidden
                if window is self.hud and self._asks:
                    if not window.IsVisible:
                        window.Visibility = _visibility('Visible')
                    continue                # a question waits: stay in sight
                if window is self.hud and not self._bar_on():
                    window.Visibility = _visibility('Hidden')
                    continue
                if not ok and window.IsVisible:
                    window.Visibility = _visibility('Hidden')
                elif ok and self._wanted and not window.IsVisible and (
                        window is self.hud or self._summary is None):
                    window.Visibility = _visibility('Visible')
        except Exception:
            pass


def _middle_button():
    """The mouse button that pans and orbits a view is down."""
    try:
        import ctypes
        return bool(ctypes.windll.user32.GetAsyncKeyState(4) & 0x8000)
    except Exception:
        return False


def _swallow(sender, e):
    e.Handled = True


def _translate_x():
    from System.Windows.Media import TranslateTransform
    return TranslateTransform.XProperty


def _translate_y():
    from System.Windows.Media import TranslateTransform
    return TranslateTransform.YProperty


def _thickness(n):
    from System.Windows import Thickness
    return Thickness(n)


def _visibility(name):
    from System.Windows import Visibility
    return getattr(Visibility, name)


_PID = [None]


def _hwnd_int(hwnd):
    try:
        return int(hwnd.ToInt64())      # System.IntPtr
    except AttributeError:
        return int(hwnd or 0)


def _front_info(revit_hwnd):
    """(foreground window is Revit, Revit minimized, foreground window rect in
    screen px or None). Unknown -> (True, False, None): keep showing."""
    try:
        import ctypes

        class _RECT(ctypes.Structure):
            _fields_ = [('left', ctypes.c_long), ('top', ctypes.c_long),
                        ('right', ctypes.c_long), ('bottom', ctypes.c_long)]

        user32 = ctypes.windll.user32
        if _PID[0] is None:
            from System.Diagnostics import Process
            _PID[0] = Process.GetCurrentProcess().Id
        minimized = False
        main = _hwnd_int(revit_hwnd)
        if main:
            minimized = bool(user32.IsIconic(ctypes.c_void_p(main)))
        hwnd = user32.GetForegroundWindow()
        pid = ctypes.c_ulong(0)
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        if pid.value == _PID[0]:
            return True, minimized, None
        r = _RECT()
        if not hwnd or not user32.GetWindowRect(ctypes.c_void_p(hwnd), ctypes.byref(r)):
            return False, minimized, None
        return False, minimized, (r.left, r.top, r.right, r.bottom)
    except Exception:
        return True, False, None


def _light(snap):
    """A snapshot without Revit objects, kept for Replay."""
    views = []
    for geo in snap.get('views') or ():
        views.append(dict((k, v) for k, v in geo.items() if k != 'view'))
    active = views[0] if views else {}
    out = dict((k, v) for k, v in snap.items() if k not in ('views', 'active'))
    out['views'], out['active'] = views, active
    return out
