# -*- coding: utf-8 -*-
"""Seasonal background: snow, and from 1 January Tet li xi envelopes, fall inside every
T3Lab window and slowly pile up on its title bar and bottom edge
(docs/snow-theme.md). On by default; every title bar carries the switch
(add_switch), so no window asks about it. season() picks the look by the date.

One overlay per window, never hit-testable, so it cannot take a click. WPF
moves two tiled brushes; no Python runs per frame. The frame rate is capped
because a transparent window (AllowsTransparency) repaints whole on each frame.
The switch is snow.json, shared with T3Lab Lite; also in BG Theme > Snow.
Test: python lite_guard/test_snow.py. NOT verified in Revit.
"""
import math
import os
import random
import time

from core import paths
from core import season as seasons

SINCE_ENV = 'T3LAB_SNOW_SINCE'      # one pile for the whole Revit session, T3Lab Lite included
FULL_S = 20 * 60.0
FIRST = 0.15                        # share of the full depth when the snow starts
FRAME_RATE = 20
# (tile size, seconds to fall one tile, opacity, [(x, y, radius)]); a flake stays inside its tile.
# scatter() gives every window its own places and speed.
LAYERS = ((190, 17.0, 0.30, ((22, 30, 1.3), (88, 12, 1.0), (150, 58, 1.5), (52, 96, 1.1),
                             (118, 130, 1.4), (176, 160, 1.0), (18, 168, 1.2))),
          (260, 13.0, 0.45, ((40, 44, 2.4), (170, 24, 1.9), (228, 118, 2.6), (104, 150, 2.1),
                             (30, 214, 1.9), (192, 226, 2.3))))
# (row, height, drift): both edges keep 9 px or more free around their buttons
PILES = (('title', 7, 'M0,7 L0,4 C8,1 16,1 24,3 C34,5.5 42,2 52,1.5 C64,1 70,4.5 80,4 '
                      'C88,3.5 94,2 100,3 L100,7 Z'),
         ('bottom', 9, 'M0,9 L0,3 C10,0 20,2 30,4 C40,6 48,3 58,2 C70,1 78,5 86,5 '
                       'C92,5 96,3 100,2 L100,9 Z'))
NO_SWITCH = ('T3Dialog',)           # a question keeps its title bar bare
CLOSE_NAMES = ('btn_close', 'btn_close_chrome', 'btn_close_x', 'button_close', 'cancel_btn_top',
               'win_close')         # the X of every tool XAML (lite_guard/test_snow.py checks)
SEASON_ENV, TET_FROM = seasons.SEASON_ENV, seasons.TET_FROM     # the date and the switch: core/season.py
TET_LAYERS = ((230, 16.0, 0.38, ((30, 40, 4.6), (120, 22, 4.0), (186, 96, 5.2), (64, 150, 4.4),
                                 (150, 196, 5.0))),
              (320, 13.0, 0.48, ((40, 70, 10.0), (210, 40, 9.0), (130, 180, 11.0), (250, 250, 9.5))))
# shape, colours = one per layer (colours are T3 brushes); pile = (fill, edge)
OFF_GLYPH, OFF_BRUSH = 'slash', 'T3.TextDisabled'
SEASONS = {
    'snow': {'name': 'Snow', 'glyph': 'snow', 'layers': LAYERS,
             'shape': ('dot', 'dot'), 'colours': ('T3.Accent', 'T3.Accent'),
             'pile': ('T3.Accent.Fill', 'T3.Accent')},
    # owner, 2026-12-26: li xi envelopes, "everyone knows them"; mai petals behind
    'tet': {'name': 'Tet', 'glyph': 'lixi', 'layers': TET_LAYERS,
            'shape': ('petal', 'lixi'), 'colours': ('T3.Plot.3', 'T3.Danger.Accent'),
            'pile': ('T3.Danger.Fill', 'T3.Danger.Accent'),
            'tint': 'T3.Danger.Accent'},        # the switch while on: a red envelope
}
NS = ('xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" '
      'xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"')


snow_file, season, is_on = seasons.snow_file, seasons.season, seasons.is_on


def look():
    return SEASONS[season()]


def tip(on):
    return ('{} on. Click to turn off' if on else '{} off. Click to turn on').format(look()['name'])


def set_on(on):
    """Save this season's switch; False when it could not be written."""
    return seasons.set_on(on, paths.atomic_write)


def level(now=None):
    """How deep the snow is now, FIRST..1: it grows for the whole session."""
    now = time.time() if now is None else now
    try:
        since = float(os.environ[SINCE_ENV])
    except (KeyError, ValueError):
        since = now
        os.environ[SINCE_ENV] = '{:.0f}'.format(now)
    return min(1.0, FIRST + (1.0 - FIRST) * max(0.0, now - since) / FULL_S)


def scatter(layer, rand=random):
    """The same flakes in new places, at another speed."""
    size, seconds, opacity, flakes = layer
    return (size, seconds * rand.uniform(.8, 1.3), opacity, tuple(
        (rand.uniform(r, size - 2 * r), rand.uniform(r, size - r), r) for _x, _y, r in flakes))


def weather(rand=random, spells=8):
    """[(second, strength 0..1)]: snow that comes and goes, light or heavy. The last point is
    the first one again, so WPF can repeat it."""
    first = rand.uniform(.5, 1.0)
    points, at, now = [(0.0, first)], 0.0, first
    for _ in range(spells):
        at += rand.uniform(20, 80)              # this spell holds
        points.append((at, now))
        now = 0.0 if now and rand.random() < .45 else rand.uniform(.25, 1.0)
        at += rand.uniform(6, 14)               # then changes slowly
        points.append((at, now))
    return points + [(at + 10, first)]


def petal(x, y, r):
    """A blossom petal in the dot's place (x = left edge, y = middle), turned by where it is."""
    turn = math.radians((x * 37 + y * 17) % 360)
    cos, sin = math.cos(turn), math.sin(turn)

    def at(px, py):
        return '{:.2f},{:.2f}'.format(x + r + r * (px * cos - py * sin), y + r * (px * sin + py * cos))
    return 'M{} C{} {} {} C{} {} {} Z'.format(
        at(0, -1), at(1.1, -.6), at(.75, .9), at(0, 1), at(-.75, .9), at(-1.1, -.6), at(0, -1))


def lixi(x, y, r):
    """A li xi envelope in the dot's place, tilted a little; the seal is a hole (even-odd)."""
    turn = math.radians((x * 37 + y * 17) % 50 - 25)
    cos, sin = math.cos(turn), math.sin(turn)
    cx, w, h, seal = x + r, .55 * r, .8 * r, .2 * r

    def at(px, py):
        return '{:.2f},{:.2f}'.format(cx + px * cos - py * sin, y + px * sin + py * cos)
    return ('M{} L{} L{} L{} Z M{},{} a{s},{s} 0 1 0 {d},0 a{s},{s} 0 1 0 -{d},0 Z'.format(
        at(-w, -h), at(w, -h), at(w, h), at(-w, h), '{:.2f}'.format(cx - seal), '{:.2f}'.format(y),
        s='{:.2f}'.format(seal), d='{:.2f}'.format(2 * seal)))


SHAPES = {'petal': petal, 'lixi': lixi}


def fall_xaml(colour, layer, shape='dot'):
    size, _seconds, opacity, flakes = layer
    if shape in SHAPES:
        dots = ' '.join(SHAPES[shape](x, y, r) for x, y, r in flakes)
    else:
        dots = ' '.join('M{0},{1} a{2},{2} 0 1 0 {3},0 a{2},{2} 0 1 0 -{3},0 Z'.format(
            x, y, r, 2 * r) for x, y, r in flakes)
    return ('<Rectangle {ns} Opacity="{o}" IsHitTestVisible="False"><Rectangle.Fill>'
            '<DrawingBrush TileMode="Tile" Stretch="None" ViewportUnits="Absolute" '
            'Viewport="0,0,{s},{s}" ViewboxUnits="Absolute" Viewbox="0,0,{s},{s}">'
            '<DrawingBrush.Transform><TranslateTransform/></DrawingBrush.Transform>'
            '<DrawingBrush.Drawing><GeometryDrawing Brush="{c}" Geometry="{d}"/>'
            '</DrawingBrush.Drawing></DrawingBrush></Rectangle.Fill></Rectangle>').format(
                ns=NS, o=opacity, s=size, c=colour, d=dots)


def pile_xaml(fill, edge, height, drift):
    return ('<Path {ns} Height="{h}" Stretch="Fill" VerticalAlignment="Bottom" Data="{d}" '
            'Fill="{f}" Stroke="{e}" StrokeThickness="0.6" IsHitTestVisible="False" '
            'RenderTransformOrigin="0.5,1"><Path.RenderTransform><ScaleTransform/>'
            '</Path.RenderTransform></Path>').format(ns=NS, h=height, d=drift, f=fill, e=edge)


class _Overlay(object):
    """The snow of one window. Runs only while its elements are loaded."""

    def __init__(self, window, grid):
        from System.Windows.Controls import Grid, Panel
        from System.Windows.Markup import XamlReader
        now = look()

        def brush(key):
            return '{}'.format(window.FindResource(key).Color)
        fill, colour = map(brush, now['pile'])
        rows, cols = max(1, grid.RowDefinitions.Count), max(1, grid.ColumnDefinitions.Count)
        self.grid, self.parts, self.falls, self.piles = grid, [], [], []

        def add(xaml, row, span, z):
            part = XamlReader.Parse(xaml)
            Grid.SetRow(part, row)
            Grid.SetRowSpan(part, span)
            Grid.SetColumnSpan(part, cols)
            Panel.SetZIndex(part, z)
            self.parts.append(part)
            return part
        for edge, height, drift in PILES:
            if edge == 'title' and rows < 2:
                continue                # no title bar row to lie on
            self.piles.append(add(pile_xaml(fill, colour, height, drift),
                                  0 if edge == 'title' else rows - 1, 1, 900))
        if _can_animate():
            for key, shape, layer in zip(now['colours'], now['shape'], map(scatter, now['layers'])):
                self.falls.append((add(fall_xaml(brush(key), layer, shape), 0, rows, 901), layer))
        self.parts[0].Loaded += self.start
        self.parts[0].Unloaded += self.stop
        for part in self.parts:
            grid.Children.Add(part)
        if self.parts[0].IsLoaded:
            self.start()

    def start(self, sender=None, e=None):
        try:
            from System import TimeSpan
            from System.Windows import Duration, UIElement
            from System.Windows.Media import ScaleTransform, TranslateTransform
            from System.Windows.Media.Animation import (
                DoubleAnimation, DoubleAnimationUsingKeyFrames, KeyTime, LinearDoubleKeyFrame,
                RepeatBehavior, Timeline)

            def run(target, prop, first, last, seconds, forever):
                move = DoubleAnimation(first, last, Duration(TimeSpan.FromSeconds(seconds)))
                if forever:
                    move.RepeatBehavior = RepeatBehavior.Forever
                Timeline.SetDesiredFrameRate(move, FRAME_RATE if forever else 1)
                target.BeginAnimation(prop, move)
            now = level()
            for part in self.piles:
                run(part.RenderTransform, ScaleTransform.ScaleYProperty, now, 1.0,
                    max(1.0, FULL_S * (1.0 - now) / (1.0 - FIRST)), False)
            for part, (size, seconds, _opacity, _flakes) in self.falls:
                run(part.Fill.Transform, TranslateTransform.YProperty, 0.0, float(size),
                    seconds, True)
            spells = weather()
            for part, (_size, _seconds, opacity, _flakes) in self.falls:
                change = DoubleAnimationUsingKeyFrames()
                for at, strength in spells:
                    change.KeyFrames.Add(LinearDoubleKeyFrame(
                        opacity * strength, KeyTime.FromTimeSpan(TimeSpan.FromSeconds(at))))
                change.RepeatBehavior = RepeatBehavior.Forever
                Timeline.SetDesiredFrameRate(change, 2)
                part.BeginAnimation(UIElement.OpacityProperty, change)
        except Exception:
            pass

    def stop(self, sender=None, e=None):
        """A forever animation keeps ticking on Revit's UI thread until it is taken off."""
        try:
            from System.Windows import UIElement
            from System.Windows.Media import ScaleTransform, TranslateTransform
            for part in self.piles:
                part.RenderTransform.BeginAnimation(ScaleTransform.ScaleYProperty, None)
            for part, _layer in self.falls:
                part.Fill.Transform.BeginAnimation(TranslateTransform.YProperty, None)
                part.BeginAnimation(UIElement.OpacityProperty, None)
        except Exception:
            pass

    def remove(self):
        self.stop()
        for part in self.parts:
            try:
                self.grid.Children.Remove(part)
            except Exception:
                pass


def _show(window, on):
    """Glyph and tip of the title bar switch; True when it had to change."""
    button = getattr(window, '_t3_snow_switch', None)
    state = (season(), on)              # a window open over New Year's night changes season
    if button is None or getattr(window, '_t3_snow_on', None) == state:
        return False
    window._t3_snow_on = state
    from GUI import t3_code_ui
    now = look()
    icon = t3_code_ui.icon(now['glyph'], owner=window)
    try:
        if not on:                      # the same icon under a grey slash (owner, 2026-12-26)
            from System.Windows.Controls import Grid
            slash = t3_code_ui.icon(OFF_GLYPH, owner=window)
            t3_code_ui.set_icon_brush(slash, window.FindResource(OFF_BRUSH))
            both = Grid()
            both.Children.Add(icon)
            both.Children.Add(slash)
            icon = both
        elif now.get('tint'):
            t3_code_ui.set_icon_brush(icon, window.FindResource(now['tint']))
    except Exception:
        pass                            # the plain icon in the title bar's ink; the tip tells the state
    button.Content = icon
    button.ToolTip = tip(on)
    return True


def toggle(window):
    """The switch was clicked: save, then show it here. Other windows follow when activated."""
    on = not is_on()
    if set_on(on):
        _show(window, on)
        attach(window, on)
        changed = getattr(window, 'snow_switched', None)    # BG Theme keeps its own checkbox equal
        if changed is not None:
            changed(on)
    return is_on()


def follow(window):
    """A window that comes to the front takes the switch as another window (or T3Lab Lite) left it."""
    try:
        on = is_on()
        if not _show(window, on):
            return False
        attach(window, on)
        return True
    except Exception:
        return False


def add_switch(window):
    """The season's on / off button left of the window buttons, in the X's own row. Never raises."""
    try:
        if type(window).__name__ in NO_SWITCH or getattr(window, '_t3_snow_switch', None) is not None:
            return False
        from System.Windows.Controls import Button, StackPanel
        from System.Windows.Shell import WindowChrome
        from GUI import t3_code_ui
        close = next((b for b in (window.FindName(n) for n in CLOSE_NAMES) if b is not None), None)
        row = getattr(close, 'Parent', None)
        if not isinstance(row, StackPanel):
            return False
        button = Button()
        button.Style = window.FindResource('T3.WinCtrl')
        button.Focusable = False        # Tab order of the tool stays as its XAML has it
        WindowChrome.SetIsHitTestVisibleInChrome(button, True)
        first = next((i for i, child in enumerate(row.Children) if isinstance(child, Button)), 0)
        row.Children.Insert(first, button)
        window._t3_snow_switch = button
        _show(window, is_on())
        button.Click += lambda sender, e: toggle(window)
        window.Activated += lambda sender, e: follow(window)
        return True
    except Exception:
        return False


def _can_animate():
    """No falling flakes over Remote Desktop or with Windows animations off: only the pile."""
    try:
        from System.Windows import SystemParameters
        from System.Windows.Media import RenderCapability
        return bool(SystemParameters.ClientAreaAnimation) and (RenderCapability.Tier >> 16) > 0
    except Exception:
        return False


def attach(window, on=None):
    """Put the snow on `window`, or take it off. Never raises: a tool opens without it."""
    try:
        old = getattr(window, '_t3_snow', None)
        if old is not None:
            old.remove()
            window._t3_snow = None
        if not (is_on() if on is None else on):
            return False
        from System.Windows.Controls import Grid
        grid = getattr(getattr(window, 'Content', None), 'Child', None)
        if not isinstance(grid, Grid):
            return False
        window._t3_snow = _Overlay(window, grid)
        return True
    except Exception:
        return False
