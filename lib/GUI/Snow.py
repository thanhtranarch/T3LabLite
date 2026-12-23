# -*- coding: utf-8 -*-
"""Snow theme: flakes fall inside every T3Lab window and slowly pile up on its
title bar and bottom edge (docs/snow-theme.md). On by default; the first window
that shows it asks once whether to turn it off.

One overlay per window, never hit-testable, so it cannot take a click. WPF
moves two tiled brushes; no Python runs per frame. The frame rate is capped
because a transparent window (AllowsTransparency) repaints whole on each frame.
The switch is snow.json, shared with Agent Studio and T3Lab Lite; BG Theme > Snow.
Test: python lite_guard/test_snow.py. NOT verified in Revit.
"""
import io
import json
import os
import random
import time

from core import paths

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
NO_QUESTION = ('T3Dialog',)         # a question on top of a question
QUESTION = ('Snow now falls in T3Lab windows and slowly piles up. Do you want to keep it?\n\n'
            'You can change this later in Settings > BG Theme > Snow.')
NS = ('xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" '
      'xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"')


def snow_file():                    # = core/agent_studio.snow_file
    return os.path.join(paths.settings_dir(), 'snow.json')


def _read():
    try:
        with io.open(snow_file(), 'r', encoding='utf-8') as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def is_on():
    return _read().get('on') is not False


def set_on(on):
    """Save the switch (no need to ask any more); False when it could not be written."""
    try:
        paths.atomic_write(snow_file(),
                           json.dumps({'on': bool(on), 'asked': True}, ensure_ascii=False).encode('utf-8'))
        return True
    except Exception:
        return False


def show_garden():
    """Agent Studio opens on its Garden scene: only that one has snow to play with."""
    folder = os.path.join(paths.settings_dir(), 'studio')       # = core/agent_studio.studio_dir
    path, look = os.path.join(folder, 'look.json'), {}
    try:
        with io.open(path, 'r', encoding='utf-8') as f:
            look = json.load(f)
    except (IOError, OSError, ValueError):
        pass
    look = dict(look if isinstance(look, dict) else {}, scene='Garden')
    try:
        if not os.path.isdir(folder):
            os.makedirs(folder)
        paths.atomic_write(path, json.dumps(look, ensure_ascii=False).encode('utf-8'))
    except Exception:
        pass                        # the Studio still opens, on the scene used last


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


def fall_xaml(colour, layer):
    size, _seconds, opacity, flakes = layer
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
        colour = '{}'.format(window.FindResource('T3.Accent').Color)
        fill = '{}'.format(window.FindResource('T3.Accent.Fill').Color)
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
            for layer in map(scatter, LAYERS):
                self.falls.append((add(fall_xaml(colour, layer), 0, rows, 901), layer))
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


def _ask_once(window):
    """After the first window that shows snow is up and idle. ApplicationIdle is below the
    priority _do_events pumps at, so the question never lands inside a running job."""
    if _read().get('asked') or type(window).__name__ in NO_QUESTION:
        return
    from System import Action
    from System.Windows.Threading import DispatcherPriority

    def ask():
        # Saved first: a second window, or a crash here, must not ask again.
        if _read().get('asked') or not window.IsActive or not set_on(True):
            return
        from GUI import T3Dialog
        # Closing the question keeps the snow: only the button turns it off.
        if T3Dialog.choose(QUESTION, ('Keep snow', 'Turn off'), title='Snow theme',
                           owner=window) == 'Turn off':
            set_on(False)
            attach(window)

    def rendered(sender, e):
        window.ContentRendered -= rendered
        window.Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, Action(ask))
    window.ContentRendered += rendered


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
        if on is None:
            _ask_once(window)
        return True
    except Exception:
        return False
