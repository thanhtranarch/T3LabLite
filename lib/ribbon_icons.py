# -*- coding: utf-8 -*-
"""Ribbon icons pixel-exact at any Windows display scale — IronPython part.

pyRevit loads `icon.png` and lets WPF rescale it, so icons are soft on a
125-150 % laptop: 7.x decodes 32 px at 96 DPI and WPF stretches it to 40/48 px;
6.5.5 decodes 2x size * scale and WPF halves it. SVG is never read
(pyRevit 7.1 IconManager.LoadBitmapSource skips `.svg`).

dev/build_icons.py renders every T3 Clay icon from its SVG at each pixel size
into strips (`lib/GUI/Resources/ribbon_icons/{light,dark}_<px>.png` +
`index.json`). Here, once pyRevit has built the ribbon, each T3Lab button gets
the strip cell matching the screen scale with DPI = 96 * px / logical, so one
bitmap pixel lands on one screen pixel. A watchdog on Idling puts them back
when pyRevit replaces them (theme change, Reload) or the theme / scale changes.

The 4 locked icons (dev/icons/iconlib.EXEMPT_BUNDLES) are not in the strips and
keep pyRevit's bitmap. Opt-out per machine: env T3LAB_NO_CRISP_ICONS=1 or file
%APPDATA%\\T3LabAI\\ribbon_icons.disabled. Test: dev/test_ribbon_icons.py.

IronPython 2.7 / 3.4 (startup.py) and CPython (test): no f-strings. Nothing
here raises: startup.py must never make Revit fail to start.
"""
from __future__ import unicode_literals

import io
import json
import os
import time

INDEX_FILE = "index.json"
OPT_OUT_ENV = "T3LAB_NO_CRISP_ICONS"
OPT_OUT_FILE = "ribbon_icons.disabled"
LOG_FILE = "ribbon_icons.log"
# AppDomain outlives a pyRevit Reload: a handler from an older startup.py run
# sees a newer token and unhooks itself. Keyed per extension folder: T3Lab and
# T3Lab Lite share the AppDomain and each needs its own watchdog.
TOKEN_KEY = "T3Lab.RibbonIcons.Token"
CHECK_EVERY_S = 2.0
# Ribbon not found after this many checks -> stop looking (pyRevit failed).
FIND_MAX_TRIES = 90
FIRST_DARK_YEAR = 2024      # Revit 2021-2023 report "Dark" but keep a light ribbon

INSTALLED = "installed"
SKIPPED = "skipped"
FAILED = "failed"


def _err(exc):
    try:
        return "%s" % (getattr(exc, "Message", None) or exc)
    except Exception:
        return "<unprintable error>"


def _lib_dir():
    return os.path.dirname(os.path.abspath(__file__))


def token_key():
    return "%s|%s" % (TOKEN_KEY, os.path.normcase(_lib_dir()))


def strip_dir():
    return os.path.join(_lib_dir(), "GUI", "Resources", "ribbon_icons")


def _data_dir():
    return os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "T3LabAI")


def opted_out():
    if (os.environ.get(OPT_OUT_ENV) or "").strip() not in ("", "0"):
        return True
    return os.path.isfile(os.path.join(_data_dir(), OPT_OUT_FILE))


def _log_once(text, _seen=set()):
    """First occurrence of each message -> %APPDATA%\\T3LabAI\\ribbon_icons.log."""
    if text in _seen:
        return
    _seen.add(text)
    try:
        path = os.path.join(_data_dir(), LOG_FILE)
        if not os.path.isdir(os.path.dirname(path)):
            os.makedirs(os.path.dirname(path))
        with io.open(path, "a", encoding="utf-8") as fh:
            fh.write("%s  %s\n" % (time.strftime("%Y-%m-%d %H:%M:%S"), text))
    except Exception:
        pass


# ── Pure logic (tested on CPython) ───────────────────────────────────────


def load_index(folder=None):
    """index.json as a dict, or None when missing / unreadable / inconsistent."""
    try:
        with io.open(os.path.join(folder or strip_dir(), INDEX_FILE), encoding="utf-8") as fh:
            data = json.load(fh)
        names, sizes, logical = data["names"], data["sizes"], data["logical"]
        if not names or not sizes or len(set(names)) != len(names) or len(logical) != 2:
            return None
        return data
    except Exception:
        return None


def pick_pixels(logical, scale, sizes):
    """Rendered size closest to logical * scale (a tie takes the larger)."""
    want = logical * scale
    return min(sizes, key=lambda s: (abs(s - want), -s))


def dpi_for(pixels, logical):
    """DPI that makes a `pixels` bitmap exactly `logical` device-independent px."""
    return 96.0 * pixels / logical


def theme_name(dark):
    return "dark" if dark else "light"


def strip_path(folder, dark, pixels):
    return os.path.join(folder, "%s_%d.png" % (theme_name(dark), pixels))


def plan(index, scale, dark, folder=None):
    """{'small'|'large': (strip path, pixels, dpi)} for this scale and theme."""
    folder = folder or strip_dir()
    small, large = index["logical"]
    out = {}
    for key, logical in (("small", small), ("large", large)):
        px = pick_pixels(logical, scale, index["sizes"])
        out[key] = (strip_path(folder, dark, px), px, dpi_for(px, logical))
    return out


def collect_items(uiapp, names, tabs):
    """[(name, RibbonItem)] for every button named in `names`, children included.

    RibbonPanel.GetItems() returns stacked buttons too; pulldown / split buttons
    expose their members through GetItems(). Never raises.
    """
    wanted = set(names)
    found = []
    seen = set()

    def visit(item, depth):
        try:
            name = item.Name
        except Exception:
            return
        if name in wanted and name not in seen:
            seen.add(name)
            found.append((name, item))
        if depth == 0 and hasattr(item, "GetItems"):
            try:
                for child in item.GetItems() or []:
                    visit(child, 1)
            except Exception:
                pass

    for tab in tabs:
        try:
            panels = uiapp.GetRibbonPanels(tab)
        except Exception:
            continue
        for panel in panels or []:
            try:
                items = panel.GetItems()
            except Exception:
                continue
            for item in items or []:
                visit(item, 0)
    return found


def _same(a, b):
    if a is b:
        return True
    try:
        from System import Object
        return bool(Object.ReferenceEquals(a, b))
    except Exception:
        return False


def apply_icons(items, icons):
    """Set Image / LargeImage from icons[name] = (small, large). Returns count set."""
    done = 0
    for name, item in items:
        pair = icons.get(name)
        if pair is None:
            continue
        try:
            if not _same(item.Image, pair[0]):
                item.Image = pair[0]
            if not _same(item.LargeImage, pair[1]):
                item.LargeImage = pair[1]
            done += 1
        except Exception:
            continue
    return done


def all_ours(items, icons):
    """True while every item still shows the bitmaps we gave it."""
    for name, item in items:
        pair = icons.get(name)
        if pair is None:
            continue
        try:
            if not (_same(item.Image, pair[0]) and _same(item.LargeImage, pair[1])):
                return False
        except Exception:
            return False
    return True


# ── Revit / WPF (only inside Revit) ──────────────────────────────────────


_REFS = []


def _add_refs():
    if not _REFS:
        import clr
        for name in ("AdWindows", "PresentationCore", "WindowsBase", "System.Drawing"):
            try:
                clr.AddReference(name)
            except Exception:
                pass
        _REFS.append(True)


def screen_scale():
    """Device pixels per WPF unit where the ribbon is drawn (1.25 at 125 %)."""
    try:
        _add_refs()
        from Autodesk.Windows import ComponentManager
        from System.Windows import PresentationSource
        source = PresentationSource.FromVisual(ComponentManager.Ribbon)
        if source is not None and source.CompositionTarget is not None:
            scale = source.CompositionTarget.TransformToDevice.M11
            if scale > 0:
                return float(scale)
    except Exception:
        pass
    try:
        _add_refs()
        from System import IntPtr
        from System.Drawing import Graphics
        g = Graphics.FromHwnd(IntPtr.Zero)
        try:
            return float(g.DpiX) / 96.0
        finally:
            g.Dispose()
    except Exception:
        return 1.0


def is_dark(uiapp):
    """Revit 2024+ under the Dark theme (same rule as pyRevit's RevitThemeDetector)."""
    year = 0
    for attr in ("Application", "ControlledApplication"):    # UIApplication / at startup
        try:
            year = int(getattr(uiapp, attr).VersionNumber)
            break
        except Exception:
            continue
    if year and year < FIRST_DARK_YEAR:
        return False
    try:
        from Autodesk.Revit import UI
        manager = getattr(UI, "UIThemeManager", None)
        return manager is not None and "%s" % manager.CurrentTheme == "Dark"
    except Exception:
        return False


def _read_strip(path):
    """(width, height, BGRA bytes) of a strip PNG."""
    from System import Array, Byte, Uri, UriKind
    from System.Windows.Media import PixelFormats
    from System.Windows.Media.Imaging import (BitmapCacheOption, BitmapCreateOptions,
                                              BitmapImage, FormatConvertedBitmap)
    image = BitmapImage()
    image.BeginInit()
    image.UriSource = Uri(path, UriKind.Absolute)
    image.CacheOption = BitmapCacheOption.OnLoad
    image.CreateOptions = BitmapCreateOptions.IgnoreColorProfile
    image.EndInit()
    image.Freeze()
    bgra = FormatConvertedBitmap(image, PixelFormats.Bgra32, None, 0)
    width, height = bgra.PixelWidth, bgra.PixelHeight
    pixels = Array.CreateInstance(Byte, width * height * 4)
    bgra.CopyPixels(pixels, width * 4, 0)
    return width, height, pixels


def _cell(strip, column, pixels, dpi):
    """Frozen BitmapSource of one strip cell at the given DPI."""
    from System import Array, Byte
    from System.Windows.Media import PixelFormats
    from System.Windows.Media.Imaging import BitmapSource
    width, _height, data = strip
    stride = pixels * 4
    cell = Array.CreateInstance(Byte, stride * pixels)
    for row in range(pixels):
        Array.Copy(data, (row * width + column * pixels) * 4, cell, row * stride, stride)
    bitmap = BitmapSource.Create(pixels, pixels, dpi, dpi, PixelFormats.Bgra32, None, cell, stride)
    bitmap.Freeze()
    return bitmap


def build_icons(index, scale, dark, names, folder=None, reader=None, cell=None):
    """{name: (small, large)} for the names present in the strips."""
    reader = reader or _read_strip
    cell = cell or _cell
    columns = dict((n, i) for i, n in enumerate(index["names"]))
    steps = plan(index, scale, dark, folder)
    strips = {}
    for key in ("small", "large"):
        path, px, _dpi = steps[key]
        if path not in strips:
            strips[path] = reader(path)
    icons = {}
    for name in names:
        col = columns.get(name)
        if col is None:
            continue
        icons[name] = tuple(cell(strips[steps[k][0]], col, steps[k][1], steps[k][2])
                            for k in ("small", "large"))
    return icons


class Watchdog(object):
    """Idling handler: find the buttons, give them exact bitmaps, keep them."""

    def __init__(self, uiapp, index, tabs, token):
        self.uiapp = uiapp
        self.index = index
        self.tabs = tabs
        self.token = token
        self.items = []
        self.icons = {}
        self.state = None           # (scale, dark) the icons were built for
        self.tries = 0
        self.last = 0.0
        # One delegate object, so `Idling -=` removes exactly what `+=` added.
        self.handler = lambda sender, args: self.on_idling(sender, args)

    def _current(self):
        try:
            from System import AppDomain
            return AppDomain.CurrentDomain.GetData(token_key()) == self.token
        except Exception:
            return True

    def unhook(self):
        try:
            self.uiapp.Idling -= self.handler
        except Exception:
            pass

    def tick(self):
        """One check. Returns False when the watchdog should stop."""
        if not self.items:
            self.tries += 1
            self.items = collect_items(self.uiapp, self.index["names"], self.tabs)
            if not self.items:
                return self.tries < FIND_MAX_TRIES
        state = (round(screen_scale(), 2), is_dark(self.uiapp))
        if state != self.state:
            self.icons = build_icons(self.index, state[0], state[1],
                                     [n for n, _ in self.items])
            self.state = state
        elif all_ours(self.items, self.icons):
            return True
        apply_icons(self.items, self.icons)
        return True

    def on_idling(self, sender, args):
        now = time.time()
        if now - self.last < CHECK_EVERY_S:
            return
        self.last = now
        if not self._current():
            self.unhook()
            return
        try:
            if not self.tick():
                _log_once("T3Lab buttons not found on the ribbon; pyRevit icons kept")
                self.unhook()
        except Exception as exc:
            _log_once("crisp ribbon icons stopped: %s" % _err(exc))
            self.unhook()


def install(revit_handle):
    """Hook the watchdog. Returns (state, detail); never raises."""
    try:
        if opted_out():
            return SKIPPED, "opted out (%s / %s)" % (OPT_OUT_ENV, OPT_OUT_FILE)
        index = load_index()
        if index is None:
            return FAILED, "no usable %s in %s (run dev/build_icons.py)" % (INDEX_FILE, strip_dir())
        import ribbon_memory
        uiapp = ribbon_memory._uiapp(revit_handle)
        if uiapp is None:
            return FAILED, "no UIApplication / UIControlledApplication at startup"
        from System import AppDomain, Guid
        token = Guid.NewGuid().ToString()
        AppDomain.CurrentDomain.SetData(token_key(), token)
        dog = Watchdog(uiapp, index, ribbon_memory.tab_names(), token)
        uiapp.Idling += dog.handler
        _DOGS[:] = [dog]
        return INSTALLED, "%d icons" % len(index["names"])
    except Exception as exc:
        return FAILED, _err(exc)


_DOGS = []
