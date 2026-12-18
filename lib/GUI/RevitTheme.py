# -*- coding: utf-8 -*-
"""
Revit theme bridge for the T3Lab Assistant surface.

Two jobs:

1. **Follow Revit.** Revit 2024+ exposes ``UIThemeManager.CurrentTheme``
   (Light / Dark). The assistant lives inside a Revit DockablePane, so a
   hardcoded light surface reads as a foreign window glued into the host —
   a white rectangle glaring out of a dark Revit. ``current_theme()`` reads
   the host theme (Light on older hosts, which have no dark mode) and every
   palette lookup follows it.

2. **One palette, one place.** The assistant is a *chat* surface, not a tool
   dialog, so it does not use the Lumina tool palette in
   ``.claude/rules/ui-design-standard.md``; it uses **Revit's own UI greys**
   plus the chat split (filled user bubble · bubble-less assistant text). That
   deviation is deliberate and scoped to this one surface — the copyright amber
   ``#F59E0B`` and the shared button styles are untouched, so the Lumina audit
   still passes. Everything else routes through the tokens below rather than
   being re-typed as a hex literal in 70 different places.

Usage from XAML (re-themes live, no reload):

    Background="{DynamicResource T3ThemeChatBg}"

Usage from code (bubbles, chips, cards built in script.py):

    from GUI.RevitTheme import brush, rgb
    border.Background = brush('CardBg')

``apply(window)`` writes every token into the element's ``Resources`` as a
``SolidColorBrush`` named ``T3Theme<Token>``, so a theme flip is a single
call — WPF re-evaluates every ``DynamicResource`` that points at it.

Pure Python + guarded .NET imports, so it stays importable under CPython 3 for
the headless tests.

Author: Tran Tien Thanh
"""
from __future__ import unicode_literals


# ─── Palettes ─────────────────────────────────────────────────────────────────
# T3 Design System v2 (owner's choice 2026-12-18, replacing Revit's own greys):
# light = v2 light tokens, dark = v2 night tokens (t3lab-designsystem
# dist/tokens.css). Revit still decides which of the two is shown, and the pane
# stays a Revit dock pane. Keep in step with T3Lab.Styles.xaml and
# T3LabAssistantDialog._LIGHT_FALLBACK (dev/test_assistant_ui.py checks).

_LIGHT = {
    'AppBg':                  '#FAFAFA',
    'DialogBg':               '#FAFAFA',
    'ChromeBg':               '#FFFFFF',
    'ChatBg':                 '#FFFFFF',
    'CardBg':                 '#FFFFFF',
    'CardBorder':             '#E3E3E3',
    'Divider':                '#EBEBEB',
    'GroupBorder':            '#EBEBEB',
    'PaneEdge':               '#E3E3E3',
    'Ink':                    '#0A0A0A',
    'GroupHeaderFg':          '#0A0A0A',
    'Muted':                  '#52525B',
    'Faint':                  '#A1A1AA',
    'Accent':                 '#0B9DB8',
    'AccentHover':            '#0B8FAA',
    'AccentSoft':             '#E9F6F9',
    'Blue':                   '#0B8FAA',
    'OnAccent':               '#FFFFFF',
    'ControlBg':              '#FFFFFF',
    'ControlBorder':          '#D6D6D6',
    'ControlHoverBg':         '#F5F5F5',
    'ControlHoverBorder':     '#C2C2C2',
    'ControlPressedBg':       '#EDEDED',
    'ControlPressedBorder':   '#B8B8B8',
    'ControlDisabledBg':      '#F5F5F5',
    'ControlDisabledBorder':  '#EBEBEB',
    'ControlDisabledFg':      '#A1A1AA',
    'FieldBg':                '#FFFFFF',
    'FieldBorder':            '#D6D6D6',
    'FieldFocusBorder':       '#0B8FAA',
    'IconFg':                 '#5F5F69',
    'IconFgHover':            '#0A0A0A',
    'IconHoverBg':            '#EDEDED',
    'InputText':              '#0A0A0A',
    'InputCaret':             '#0A0A0A',
    'HeaderBg':               '#F5F5F5',
    'HeaderFg':               '#0A0A0A',
    'RowAltBg':               '#FAFAFA',
    'RowHoverBg':             '#F5F5F5',
    'RowSelectedBg':          '#0B9DB8',
    'SelectedBg':             '#EDEDED',
    'GridLine':               '#EBEBEB',
    'ProgressTrack':          '#EDEDED',
    'ProgressBorder':         '#E3E3E3',
    'ProgressFill':           '#0B9DB8',
    'StatusBarBg':            '#FAFAFA',
    'TrackBg':                '#EDEDED',
    'ThumbBg':                '#FFFFFF',
    'TabStripBg':             '#EDEDED',
    'TabActiveBg':            '#FFFFFF',
    'TabHoverBg':             '#F5F5F5',
    'Success':                '#24722F',
    'Warning':                '#816A03',
    'Danger':                 '#D93A2B',
    'SuccessSoft':            '#E6F3E8',
    'WarningSoft':            '#F6F2E0',
    'DangerSoft':             '#FAE7E6',
    'Amber':                  '#B08F00',
    'Brand':                  '#EA680C',
    'CheckFill':              '#0A0A0A',
    'ComposerBg':             '#FFFFFF',
    'UserBubbleBg':           '#EDEDED',
    'UserBubbleText':         '#0A0A0A',
    'BotText':                '#0A0A0A',
    'CodeBg':                 '#F5F5F5',
    'CodeFg':                 '#0A0A0A',
    'ScrollThumb':            '#D6D6D6',
    'Shadow':                 '#000000',
}
_DARK = {
    'AppBg':                  '#0A0A0A',
    'DialogBg':               '#0A0A0A',
    'ChromeBg':               '#141416',
    'ChatBg':                 '#141416',
    'CardBg':                 '#1B1B1E',
    'CardBorder':             '#34343A',
    'Divider':                '#222226',
    'GroupBorder':            '#34343A',
    'PaneEdge':               '#222226',
    'Ink':                    '#ECECEF',
    'GroupHeaderFg':          '#ECECEF',
    'Muted':                  '#A1A1AA',
    'Faint':                  '#8B8B95',
    'Accent':                 '#3FD0E8',
    'AccentHover':            '#66DAED',
    'AccentSoft':             '#10343B',
    'Blue':                   '#3FD0E8',
    'OnAccent':               '#0A0A0A',
    'ControlBg':              '#1B1B1E',
    'ControlBorder':          '#34343A',
    'ControlHoverBg':         '#242428',
    'ControlHoverBorder':     '#45454C',
    'ControlPressedBg':       '#2E2E33',
    'ControlPressedBorder':   '#52525B',
    'ControlDisabledBg':      '#141416',
    'ControlDisabledBorder':  '#222226',
    'ControlDisabledFg':      '#5F5F69',
    'FieldBg':                '#141416',
    'FieldBorder':            '#34343A',
    'FieldFocusBorder':       '#3FD0E8',
    'IconFg':                 '#8B8B95',
    'IconFgHover':            '#ECECEF',
    'IconHoverBg':            '#242428',
    'InputText':              '#ECECEF',
    'InputCaret':             '#ECECEF',
    'HeaderBg':               '#1B1B1E',
    'HeaderFg':               '#ECECEF',
    'RowAltBg':               '#18181B',
    'RowHoverBg':             '#242428',
    'RowSelectedBg':          '#0B9DB8',
    'SelectedBg':             '#2E2E33',
    'GridLine':               '#222226',
    'ProgressTrack':          '#242428',
    'ProgressBorder':         '#34343A',
    'ProgressFill':           '#3FD0E8',
    'StatusBarBg':            '#141416',
    'TrackBg':                '#242428',
    'ThumbBg':                '#1B1B1E',
    'TabStripBg':             '#141416',
    'TabActiveBg':            '#242428',
    'TabHoverBg':             '#1B1B1E',
    'Success':                '#5ACB6A',
    'Warning':                '#EFD443',
    'Danger':                 '#F0503F',
    'SuccessSoft':            '#16301C',
    'WarningSoft':            '#332D10',
    'DangerSoft':             '#3A1714',
    'Amber':                  '#EFD443',
    'Brand':                  '#FF8A3D',
    'CheckFill':              '#F4F4F5',
    'ComposerBg':             '#1B1B1E',
    'UserBubbleBg':           '#242428',
    'UserBubbleText':         '#ECECEF',
    'BotText':                '#ECECEF',
    'CodeBg':                 '#0A0A0A',
    'CodeFg':                 '#ECECEF',
    'ScrollThumb':            '#45454C',
    'Shadow':                 '#000000',
}
_PALETTES = {'light': _LIGHT, 'dark': _DARK}

#: Resource-key prefix used for the brushes written by :func:`apply`.
RESOURCE_PREFIX = 'T3Theme'

_brush_cache = {}       # (theme, token) -> SolidColorBrush
_forced_theme = None    # set by force_theme() for previews/tests

_use_host = False       # v2 palette wins; True = Revit's own brushes (pre-2026-12-18)
_host_dicts = {}        # theme -> ResourceDictionary | False (tried, unavailable)
_host_hex_cache = {}    # (theme, token) -> '#RRGGBB' | None
_host_error = None      # why the bridge found nothing, for the diagnostic
_host_usable_cache = {}  # theme -> (usable, resolved, total)

#: Fraction of the mapped tokens the host must answer for before its values
#: are used at all. Below this the curated palette wins outright — it is the
#: same product's colours anyway, and a consistent copy beats a mixture.
HOST_MIN_COVERAGE = 0.75


# ─── Host theme detection ─────────────────────────────────────────────────────

def current_theme():
    """``'dark'`` or ``'light'`` — whichever Revit is currently using.

    ``UIThemeManager`` only exists on Revit 2024+. Older hosts have no dark
    mode at all, so 'light' is the correct answer there, not a fallback we
    are settling for.
    """
    if _forced_theme is not None:
        return _forced_theme
    try:
        import clr
        clr.AddReference('RevitAPIUI')
        import Autodesk.Revit.UI as _RUI
        mgr = getattr(_RUI, 'UIThemeManager', None)
        if mgr is None:
            return 'light'
        if 'dark' in str(mgr.CurrentTheme).lower():
            return 'dark'
    except Exception:
        pass
    return 'light'


def force_theme(theme):
    """Pin the theme ('light' / 'dark'), or pass None to follow Revit again."""
    global _forced_theme
    _forced_theme = theme if theme in _PALETTES else None


# ─── Host palette bridge ──────────────────────────────────────────────────────
# The two palettes above are a *curated copy* of Revit's greys — values read off
# the product and typed in here. Close, but still a copy: it drifts the moment
# Autodesk retunes a grey, and by construction it can never be more than close.
#
# It does not have to be a copy. Revit paints its own dialogs from a WPF
# ResourceDictionary that ships inside UIFramework.dll and is reachable from
# in-process:
#
#     UIFramework.ApplicationTheme.CurrentTheme     the dictionary Revit is
#                                                   painting with right now
#     UIFramework.ApplicationTheme.FullLightTheme   the light one, explicitly
#     UIFramework.ApplicationTheme.FullDarkTheme    the dark one, explicitly
#
# Pulling a colour out of there is not "matching Revit"; it is the same brush
# value the host uses for its own combo boxes. A T3Lab field and a Revit field
# then agree to the pixel, and keep agreeing across product updates.
#
# Key naming is version-dependent. Verified against the installed products:
#
#   Revit 2025 / 2026   keys carry a theme suffix — ComboBoxBorderBrush_LightTheme,
#                       ComboBoxBorderBrush_DarkTheme — and both Full*Theme
#                       dictionaries exist. Full coverage.
#   Revit 2023          one unsuffixed set (ComboBoxBorderBrush) and no light/dark
#                       split, because the product has no dark mode. Partial
#                       coverage. Note the shipped spelling CheckBoxBackGroundBrush
#                       — capital G — which is why the candidate lists below carry
#                       both spellings.
#   Revit 2024          could not be verified here. The lookup simply finds
#                       nothing and the curated value stands.
#
# Every token the host does not expose keeps its curated value, so an unknown
# host degrades to exactly today's behaviour — never to an unpainted control.
# ``use_host_palette(False)`` turns the whole bridge off if a mapping ever reads
# wrong on a version we could not test.

#: token -> Revit resource keys to try, best first. Only tokens with a genuine
#: counterpart in Revit's own chrome appear here; the rest are ours to choose.
_HOST_KEYS = {
    # Verified against the decoded dictionaries (dev/dump_revit_theme.ps1).
    # Revit exposes TWO naming schemes and both are tried: the HIG/ThemeColor
    # names below, and the suffixed ApplicationThemeFull* names after them.
    'DialogBg':             ('MainWindowBackgroundColor', 'ChromeBackgroundBrush'),
    'AppBg':                ('MainWindowBackgroundColor', 'ChromeBackgroundBrush'),
    'ChatBg':               ('AGridInteriorColor', 'TreeCtrlBackgroundColor'),
    'CardBg':               ('ComboItemBgColor', 'DropDownListBoxBackgroundBrush'),
    'CardBorder':           ('ComboBorderColor', 'DropDownListBoxBorderBrush'),
    'Divider':              ('AGridBorderColor', 'ComboSeperatorColor',
                             'ListBoxSeparatorBrush'),
    'GroupBorder':          ('AGridButtonBorderColor', 'HigOptionBarBtnBorder'),
    'PaneEdge':             ('HigStatusBarBarrage',),

    'Ink':                  ('ButtonTextColor', 'ChromeForegroundBrush'),
    'GroupHeaderFg':        ('ButtonTextColor',),
    'Muted':                ('AGridDisabledTextColor',),
    'Faint':                ('ComboDisabledTextColor', 'TextPromptForegroundBrush'),

    'Accent':               ('PushButtonBorderFocusColor', 'ComboPressedBorderColor'),
    'AccentHover':          ('OKButtonHoverColor',),
    'Blue':                 ('HigHyperlinkText',),
    'CheckFill':            ('PushButtonBorderFocusColor',),

    'ControlBg':            ('PushButtonFaceColor',),
    'ControlBorder':        ('PushButtonBorderColor',),
    'ControlHoverBg':       ('PushButtonHoverColor',),
    'ControlHoverBorder':   ('PushButtonBorderHoverColor',),
    'ControlPressedBg':     ('PushButtonPressedColor',),
    'ControlPressedBorder': ('PushButtonBorderPressedColor',),
    'ControlDisabledBg':    ('PushButtonDisabledColor', 'TextBoxDisabledBackgroundBrush'),
    'ControlDisabledBorder': ('PushButtonBorderDisabledColor',),
    'ControlDisabledFg':    ('PushButtonDisabledTextColor', 'DisabledForegroundBrush'),

    'FieldBg':              ('ComboBackgroundColor', 'ComboBoxBackgroundBrush'),
    'FieldBorder':          ('ComboBorderColor', 'ComboBoxBorderBrush'),
    'FieldFocusBorder':     ('ComboPressedBorderColor', 'HigOptionBarEditBorderFocus'),
    'IconFg':               ('ComboArrowColor', 'ComboBoxArrowBrush'),
    'IconFgHover':          ('ComboArrowPressedColor',),
    'IconHoverBg':          ('HigIconBkgHover',),
    'InputText':            ('ComboTextColor',),
    'InputCaret':           ('ComboTextColor',),

    'HeaderBg':             ('ScheduleHeaderColor', 'AGridHeaderColor',
                             'ListHeaderBackgroundBrush'),
    'HeaderFg':             ('ButtonTextColor',),
    'RowAltBg':             ('AGridInteriorColor',),
    'RowHoverBg':           ('ComboItemHoverColor', 'ListBoxRollOverBackgroundBrush'),
    'RowSelectedBg':        ('ScheduleHeaderSelectedColor', 'ListBoxSelectBackgroundBrush'),
    'SelectedBg':           ('TreeViewUnFocusBackgroundColor',),
    'GridLine':             ('ScheduleHeaderBorderColor', 'AGridBorderColor'),

    'ProgressTrack':        ('HigProgressCtrlBkg',),
    'ProgressFill':         ('HigProgressCtrlFront',),
    'ProgressBorder':       ('PushButtonBorderColor',),
    'StatusBarBg':          ('HigStatusBarBkg',),
    'TrackBg':              ('HigProgressCtrlBkg',),
    'ThumbBg':              ('PushButtonFaceColor',),

    'TabActiveBg':          ('AGridInteriorColor',),
    'TabHoverBg':           ('ComboItemHoverColor',),
}


def use_host_palette(enabled=True):
    """Turn the live Revit lookup on or off. On by default."""
    global _use_host
    _use_host = bool(enabled)
    _brush_cache.clear()
    _host_hex_cache.clear()
    _host_usable_cache.clear()


def _host_dictionary(theme):
    """Revit's own ResourceDictionary for `theme`, or None.

    Two ways in, tried in order:

    1. ``UIFramework.ApplicationTheme`` — the live dictionary Revit is painting
       with. Preferred, because it is whatever the running product decided.
    2. The pack URI for ``themes/themecolor{light,dark}.xaml``. Slower, but it
       does not depend on the ApplicationTheme members being reachable from
       IronPython, which is the failure this fallback exists for.

    ``CurrentTheme`` is only accepted when it *is* the theme being asked for —
    previewing light while Revit runs dark would otherwise silently return the
    dark dictionary and paint a light window in dark greys.

    On failure the reason is kept in ``_host_error`` rather than thrown away, so
    a window can report "0 of N from Revit — <reason>" instead of just 0.
    """
    global _host_error
    cached = _host_dicts.get(theme)
    if cached is not None:
        return cached or None

    found = None
    reasons = []

    try:
        import clr
        try:
            clr.AddReference('UIFramework')
        except Exception as ex:
            reasons.append('AddReference: %s' % ex)
        import UIFramework
        app_theme = getattr(UIFramework, 'ApplicationTheme', None)
        if app_theme is None:
            reasons.append('no UIFramework.ApplicationTheme')
        else:
            names = ['FullDarkTheme'] if theme == 'dark' else ['FullLightTheme']
            if theme == current_theme():
                names.append('CurrentTheme')
            for name in names:
                try:
                    candidate = getattr(app_theme, name, None)
                except Exception as ex:
                    reasons.append('%s: %s' % (name, ex))
                    continue
                if candidate is None:
                    reasons.append('%s is None' % name)
                elif not hasattr(candidate, 'Keys'):
                    reasons.append('%s is %s' % (name, type(candidate).__name__))
                else:
                    found = candidate
                    break
    except Exception as ex:
        reasons.append('import UIFramework: %s' % ex)

    if found is None:
        # Fallback: load the theme colour dictionary straight off the assembly.
        # These are the 90 keys the curated palette was decoded from, so a hit
        # here is exactly as good as a hit above.
        leaf = 'themecolordark' if theme == 'dark' else 'themecolorlight'
        uri = 'pack://application:,,,/UIFramework;component/themes/%s.xaml' % leaf
        try:
            from System import Uri, UriKind
            from System.Windows import ResourceDictionary
            rd = ResourceDictionary()
            rd.Source = Uri(uri, UriKind.Absolute)
            if hasattr(rd, 'Keys') and rd.Count:
                found = rd
        except Exception as ex:
            reasons.append('pack uri: %s' % ex)

    if found is None:
        _host_error = '; '.join(reasons) or 'no reason captured'
    else:
        _host_error = None

    _host_dicts[theme] = found if found is not None else False
    return found


def _solid_hex(resource):
    """'#RRGGBB' for a SolidColorBrush or a raw Color; None for anything else.

    Gradient brushes have no ``.Color`` and drop out here on their own, which
    is what we want — a gradient cannot stand in for a flat token.
    """
    if resource is None:
        return None
    col = getattr(resource, 'Color', None)
    if col is None and hasattr(resource, 'R') and hasattr(resource, 'B'):
        col = resource                 # the *Color_* keys are raw Colors
    if col is None:
        return None
    try:
        if int(getattr(col, 'A', 255)) < 8:
            return None                # transparent: useless as a surface value
        return '#%02X%02X%02X' % (int(col.R), int(col.G), int(col.B))
    except Exception:
        return None


def _host_hex_raw(token, theme):
    """The colour Revit itself uses for `token`, or None. Ungated."""
    key = (theme, token)
    if key in _host_hex_cache:
        return _host_hex_cache[key]

    value = None
    candidates = _HOST_KEYS.get(token)
    if candidates:
        rd = _host_dictionary(theme)
        if rd is not None:
            suffix = '_DarkTheme' if theme == 'dark' else '_LightTheme'
            for base in candidates:
                for name in (base + suffix, base):
                    try:
                        value = _solid_hex(rd[name])
                    except Exception:
                        value = None
                    if value:
                        break
                if value:
                    break

    _host_hex_cache[key] = value
    return value


def host_coverage(theme=None):
    """``(usable, resolved, total)`` for the host lookup on `theme`.

    Probes every mapped token once and caches the verdict. ``usable`` is False
    when the host answered for fewer than :data:`HOST_MIN_COVERAGE` of them, in
    which case nothing from the host is used.
    """
    theme = theme or current_theme()
    cached = _host_usable_cache.get(theme)
    if cached is not None:
        return cached
    total = len(_HOST_KEYS)
    resolved = 0
    for token in _HOST_KEYS:
        if _host_hex_raw(token, theme):
            resolved += 1
    usable = total > 0 and (float(resolved) / total) >= HOST_MIN_COVERAGE
    verdict = (usable, resolved, total)
    _host_usable_cache[theme] = verdict
    return verdict


def _host_hex(token, theme):
    """The host's colour for `token`, but only if the host is trustworthy here."""
    if not host_coverage(theme)[0]:
        return None
    return _host_hex_raw(token, theme)


def host_resource(base, theme=None):
    """A raw resource object from Revit's dictionary — not a colour.

    Some of Revit's control states are not brushes at all. A checked check box
    is drawn from ``CheckBoxCheckedImage_LightTheme`` / ``_DarkTheme``: an
    ImageSource, not a fill. ``hex_of`` cannot carry that, so this returns the
    object itself and the caller decides what to do with it.
    """
    theme = theme or current_theme()
    rd = _host_dictionary(theme)
    if rd is None:
        return None
    suffix = '_DarkTheme' if theme == 'dark' else '_LightTheme'
    for name in (base + suffix, base):
        try:
            found = rd[name]
        except Exception:
            found = None
        if found is not None:
            return found
    return None


def _fallback_check_glyph(theme):
    """A white tick on the CheckFill square, built when the host has no image.

    Same shape as the host's, so the two are interchangeable in the template
    and the XAML never has to know which one it got.
    """
    try:
        from System.Windows import Rect, Point
        from System.Windows.Media import (DrawingGroup, GeometryDrawing,
                                          RectangleGeometry, PathGeometry,
                                          PathFigure, LineSegment, Pen,
                                          DrawingImage, PenLineCap)
        group = DrawingGroup()

        # Authored at 13px, the size the template asks for, so the tick is
        # pixel-crisp instead of being scaled down from a 16px drawing.
        box = GeometryDrawing()
        box.Brush = brush('CheckFill', theme)
        box.Geometry = RectangleGeometry(Rect(0, 0, 13, 13), 2, 2)
        group.Children.Add(box)

        fig = PathFigure()
        fig.StartPoint = Point(3.0, 6.9)
        fig.Segments.Add(LineSegment(Point(5.5, 9.4), True))
        fig.Segments.Add(LineSegment(Point(10.0, 4.2), True))
        geom = PathGeometry()
        geom.Figures.Add(fig)

        pen = Pen(brush('OnAccent', theme), 1.6)
        pen.StartLineCap = PenLineCap.Round
        pen.EndLineCap = PenLineCap.Round
        tick = GeometryDrawing()
        tick.Geometry = geom
        tick.Pen = pen
        group.Children.Add(tick)

        image = DrawingImage(group)
        try:
            image.Freeze()
        except Exception:
            pass
        return image
    except Exception:
        return None


# The progress bar needs no builder any more. Revit's dialog progress is a flat
# HigProgressCtrlFront (#38ABDF, the same on both themes) over HigProgressCtrlBkg,
# so it is two ordinary tokens. The Aero green gradient this used to build is the
# Win32 status-bar control from the *main window*, not what a dialog shows.


def host_font():
    """``(family, size)`` of the OS message font — what Revit's dialogs use.

    Hardcoding "Segoe UI" 12 is right on a default English or Vietnamese
    Windows and wrong the moment the user scales their UI font or runs a
    locale with a different shell face. Returns ``(None, None)`` when the
    lookup fails, and the caller keeps whatever the XAML declared.
    """
    try:
        from System.Windows import SystemFonts
        return (SystemFonts.MessageFontFamily, float(SystemFonts.MessageFontSize))
    except Exception:
        return (None, None)


# ─── Token lookup ─────────────────────────────────────────────────────────────

def palette(theme=None):
    """The whole ``{token: '#RRGGBB'}`` table for a theme."""
    return _PALETTES.get(theme or current_theme(), _LIGHT)


def hex_of(token, theme=None):
    """Hex string for a token.

    Revit's own value wins when the host exposes one (see the host bridge
    above); otherwise the curated palette answers. Unknown tokens fall back to
    the ink colour so a typo shows up as visibly wrong text instead of an
    invisible crash.

    Everything else in this module — ``rgb``, ``brush``, ``color``, ``apply``
    — routes through here, so the host bridge reaches XAML, code-built
    elements and the resource dictionary through one path.
    """
    theme = theme or current_theme()
    if _use_host:
        live = _host_hex(token, theme)
        if live:
            return live
    pal = _PALETTES.get(theme, _LIGHT)
    return pal.get(token, pal['Ink'])


def rgb(token, theme=None):
    """``(r, g, b)`` for a token — for code that builds ``Color.FromRgb``."""
    h = hex_of(token, theme).lstrip('#')
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def brush(token, theme=None):
    """A frozen ``SolidColorBrush`` for a token, cached per theme.

    Frozen so the same instance can be shared across every bubble without WPF
    having to track it per-element; cached so a 500-message conversation does
    not allocate 500 identical brushes.
    """
    theme = theme or current_theme()
    key = (theme, token)
    cached = _brush_cache.get(key)
    if cached is not None:
        return cached
    from System.Windows.Media import SolidColorBrush, Color
    r, g, b = rgb(token, theme)
    br = SolidColorBrush(Color.FromRgb(r, g, b))
    try:
        br.Freeze()
    except Exception:
        pass
    _brush_cache[key] = br
    return br


def color(token, theme=None):
    """A ``System.Windows.Media.Color`` for a token (shadows, gradients)."""
    from System.Windows.Media import Color
    r, g, b = rgb(token, theme)
    return Color.FromRgb(r, g, b)


# ─── Resource injection ───────────────────────────────────────────────────────

def apply(element, theme=None):
    """Write every token into ``element.Resources``.

    Two keys per token:

    ``T3Theme<Token>``
        a ``SolidColorBrush`` — what almost everything binds to.
    ``T3Theme<Token>Color``
        the raw ``Color``. Some properties are typed ``Color``, not ``Brush``
        — ``DropShadowEffect.Color`` above all — and a brush bound there
        silently fails to apply. Without this the popup and composer shadows
        had to carry a hardcoded hex, which meant they kept their light-theme
        value on Revit's dark chrome and stopped separating the popup from
        what was behind it.

    Call once after the XAML loads, and again whenever the host theme changes:
    WPF re-evaluates every ``DynamicResource`` bound to these keys, so the
    whole window re-skins without being rebuilt. Returns the theme applied, or
    None if the element has no usable resource dictionary.
    """
    theme = theme or current_theme()
    try:
        res = element.Resources
    except Exception:
        return None
    for token in palette(theme):
        try:
            res[RESOURCE_PREFIX + token] = brush(token, theme)
        except Exception:
            pass
        try:
            res[RESOURCE_PREFIX + token + 'Color'] = color(token, theme)
        except Exception:
            pass

    # Non-colour resources. The checked check box is an ImageSource in Revit,
    # so the XAML binds one key and gets whichever source is available: the
    # host's own image, or a drawn stand-in with the same geometry.
    try:
        glyph = host_resource('CheckBoxCheckedImage', theme) if _use_host else None
        if glyph is None:
            glyph = _fallback_check_glyph(theme)
        if glyph is not None:
            res[RESOURCE_PREFIX + 'CheckedGlyph'] = glyph
    except Exception:
        pass
    return theme
