# -*- coding: utf-8 -*-
"""T3 v2 look for windows built in Python code (no XAML file).

`skin(win)` merges the T3 stylesheet into the window and sets canvas, font and
text colour; `style()` / `res()` / `brush()` hand out `T3.*` resources and
`icon()` / `set_icon()` the T3 Space Solid glyphs. The stylesheet is the synced
block of the first tool XAML that carries it (all hold the same copy). Without
.NET (tests) or if parsing fails, everything degrades to plain WPF, never raises.
"""
import io
import os
import re

_HERE = os.path.dirname(os.path.abspath(__file__))
_TOOLS = os.path.join(_HERE, 'Tools')
_BEGIN = u'<!-- ═══ T3 STYLES'
_END = u'<!-- ═══ HẾT T3 STYLES ═══ -->'
_NS = (u'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" '
       u'xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" '
       u'xmlns:sys="clr-namespace:System;assembly=mscorlib" '
       u'xmlns:shell="clr-namespace:System.Windows.Shell;assembly=PresentationFramework"')
_CACHE = {}

# v2 hexes for code that only needs a colour (and as the fallback).
TOKENS = {
    'T3.Canvas': '#FAFAFA', 'T3.Surface': '#FFFFFF', 'T3.SurfaceSunken': '#F5F5F5',
    'T3.Hover': '#EDEDED', 'T3.Ink': '#0A0A0A', 'T3.Text': '#0A0A0A',
    'T3.TextSecondary': '#52525B', 'T3.TextMuted': '#5F5F69', 'T3.TextDisabled': '#A1A1AA',
    'T3.Border': '#14000000', 'T3.BorderStrong': '#29000000', 'T3.Accent': '#0B9DB8',
    'T3.Success.Text': '#24722F', 'T3.Warning.Text': '#816A03', 'T3.Danger.Text': '#D93A2B',
    'T3.Accent.Fill': '#E9F6F9', 'T3.Success.Fill': '#E6F3E8', 'T3.Warning.Fill': '#F6F2E0',
    'T3.Danger.Fill': '#FAE7E6',
}


def stylesheet_text():
    """The inlined T3 block as a standalone ResourceDictionary (XAML text)."""
    if 'text' not in _CACHE:
        body = u''
        for name in sorted(os.listdir(_TOOLS)):
            if not name.endswith('.xaml'):
                continue
            with io.open(os.path.join(_TOOLS, name), encoding='utf-8') as fh:
                src = fh.read()
            a, b = src.find(_BEGIN), src.find(_END)
            if a >= 0 and b > a:
                body = src[a:b]
                break
        _CACHE['text'] = u'<ResourceDictionary %s>%s</ResourceDictionary>' % (_NS, body)
    return _CACHE['text']


def _dictionary():
    if 'rd' not in _CACHE:
        rd = None
        try:
            from System.Windows.Markup import XamlReader
            rd = XamlReader.Parse(stylesheet_text())
        except Exception:
            try:
                from System.IO import MemoryStream
                from System.Text import Encoding
                from System.Windows.Markup import XamlReader
                rd = XamlReader.Load(MemoryStream(Encoding.UTF8.GetBytes(stylesheet_text())))
            except Exception:
                rd = None
        _CACHE['rd'] = rd
    return _CACHE['rd']


def brush(key):
    """A frozen SolidColorBrush for a T3 colour key (hex fallback, no window needed)."""
    rd = _dictionary()
    try:
        if rd is not None and rd.Contains(key):
            return rd[key]
    except Exception:
        pass
    from System.Windows.Media import BrushConverter
    return BrushConverter().ConvertFromString(TOKENS.get(key, '#0A0A0A'))


# Plain controls in a code-built window get these styles without naming them.
_DEFAULT_STYLES = (
    ('Button', 'T3.Button.Secondary'), ('TextBox', 'T3.TextBox'),
    ('ComboBox', 'T3.ComboBox'), ('ComboBoxItem', 'T3.ComboBoxItem'),
    ('ListBox', 'T3.ListBox'), ('CheckBox', 'T3.CheckBox'),
    ('RadioButton', 'T3.RadioButton'), ('DataGrid', 'T3.DataGrid'),
    ('ProgressBar', 'T3.ProgressBar'), ('TreeView', 'T3.TreeView'),
)


def _add_default_styles(win, rd):
    import clr
    import System.Windows.Controls as C
    for name, key in _DEFAULT_STYLES:
        try:
            t = clr.GetClrType(getattr(C, name))
            if rd.Contains(key) and not win.Resources.Contains(t):
                win.Resources.Add(t, rd[key])
        except Exception:
            pass


def skin(win):
    """Merge the T3 stylesheet into `win`; canvas background, Inter stack, 13 px, ink text,
    and T3 styles as the default for plain buttons, inputs and lists."""
    rd = _dictionary()
    try:
        if rd is not None:
            win.Resources.MergedDictionaries.Add(rd)
            _add_default_styles(win, rd)
            win.FontFamily = rd['T3.Font']
        win.Background = brush('T3.Canvas')
        win.Foreground = brush('T3.Text')
        win.FontSize = 13.0
        win.UseLayoutRounding = True
        win.SnapsToDevicePixels = True
    except Exception:
        pass
    return win


def res(win, key, default=None):
    try:
        return win.FindResource(key)
    except Exception:
        return default


def style(element, key, win=None):
    """Give `element` the `T3.*` style `key` (looked up from `win` or the stylesheet)."""
    st = res(win, key) if win is not None else None
    if st is None:
        rd = _dictionary()
        try:
            st = rd[key] if rd is not None and rd.Contains(key) else None
        except Exception:
            st = None
    if st is not None:
        try:
            element.Style = st
        except Exception:
            pass
    return element


def glyph(name, size=16):
    """A T3 Space Solid icon (Path) for code-built UI; colour follows the parent's Foreground."""
    from System.Windows.Shapes import Path
    p = Path()
    rd = _dictionary()
    try:
        p.Data = rd['T3.Glyph.' + name]
        p.Style = rd['T3.Glyph']
        if size != 16:
            from System.Windows.Media import ScaleTransform
            p.LayoutTransform = ScaleTransform(size / 24.0, size / 24.0)
    except Exception:
        pass
    return p


def glyph_names():
    """Names of every T3.Glyph.* in the stylesheet (no .NET needed)."""
    return re.findall(r'<StreamGeometry x:Key="T3\.Glyph\.([\w-]+)"', stylesheet_text())


# MDL2 code point -> T3 glyph name; a copy of dev/icons/t3_glyphs.py MDL2
# (dev/test_t3_code_ui.py keeps them equal).
MDL2_GLYPHS = {
    "E838": "project", "E895": "sync", "E8D4": "team", "EA39": "blocked", "EC61": "check",
    "E74C": "skills", "E723": "link", "ED25": "project", "E8B7": "project",
    "E707": "pin", "E70D": "chevron-down", "E70E": "chevron-up", "E70F": "edit", "E710": "add",
    "E711": "close", "E713": "settings", "E71A": "stop", "E71B": "link", "E721": "search",
    "E727": "pattern", "E72C": "sync", "E73E": "check", "E74A": "arrow-up", "E74B": "arrow-down",
    "E74D": "delete", "E74E": "save", "E753": "cloud", "E768": "play", "E769": "pause",
    "E76B": "chevron-left", "E76C": "chevron-right", "E774": "globe", "E783": "blocked",
    "E790": "palette", "E7A7": "undo", "E7B3": "eye", "E7B7": "grid", "E7BA": "warning",
    "E7C3": "drawings", "E7C9": "mcp-cursors", "E809": "floor", "E80A": "ceiling", "E80F": "room",
    "E81C": "routines", "E81E": "layers", "E825": "column", "E896": "export", "E8A1": "preview",
    "E8A3": "search", "E8AB": "transfer", "E8AC": "rename", "E8B5": "import",
    "E8BB": "chrome-close", "E8BD": "chat", "E8C8": "copy", "E8D2": "text", "E8E5": "project",
    "E8EC": "tag", "E8EF": "element", "E8F1": "family", "E8FD": "list", "E90F": "tools",
    "E921": "chrome-min", "E922": "chrome-max", "E923": "chrome-max", "E933": "beam",
    "E943": "agent", "E946": "info", "E95F": "duct", "E9A6": "expand", "E9D5": "plan",
    "E9E9": "mcp-settings", "EA3A": "circle", "EA80": "tip", "ECA5": "wall", "ED5E": "dimension",
    "EF90": "lines", "F140": "blocked", "F158": "models",
}


def glyph_key(glyph):
    """`T3.Glyph.<name>` for a glyph name or a one-character MDL2 icon, else None."""
    if not glyph:
        return None
    name = MDL2_GLYPHS.get('%04X' % ord(glyph[0])) if len(glyph) == 1 else glyph
    return 'T3.Glyph.' + name if name else None


def glyph_data(glyph):
    """Path data (24 x 24) of a T3 icon, by name or MDL2 character, or ''. No .NET needed."""
    if 'data' not in _CACHE:
        _CACHE['data'] = dict(re.findall(r'<StreamGeometry x:Key="(T3\.Glyph\.[\w-]+)"[^>]*>([^<]+)<',
                                         stylesheet_text()))
    return _CACHE['data'].get(glyph_key(glyph), '').strip()


def _is_path(element):
    try:
        from System.Windows.Shapes import Path
        return isinstance(element, Path)
    except Exception:
        return type(element).__name__ == 'Path'


def set_icon(element, glyph):
    """Show `glyph` (name or MDL2 char) on a T3 icon: a Path gets the T3 geometry,
    an MDL2 TextBlock its text."""
    if element is None:
        return
    if _is_path(element):
        key = glyph_key(glyph)
        geo = res(element, key) if key else None
        if geo is None and key:
            rd = _dictionary()
            try:
                geo = rd[key] if rd is not None and rd.Contains(key) else None
            except Exception:
                geo = None
        if geo is not None:
            element.Data = geo
    else:
        element.Text = glyph


def set_icon_brush(element, brush_value):
    """Colour a T3 icon (Path: Fill, TextBlock: Foreground)."""
    if element is None or brush_value is None:
        return
    if _is_path(element):
        element.Fill = brush_value
    else:
        element.Foreground = brush_value


def icon(glyph, style_key='T3.Glyph', owner=None):
    """A code-built T3 icon: a Path with the glyph geometry, or an MDL2 TextBlock
    when the glyph has no T3 drawing. Colour it with set_icon_brush / 'Fill'."""
    from System.Windows.Shapes import Path
    key = glyph_key(glyph)
    rd = _dictionary()
    geo = None
    try:
        geo = rd[key] if key and rd is not None and rd.Contains(key) else None
    except Exception:
        geo = None
    if geo is None:
        from System.Windows.Controls import TextBlock
        from System.Windows.Media import FontFamily
        tb = TextBlock()
        tb.Text = glyph
        tb.FontFamily = FontFamily(u"Segoe MDL2 Assets")
        return tb
    p = Path()
    p.Data = geo
    style(p, style_key, owner)
    return p


def fg_property(element):
    """'Fill' for a Path icon, 'Foreground' otherwise (for theme bindings)."""
    return 'Fill' if _is_path(element) else 'Foreground'
