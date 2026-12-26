#!/usr/bin/env python3
"""T3 Space Solid glyphs for tool windows: the DS set + the T3Lab tool additions.

DS icons come from t3lab-designsystem `icons/icons.json` (copied into
`dev/icons/ds_icons.json`, 24 grid, filled, evenodd). EXTRA icons are drawn
here in the same style for tool concepts the DS set has no icon for; they are
proposals for the DS repo (`python3 dev/icons/t3_glyphs.py --proposal out.json`).

`python3 dev/icons/t3_glyphs.py` rewrites the GLYPHS block of the reference
stylesheet; then run `dev/sync_t3_styles.py`. `--check` verifies it, `--html out.html`
previews all. Test: `python3 dev/test_t3_glyphs.py`.
"""
from __future__ import print_function

import io
import json
import math
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
DS_JSON = os.path.join(HERE, "ds_icons.json")
STYLES = os.path.join(ROOT, "pyRevit UI Design System", "T3Lab.Styles.xaml")
BEGIN = "<!-- ═══ T3 GLYPHS — SINH BỞI dev/icons/t3_glyphs.py ═══ -->"
END = "<!-- ═══ HẾT T3 GLYPHS ═══ -->"


# ── shape helpers (24 grid) ─────────────────────────────────────────────────
def f(v):
    s = ("%.2f" % v).rstrip("0").rstrip(".")
    return "0" if s in ("-0", "") else s


def rr(x, y, w, h, r):
    """Rounded rectangle, clockwise."""
    r = min(r, w / 2.0, h / 2.0)
    if r <= 0:
        return "M%s %sH%sV%sH%sZ" % (f(x), f(y), f(x + w), f(y + h), f(x))
    return ("M%s %sH%sA%s %s 0 0 1 %s %sV%sA%s %s 0 0 1 %s %sH%sA%s %s 0 0 1 %s %sV%sA%s %s 0 0 1 %s %sZ"
            % (f(x + r), f(y), f(x + w - r), f(r), f(r), f(x + w), f(y + r), f(y + h - r),
               f(r), f(r), f(x + w - r), f(y + h), f(x + r), f(r), f(r), f(x), f(y + h - r),
               f(y + r), f(r), f(r), f(x + r), f(y)))


def circ(cx, cy, r):
    return "M%s %sA%s %s 0 1 1 %s %sA%s %s 0 1 1 %s %sZ" % (
        f(cx - r), f(cy), f(r), f(r), f(cx + r), f(cy), f(r), f(r), f(cx - r), f(cy))


def poly(*pts):
    """Polygon, always clockwise on screen so nonzero glyphs union cleanly."""
    area = sum(x1 * y2 - x2 * y1 for (x1, y1), (x2, y2) in zip(pts, pts[1:] + pts[:1]))
    if area < 0:
        pts = pts[::-1]
    return "M" + "L".join("%s %s" % (f(x), f(y)) for x, y in pts) + "Z"


def bar(x1, y1, x2, y2, w):
    """A straight stroke of width w as a filled quad (square ends)."""
    dx, dy = x2 - x1, y2 - y1
    n = math.hypot(dx, dy) or 1.0
    ox, oy = -dy / n * w / 2.0, dx / n * w / 2.0
    return poly((x1 + ox, y1 + oy), (x2 + ox, y2 + oy), (x2 - ox, y2 - oy), (x1 - ox, y1 - oy))


def chevron(direction, w=2.0):
    pts = {"down": ((7, 9.5), (12, 14.5), (17, 9.5)), "up": ((7, 14.5), (12, 9.5), (17, 14.5)),
           "right": ((9.5, 7), (14.5, 12), (9.5, 17)), "left": ((14.5, 7), (9.5, 12), (14.5, 17))}[direction]
    return (bar(pts[0][0], pts[0][1], pts[1][0], pts[1][1], w) + bar(pts[1][0], pts[1][1], pts[2][0], pts[2][1], w)
            + circ(pts[1][0], pts[1][1], w / 2.0))


def arrow(direction):
    shaft = {"up": bar(12, 20, 12, 10.5, 2.5), "down": bar(12, 4, 12, 13.5, 2.5)}[direction]
    head = {"up": poly((12, 3), (18.5, 10.5), (5.5, 10.5)), "down": poly((12, 21), (5.5, 13.5), (18.5, 13.5))}[direction]
    return shaft + head


# ── tool icons the DS set lacks (proposals) ─────────────────────────────────
EXTRA = {
    # window chrome — thin, like the Codicons the DS uses for small glyphs
    "chrome-close": bar(6, 6, 18, 18, 1.5) + bar(18, 6, 6, 18, 1.5),
    "chrome-min": rr(6, 11.25, 12, 1.5, 0),
    "chrome-max": rr(6, 6, 12, 12, 1) + rr(7.5, 7.5, 9, 9, 0),
    "chevron-down": chevron("down"), "chevron-up": chevron("up"),
    "chevron-left": chevron("left"), "chevron-right": chevron("right"),
    "arrow-up": arrow("up"), "arrow-down": arrow("down"),
    # actions
    "add": rr(10.75, 4, 2.5, 16, 1.25) + rr(4, 10.75, 16, 2.5, 1.25),
    "check": bar(4.5, 12.5, 9.5, 17.5, 2.75) + bar(9.5, 17.5, 19.5, 7.5, 2.75) + circ(9.5, 17.5, 1.375),
    "close": bar(6, 6, 18, 18, 2.75) + bar(18, 6, 6, 18, 2.75),
    "delete": rr(4, 5, 16, 2.5, 1.25) + rr(9.5, 3, 5, 2.5, 1) + rr(6, 9, 12, 12, 2)
              + rr(9.25, 12, 1.5, 6, .75) + rr(13.25, 12, 1.5, 6, .75),
    "save": rr(4, 4, 16, 16, 3) + rr(7.5, 6.5, 9, 4.5, 1) + circ(12, 15.5, 2),
    "rename": rr(3, 7, 13, 10, 2.5) + rr(5.5, 11, 6, 2, 1) + rr(18, 4, 2, 16, 1) + rr(16.5, 4, 5, 1.75, .8)
              + rr(16.5, 18.25, 5, 1.75, .8),
    "import": rr(3, 15, 18, 6, 2.5) + rr(7, 17, 10, 2, 1) + bar(12, 3, 12, 8.5, 2.5) + poly((12, 14), (7, 8.5), (17, 8.5)),
    "export": rr(3, 15, 18, 6, 2.5) + rr(7, 17, 10, 2, 1) + bar(12, 13, 12, 8.5, 2.5) + poly((12, 3), (17, 8.5), (7, 8.5)),
    "transfer": bar(4, 8, 14.5, 8, 2.5) + poly((20, 8), (14.5, 3.5), (14.5, 12.5)) + bar(20, 16, 9.5, 16, 2.5)
                + poly((4, 16), (9.5, 11.5), (9.5, 20.5)),
    "undo": poly((3, 9), (9, 3.5), (9, 14.5)) + "M8.5 7.75H14A6.25 6.25 0 0 1 14 20.25H7V17.75H14A3.75 3.75 0 0 0 14 10.25H8.5Z",
    "play": "M7 4.8A1.5 1.5 0 0 1 9.3 3.6L19.6 10.8A1.5 1.5 0 0 1 19.6 13.2L9.3 20.4A1.5 1.5 0 0 1 7 19.2Z",
    "pause": rr(6, 4, 4.5, 16, 1.5) + rr(13.5, 4, 4.5, 16, 1.5),
    "stop": rr(5, 5, 14, 14, 3),
    # status
    "info": circ(12, 12, 9) + rr(10.75, 10.5, 2.5, 7, 1.25) + circ(12, 7.75, 1.5),
    "warning": "M10.3 3.9A2 2 0 0 1 13.7 3.9L21.6 17.9A2 2 0 0 1 19.9 21H4.1A2 2 0 0 1 2.4 17.9Z"
               + rr(10.85, 8.5, 2.3, 6.5, 1.15) + circ(12, 17.75, 1.35),
    "tip": "M12 2.5A7 7 0 0 1 16.5 14.9V16.5H7.5V14.9A7 7 0 0 1 12 2.5Z" + rr(8, 18, 8, 2, 1) + rr(9.5, 20.5, 5, 1.75, .85),
    "blocked": circ(12, 12, 9) + circ(12, 12, 6.5) + bar(7.4, 7.4, 16.6, 16.6, 2.5),
    "circle": circ(12, 12, 8) + circ(12, 12, 5.5),
    "eye": "M12 5C17 5 20.6 9 22 12C20.6 15 17 19 12 19C7 19 3.4 15 2 12C3.4 9 7 5 12 5Z" + circ(12, 12, 4) + circ(12, 12, 1.75),
    "globe": circ(12, 12, 9) + "M12 4.6C10.6 6.4 9.8 9 9.8 12C9.8 15 10.6 17.6 12 19.4C13.4 17.6 14.2 15 14.2 12C14.2 9 13.4 6.4 12 4.6Z"
             + rr(4.5, 11.1, 15, 1.8, 0),
    "cloud": "M7.5 19A4.5 4.5 0 0 1 6.6 10.1A6 6 0 0 1 18 9.3A4.9 4.9 0 0 1 17.5 19Z",
    "tag": "M3 5A2 2 0 0 1 5 3H11.2A2 2 0 0 1 12.6 3.6L20.4 11.4A2 2 0 0 1 20.4 14.2L14.2 20.4A2 2 0 0 1 11.4 20.4L3.6 12.6A2 2 0 0 1 3 11.2Z"
           + circ(7.75, 7.75, 1.75),
    "link": rr(2.5, 8, 10, 8, 4) + rr(5, 10.5, 5, 3, 1.5) + rr(11.5, 8, 10, 8, 4) + rr(14, 10.5, 5, 3, 1.5),
    "list": rr(3, 4.5, 3.5, 3.5, 1.2) + rr(9, 5, 12, 2.5, 1.25) + rr(3, 10.25, 3.5, 3.5, 1.2) + rr(9, 10.75, 12, 2.5, 1.25)
            + rr(3, 16, 3.5, 3.5, 1.2) + rr(9, 16.5, 12, 2.5, 1.25),
    "preview": rr(3, 4, 18, 16, 3) + rr(5.5, 8.5, 13, 9, 1) + circ(7, 6.25, .9) + circ(10, 6.25, .9),
    "palette": "M12 3A9 9 0 0 0 12 21C13.4 21 14 20.2 14 19.3C14 18.2 13 17.8 13 16.8C13 15.7 13.9 15 15 15H17A4 4 0 0 0 21 11C21 6.6 17 3 12 3Z"
               + circ(7.5, 11, 1.5) + circ(10, 7, 1.5) + circ(15, 7.5, 1.5),
    "pin": "M12 2.5A7 7 0 0 1 19 9.5C19 14.5 12 21.5 12 21.5C12 21.5 5 14.5 5 9.5A7 7 0 0 1 12 2.5Z" + circ(12, 9.5, 2.5),
    "tools": "M14.5 3A5.5 5.5 0 0 1 21 9.5L18.2 8.6L16.6 10.2L17.5 13A5.5 5.5 0 0 1 12.4 11.6L5.1 18.9A1.9 1.9 0 0 1 2.4 16.2L9.7 8.9A5.5 5.5 0 0 1 14.5 3Z",
    "layers": poly((12, 3), (21.5, 8), (12, 13), (2.5, 8)) + poly((5.2, 11.6), (12, 15.2), (18.8, 11.6), (21.5, 13), (12, 18), (2.5, 13)),
    "pattern": rr(3, 3, 7.5, 7.5, 2) + rr(13.5, 3, 7.5, 7.5, 3.75) + rr(3, 13.5, 7.5, 7.5, 3.75) + rr(13.5, 13.5, 7.5, 7.5, 2),
    # Revit / CAD concepts
    "room": poly((12, 3), (21, 10), (21, 21), (3, 21), (3, 10)) + rr(9.5, 14, 5, 7, 1),
    "wall": rr(3, 4, 8, 4.5, 1) + rr(13, 4, 8, 4.5, 1) + rr(3, 10, 4, 4.5, 1) + rr(8.5, 10, 7, 4.5, 1)
            + rr(17, 10, 4, 4.5, 1) + rr(3, 16, 8, 4.5, 1) + rr(13, 16, 8, 4.5, 1),
    "floor": poly((7, 9), (21, 9), (17, 16), (3, 16)) + rr(3, 18, 14, 2.5, 1.25),
    "ceiling": rr(7, 3.5, 14, 2.5, 1.25) + poly((7, 8), (21, 8), (17, 15), (3, 15)),
    "column": rr(5, 3, 14, 3, 1) + rr(8, 7, 8, 10, 1) + rr(5, 18, 14, 3, 1),
    "beam": rr(2.5, 6, 19, 3, 1) + rr(2.5, 15, 19, 3, 1) + rr(10.5, 9.75, 3, 4.5, 0) + rr(3.5, 10.75, 3, 2.5, 0)
            + rr(17.5, 10.75, 3, 2.5, 0),
    "grid": circ(5.5, 5.5, 2.5) + rr(10, 4.4, 11.5, 2.2, 1.1) + circ(5.5, 18.5, 2.5) + rr(10, 17.4, 11.5, 2.2, 1.1)
            + rr(15.4, 2, 2.2, 20, 1.1),
    "lines": bar(4, 18, 11, 7, 2.2) + bar(11, 7, 20, 17, 2.2) + circ(4, 18, 2.2) + circ(11, 7, 2.2) + circ(20, 17, 2.2),
    "dimension": rr(3, 5, 2, 14, 1) + rr(19, 5, 2, 14, 1) + rr(5, 11, 14, 2, 0) + poly((5, 12), (9, 8.5), (9, 15.5))
                 + poly((19, 12), (15, 8.5), (15, 15.5)),
    "text": rr(4, 4, 16, 3, 1.2) + rr(10.5, 4, 3, 16, 1.2),
    "table": rr(3, 4, 18, 16, 3) + rr(5.5, 9.5, 5.5, 3.75, .5) + rr(13, 9.5, 5.5, 3.75, .5) + rr(5.5, 15, 5.5, 2.75, .5)
             + rr(13, 15, 5.5, 2.75, .5),
}
EXTRA["copy"] = rr(8, 7, 12, 14, 2.5) + "M6 17H5.5A2.5 2.5 0 0 1 3 14.5V5.5A2.5 2.5 0 0 1 5.5 3H13.5A2.5 2.5 0 0 1 16 5.5H6Z"
EXTRA["duct"] = rr(2.5, 8, 11, 8, 2) + "M15 8H18.5A3 3 0 0 1 21.5 11V21H15Z"
EXTRA["edit"] = poly((15.5, 3.5), (20.5, 8.5), (9, 20), (4, 20), (4, 15)) + poly((13.4, 7.4), (16.6, 10.6), (15.4, 11.8), (12.2, 8.6))

# Bars that cross each other: drawn nonzero so the crossing stays filled
# (evenodd would punch a hole there); none of these has an intended hole.

def snowflake():
    """Six arms with a twig each side (the title bar's snow switch)."""
    reach, twig, w = 9.0, 5.6, 1.6
    out = circ(12, 12, w / 2.0)
    for k in range(6):
        a = math.radians(90 + 60 * k)
        ux, uy = math.cos(a), math.sin(a)
        out += bar(12, 12, 12 + reach * ux, 12 + reach * uy, w)
        for side in (-1, 1):
            b = a + side * math.radians(55)
            px, py = 12 + twig * ux, 12 + twig * uy
            out += bar(px, py, px + 2.6 * math.cos(b), py + 2.6 * math.sin(b), w)
    return out


def lixi():
    """A li xi envelope (Tet), filled: the switch shows it red. Flap line and seal are cut out."""
    return (rr(5, 2, 14, 20, 3) + poly((5, 6), (12, 11.2), (19, 6), (19, 7.6), (12, 12.8), (5, 7.6))
            + circ(12, 16.2, 2))


EXTRA["lixi"] = lixi()
EXTRA["snow"] = snowflake()
# "Off": drawn over a switch's icon in grey (T3.TextDisabled), never part of the icon itself,
# so every switched-off icon reads the same way (owner, 2026-12-26).
EXTRA["slash"] = bar(3, 3, 21, 21, 2.2)

# DS glyphs redrawn here (owner, 2026-12-26: the DS robot and frame read badly at 16 px).
REDRAWN = {
    # a face and nothing else: a round head, two upright eyes
    "agent": rr(3.5, 5, 17, 14, 5.5) + rr(8.2, 9.6, 2.4, 4.8, 1.2) + rr(13.4, 9.6, 2.4, 4.8, 1.2),
    # a box seen from a corner: top, left and right face
    "element": (poly((12, 2.2), (20.2, 6.8), (12, 11.4), (3.8, 6.8))
                + poly((3.2, 8.5), (11.2, 13), (11.2, 22), (3.2, 17.5))
                + poly((20.8, 8.5), (20.8, 17.5), (12.8, 22), (12.8, 13))),
}

NONZERO = {"snow", "add", "close", "chrome-close", "check", "chevron-down", "chevron-up", "chevron-left", "chevron-right",
           "grid", "lines", "dimension", "text"}

# MDL2 code point → glyph name (DS name or EXTRA name).
MDL2 = {
    "E8BB": "chrome-close", "E921": "chrome-min", "E922": "chrome-max", "E923": "chrome-max",
    "E71A": "stop", "E70D": "chevron-down", "E70E": "chevron-up", "E76C": "chevron-right", "E76B": "chevron-left",
    "E74A": "arrow-up", "E74B": "arrow-down", "EA80": "tip", "E74D": "delete", "E769": "pause", "E768": "play",
    "E8E5": "project", "E8FD": "list", "E72C": "sync", "E7C9": "mcp-cursors", "E710": "add", "E8B5": "import",
    "E896": "export", "E74E": "save", "E73E": "check", "E8AC": "rename", "E713": "settings", "E80F": "room",
    "E8AB": "transfer", "E8C8": "copy", "E7B3": "eye", "E774": "globe", "E8A1": "preview", "E7A7": "undo",
    "E7BA": "warning", "EA3A": "circle", "E711": "close", "E8EC": "tag", "E9D5": "plan", "E70F": "edit",
    "E809": "floor", "E90F": "tools", "E946": "info", "E8A3": "search", "E721": "search", "E8F1": "family",
    "E753": "cloud", "E790": "palette", "E71B": "link", "E7C3": "drawings", "E81C": "routines", "E707": "pin",
    "E727": "pattern", "E81E": "layers", "F158": "models", "E8EF": "element", "E9A6": "expand", "ED5E": "dimension",
    "E8D2": "text", "E943": "agent", "E9E9": "mcp-settings", "F140": "blocked", "ECA5": "wall", "E80A": "ceiling",
    "E825": "column", "E933": "beam", "E7B7": "grid", "EF90": "lines", "E95F": "duct",
    "E783": "blocked", "E8BD": "chat", "E74C": "skills", "E723": "link", "ED25": "project",
    "E8B7": "project", "E838": "project", "E895": "sync", "E8D4": "team", "EA39": "blocked", "EC61": "check",
}


def ds_icons():
    with io.open(DS_JSON, encoding="utf-8") as fh:
        return json.load(fh)["icons"]


def all_glyphs():
    g = dict((k, "".join(v["parts"])) for k, v in ds_icons().items())
    for k, v in REDRAWN.items():
        assert k in g, "REDRAWN is for DS glyphs only: " + k
        g[k] = v
    for k, v in EXTRA.items():
        assert k not in g, "EXTRA name clashes with the DS set: " + k
        g[k] = v
    return g


def xaml_block(glyphs):
    lines = [BEGIN,
             "  <!-- T3 Space Solid (DS) + tool additions. Dùng: Path, Data = T3.Glyph.(tên), Style = T3.Glyph*;",
             "       tên ↔ MDL2 trong dev/icons/t3_glyphs.py. -->"]
    for k in sorted(glyphs):
        rule = "F1" if k in NONZERO else "F0"
        lines.append('  <StreamGeometry x:Key="T3.Glyph.%s">%s %s</StreamGeometry>' % (k, rule, glyphs[k]))
    lines.append("  " + END)
    return "\n".join(lines)


def write_styles(glyphs):
    with io.open(STYLES, encoding="utf-8") as fh:
        s = fh.read()
    block = xaml_block(glyphs)
    if BEGIN in s:
        s = re.sub(re.escape(BEGIN) + ".*?" + re.escape(END), lambda m: block.strip(), s, flags=re.S)
    else:
        anchor = "  <!-- Icon nền:"
        assert anchor in s
        s = s.replace(anchor, "  " + block.strip() + "\n\n" + anchor, 1)
    with io.open(STYLES, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(s)


def html(glyphs, path):
    extra = set(EXTRA)
    cells = []
    for k in sorted(glyphs, key=lambda n: (n in extra, n)):
        cells.append('<div><svg width="40" height="40" viewBox="0 0 24 24"><path fill-rule="%s" d="%s"/></svg>'
                     '<br>%s%s</div>' % ("nonzero" if k in NONZERO else "evenodd", glyphs[k], k, " *" if k in extra else ""))
    with io.open(path, "w", encoding="utf-8") as fh:
        fh.write(u'<html><body style="font:11px Inter,sans-serif;display:grid;grid-template-columns:repeat(10,100px);'
                 u'gap:12px;padding:16px;text-align:center;color:#0A0A0A">' + u"".join(cells) + u"</body></html>")


def main(argv):
    glyphs = all_glyphs()
    missing = sorted(set(MDL2.values()) - set(glyphs))
    if missing:
        print("MDL2 map points at unknown glyphs: " + ", ".join(missing))
        return 1
    if "--html" in argv:
        html(glyphs, argv[argv.index("--html") + 1])
        return 0
    if "--proposal" in argv:
        out = dict((k, {"group": "tool", "parts": [EXTRA[k]]}) for k in sorted(EXTRA))
        with io.open(argv[argv.index("--proposal") + 1], "w", encoding="utf-8") as fh:
            fh.write(json.dumps(out, indent=1, ensure_ascii=False))
        return 0
    if "--check" in argv:
        with io.open(STYLES, encoding="utf-8") as fh:
            ok = xaml_block(glyphs).strip() in fh.read()
        print("T3 GLYPHS: " + ("in sync" if ok else "out of sync — run python3 dev/icons/t3_glyphs.py"))
        return 0 if ok else 1
    write_styles(glyphs)
    print("T3 GLYPHS: %d (DS %d + %d tool additions)" % (len(glyphs), len(glyphs) - len(EXTRA), len(EXTRA)))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
