# -*- coding: utf-8 -*-
"""Image to Drafting: tracing in pure Python (GUI/ImageVectorizer.py) and the
potrace SVG -> Revit mapping. Run: python3 lite_guard/test_image_vectorizer.py
"""
import ast
import io
import math
import os
import random
import re
import sys
import tempfile
import time
import unittest
import xml.etree.ElementTree as ET
from types import SimpleNamespace as NS

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GUI = os.path.join(REPO, 'lib', 'GUI')
sys.path.insert(0, os.path.dirname(GUI))

from GUI import ImageVectorizer as V  # noqa: E402


def canvas(w, h, strokes, thick):
    """White luma image with straight black strokes ((x1, y1), (x2, y2))."""
    px = bytearray(b'\xff') * (w * h)
    for (x1, y1), (x2, y2) in strokes:
        n = 2 * max(abs(x2 - x1), abs(y2 - y1)) + 1
        for i in range(n + 1):
            x, y = int(x1 + (x2 - x1) * i / n), int(y1 + (y2 - y1) * i / n)
            for row in range(y, y + thick):
                px[row * w + x:row * w + x + thick] = b'\0' * thick
    return bytes(px)


def slow_thin(grid, w, h):
    """Textbook Zhang-Suen on {(x, y)}, the reference for the bit version."""
    ring = ((0, -1), (1, -1), (1, 0), (1, 1), (0, 1), (-1, 1), (-1, 0), (-1, -1))
    on = set(grid)
    while True:
        before = len(on)
        for first in (True, False):
            gone = []
            for x, y in on:
                p = [(x + dx, y + dy) in on for dx, dy in ring]
                ups = sum(1 for i in range(8) if not p[i] and p[(i + 1) % 8])
                if not 2 <= sum(p) <= 6 or ups != 1:
                    continue
                n, e, s, west = p[0::2]
                if (first and not (n and e and s) and not (e and s and west)) or \
                        (not first and not (n and e and west) and not (n and s and west)):
                    gone.append((x, y))
            on.difference_update(gone)
        if len(on) == before:
            return on


def pixels(bitmap):
    text, s = bitmap.text(), bitmap.stride
    return set((i % s - 1, i // s - 1) for i, c in enumerate(text) if c == '1')


class Tracing(unittest.TestCase):

    def test_thinning_equals_the_reference(self):
        rnd = random.Random(4)
        for density in (0.5, 0.75, 0.9):
            w, h = 37, 29
            gray = bytes(0 if rnd.random() < density else 255 for _ in range(w * h))
            b = V.Bitmap.from_gray(gray, w, h, 128)
            want = slow_thin(pixels(b), w, h)
            b._cut_corners = lambda full: None
            b.thin()
            self.assertEqual(pixels(b), want)

    def test_straight_strokes_become_one_segment(self):
        for end in ((220, 20), (220, 220), (220, 90), (90, 220), (20, 220)):
            for thick in (1, 3):
                gray = canvas(300, 300, [((20, 20), end)], thick)
                lines = V.centerlines(V.Bitmap.from_gray(gray, 300, 300, 128), 2, 1.0)
                self.assertEqual(len(lines), 1, end)
                self.assertEqual(len(lines[0]), 2, end)
                for got, want in zip(sorted(lines[0]), sorted([(20, 20), end])):
                    self.assertLess(math.hypot(got[0] - want[0], got[1] - want[1]), 3)

    def test_rectangle_is_closed(self):
        box = [((20, 20), (120, 20)), ((120, 20), (120, 90)),
               ((120, 90), (20, 90)), ((20, 90), (20, 20))]
        lines = V.centerlines(V.Bitmap.from_gray(canvas(150, 120, box, 3), 150, 120, 128), 2, 1.0)
        self.assertEqual(len(lines), 1)
        self.assertEqual(lines[0][0], lines[0][-1])
        self.assertLessEqual(len(lines[0]), 7)

    def test_branches_meet(self):
        gray = canvas(200, 200, [((20, 100), (180, 100)), ((100, 20), (100, 100))], 1)
        lines = V.centerlines(V.Bitmap.from_gray(gray, 200, 200, 128), 2, 1.0)
        ends = [p for line in lines for p in (line[0], line[-1])]
        for want in ((20, 100), (180, 100), (100, 20)):
            self.assertIn(want, ends)
        self.assertGreaterEqual(sum(1 for x, y in ends if abs(x - 100) < 3 and abs(y - 100) < 3), 3)

    def test_two_level_image_has_a_threshold(self):
        gray = canvas(100, 100, [((10, 10), (90, 10))], 2)
        cut = V.otsu_threshold(gray)
        self.assertTrue(pixels(V.Bitmap.from_gray(gray, 100, 100, cut)))
        self.assertLess(cut, 256)

    def test_stop_ends_the_thinning(self):
        gray = canvas(100, 100, [((10, 10), (80, 10))], 12)
        self.assertIsNone(V.centerlines(V.Bitmap.from_gray(gray, 100, 100, 128), 2, 1.0,
                                        step=lambda: False))

    def test_pbm(self):
        data = V.Bitmap.from_gray(b'\0' + b'\xff' * 8 + b'\0' + b'\xff' * 8, 9, 2, 128).pbm()
        self.assertEqual(data, b'P4\n9 2\n' + b'\x80\x00' + b'\x80\x00')

    def test_a4_page_at_150_dpi_is_fast(self):
        rnd, w, h = random.Random(1), 1240, 1754
        strokes = []
        for _ in range(400):
            x, y, n = rnd.randint(20, 800), rnd.randint(20, 1300), rnd.randint(40, 390)
            strokes.append(((x, y), rnd.choice([(x + n, y), (x, y + n), (x + n, y + n // 3)])))
        gray = canvas(w, h, strokes, 3)
        start = time.time()
        V.centerlines(V.Bitmap.from_gray(gray, w, h, V.otsu_threshold(gray)), 2, 1.0)
        self.assertLess(time.time() - start, 20)      # about 1 s on a dev machine


class Segments(unittest.TestCase):

    def test_short_steps_leave_no_gap(self):
        segs = V.chain_segments([(0, 0), (1, 0), (2, 0), (3, 0), (10, 0), (10.5, 0)], 1.5)
        self.assertEqual(segs, [((0, 0), (2, 0)), ((2, 0), (10.5, 0))])

    def test_two_sides_of_a_stroke_merge(self):
        segs = [((0, 0), (50, 0)), ((50, 1), (0, 1)), ((0, 30), (50, 30))]
        self.assertEqual(V.dedup_segments(segs, 2),
                         [((0, 0.5), (50, 0.5)), ((0, 30), (50, 30))])

    def test_many_segments(self):
        segs = [((i % 200 * 9.0, i // 200 * 9.0), (i % 200 * 9.0 + 6, i // 200 * 9.0))
                for i in range(20000)]
        start = time.time()
        self.assertEqual(len(V.dedup_segments(segs, 2)), len(segs))
        self.assertLess(time.time() - start, 10)

    def test_potrace_group_transform(self):
        """A 100 x 50 px image: potrace coordinates are x10 with Y up."""
        with io.open(os.path.join(GUI, 'ImageToDraftingDialog.py'), encoding='utf-8') as fh:
            tree = ast.parse(fh.read())
        names = {'_TOK_RE', '_CMD_ARGC', '_TRANSFORM_RE', '_cubic', '_tess', 'parse_svg_path',
                 '_svg_paths', 'svg_to_revit_segments'}
        body = [n for n in tree.body if getattr(n, 'name', None) in names or
                (isinstance(n, ast.Assign) and n.targets[0].id in names
                 if isinstance(n, ast.Assign) and isinstance(n.targets[0], ast.Name) else False)]

        class XYZ(object):
            def __init__(self, x, y, z):
                self.X, self.Y = x, y

            def DistanceTo(self, o):
                return math.hypot(self.X - o.X, self.Y - o.Y)

        scope = {'re': re, 'ET': ET, 'ImageVectorizer': V, 'DB': NS(XYZ=XYZ)}
        exec(compile(ast.Module(body=body, type_ignores=[]), 'dialog', 'exec'), scope)
        path = os.path.join(tempfile.mkdtemp(), 'a.svg')
        with io.open(path, 'w') as fh:
            fh.write(u'<svg xmlns="http://www.w3.org/2000/svg" width="100pt" height="50pt" '
                     u'viewBox="0 0 100 50"><g transform="translate(0,50) scale(0.1,-0.1)">'
                     u'<path d="M100 400 l800 0 0 -300z"/></g></svg>')
        segs, err = scope['svg_to_revit_segments'](path, 304.8, 2, 0.003)
        self.assertIsNone(err)
        first = segs[0]                                # 100 px = 1 ft
        self.assertAlmostEqual(first[0].X, 0.1)
        self.assertAlmostEqual(first[0].Y, 0.4)        # 40 px above the bottom edge
        self.assertAlmostEqual(first[1].X, 0.9)


if __name__ == '__main__':
    unittest.main()
