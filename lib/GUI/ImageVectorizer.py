# -*- coding: utf-8 -*-
"""Image pixels -> centerlines / 1-bit image for Image to Drafting. Stdlib only.

The engine has no numpy and a C# helper cannot be compiled at run time on
.NET 8+ (Revit 2025+). The whole image is one Python int, one bit per pixel, so
each thinning pass is a few dozen big-int operations instead of a loop over
every pixel. Test: lite_guard/test_image_vectorizer.py.
"""
import math

MAX_PRUNE_RUNS = 10


# ── PIXELS -> BITS ───────────────────────────────────────────────────────────

def gray_bytes(bgra):
    """One luma byte per pixel of a 32 bpp B,G,R,A buffer."""
    blue, green, red = bgra[0::4], bgra[1::4], bgra[2::4]
    if blue == green == red:                 # scans and Ghostscript's bmpgray
        return blue
    return bytes([(r * 299 + g * 587 + b * 114) // 1000
                  for r, g, b in zip(red, green, blue)])


def otsu_threshold(gray):
    """A pixel is dark when its luma is below this value."""
    hist = [gray.count(bytes([i])) for i in range(256)]
    total = len(gray)
    weighted = float(sum(i * n for i, n in enumerate(hist)))
    below, sum_below, best, threshold = 0, 0.0, 0.0, 128
    for i, n in enumerate(hist):
        below += n
        above = total - below
        if not below:
            continue
        if not above:
            break
        sum_below += i * n
        gap = sum_below / below - (weighted - sum_below) / above
        spread = float(below) * above * gap * gap
        if spread > best:
            best, threshold = spread, i + 1   # level i itself is on the dark side
    return threshold


class Bitmap(object):
    """1-bit image with a one-pixel empty frame. Pixel (x, y) of the frame grid
    is bit (count - 1 - y * stride - x) of `bits`, so x + 1 is one bit lower."""

    def __init__(self, bits, width, height):
        self.bits, self.width, self.height = bits, width, height
        self.stride = width + 2
        self.count = self.stride * (height + 2)

    @classmethod
    def from_gray(cls, gray, width, height, threshold, invert=False):
        dark, light = (b'0', b'1') if invert else (b'1', b'0')
        cut = max(0, min(256, threshold))
        text = gray.translate(dark * cut + light * (256 - cut))
        blank = b'0' * (width + 2)
        rows = [blank]
        rows.extend(b'0' + text[y * width:(y + 1) * width] + b'0' for y in range(height))
        rows.append(blank)
        return cls(int(b''.join(rows), 2), width, height)

    def text(self):
        """The frame grid as '0' / '1' characters, row by row."""
        return bin(self.bits)[2:].zfill(self.count)

    # ── ERODE / THIN ─────────────────────────────────────────────────────────

    def erode(self, passes):
        """Clear pixels whose four neighbours are dark: a solid stroke becomes hollow."""
        s = self.stride
        for _ in range(passes):
            b = self.bits
            self.bits = b & ~((b >> s) & (b << s) & (b >> 1) & (b << 1))

    def thin(self, step=None):
        """Zhang-Suen thinning to one-pixel lines. step(): False stops (returns False)."""
        full = (1 << self.count) - 1
        while True:
            before = self.bits
            for first in (True, False):
                self._thin_pass(full, first)
            if self.bits == before:
                self._cut_corners(full)
                return True
            if step is not None and step() is False:
                return False

    def _ring(self, full):
        """The eight neighbours, clockwise from north: p2 .. p9 of Zhang-Suen."""
        s, b = self.stride, self.bits
        north, south = b >> s, (b << s) & full
        return [north, (north << 1) & full, (b << 1) & full, (south << 1) & full,
                south, south >> 1, b >> 1, north >> 1]

    def _cut_corners(self, full):
        """Drop the corner pixel of each stair step (its two neighbours touch by
        the diagonal), or every step of a sloped line reads as a branch point."""
        for i in (0, 2, 4, 6):
            ring = self._ring(full)
            a, corner, b = ring[i], ring[i + 1], ring[(i + 2) % 8]
            c, opposite, d = ring[(i + 4) % 8], ring[(i + 5) % 8], ring[(i + 6) % 8]
            self.bits &= ~(a & b & ~corner & ~opposite & ~(c & d))

    def _thin_pass(self, full, first):
        ring = self._ring(full)
        north, east, south, west = ring[0::2]
        off = [p ^ full for p in ring]
        any_on = two_on = any_off = two_off = any_up = two_up = 0
        for i, p in enumerate(ring):
            two_on |= any_on & p
            any_on |= p
            two_off |= any_off & off[i]
            any_off |= off[i]
            up = off[i] & ring[(i + 1) % 8]                       # a 0 -> 1 step
            two_up |= any_up & up
            any_up |= up
        if first:
            keep = south & east & (north | west)
        else:
            keep = north & west & (east | south)
        self.bits &= ~(two_on & two_off & any_up & ~two_up & ~keep)

    def pbm(self):
        """Binary PBM (P4) for potrace: 1 = black."""
        text, s = self.text(), self.stride
        size = (self.width + 7) // 8
        pad = '0' * (size * 8 - self.width)
        rows = [int(text[y * s + 1:y * s + 1 + self.width] + pad, 2).to_bytes(size, 'big')
                for y in range(1, self.height + 1)]
        return 'P4\n{} {}\n'.format(self.width, self.height).encode('ascii') + b''.join(rows)


# ── SKELETON -> POLYLINES ────────────────────────────────────────────────────

class _Skeleton(object):
    """The dark pixels of a thinned Bitmap as a set of flat frame indexes."""

    def __init__(self, bitmap):
        s = self.stride = bitmap.stride
        self.steps = (-s - 1, -s, -s + 1, -1, 1, s - 1, s, s + 1)
        text, at, pixels = bitmap.text(), -1, []
        while True:
            at = text.find('1', at + 1)
            if at < 0:
                break
            pixels.append(at)
        self.order = pixels
        self.on = set(pixels)

    def around(self, p):
        on = self.on
        return [p + d for d in self.steps if p + d in on]

    def prune(self, length):
        """Drop side branches up to `length` pixels, and specks half that long."""
        if length <= 0:
            return
        for _ in range(MAX_PRUNE_RUNS):
            visited, gone = set(), []
            for start in self.order:
                if start in visited or len(self.around(start)) != 1:
                    continue
                path, p, limit = [start], start, 0      # limit 0: longer than `length`
                visited.add(start)
                while len(path) <= length:
                    ahead = [n for n in self.around(p) if n not in visited]
                    if not ahead:
                        limit = max(2, length // 2)
                        break
                    p = ahead[-1]
                    if len(self.around(p)) >= 3:
                        limit = length
                        break
                    path.append(p)
                    visited.add(p)
                if len(path) <= limit:
                    gone.extend(path)
            if not gone:
                return
            self.on.difference_update(gone)
            self.order = [p for p in self.order if p in self.on]

    def trace(self):
        """Polylines of (x, y) image pixels: open ends first, then branches, then loops."""
        degree = dict((p, len(self.around(p))) for p in self.order)
        visited = set()
        lines = []

        def walk(path):
            p = path[-1]
            while True:
                near = self.around(p)
                ahead = next((n for n in near if n not in visited), None)
                if ahead is None:
                    # close the last pixel onto the branch point or loop it ran into
                    for n in near:
                        if n not in path[-2:] and (degree[n] >= 3 or n == path[0]):
                            path.append(n)
                            break
                    break
                visited.add(ahead)
                path.append(ahead)
                p = ahead
                if degree[p] >= 3:
                    break
            if len(path) >= 2:
                lines.append(path)

        for p in self.order:
            if degree[p] == 1 and p not in visited:
                visited.add(p)
                walk([p])
        for p in self.order:
            if degree[p] >= 3:
                for n in self.around(p):
                    if n not in visited:
                        visited.add(p)
                        visited.add(n)
                        walk([p, n])
        for p in self.order:
            if p not in visited:
                visited.add(p)
                walk([p])
        s = self.stride
        return [[(p % s - 1, p // s - 1) for p in path] for path in lines]


def simplify(points, tolerance):
    """Ramer-Douglas-Peucker. A closed line is split at its farthest point first."""
    last = len(points) - 1
    if last < 2:
        return list(points)
    keep = set((0, last))
    stack = [(0, last)]
    while stack:
        a, b = stack.pop()
        ax, ay = points[a]
        dx, dy = points[b][0] - ax, points[b][1] - ay
        size = math.hypot(dx, dy)
        far, at = tolerance, None
        for i in range(a + 1, b):
            px, py = points[i][0] - ax, points[i][1] - ay
            d = abs(px * dy - py * dx) / size if size else math.hypot(px, py)
            if d > far:
                far, at = d, i
        if at is not None:
            keep.add(at)
            stack.append((a, at))
            stack.append((at, b))
    return [points[i] for i in sorted(keep)]


def centerlines(bitmap, prune_length, tolerance, step=None):
    """[[(x, y), ...]] in image pixels, y down; None when step() asked to stop."""
    if not bitmap.thin(step):
        return None
    skeleton = _Skeleton(bitmap)
    skeleton.prune(prune_length)
    return [simplify(line, tolerance) for line in skeleton.trace()]


# ── POLYLINES -> SEGMENTS ────────────────────────────────────────────────────

def chain_segments(points, min_length):
    """Segments along a polyline, short steps merged: Revit refuses short curves
    and dropping them one by one would leave gaps."""
    out = []
    start = points[0]
    for p in points[1:]:
        if math.hypot(p[0] - start[0], p[1] - start[1]) > min_length:
            out.append((start, p))
            start = p
    if out and start != points[-1]:
        out[-1] = (out[-1][0], points[-1])      # the short rest goes to the last segment
    return out


def dedup_segments(segs, merge_px):
    """Average the two sides of a thin stroke: both end pairs within merge_px.

    A segment shorter than merge_px is left alone, or it would merge with its
    own neighbour along the curve.
    """
    limit = float(merge_px) ** 2
    cell = float(merge_px)
    cells = {}
    keys = []
    for i, ((x1, y1), (x2, y2)) in enumerate(segs):
        key = None
        if (x2 - x1) ** 2 + (y2 - y1) ** 2 >= limit:
            key = (int(math.floor((x1 + x2) / 2.0 / cell)), int(math.floor((y1 + y2) / 2.0 / cell)))
            cells.setdefault(key, []).append(i)
        keys.append(key)

    def near(a, b):
        return (a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2 < limit

    def middle(a, b):
        return ((a[0] + b[0]) / 2.0, (a[1] + b[1]) / 2.0)

    used, out = set(), []
    for i, (p, q) in enumerate(segs):
        if i in used:
            continue
        match = None
        if keys[i] is not None:
            cx, cy = keys[i]
            for j in sorted(j for dx in (-1, 0, 1) for dy in (-1, 0, 1)
                            for j in cells.get((cx + dx, cy + dy), ())
                            if j > i and j not in used):
                a, b = segs[j]
                if near(p, a) and near(q, b):
                    match = (j, a, b)
                elif near(p, b) and near(q, a):
                    match = (j, b, a)
                if match:
                    break
        if match:
            used.add(match[0])
            out.append((middle(p, match[1]), middle(q, match[2])))
        else:
            out.append((p, q))
    return out
