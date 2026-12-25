"""Is a point inside a FamiGen family? For checking a conversion against measured points.

`inside(schema)` returns a test built from the shared preview meshes
(FamilyGen/preview_mesh.py): a point is in the family when it is in a solid form and in
no void form - what Revit builds when the voids cut. `probe.tsv` fixtures
(lite_guard/fixtures/3d_builds/*/probe.tsv) hold points measured by the 3D Builds kernel:
`body x y z distance`, distance < 0 inside the body. Points closer to the surface than a
tolerance are skipped (the preview draws arcs as short lines).
Used by lite_guard/test_famigen_3d_build.py.
"""
import io


class _Solid(object):
    def __init__(self, mesh):
        pts = mesh.positions
        self.lo = [min(p[k] for p in pts) for k in range(3)]
        self.hi = [max(p[k] for p in pts) for k in range(3)]
        self.tris = []
        for a, b, c in mesh.triangles:
            p, q, r = pts[a], pts[b], pts[c]
            det = (q[0] - p[0]) * (r[1] - p[1]) - (r[0] - p[0]) * (q[1] - p[1])
            if abs(det) > 1e-12:            # a face seen edge-on never stops a vertical ray
                self.tris.append((min(p[0], q[0], r[0]), max(p[0], q[0], r[0]),
                                  min(p[1], q[1], r[1]), max(p[1], q[1], r[1]), p, q, r, det))

    def has(self, x, y, z):
        if not (self.lo[0] < x < self.hi[0] and self.lo[1] < y < self.hi[1]
                and self.lo[2] < z < self.hi[2]):
            return False
        hits = 0
        for x0, x1, y0, y1, p, q, r, det in self.tris:
            if x < x0 or x > x1 or y < y0 or y > y1:
                continue
            u = ((x - p[0]) * (r[1] - p[1]) - (r[0] - p[0]) * (y - p[1])) / det
            v = ((q[0] - p[0]) * (y - p[1]) - (x - p[0]) * (q[1] - p[1])) / det
            if u < 0 or v < 0 or u + v > 1:
                continue
            if p[2] + u * (q[2] - p[2]) + v * (r[2] - p[2]) > z:
                hits += 1
        return hits % 2 == 1


def inside(schema):
    """f(x, y, z) -> True when the point is in the family the schema describes."""
    from FamilyGen.preview_mesh import build_preview
    model = build_preview(schema)
    solids = [_Solid(m) for m in model.meshes if m.is_solid and m.triangles]
    voids = [_Solid(m) for m in model.meshes if not m.is_solid and m.triangles]

    def test(x, y, z):
        return any(s.has(x, y, z) for s in solids) and not any(s.has(x, y, z) for s in voids)
    return test


def read_points(path):
    """{body: [(x, y, z, distance)]} of a probe.tsv file."""
    out = {}
    with io.open(path, encoding='utf-8') as handle:
        for line in handle:
            cells = line.split()
            if len(cells) == 5 and not line.startswith('#'):
                out.setdefault(cells[0], []).append(tuple(float(c) for c in cells[1:]))
    return out


def compare(schema, points, tolerance=0.5):
    """(checked, [wrong points]) for one body's measured points."""
    test = inside(schema)
    checked, wrong = 0, []
    for x, y, z, d in points:
        if abs(d) < tolerance:
            continue
        checked += 1
        if test(x, y, z) != (d < 0):
            wrong.append((x, y, z, d))
    return checked, wrong
