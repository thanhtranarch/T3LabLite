# -*- coding: utf-8 -*-
"""Sort the layers of a CAD file into keep / hide / ask for one trade, pure
Python. A layer is judged by its name AND by what it holds (line count, closed
shapes, size): a name alone lies, and an unsure layer goes to `ask`, never to
`hide`. Nothing here deletes: the buckets are advice for a person to confirm.

row  {'layer', 'lines', 'closed', 'curves'}   (core/tools/from_source.layer_rows)

Engine-agnostic (CPython 3 + IronPython 2.7).
Doc: docs/drawing-quality.md. Test: lite_guard/test_cad_triage.py.
"""
from __future__ import division, unicode_literals

import re

# What a layer shows -> words found in layer names (AIA / ISO 13567 / BS 1192
# fragments and the Vietnamese and English words offices use). The first kind with a
# hit wins; annotation kinds come first, so "A-WALL-DIMS" is dimensions, not walls.
# A word under 4 letters must be a whole token of the name ("KT" alone is left out:
# it is both "kich thuoc" and "kien truc").
KINDS = (
    ('dimension', ('dim', 'dims', 'kichthuoc', 'kich thuoc')),
    ('text', ('text', 'txt', 'note', 'anno', 'ghichu', 'ghi chu', 'chu', 'label', 'iden')),
    ('hatch', ('hatch', 'patt', 'fill', 'pattern', 'vatlieu', 'vat lieu')),
    ('title', ('title', 'ttlb', 'border', 'frame', 'khung', 'khungten', 'sheet', 'logo')),
    ('viewport', ('defpoints', 'vport', 'viewport', 'xref')),
    ('grid', ('grid', 'truc', 'luoitruc', 'axis', 'axes')),
    ('column', ('col', 'cols', 'column', 'cot')),
    ('beam', ('beam', 'dam')),
    ('wall', ('wall', 'tuong', 'partition', 'vach')),
    ('window', ('window', 'glaz', 'cuaso', 'cua so', 'wind')),
    ('door', ('door', 'cua', 'cuadi')),
    ('stair', ('stair', 'strs', 'thang', 'cauthang', 'ramp', 'lift')),
    ('slab', ('slab', 'floor', 'flor', 'san')),
    ('ceiling', ('ceiling', 'clng', 'tran')),
    ('roof', ('roof', 'mai')),
    ('furniture', ('furn', 'furniture', 'noithat', 'noi that', 'casework', 'eqpm',
                   'equip', 'thietbi')),
    ('plumbing_fixture', ('sanitary', 'wc', 'toilet', 'fixt', 'plumb', 'vesinh', 've sinh')),
    ('landscape', ('tree', 'plant', 'landscape', 'cay', 'canhquan', 'site')),
    ('duct', ('duct', 'hvac', 'ongio', 'gio')),
    ('pipe', ('pipe', 'ong', 'capnuoc', 'thoatnuoc', 'drain', 'sprk', 'sprinkler')),
    ('electrical', ('elec', 'lite', 'light', 'power', 'dien', 'cable', 'tray', 'den')),
    ('fire', ('fire', 'alarm', 'pccc', 'baochay', 'bao chay', 'smoke', 'detector')),
)

BASE = ('grid', 'column', 'wall', 'door', 'window', 'stair')   # the building every trade reads
# trade -> (what it keeps on top of BASE, what it asks a person about)
TRADES = {
    'architecture': (('slab', 'ceiling', 'roof', 'furniture', 'plumbing_fixture', 'beam'),
                     ('landscape',)),
    'structure': (('beam', 'slab'), ('roof',)),
    'mechanical': (('ceiling', 'duct', 'beam'), ('plumbing_fixture', 'slab')),
    'plumbing': (('plumbing_fixture', 'pipe'), ('slab', 'beam')),
    'electrical': (('ceiling', 'electrical'), ('furniture', 'plumbing_fixture')),
    'fire_alarm': (('ceiling', 'fire'), ('furniture', 'electrical')),
    'fire_protection': (('ceiling', 'fire', 'pipe', 'beam'), ('duct',)),
}
ANNOTATION = ('dimension', 'text', 'hatch', 'title', 'viewport')

_SPLIT = re.compile(r'[^a-z0-9]+')
BIG_LAYER = 200          # an unnamed layer with this many curves matters: ask, never hide


def _fold(text):
    text = '{}'.format(text or '').lower()
    for src, dst in (('đ', 'd'), ('ă', 'a'), ('â', 'a'), ('ê', 'e'), ('ô', 'o'), ('ơ', 'o'),
                     ('ư', 'u')):
        text = text.replace(src, dst)
    try:
        import unicodedata
        text = ''.join(c for c in unicodedata.normalize('NFD', text)
                       if unicodedata.category(c) != 'Mn')
    except Exception:
        pass
    return text


def layer_kind(name):
    """(kind, matched word) from the layer name, or ('', '')."""
    folded = _fold(name)
    tokens = [t for t in _SPLIT.split(folded) if t]
    joined = ''.join(tokens)
    for kind, words in KINDS:
        for word in words:
            w = word.replace(' ', '')
            if w in tokens or (len(w) >= 4 and w in joined):
                return kind, word
    return '', ''


def _content_doubt(kind, row):
    """Why the content of a layer contradicts its name ('' = it fits)."""
    lines, closed = row.get('lines', 0), row.get('closed', 0)
    curves = row.get('curves', 0)
    if kind == 'grid' and curves > 400:
        return 'named as grids but holds {} curves; grids are few long lines'.format(curves)
    if kind == 'column' and curves >= 8 and not closed:
        return 'named as columns but holds no closed shape'
    if kind == 'wall' and lines < 4:
        return 'named as walls but holds {} straight line(s)'.format(lines)
    if kind in ('text', 'dimension') and curves > 2000:
        return 'named as annotation but holds {} curves; may be exploded geometry'.format(
            curves)
    return ''


def triage(rows, trade='architecture'):
    """{'keep': [...], 'hide': [...], 'ask': [...], 'totals': {...}} for `trade`.
    Every row lands in exactly one bucket with its reason; curves are counted so
    the answer accounts for the whole file."""
    if trade not in TRADES:
        raise ValueError('trade must be one of: {}'.format(', '.join(sorted(TRADES))))
    keeps, asks = TRADES[trade]
    out = {'keep': [], 'hide': [], 'ask': []}
    for row in rows:
        name = row.get('layer', '')
        curves = row.get('curves', 0)
        kind, word = layer_kind(name)
        entry = {'layer': name, 'kind': kind or 'unknown', 'curves': curves}
        if not curves:
            bucket, why = 'hide', 'empty layer'
        elif not kind:
            bucket = 'ask'
            why = ('name says nothing and it holds {} curves'.format(curves)
                   if curves >= BIG_LAYER else 'name says nothing')
        else:
            doubt = _content_doubt(kind, row)
            if doubt:
                bucket, why = 'ask', doubt
            elif kind in BASE or kind in keeps:
                bucket, why = 'keep', 'name contains "{}": {} is base for {}'.format(
                    word, kind, trade)
            elif kind in asks:
                bucket, why = 'ask', '{} may or may not matter to {}'.format(kind, trade)
            elif kind in ANNOTATION:
                bucket, why = 'hide', 'name contains "{}": {} of the source drawing'.format(
                    word, kind)
            else:
                bucket, why = 'hide', 'name contains "{}": {} is not needed for {}'.format(
                    word, kind, trade)
        entry['why'] = why
        out[bucket].append(entry)
    total = sum(r.get('curves', 0) for r in rows)
    out['totals'] = dict((b, sum(e['curves'] for e in out[b])) for b in ('keep', 'hide', 'ask'))
    out['totals']['all'] = total
    out['totals']['accounted'] = sum(out['totals'][b] for b in ('keep', 'hide', 'ask')) == total
    return out
