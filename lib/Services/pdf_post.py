# -*- coding: utf-8 -*-
"""BatchOut PDF post-processing: check, merge and losslessly shrink the PDFs Revit wrote.

CPython 3.9+ (vendored pypdf), no Revit, no native code. Never import it from a
module the MCP server (IronPython) loads: that side goes through pdf_post_cli.
Design: docs/batchout-pdf.md §6, §8. Test: lite_guard/test_pdf_post.py.

Nothing is rasterised, downsampled or outlined. The original file is replaced only
by one that passed compare(); any doubt keeps Revit's own file.
"""
import hashlib
import math
import os
import re
import sys
import zlib

_VENDOR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'vendor')

ROUND_DEFAULT_PT = 0.0      # path coordinate rounding; 0.001 once measured on real sheets (R1)
MIN_GAIN = 0.03             # smaller gain than this: keep Revit's own file
SIZE_TOLERANCE_MM = 2.0
MM_PER_PT = 25.4 / 72.0
EMPTY_PAGE_BYTES = 200      # decoded page content below this = nothing drawn
THIN_PAGE_BYTES = 2000      # ... and suspicious on a sheet that has viewports
MAX_REWRITE_BYTES = 80 * 1024 * 1024    # decoded; a bigger page keeps its stream


def _pypdf():
    if _VENDOR not in sys.path:
        sys.path.append(_VENDOR)
    import pypdf
    return pypdf


def available():
    """(ok, reason) — can pypdf be loaded here."""
    try:
        _pypdf()
        return True, ''
    except Exception as ex:
        return False, '{}'.format(ex)


# ─── Content stream scanner ───────────────────────────────────────────────────

_TOKEN = re.compile(
    rb'(?P<ws>(?:[\x00\t\n\x0c\r ]+|%[^\r\n]*)+)'
    rb'|(?P<num>[+-]?(?:\d+\.?\d*|\.\d+)(?=[\x00\t\n\x0c\r ()<>\[\]{}/%]|$))'
    rb'|(?P<name>/[^\x00\t\n\x0c\r ()<>\[\]{}/%]*)'
    rb'|(?P<open><<|\[)|(?P<close>>>|\])'
    rb'|(?P<hex><[0-9A-Fa-f\x00\t\n\x0c\r ]*>)'
    rb'|(?P<str>\((?:[^()\\]|\\[\s\S])*\))'
    rb'|(?P<nested>\()'
    rb'|(?P<op>[^\x00\t\n\x0c\r ()<>\[\]{}/%]+)')
_NESTED = re.compile(rb'[^()\\]+|\\[\s\S]|[()]')


class Unsupported(ValueError):
    """Content this scanner will not touch (inline image, damaged syntax)."""


def _nested_end(data, pos):
    depth = 0
    while True:
        m = _NESTED.match(data, pos)
        if m is None:
            raise Unsupported('unterminated string')
        pos = m.end()
        if m.group() == b'(':
            depth += 1
        elif m.group() == b')':
            depth -= 1
            if depth == 0:
                return pos


def operations(data):
    """Yield (operator, [operand bytes], start, end) of a page content stream."""
    pos, n, start, depth = 0, len(data), None, 0
    operands = []
    match = _TOKEN.match
    while pos < n:
        m = match(data, pos)
        if m is None:
            raise Unsupported('unexpected byte at {}'.format(pos))
        kind, end = m.lastgroup, m.end()
        if kind == 'ws':
            pos = end
            continue
        if start is None:
            start = pos
        if kind == 'nested':
            end = _nested_end(data, pos)
        if kind == 'op' and depth == 0 and m.group() not in (b'true', b'false', b'null'):
            op = m.group()
            if op == b'BI':
                raise Unsupported('inline image')
            yield op, operands, start, end
            operands, start = [], None
        else:
            if kind == 'open':
                depth += 1
            elif kind == 'close':
                depth -= 1
                if depth < 0:
                    raise Unsupported('unbalanced bracket')
            operands.append(data[pos:end])
        pos = end
    if operands or depth:
        raise Unsupported('operands without an operator')


# Operators that set one graphics state value. The three colour operators of a
# side share one slot: "1 0 0 rg / 0 g / 1 0 0 rg" needs all three.
_SLOT = {b'w': 'w', b'J': 'J', b'j': 'j', b'M': 'M', b'd': 'd', b'ri': 'ri', b'i': 'i',
         b'RG': 'stroke', b'G': 'stroke', b'K': 'stroke',
         b'rg': 'fill', b'g': 'fill', b'k': 'fill'}
_FORGET = {b'gs', b'cs', b'CS', b'sc', b'SC', b'scn', b'SCN'}
_PATH = {b'm', b'l', b'c', b'v', b'y', b're'}
_PAINT = {b'S', b's', b'f', b'F', b'f*', b'B', b'B*', b'b', b'b*', b'n'}
_TEXT = {b'Tj', b'TJ', b"'", b'"'}


def _numbers(operands):
    return [float(x) for x in operands]


def _short(value, places):
    text = ('%.*f' % (places, value)) if places else '%d' % round(value)
    if '.' in text:
        text = text.rstrip('0').rstrip('.')
    if text in ('-0', ''):
        text = '0'
    if text.startswith('0.'):
        text = text[1:]
    elif text.startswith('-0.'):
        text = '-' + text[2:]
    return text.encode('ascii')


def rewrite_content(data, tol_pt=0.0):
    """(new content, stats): drop operators that set a graphics state value to
    what it already is; with `tol_pt`, round path coordinates to that step.

    Everything kept is copied byte for byte. Raises Unsupported (or ValueError)
    when the stream holds something the rules do not cover.
    """
    out, state, stack = [], {}, []
    scale, in_text, path_open = 1.0, False, False
    ops = dropped = 0
    max_delta = 0.0
    for op, operands, start, end in operations(data):
        ops += 1
        slot = _SLOT.get(op)
        if slot is not None:
            value = (op, tuple(operands))
            if state.get(slot) == value and not in_text and not path_open:
                dropped += 1
                continue
            state[slot] = value
        elif op in _PATH:
            path_open = True
            if tol_pt > 0:
                places = max(0, int(math.ceil(math.log10(scale / tol_pt))))
                fresh = []
                for old in operands:
                    new = _short(float(old), places)
                    if len(new) >= len(old):
                        new = old
                    else:
                        max_delta = max(max_delta, abs(float(new) - float(old)) * scale)
                    fresh.append(new)
                out.append(b' '.join(fresh) + b' ' + op)
                continue
        elif op in _PAINT:
            path_open = False
        elif op == b'q':
            stack.append((dict(state), scale))
        elif op == b'Q':
            state, scale = stack.pop() if stack else ({}, 1.0)
        elif op == b'cm':
            a, b, c, d = _numbers(operands[:4])
            scale *= max(math.hypot(a, b), math.hypot(c, d), 1e-9)
        elif op == b'BT':
            in_text = True
        elif op == b'ET':
            in_text = False
        elif op in _FORGET:
            state = {}
        out.append(data[start:end])
    if tol_pt > 0 and max_delta > tol_pt / 2.0 + 1e-9:
        raise ValueError('rounding moved a point by {:.6f} pt'.format(max_delta))
    return b'\n'.join(out) + b'\n', {'ops': ops, 'dropped': dropped, 'max_delta_pt': max_delta}


def fingerprint(data, with_paths=True):
    """Digest of what a content stream draws: every operator that is not a plain
    state setter, together with the whole state in force when it runs.

    Two streams with the same digest differ only in redundant state operators.
    Kept independent of rewrite_content on purpose: it judges its output.
    """
    digest = hashlib.sha256()
    state, stack = {}, []
    for op, operands, _start, _end in operations(data):
        slot = _SLOT.get(op)
        if slot is not None:
            state[slot] = (op,) + tuple(operands)
            continue
        if op == b'q':
            stack.append(dict(state))
        elif op == b'Q':
            state = stack.pop() if stack else {}
        elif op in _FORGET:
            # May change any value: from here on every slot counts as different
            # from what a later identical setter would give.
            state = dict((k, (b'after', op) + tuple(operands) + v) for k, v in state.items())
            state[op.lower().decode('ascii')] = tuple(operands)
        digest.update(op + b'\x00')
        if with_paths or op not in _PATH:
            digest.update(b' '.join(operands))
        if op in _PAINT or op in _TEXT or op in (b'Do', b'sh', b'BT', b'gs'):
            for key in sorted(state):
                digest.update(b'\x01' + key.encode('ascii') + b' '.join(state[key]))
    return digest.hexdigest()


# ─── Reading ──────────────────────────────────────────────────────────────────

def _reader(path):
    return _pypdf().PdfReader(path, strict=False)


def _obj(value):
    return value.get_object() if hasattr(value, 'get_object') else value


def _content(page):
    contents = page.get_contents()
    return contents.get_data() if contents is not None else b''


def _box(page, name):
    box = getattr(page, name)
    return [round(float(v), 3) for v in (box.left, box.bottom, box.right, box.top)]


def _annotations(page):
    out = []
    for ref in _obj(page.get('/Annots')) or []:
        annot = _obj(ref)
        action = _obj(annot.get('/A')) or {}
        out.append((str(annot.get('/Subtype')), [round(float(v), 2) for v in annot.get('/Rect', [])],
                    str(_obj(action.get('/URI')) or '')))
    return out


def _fonts(page):
    fonts = _obj((_obj(page.get('/Resources')) or {}).get('/Font')) or {}
    return sorted('{}={}'.format(k, _obj(v).get('/BaseFont')) for k, v in fonts.items())


def _layers(reader):
    props = _obj(reader.root_object.get('/OCProperties')) or {}
    return [str(_obj(o).get('/Name')) for o in _obj(props.get('/OCGs')) or []]


def inspect(path):
    """Facts about one PDF, for the checks, the report and the benchmark."""
    reader = _reader(path)
    with open(path, 'rb') as f:
        head = f.read(1024)
        f.seek(max(0, os.path.getsize(path) - 2048))
        tail = f.read()
    info = {'version': reader.pdf_header.replace('%PDF-', ''), 'bytes': os.path.getsize(path),
            'producer': str((reader.metadata or {}).get('/Producer') or ''),
            'pages': len(reader.pages), 'eof_ok': b'%PDF-' in head and b'%%EOF' in tail,
            'boxes_pt': [], 'rotate': [], 'links': 0, 'content_decoded': [],
            'forms': [], 'fonts': [], 'layers': _layers(reader),
            'content_bytes': 0, 'image_bytes': 0, 'font_bytes': 0}
    with open(path, 'rb') as f:
        info['object_streams'] = b'/ObjStm' in f.read()
    for page in reader.pages:
        info['boxes_pt'].append(_box(page, 'mediabox'))
        info['rotate'].append(int(page.get('/Rotate') or 0))
        info['links'] += len(_annotations(page))
        info['fonts'] += _fonts(page)
        content = _content(page)
        info['content_decoded'].append(len(content))
        info['forms'].append(bool(re.search(br'(?<![\w/])Do(?!\w)', content)))
    seen = set()

    def walk(node, kind, depth=0):
        """Encoded bytes by what they are used for; every stream counted once."""
        ref = getattr(node, 'idnum', None)
        if ref is not None:
            if ref in seen:
                return
            seen.add(ref)
        node = _obj(node)
        if depth > 12 or not isinstance(node, (dict, list)):
            return
        data = getattr(node, '_data', None)
        if isinstance(data, bytes):
            sub = 'image_bytes' if node.get('/Subtype') == '/Image' else kind
            if sub:
                info[sub] += len(data)
        items = [(None, v) for v in node] if isinstance(node, list) else list(node.items())
        for key, _value in items:
            if key in ('/Parent', '/P', '/Dest', '/Annots', '/Length'):
                continue
            raw = _value if key is None else node.raw_get(key)
            walk(raw, 'content_bytes' if key == '/Contents' else
                 'font_bytes' if key == '/Font' else kind, depth + 1)

    for page in reader.pages:
        for key in ('/Contents', '/Resources'):
            if key in page:
                walk(page.raw_get(key), 'content_bytes' if key == '/Contents' else None)
    return info


def verify(path, pages=1, size_mm=None, has_viewports=None):
    """('ok' | 'check' | 'failed', [problems]) for a file Revit or merge() wrote.

    `size_mm`: expected (width, height), either way round. 'check' = the file is
    usable but someone should look at it.
    """
    if not os.path.isfile(path) or os.path.getsize(path) == 0:
        return 'failed', ['no PDF file']
    with open(path, 'rb') as f:
        head = f.read(1024)
        f.seek(max(0, os.path.getsize(path) - 2048))
        tail = f.read()
    if b'%PDF-' not in head:
        return 'failed', ['the file is not a PDF']
    if b'%%EOF' not in tail:
        return 'failed', ['the PDF is cut off']
    try:
        info = inspect(path)
    except Exception as ex:         # may be this reader, not the file: do not call it lost
        return 'check', ['the PDF could not be inspected ({})'.format(ex)]
    problems = []
    if pages is not None and info['pages'] != pages:
        problems.append('{} page(s) instead of {}'.format(info['pages'], pages))
    # A page can draw through one form or image: then its own content is tiny.
    drawn = [max(n, THIN_PAGE_BYTES) if form else n
             for n, form in zip(info['content_decoded'], info['forms'])]
    empty = [i + 1 for i, n in enumerate(drawn) if n < EMPTY_PAGE_BYTES]
    if empty and has_viewports:
        problems.append('page {} is empty'.format(', '.join(map(str, empty[:10]))))
    if problems:
        return 'failed', problems
    if empty:                       # a sheet with nothing on it is legitimate
        problems.append('page {} is empty'.format(', '.join(map(str, empty[:10]))))
    if size_mm and all(size_mm):
        want = sorted(size_mm)
        for i, box in enumerate(info['boxes_pt']):
            have = sorted(((box[2] - box[0]) * MM_PER_PT, (box[3] - box[1]) * MM_PER_PT))
            if any(abs(a - b) > SIZE_TOLERANCE_MM for a, b in zip(want, have)):
                problems.append('page {} is {:.0f} x {:.0f} mm, expected {:.0f} x {:.0f} mm'.format(
                    i + 1, have[1], have[0], want[1], want[0]))
    if has_viewports and min(drawn) < THIN_PAGE_BYTES:
        problems.append('almost nothing is drawn on this sheet')
    return ('check' if problems else 'ok'), problems


# ─── Writing ──────────────────────────────────────────────────────────────────

def _streams(writer):
    from pypdf.generic import StreamObject
    for index, obj in enumerate(writer._objects):
        if isinstance(obj, StreamObject):
            yield index, obj


def _filter_of(stream):
    value = _obj(stream.get('/Filter'))
    if isinstance(value, list):
        return str(value[0]) if len(value) == 1 else 'several'
    return str(value) if value is not None else None


def recompress(writer, level=9):
    """Deflate every Flate (or unfiltered) stream again at `level`; the decoded
    bytes, predictor included, do not change. JPEG and other data is left alone."""
    from pypdf.generic import NameObject
    saved = 0
    for _index, stream in _streams(writer):
        data = stream._data
        if not isinstance(data, bytes) or stream.get('/Type') == '/Metadata':
            continue
        kind = _filter_of(stream)
        try:
            if kind == '/FlateDecode':
                fresh = zlib.compress(zlib.decompress(data), level)
            elif kind is None:
                fresh = zlib.compress(data, level)
            else:
                continue
        except zlib.error:
            continue
        if len(fresh) < len(data):
            saved += len(data) - len(fresh)
            stream._data = fresh
            if kind is None:
                stream[NameObject('/Filter')] = NameObject('/FlateDecode')
    return saved


def _digest(obj):
    """Structure of a PDF object as text; references by number."""
    if hasattr(obj, 'idnum'):
        return 'R{}'.format(obj.idnum)
    if hasattr(obj, 'raw_get'):
        return '<{}>'.format('|'.join('{}:{}'.format(k, _digest(obj.raw_get(k)))
                                      for k in sorted(obj.keys()) if k != '/Length'))
    if isinstance(obj, list):
        return '[{}]'.format('|'.join(_digest(list.__getitem__(obj, i)) for i in range(len(obj))))
    return '{}:{!r}'.format(type(obj).__name__, obj)


def dedup_streams(writer):
    """Make identical streams (fonts, images, forms) one object; returns how many
    copies went. Dictionaries are never merged: layers with the same name would be."""
    from pypdf.generic import IndirectObject, NullObject
    removed = 0
    for _round in range(3):         # an image can only match once its soft mask did
        first, swap = {}, {}
        for index, stream in _streams(writer):
            data = stream._data if isinstance(stream._data, bytes) else b''
            key = (hashlib.sha256(data).digest(), _digest(stream))
            if key in first:
                swap[index + 1] = first[key]
            else:
                first[key] = index + 1
        if not swap:
            break

        def fix(node):
            if isinstance(node, dict):
                for key in list(node.keys()):       # iterating a TreeObject gives its children
                    raw = node.raw_get(key)
                    if isinstance(raw, IndirectObject):
                        if raw.idnum in swap:
                            node[key] = IndirectObject(swap[raw.idnum], 0, writer)
                    else:
                        fix(raw)
            elif isinstance(node, list):
                for i in range(len(node)):
                    raw = list.__getitem__(node, i)
                    if isinstance(raw, IndirectObject):
                        if raw.idnum in swap:
                            node[i] = IndirectObject(swap[raw.idnum], 0, writer)
                    else:
                        fix(raw)

        for obj in writer._objects:
            if obj is not None:
                fix(obj)
        for number in swap:
            writer._objects[number - 1] = NullObject()
        removed += len(swap)
    return removed


def _write(writer, path):
    with open(path, 'wb') as f:
        writer.write(f)
        f.flush()
        os.fsync(f.fileno())


def _carry_layers(writer, readers):
    """pypdf's append drops /OCProperties: rebuild it from every source file."""
    from pypdf.generic import ArrayObject, DictionaryObject, NameObject, TextStringObject
    lists = {'/OCGs': [], '/Order': [], '/ON': [], '/OFF': [], '/Locked': [], '/AS': []}
    for reader in readers:
        source = _obj(reader.root_object.get('/OCProperties'))
        if not source:
            continue
        props = source.clone(writer, force_duplicate=False)
        config = _obj(props.get('/D')) or DictionaryObject()
        for key in lists:
            holder = props if key == '/OCGs' else config
            value = _obj(holder.get(key)) if key in holder else None
            if key == '/Order' and value is None:
                value = _obj(props.get('/OCGs'))
            for i in range(len(value or [])):
                lists[key].append(list.__getitem__(value, i))
        if str(config.get('/BaseState')) == '/OFF':
            on = set(getattr(v, 'idnum', None) for v in _obj(config.get('/ON')) or [])
            groups = _obj(props.get('/OCGs')) or []
            for i in range(len(groups)):
                ref = list.__getitem__(groups, i)
                if ref.idnum not in on:
                    lists['/OFF'].append(ref)
    if not lists['/OCGs']:
        return
    config = DictionaryObject({NameObject('/Name'): TextStringObject('Default')})
    for key in ('/Order', '/ON', '/OFF', '/Locked', '/AS'):
        if lists[key]:
            config[NameObject(key)] = ArrayObject(lists[key])
    writer.root_object[NameObject('/OCProperties')] = DictionaryObject({
        NameObject('/OCGs'): ArrayObject(lists['/OCGs']), NameObject('/D'): config})


def merge(parts, out, titles, level=9):
    """Join single-sheet PDFs in the given order, one bookmark per file.

    Page content is copied, not re-interpreted. Identical fonts and images are
    stored once. Returns {'pages', 'bytes', 'layers'}; raises when the result is
    not complete (the parts are never touched)."""
    pypdf = _pypdf()
    writer = pypdf.PdfWriter()
    readers = []
    expected = links = layers = 0
    versions = []
    for path, title in zip(parts, titles):
        reader = _reader(path)
        first = len(writer.pages)
        writer.append(reader, import_outline=False)
        writer.add_outline_item(title, first)
        readers.append(reader)
        expected += len(reader.pages)
        layers += len(_layers(reader))
        links += sum(len(_annotations(p)) for p in reader.pages)
        versions.append(reader.pdf_header)
    _carry_layers(writer, readers)
    if versions:
        writer.pdf_header = max(versions)
    recompress(writer, level)
    dedup_streams(writer)
    writer.compress_identical_objects(remove_duplicates=False, remove_unreferenced=True)
    _write(writer, out)

    check = _reader(out)
    problems = []
    if len(check.pages) != expected:
        problems.append('{} of {} pages'.format(len(check.pages), expected))
    if len(_layers(check)) != layers:
        problems.append('{} of {} layers'.format(len(_layers(check)), layers))
    if sum(len(_annotations(p)) for p in check.pages) != links:
        problems.append('links were lost')
    index = 0
    for reader in readers:
        for page in reader.pages:
            if not problems and _content(page) != _content(check.pages[index]):
                problems.append('page {} changed'.format(index + 1))
            index += 1
    if problems:
        os.remove(out)
        raise ValueError('the combined PDF is not complete: ' + ', '.join(problems))
    return {'pages': expected, 'bytes': os.path.getsize(out), 'layers': layers}


def compare(a, b, tol_pt=0.0):
    """What differs between two PDFs that must show the same thing ([] = nothing)."""
    one, two = _reader(a), _reader(b)
    if len(one.pages) != len(two.pages):
        return ['page count']
    diff = []
    if _layers(one) != _layers(two):
        diff.append('layers')
    for p, q in zip(one.pages, two.pages):
        for label, old, new in (
                ('page size', _box(p, 'mediabox'), _box(q, 'mediabox')),
                ('crop box', _box(p, 'cropbox'), _box(q, 'cropbox')),
                ('rotation', int(p.get('/Rotate') or 0), int(q.get('/Rotate') or 0)),
                ('links', _annotations(p), _annotations(q)),
                ('fonts', _fonts(p), _fonts(q))):
            if old != new and label not in diff:
                diff.append(label)
        old, new = _content(p), _content(q)
        if old != new and 'drawing' not in diff:
            try:
                same = fingerprint(old, tol_pt <= 0) == fingerprint(new, tol_pt <= 0)
            except ValueError:
                same = False
            if not same:
                diff.append('drawing')
    return diff


def optimise(src, dst, tol_pt=ROUND_DEFAULT_PT, level=9, rewrite=True, min_gain=MIN_GAIN):
    """Write a smaller, equivalent copy of `src` to `dst`.

    Returns {'before', 'after', 'kept', 'note', 'pages_rewritten'}. When the copy
    is not clearly smaller or not proven equivalent, `dst` does not exist and
    'kept' is 'original'. `src` is never written."""
    from pathlib import Path     # ipy-ok: CPython-only module
    pypdf = _pypdf()
    before = os.path.getsize(src)
    result = {'before': before, 'after': before, 'kept': 'original', 'note': '',
              'pages_rewritten': 0}

    def keep(note):
        if os.path.exists(dst):
            os.remove(dst)
        result['note'] = note
        return result

    writer = pypdf.PdfWriter(clone_from=Path(src))
    if rewrite:
        from pypdf.generic import NameObject, StreamObject
        for page in writer.pages:
            data = _content(page)
            if not data or len(data) > MAX_REWRITE_BYTES:
                continue
            try:
                fresh, stats = rewrite_content(data, tol_pt)
            except ValueError:
                continue                    # this page keeps Revit's stream
            if len(fresh) < len(data):
                stream = StreamObject()
                stream._data = fresh
                page[NameObject('/Contents')] = writer._add_object(stream)
                result['pages_rewritten'] += 1
    recompress(writer, level)
    dedup_streams(writer)
    writer.compress_identical_objects(remove_duplicates=False, remove_unreferenced=True)
    _write(writer, dst)
    after = os.path.getsize(dst)
    if after > before * (1.0 - min_gain):
        return keep('not smaller')
    diff = compare(src, dst, tol_pt if rewrite else 0.0)
    if diff:
        return keep('{} differs'.format(diff[0]))
    result.update(after=after, kept='optimised')
    return result


# ─── Requests (pdf_post_cli, pdf_post_runner) ─────────────────────────────────

def _replace(src, dst):
    os.replace(src, dst)         # ipy-ok: CPython-only module


def run_request(request):
    """One job from a plain dict; the result is a plain dict too (JSON on both ends).

    finish: verify `path`, then shrink it in place (`optimise` false: check only).
    merge:  join `parts` into `out`, then verify it.
    """
    op = request.get('op')
    if op == 'finish':
        path = request['path']
        status, problems = verify(path, request.get('pages', 1), request.get('size_mm'),
                                  request.get('has_viewports'))
        result = {'status': status, 'problems': problems, 'before': None, 'after': None,
                  'note': ''}
        if status == 'failed':
            return result
        result['before'] = result['after'] = os.path.getsize(path)
        if not request.get('optimise', True):
            return result
        tmp = path + '.t3opt'
        try:
            done = optimise(path, tmp, request.get('tol_pt', ROUND_DEFAULT_PT),
                            rewrite=request.get('rewrite', True))
            if done['kept'] == 'optimised':
                _replace(tmp, path)
                result['after'] = done['after']
            result['note'] = done['note']
        except Exception as ex:
            result['note'] = '{}'.format(ex) or type(ex).__name__
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)
        return result
    if op == 'merge':
        tmp = request['out'] + '.t3merge'
        try:
            done = merge(request['parts'], tmp, request['titles'])
            status, problems = verify(tmp, done['pages'])
            if status == 'failed':
                raise ValueError('; '.join(problems))
            _replace(tmp, request['out'])
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)
        done['status'] = status
        return done
    raise ValueError('unknown request: {}'.format(op))
