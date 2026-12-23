#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Measure what BatchOut's PDF step does to real sheets (dev machine, Python 3.10+).

    pip install pypdfium2 numpy        (optional: render time and pixel difference)
    python lite_guard/bench_pdf_post.py D:\\pdfs --out D:\\out [--round 0.001] [--dpi 150] [--report r.md]
    python lite_guard/bench_pdf_post.py --compare revit.pdf other.pdf

The source PDFs are only read. Pass: no difference, no pixel changed, no slower render.
"""
import argparse
import glob
import os
import statistics
import sys
import time

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'lib')
sys.path.insert(0, LIB)
from Services import pdf_post  # noqa: E402

try:
    import numpy
    import pypdfium2
except ImportError:
    pypdfium2 = None


def render(path, dpi, runs=3):
    """(median seconds, [page arrays]) or (None, None) without pypdfium2."""
    if pypdfium2 is None:
        return None, None
    times = []
    for _ in range(runs):
        began = time.perf_counter()
        doc = pypdfium2.PdfDocument(path)
        pages = [doc[i].render(scale=dpi / 72.0).to_numpy().copy() for i in range(len(doc))]
        times.append(time.perf_counter() - began)
        doc.close()
    return statistics.median(times), pages


def pixels(one, two):
    """Largest difference of any pixel (0-255), None when not comparable."""
    if one is None or two is None:
        return None
    if [p.shape for p in one] != [p.shape for p in two]:
        return 255
    return max(int(numpy.abs(a.astype('int16') - b.astype('int16')).max()) for a, b in zip(one, two))


def row(name, src, dst, tol, dpi):
    before, after = os.path.getsize(src), os.path.getsize(dst)
    t0, p0 = render(src, dpi)
    t1, p1 = render(dst, dpi)
    diff = pdf_post.compare(src, dst, tol)
    return '| {} | {:,} | {:,} | {:.1f} % | {} | {} | {} |'.format(
        name, before, after, 100.0 * (before - after) / before,
        '-' if t0 is None else '{:.2f} -> {:.2f} s'.format(t0, t1),
        '-' if p0 is None else pixels(p0, p1), ', '.join(diff) or 'none')


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument('folder', nargs='?')
    ap.add_argument('--compare', nargs=2, metavar='PDF')
    ap.add_argument('--out')
    ap.add_argument('--round', type=float, default=pdf_post.ROUND_DEFAULT_PT)
    ap.add_argument('--dpi', type=int, default=150)
    ap.add_argument('--report')
    args = ap.parse_args(argv)
    head = ['| file | before | after | smaller | render | max pixel diff | differs |',
            '|---|---|---|---|---|---|---|']
    if args.compare:
        lines = head + [row(os.path.basename(args.compare[1]), args.compare[0], args.compare[1], 0.0,
                            args.dpi)]
    else:
        if not args.folder or not args.out:
            ap.error('a folder and --out are needed (or --compare a.pdf b.pdf)')
        os.makedirs(args.out, exist_ok=True)
        if os.path.realpath(args.out) == os.path.realpath(args.folder):
            ap.error('--out must be another folder: the source PDFs are only read')
        sources = sorted(glob.glob(os.path.join(args.folder, '*.pdf')))
        if not sources:
            ap.error('no PDF in {}'.format(args.folder))
        info = pdf_post.inspect(sources[0])
        lines = ['PDF {version} by {producer}; object streams: {object_streams}; content {content_bytes:,} B, '
                 'images {image_bytes:,} B, fonts {font_bytes:,} B'.format(**info), ''] + head
        for src in sources:
            name = os.path.basename(src)
            dst = os.path.join(args.out, name)
            began = time.perf_counter()
            done = pdf_post.optimise(src, dst, args.round)
            spent = time.perf_counter() - began
            if done['kept'] == 'original':
                lines.append('| {} | {:,} | kept ({}) | | | | |'.format(name, done['before'], done['note']))
            else:
                lines.append(row('{} ({:.1f} s)'.format(name, spent), src, dst, args.round, args.dpi))
        if len(sources) > 1:
            combined = os.path.join(args.out, '_combined.pdf')
            done = pdf_post.merge(sources, combined, [os.path.basename(s) for s in sources])
            lines += ['', 'Combined: {:,} B in one file, {:,} B as single files, {} pages, {} layers'.format(
                done['bytes'], sum(os.path.getsize(s) for s in sources), done['pages'], done['layers'])]
    text = '\n'.join(lines)
    print(text)
    if args.report:
        with open(args.report, 'w', encoding='utf-8') as f:
            f.write(text + '\n')
    return 0


if __name__ == '__main__':
    sys.exit(main())
