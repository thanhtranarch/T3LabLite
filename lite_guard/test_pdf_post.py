#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Services/pdf_post.py: check, shrink and combine PDFs without changing what they show."""
import os
import tempfile
import unittest

import pdf_samples
from Services import pdf_post as P


class Case(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = tmp.name

    def pdf(self, name='a.pdf', **kwargs):
        return pdf_samples.write(os.path.join(self.dir, name), **kwargs)


class Verify(Case):
    def raw(self, data):
        path = os.path.join(self.dir, 'raw.pdf')
        with open(path, 'wb') as f:
            f.write(data)
        return path

    def test_good_file(self):
        self.assertEqual(P.verify(self.pdf(), 1, (841, 594), True), ('ok', []))
        self.assertEqual(P.verify(self.pdf(), 1, (594, 841), True), ('ok', []))    # either way round

    def test_unusable_files_fail(self):
        self.assertEqual(P.verify(os.path.join(self.dir, 'no.pdf'))[0], 'failed')
        self.assertEqual(P.verify(self.raw(b''))[0], 'failed')
        self.assertEqual(P.verify(self.raw(b'<html>'))[0], 'failed')
        with open(self.pdf(), 'rb') as f:
            whole = f.read()
        self.assertEqual(P.verify(self.raw(whole[:len(whole) // 2])),
                         ('failed', ['the PDF is cut off']))
        self.assertEqual(P.verify(self.pdf(), pages=2)[0], 'failed')

    def test_empty_page(self):
        empty = self.pdf(data=b'q Q\n')
        self.assertEqual(P.verify(empty, 1, None, True), ('failed', ['page 1 is empty']))
        self.assertEqual(P.verify(empty, 1, None, False)[0], 'check')   # a blank sheet is legal
        form = self.pdf('form.pdf', data=b'q /X0 Do Q\n')          # all of it in one form
        self.assertEqual(P.verify(form, 1, None, True), ('ok', []))

    def test_wrong_size_and_thin_page_ask_for_a_look(self):
        self.assertEqual(P.verify(self.pdf(), 1, (297, 210), True)[0], 'check')
        thin = self.pdf(data=b'0 0 m 1 1 l S\n' * 30)
        self.assertEqual(P.verify(thin, 1, None, True)[0], 'check')


class Optimise(Case):
    def test_smaller_same_drawing_source_untouched(self):
        src, dst = self.pdf(layers=3, link='https://t3.test'), os.path.join(self.dir, 'b.pdf')
        with open(src, 'rb') as f:
            before = f.read()
        result = P.optimise(src, dst)
        self.assertEqual((result['kept'], result['pages_rewritten']), ('optimised', 1))
        self.assertLess(os.path.getsize(dst), len(before))
        self.assertEqual(P.compare(src, dst), [])
        a, b = P.inspect(src), P.inspect(dst)
        for key in ('pages', 'boxes_pt', 'rotate', 'links', 'fonts', 'layers', 'version'):
            self.assertEqual(a[key], b[key], key)
        with open(src, 'rb') as f:
            self.assertEqual(f.read(), before)

    def test_an_already_small_file_is_kept(self):
        first, second = os.path.join(self.dir, '1.pdf'), os.path.join(self.dir, '2.pdf')
        P.optimise(self.pdf(), first)
        result = P.optimise(first, second)
        self.assertEqual((result['kept'], result['note']), ('original', 'not smaller'))
        self.assertFalse(os.path.exists(second))

    def test_a_copy_that_draws_something_else_is_thrown_away(self):
        real = P.rewrite_content
        self.addCleanup(setattr, P, 'rewrite_content', real)
        P.rewrite_content = lambda data, tol=0: (b'0 0 m 1 1 l S\n', {})
        path = self.pdf()
        size = os.path.getsize(path)
        result = P.run_request({'op': 'finish', 'path': path, 'has_viewports': True})
        self.assertEqual((result['status'], result['note']), ('ok', 'drawing differs'))
        self.assertEqual(os.path.getsize(path), size)
        self.assertEqual(os.listdir(self.dir), ['a.pdf'])

    def test_compare_sees_each_kind_of_change(self):
        a = self.pdf('a.pdf', link='https://a')
        self.assertEqual(P.compare(a, self.pdf('b.pdf', link='https://b')), ['links'])
        self.assertIn('page size', P.compare(a, self.pdf('c.pdf', link='https://a', size=(100, 100))))
        self.assertEqual(P.compare(a, self.pdf('d.pdf', link='https://a', layers=1)), ['layers'])
        self.assertEqual(P.compare(a, self.pdf('e.pdf', pages=('A1', 'A2'))), ['page count'])


class Merge(Case):
    def test_everything_is_there_once(self):
        parts = [self.pdf('{}.pdf'.format(n), pages=(n,), layers=2, link='https://' + n)
                 for n in ('A1', 'A2', 'A3')]
        out = os.path.join(self.dir, 'all.pdf')
        done = P.merge(parts, out, ['A1 - Tầng 1', 'A2', 'A3'])
        self.assertEqual((done['pages'], done['layers']), (3, 6))
        reader = P._reader(out)
        self.assertEqual([o.title for o in reader.outline], ['A1 - Tầng 1', 'A2', 'A3'])
        self.assertEqual([reader.get_destination_page_number(o) for o in reader.outline], [0, 1, 2])
        for i, part in enumerate(parts):
            self.assertEqual(P._content(reader.pages[i]), P._content(P._reader(part).pages[0]))
        self.assertLess(done['bytes'], 0.7 * sum(os.path.getsize(p) for p in parts))  # one font

    def test_layers_that_are_off_stay_off(self):
        path = self.pdf(layers=2)
        from pypdf import PdfWriter
        from pypdf.generic import ArrayObject, NameObject
        w = PdfWriter(clone_from=path)
        config = w.root_object['/OCProperties']['/D']
        groups = w.root_object['/OCProperties']['/OCGs']
        config[NameObject('/OFF')] = ArrayObject([list.__getitem__(groups, 1)])
        w.write(path)
        out = os.path.join(self.dir, 'all.pdf')
        P.merge([path, self.pdf('b.pdf', layers=1)], out, ['a', 'b'])
        self.assertEqual(len(P._reader(out).root_object['/OCProperties']['/D']['/OFF']), 1)

    def test_a_broken_part_raises_and_leaves_nothing(self):
        bad = os.path.join(self.dir, 'bad.pdf')
        with open(bad, 'wb') as f:
            f.write(b'%PDF-1.7 nothing')
        out = os.path.join(self.dir, 'all.pdf')
        with self.assertRaises(Exception):
            P.run_request({'op': 'merge', 'parts': [self.pdf(), bad], 'titles': ['a', 'b'],
                           'out': out})
        self.assertEqual(sorted(os.listdir(self.dir)), ['a.pdf', 'bad.pdf'])


if __name__ == '__main__':
    unittest.main()
