#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Services/batchout_delivery.py: every failure still gives the user Revit's files."""
import os
import unittest
from unittest import mock

import pdf_samples
from batchout_fakes import write_cad
from batchout_fakes import JobCase
from Services import batchout_delivery as D
from Services import pdf_post


class Deliver(JobCase):
    def make(self, combined=None, **kwargs):
        self.work = os.path.join(self.tmp, 'work')
        os.makedirs(self.work, exist_ok=True)
        self.events = {}
        kwargs.setdefault('python', None)
        self.d = D.Delivery(self.out, self.work, combined=combined, **kwargs)
        return self.d

    def add(self, key, number, path=None):
        path = path or pdf_samples.write(os.path.join(self.work, '{:04d}.pdf'.format(key)), [number])
        self.d.add(key, path, number, number + ' - Plan', True)

    def finish(self, order):
        self.d.close(order)
        self.d.drain(lambda e: self.events.__setitem__(e['key'], e))
        return sorted(os.listdir(self.out))

    def test_singles(self):
        self.make()
        self.add(0, 'A1')
        self.add(1, 'A2')
        self.assertEqual(self.finish([0, 1]), ['A1.pdf', 'A2.pdf'])
        self.assertEqual(self.events[0]['status'], 'ok')
        self.assertLess(self.events[0]['after'], self.events[0]['before'])

    def test_combined_in_page_order_whatever_came_first(self):
        self.make('Set')
        self.add(1, 'A2')
        self.add(0, 'A1')
        self.assertEqual(self.finish([0, 1]), ['Set.pdf'])
        titles = [o.title for o in pdf_post._reader(self.d.combined_path).outline]
        self.assertEqual(titles, ['A1 - Plan', 'A2 - Plan'])
        self.assertEqual(self.events[1]['path'], self.d.combined_path)

    def test_missing_sheet_is_in_the_file_name(self):
        self.make('Set')
        self.add(0, 'A1')
        self.d.fail(1)
        self.assertEqual(self.finish([0, 1]), ['Set (INCOMPLETE).pdf'])

    def test_unreadable_sheet_does_not_spoil_the_set(self):
        self.make('Set')
        self.add(0, 'A1')
        bad = os.path.join(self.work, 'bad.pdf')
        with open(bad, 'wb') as f:
            f.write(b'%PDF-1.7 cut')
        self.add(1, 'A2', bad)
        self.assertEqual(self.finish([0, 1]), ['Set (INCOMPLETE).pdf'])
        self.assertEqual(self.events[1]['status'], 'failed')

    def test_failed_merge_leaves_singles(self):
        self.make('Set')
        self.add(0, 'A1')
        self.add(1, 'A2')
        with mock.patch.object(pdf_post, 'merge', side_effect=ValueError('boom')):
            self.assertEqual(self.finish([0, 1]), ['A1.pdf', 'A2.pdf'])
        self.assertIn('boom', self.d.combine_problem)
        self.assertIsNone(self.d.combined_path)

    def test_a_broken_optimiser_does_not_cost_the_file(self):
        self.make()
        self.add(0, 'A1')
        with mock.patch.object(pdf_post, 'run_request', side_effect=MemoryError('too big')):
            self.assertEqual(self.finish([0]), ['A1.pdf'])
        self.assertEqual(self.events[0]['status'], 'ok')
        self.assertIn('too big', self.events[0]['note'])

    def test_file_open_in_a_reader_gets_the_next_name(self):
        self.make()
        self.add(0, 'A1')
        real = D.replace_file
        def locked(tmp, target):
            if target.endswith('A1.pdf'):
                raise PermissionError('in use')
            real(tmp, target)
        with mock.patch.object(D, 'replace_file', side_effect=locked):
            self.assertEqual(self.finish([0]), ['A1 (2).pdf'])

    def test_an_existing_numbered_file_is_never_replaced(self):
        old = os.path.join(self.out, 'A1 (2).pdf')
        os.makedirs(self.out, exist_ok=True)
        with open(old, 'wb') as f:
            f.write(b'mine')
        self.make()
        self.add(0, 'A1')
        real = D.replace_file
        def locked(tmp, target):
            if target.endswith('A1.pdf'):
                raise PermissionError('in use')
            real(tmp, target)
        with mock.patch.object(D, 'replace_file', side_effect=locked):
            self.assertEqual(self.finish([0]), ['A1 (2).pdf', 'A1 (3).pdf'])
        with open(old, 'rb') as f:
            self.assertEqual(f.read(), b'mine')
        self.assertIn('A1 (3).pdf', self.events[0]['note'])

    def test_output_folder_that_takes_nothing(self):
        self.make()
        self.add(0, 'A1')
        with mock.patch.object(D.shutil, 'copyfile', side_effect=OSError('disk full')):
            self.assertEqual(self.finish([0]), [])
        self.assertEqual(self.events[0]['status'], 'failed')
        self.assertTrue(os.path.isfile(self.d.unplaced[0]))

    def test_other_formats_are_only_placed(self):
        self.make(ext='.dwg')
        path = os.path.join(self.work, '0000.dwg')
        with open(path, 'wb') as f:
            f.write(b'AC1032')
        self.add(0, 'A1', path)
        self.assertEqual(self.finish([0]), ['A1.dwg'])
        self.assertEqual(self.events[0]['status'], 'ok')

    def test_a_dwg_comes_with_its_xrefs(self):
        def cad(key):
            self.make(ext='.dwg')
            path = write_cad(os.path.join(self.work, str(key)), 'A1', 'dwg')
            self.add(key, 'A1', path)
            return self.finish([key])
        self.assertEqual(cad(0), ['A1-View-1.dwg', 'A1.dwg'])
        real = D.replace_file
        def locked(tmp, target):
            if 'View' in target:
                raise PermissionError('in use')
            real(tmp, target)
        with mock.patch.object(D, 'replace_file', side_effect=locked):
            cad(1)
        self.assertEqual(self.events[1]['status'], 'check')
        self.assertIn('A1-View-1.dwg', self.events[1]['problems'][0])
        self.assertEqual(len(self.d.unplaced), 1)

    def test_a_dwg_with_a_wrong_header_is_kept_and_named(self):
        self.make(ext='.dwg')
        folder = os.path.join(self.work, 'x')
        os.mkdir(folder)
        with open(os.path.join(folder, 'A1.dwg'), 'wb') as f:
            f.write(b'nothing')
        self.add(0, 'A1', os.path.join(folder, 'A1.dwg'))
        self.assertEqual(self.finish([0]), ['A1.dwg'])
        self.assertEqual(self.events[0]['status'], 'check')


if __name__ == '__main__':
    unittest.main()
