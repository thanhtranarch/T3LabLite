#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Services/batchout_snapshot.py: which file is copied, and that it is only read."""
import ast
import os
import unittest
from unittest import mock

from batchout_fakes import JobCase
from Services import batchout_snapshot as S


class Source(JobCase):
    def touch(self, *parts):
        path = os.path.join(self.tmp, *parts)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, 'wb') as f:
            f.write(b'rvt' * 1000)
        return path

    def test_file_model(self):
        path = self.touch('Nhà A.rvt')
        self.assertEqual(S.source_file({'path': path}), (path, ''))
        self.assertIn('never been saved', S.source_file({'path': ''})[1])
        self.assertIn('not found', S.source_file({'path': path + 'x'})[1])

    def test_cloud_model_comes_from_the_cache_and_never_from_a_guess(self):
        info = {'cloud': True, 'guid': 'ABC-1', 'path': 'Autodesk Docs://P/M.rvt'}
        root = os.path.join(self.tmp, 'cache')
        self.assertIn('not found', S.source_file(info, [root])[1])
        self.touch('cache', 'user', 'proj', 'LinkedModels', 'abc-1.rvt')
        self.assertIn('not found', S.source_file(info, [root])[1])
        path = self.touch('cache', 'user', 'proj', 'abc-1.rvt')
        self.assertEqual(S.source_file(info, [root]), (path, ''))
        self.touch('cache', 'other', 'proj', 'abc-1.rvt')
        self.assertIn('more than once', S.source_file(info, [root])[1])

    def test_copy(self):
        path, folder = self.touch('m.rvt'), self.make_job(1)
        self.assertEqual(S.copy(path, folder), 'snapshot/model.rvt')
        self.assertEqual(os.path.getsize(os.path.join(folder, 'snapshot', 'model.rvt')), 3000)
        with mock.patch.object(S, 'free_bytes', return_value=10):
            with self.assertRaisesRegex(EnvironmentError, 'free disk space'):
                S.copy(path, folder)

    def test_the_model_is_never_written(self):
        """The rule the owner asked for: no save, sync, transaction or relinquish."""
        banned = {'Save', 'SaveAs', 'SaveAsCloudModel', 'SynchronizeWithCentral',
                  'Transaction', 'TransactionGroup', 'RelinquishOwnership', 'ReloadLatest'}
        for module in ('batchout_snapshot', 'batchout_supervisor', 'batchout_remote'):
            with open(os.path.join(os.path.dirname(S.__file__), module + '.py'), encoding='utf-8') as f:
                used = {n.attr for n in ast.walk(ast.parse(f.read())) if isinstance(n, ast.Attribute)}
            self.assertEqual(used & banned, set(), module)


if __name__ == '__main__':
    unittest.main()
