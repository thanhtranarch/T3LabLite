#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""sync_from_dev.py on a small dev / Lite pair, and the shared-file check.

Run:  python lite_guard/test_sync_from_dev.py      Exit 0 = all pass.
"""
import contextlib
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import guard  # noqa: E402
import sync_from_dev as S  # noqa: E402

LIB = 'T3Lab.extension/lib/'
BODY = 'one\ntwo\nthree\nfour\nfive\nsix\nseven\n'


class Pair(unittest.TestCase):

    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmp, True)
        self.dev = os.path.join(self.tmp, 'dev')
        self.lite = os.path.join(self.tmp, 'lite')
        os.makedirs(self.dev)
        os.makedirs(self.lite)
        for name, value in (('ROOT', self.lite), ('STATE', os.path.join(self.lite, 'dev_sync.json'))):
            self.addCleanup(setattr, S, name, getattr(S, name))
            setattr(S, name, value)
        self.manifest = {'markers': [], 'tools': [], 'lite_only': ['lib/server.py']}
        for name, value in (('load_manifest', lambda: self.manifest), ('cmd_check', lambda staged: 0)):
            self.addCleanup(setattr, guard, name, getattr(guard, name))
            setattr(guard, name, value)
        self.git('init', '-q')
        self.commit({LIB + 'a.py': '# dev/test_a.py\n' + BODY, LIB + 'own.py': BODY,
                     LIB + 'server.py': BODY, LIB + 'devonly.py': BODY})
        self.put({'lib/a.py': '# lite_guard/test_a.py\r\n' + BODY.replace('\n', '\r\n'),
                  'lib/own.py': BODY.replace('seven', 'LITE'), 'lib/server.py': BODY.replace('one', 'LITE')})
        self.run_sync('--adopt')

    def git(self, *args):
        subprocess.run(['git', '-C', self.dev, '-c', 'user.name=t', '-c', 'user.email=t@t', '-c',
                        'core.autocrlf=false', '-c', 'commit.gpgsign=false'] + list(args),
                       check=True, stdout=subprocess.DEVNULL)

    def write(self, root, files):
        for path, text in files.items():
            full = os.path.join(root, path)
            os.makedirs(os.path.dirname(full), exist_ok=True)
            with io.open(full, 'w', encoding='utf-8', newline='') as fh:
                fh.write(text)

    def commit(self, files, drop=()):
        self.write(self.dev, files)
        for path in drop:
            os.remove(os.path.join(self.dev, path))
        self.git('add', '-A')
        self.git('commit', '-q', '-m', 'x')

    def put(self, files):
        self.write(self.lite, files)

    def get(self, path):
        raw = S._read(path)
        return None if raw is None else raw.decode('utf-8')

    def run_sync(self, *args):
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            S.main([self.dev] + list(args))
        return out.getvalue()

    def state(self):
        with io.open(S.STATE, encoding='utf-8') as fh:
            return json.load(fh)

    def errors(self):
        report = guard.Report()
        guard.check_dev(guard.WorkTree(self.lite), self.state(), self.manifest, report)
        return [msg for _check, msg in report.errors]


class SyncTests(Pair):

    def test_adopt_sorts_shared_and_own(self):
        state = self.state()
        self.assertEqual(list(state['shared']), ['lib/a.py'])       # CRLF and paths do not count
        self.assertEqual(list(state['own']), ['lib/own.py'])
        self.assertEqual(self.errors(), [])

    def test_dry_run_writes_nothing(self):
        self.commit({LIB + 'a.py': '# dev/test_a.py\nnew\n'})
        self.assertIn('UPDATE  lib/a.py', self.run_sync())
        self.assertNotIn('new', self.get('lib/a.py'))

    def test_shared_file_is_copied_with_lite_paths(self):
        self.commit({LIB + 'a.py': '# dev/test_a.py\nnew\n'})
        self.run_sync('--apply')
        self.assertEqual(self.get('lib/a.py'), '# lite_guard/test_a.py\nnew\n')
        self.assertEqual(self.errors(), [])
        self.assertIn('0 left', self.run_sync())

    def test_own_file_is_merged_and_keeps_its_lines(self):
        self.commit({LIB + 'own.py': BODY.replace('one', 'DEV')})
        self.run_sync('--apply')
        self.assertEqual(self.get('lib/own.py'), BODY.replace('one', 'DEV').replace('seven', 'LITE'))
        self.assertIn('lib/own.py', self.state()['own'])

    def test_conflict_marks_fail_the_guard(self):
        self.commit({LIB + 'own.py': BODY.replace('seven', 'DEV')})
        self.assertIn('1 conflict', self.run_sync('--apply'))
        self.assertIn('conflict marks', self.errors()[0])

    def test_new_and_port_wait_for_their_name(self):
        self.commit({LIB + 'n.py': 'n\n', LIB + 'server.py': BODY.replace('six', 'DEV')})
        out = self.run_sync('--apply')
        self.assertIn('NEW     lib/n.py', out)
        self.assertIn('PORT    lib/server.py', out)
        self.assertIsNone(self.get('lib/n.py'))
        old = self.state()['commit']
        self.run_sync('--apply', 'lib/n.py')
        self.assertEqual(self.get('lib/n.py'), 'n\n')
        self.assertEqual(self.state()['commit'], old)               # server.py still waits
        out = self.run_sync()
        self.assertNotIn('lib/n.py', out)
        self.run_sync('--apply', 'lib/server.py')
        self.assertEqual(self.get('lib/server.py'), BODY.replace('six', 'DEV').replace('one', 'LITE'))
        self.assertNotEqual(self.state()['commit'], old)

    def test_a_change_after_a_partial_sync_uses_the_right_base(self):
        self.commit({LIB + 'n.py': 'n\n', LIB + 'own.py': BODY.replace('one', 'DEV')})
        self.run_sync('--apply')                                    # n.py is left
        self.commit({LIB + 'own.py': BODY.replace('one', 'DEV2')})
        self.assertNotIn('conflict', self.run_sync('--apply'))
        self.assertEqual(self.get('lib/own.py'), BODY.replace('one', 'DEV2').replace('seven', 'LITE'))

    def test_skip_is_remembered(self):
        self.commit({LIB + 'n.py': 'n\n', LIB + 'a.py': 'x\n'})
        self.run_sync('--skip', 'lib/n.py', 'lib/a.py')
        self.assertIn('0 left', self.run_sync())
        self.assertEqual(self.state()['own']['lib/a.py'], 'dev change skipped')
        self.assertNotIn('lib/n.py', self.state()['own'])

    def test_deleted_in_dev_is_never_deleted_here(self):
        self.commit({}, drop=[LIB + 'a.py'])
        self.assertIn('GONE    lib/a.py', self.run_sync('--apply'))
        self.assertIsNotNone(self.get('lib/a.py'))
        self.run_sync('--skip', 'lib/a.py')
        self.assertIn('0 left', self.run_sync())

    def test_dev_only_file_stays_out(self):
        self.commit({LIB + 'devonly.py': 'x\n'})
        self.assertNotIn('devonly', self.run_sync('--apply'))
        self.assertIsNone(self.get('lib/devonly.py'))

    def test_lost_hook_blocks(self):
        self.manifest['markers'] = [{'file': 'lib/a.py', 'pattern': '^two$', 'why': 'tracking'}]
        self.commit({LIB + 'a.py': 'gone\n'})
        self.assertIn('BLOCKED lib/a.py  -- drops tracking', self.run_sync('--apply'))
        self.assertIn('two', self.get('lib/a.py'))

    def test_adopt_refuses_while_changes_wait(self):
        self.commit({LIB + 'a.py': 'x\n'})
        with self.assertRaises(SystemExit):
            self.run_sync('--adopt')


class GuardTests(Pair):

    def test_edit_in_lite_fails_until_declared(self):
        self.put({'lib/a.py': 'edited\n'})
        self.assertIn('was edited here', self.errors()[0])
        with contextlib.redirect_stdout(io.StringIO()):
            S.main(['--own', 'lib/a.py', 'why'])
        self.assertEqual(self.errors(), [])
        self.assertEqual(self.state()['own']['lib/a.py'], 'why')

    def test_deleted_shared_file_fails(self):
        os.remove(os.path.join(self.lite, 'lib', 'a.py'))
        self.assertIn('is gone', self.errors()[0])


class RepoTests(unittest.TestCase):

    def test_every_own_file_says_why(self):
        state = S.load_state()
        self.assertEqual([p for p, why in state['own'].items() if len(why) < 8 or 'not sorted' in why], [])
        self.assertEqual(set(state['own']) & set(state['shared']), set())

    def test_rewrites(self):
        state = {'raw': []}
        for dev, lite in (
                ("os.path.join(REPO, 'T3Lab.extension', 'lib')", "os.path.join(REPO, 'lib')"),
                ("ROOT / 'T3Lab.extension' / 'lib'", "ROOT / 'lib'"),
                ("EXT = os.path.join(REPO, 'T3Lab.extension')", 'EXT = REPO'),
                ("os.path.join(REPO, 'dev')", "os.path.join(REPO, 'lite_guard')"),
                ('docs/agents/cli.md dev/test_x.py', 'docs/cli.md lite_guard/test_x.py'),
                ('4 levels below T3Lab.extension/ (', '4 levels below T3Lab.extension/ (')):
            self.assertEqual(S.translate('x.py', dev.encode(), state).decode(), lite)
        self.assertEqual(S.to_lite('T3Lab.extension/T3Lab_Dev.tab/A.panel/x.py'), 'T3Lab.tab/A.panel/x.py')
        self.assertIsNone(S.to_lite('dev/audit_t3.py'))


if __name__ == '__main__':
    unittest.main()
