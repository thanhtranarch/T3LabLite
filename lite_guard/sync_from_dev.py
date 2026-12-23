#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Bring t3lab_dev changes into T3LabLite. One source: a shared file is edited
in dev only, and comes here through this script.

    python lite_guard/sync_from_dev.py DEV                 what dev changed since the last sync
    python lite_guard/sync_from_dev.py DEV --apply         bring it over
    python lite_guard/sync_from_dev.py DEV --apply PATH..  also NEW / PORT files (name them)
    python lite_guard/sync_from_dev.py DEV --skip PATH..   seen, not for Lite
    python lite_guard/sync_from_dev.py --own PATH "why"    Lite's copy differs from now on
    python lite_guard/sync_from_dev.py DEV --adopt         re-compare every file, rewrite the state

DEV is a git checkout of t3lab-revit-api; its committed HEAD is read, not its
unsaved edits. State: lite_guard/dev_sync.json (README.md, "One source").

Rows: UPDATE  shared file, copied          MERGE  Lite has its own lines, merged 3-way
      NEW     new in dev                   PORT   changed in dev, `lite_only` here
      GONE    deleted in dev, kept here    BLOCKED would lose a Lite hook, merge by hand
Nothing is ever deleted here. Rows left over come back in the next run.
"""
import argparse
import hashlib
import io
import json
import os
import re
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import guard  # noqa: E402

ROOT = guard.ROOT
STATE = guard.DEV_STATE
EXT = 'T3Lab.extension/'
TABS = ('T3Lab_Dev.tab/', guard.TAB_DIR + '/')
TESTS = 'lite_guard/test_'
ROOT_FILES = ('LICENSE', 'INSTALL.md', 'DESIGN.md', '.gitignore', 'AGENTS.md', 'CLAUDE.md', 'README.md')

# dev text -> Lite text, in this order. Only what follows from the folder layout.
REWRITES = [
    (re.compile(r'''(['"])T3Lab\.extension\1(, *| / )'''), ''),
    (re.compile(r'''os\.path\.join\((REPO|ROOT), (['"])T3Lab\.extension\2\)'''), r'\1'),
    (re.compile(r'''(REPO|ROOT), (['"])dev\2'''), r'\1, \2lite_guard\2'),
    (re.compile(re.escape("split('.extension')[0] + '.extension'")),
     "split('.tab' + os.sep)[0].rsplit(os.sep, 1)[0]"),
    (re.compile('# T3LabLite shares this'), '# T3Lab shares this'),
    (re.compile(r'dev/plan/batchout-pdf-v2-design\.md'), 'docs/batchout-pdf.md'),
    (re.compile(r'docs/sheet-export\.md'), 'docs/ai-tools.md'),
    (re.compile('docs/agents/'), 'docs/'),
    (re.compile('dev/test_'), 'lite_guard/test_'),
    (re.compile(r'T3Lab\.extension/(?=[\w*])'), ''),
    (re.compile(r'T3Lab_Dev\.tab'), 'T3Lab.tab'),
]


# ── paths and text ───────────────────────────────────────────────────────────

def to_lite(path):
    """Dev repo path -> Lite path, or None for files Lite never carries."""
    if path.startswith(EXT):
        path = path[len(EXT):]
        return TABS[1] + path[len(TABS[0]):] if path.startswith(TABS[0]) else path
    if path.startswith('dev/test_') or path == 'dev/tabdir.py':
        return 'lite_guard/' + path[4:]
    if path.startswith('docs/agents/'):
        return 'docs/' + path[12:]
    if path.startswith(('docs/', 'scripts/', 'skills/', 'tools/', 'api/')) or path in ROOT_FILES:
        return path
    return None


def _binary(raw):
    return b'\0' in raw[:8192]


def translate(path, raw, state):
    """The dev file as Lite should have it (LF line ends)."""
    if raw is None or _binary(raw):
        return raw
    raw = raw.replace(b'\r\n', b'\n')
    if path in state['raw']:
        return raw
    text = raw.decode('utf-8', 'surrogateescape')
    for rx, new in REWRITES:
        text = rx.sub(new, text)
    return text.encode('utf-8', 'surrogateescape')


def _lf(raw):
    return raw if raw is None or _binary(raw) else raw.replace(b'\r\n', b'\n')


def _read(path):
    try:
        with io.open(os.path.join(ROOT, path), 'rb') as fh:
            return _lf(fh.read())
    except (IOError, OSError):
        return None


def _write(path, raw):
    full = os.path.join(ROOT, path)
    if not os.path.isdir(os.path.dirname(full)):
        os.makedirs(os.path.dirname(full))
    with io.open(full, 'wb') as fh:
        fh.write(raw)


# ── the dev checkout ─────────────────────────────────────────────────────────

class Dev(object):

    def __init__(self, folder, ref='HEAD'):
        self.folder = folder
        self.head = self.git('rev-parse', ref + '^{commit}').decode().strip()

    def git(self, *args, **kw):
        proc = subprocess.run(['git', '-C', self.folder] + list(args), stdout=subprocess.PIPE,
                              stderr=subprocess.PIPE, **kw)
        if proc.returncode:
            raise SystemExit('sync_from_dev: git {}: {}'.format(
                args[0], proc.stderr.decode('utf-8', 'replace').strip()))
        return proc.stdout

    def need(self, sha):
        if subprocess.run(['git', '-C', self.folder, 'cat-file', '-e', sha + '^{commit}'],
                          stderr=subprocess.DEVNULL).returncode:
            raise SystemExit('sync_from_dev: {} does not have commit {} -- run `git fetch origin main` '
                             '(or `git fetch --unshallow`) there'.format(self.folder, sha[:12]))

    def files(self, sha):
        """{Lite path: dev path} at a commit."""
        names = self.git('ls-tree', '-r', '-z', '--name-only', sha).decode('utf-8').split('\0')
        return dict((to_lite(n), n) for n in names if n and to_lite(n))

    def changed(self, old):
        """{Lite path: dev path} touched between `old` and the commit read."""
        names = self.git('diff', '--name-only', '--no-renames', '-z', old, self.head).decode('utf-8')
        return dict((to_lite(n), n) for n in names.split('\0') if n and to_lite(n))

    def read(self, sha, name):
        proc = subprocess.run(['git', '-C', self.folder, 'show', sha + ':' + name],
                              stdout=subprocess.PIPE, stderr=subprocess.DEVNULL)
        return None if proc.returncode else proc.stdout


# ── state ────────────────────────────────────────────────────────────────────

def load_state():
    with io.open(STATE, encoding='utf-8') as fh:
        return json.load(fh)


def save_state(state):
    with io.open(STATE, 'w', encoding='utf-8', newline='\n') as fh:
        fh.write(json.dumps(state, indent=1, ensure_ascii=False, sort_keys=True) + '\n')


def lite_only(path, manifest):
    if path.startswith(TESTS):          # tests travel with the code they test
        return False
    return any(path == lo or path.startswith(lo.rstrip('/') + '/')
               for lo in manifest.get('lite_only', []))


# ── plan ─────────────────────────────────────────────────────────────────────

def block_reasons(path, lite_raw, new_raw, manifest):
    """Why writing `new_raw` over the Lite file would lose something."""
    reasons = []
    old, new = guard._text(lite_raw), guard._text(new_raw)
    for marker in manifest.get('markers', []):
        if marker['file'] == path and guard.marker_ok(marker, old) and not guard.marker_ok(marker, new):
            reasons.append('drops ' + marker['why'])
    folder, name = path.rsplit('/', 1) if '/' in path else ('', path)
    if (name == 'script.py' and folder.endswith(guard.SCRIPT_EXTS) and
            guard.RIBBON_TRACKING_RE.search(old or '') and
            not guard.RIBBON_TRACKING_RE.search(new or '')):
        reasons.append('drops ribbon click tracking (no init_cpython_paths() call)')
    if name == 'bundle.yaml' and folder.endswith(guard.CONTAINER_EXTS):
        have = guard.read_layout(new) or []
        dropped = [n for n in guard.read_layout(old) or [] if n not in have]
        if dropped:
            reasons.append('drops from the ribbon layout: ' + ', '.join(dropped))
    return reasons


def merge3(mine, base, theirs):
    """(merged bytes, number of conflicts) from `git merge-file`."""
    names = []
    try:
        for raw in (mine, base, theirs):
            fd, name = tempfile.mkstemp(prefix='t3sync_')
            names.append(name)
            with os.fdopen(fd, 'wb') as fh:
                fh.write(raw)
        proc = subprocess.run(['git', 'merge-file', '-p', '-L', 'T3LabLite', '-L', 'last sync',
                               '-L', 't3lab_dev'] + names, stdout=subprocess.PIPE)
        if proc.returncode < 0 or proc.returncode > 127:
            raise SystemExit('sync_from_dev: git merge-file failed')
        return proc.stdout, proc.returncode
    finally:
        for name in names:
            os.remove(name)


def plan(dev, state, manifest):
    """[(kind, path, new bytes or None, note)]; quiet = paths already right."""
    dev.need(state['commit'])
    changed, base = {}, {}
    for path, name in dev.changed(state['commit']).items():
        changed[path], base[path] = name, state['commit']
    for path, sha in state['ahead'].items():
        if path not in changed:
            continue
        dev.need(sha)
        base[path] = sha
        if dev.read(sha, changed[path]) == dev.read(dev.head, changed[path]):
            del changed[path]

    rows, quiet = [], []
    for path in sorted(changed):
        name = changed[path]
        old = translate(path, dev.read(base[path], name), state)
        new = translate(path, dev.read(dev.head, name), state)
        mine = _read(path)
        if mine == new or (mine is None and new is None):
            quiet.append(path)
        elif new is None:
            rows.append(('GONE', path, None, 'deleted in dev, still in Lite'))
        elif mine is None:
            if old is None:
                rows.append(('NEW', path, new, ''))
            else:
                quiet.append(path)      # dev-only file, never came to Lite
        else:
            port = lite_only(path, manifest)
            if mine == old:
                kind, out, note = 'UPDATE', new, ''
            elif _binary(new) or _binary(mine):
                rows.append(('PORT', path, None, 'binary and different: make it again for Lite'))
                continue
            else:
                out, clashes = merge3(mine, old or b'', new)
                kind = 'MERGE'
                note = '{} conflict(s) to settle by hand'.format(clashes) if clashes else ''
            why = block_reasons(path, mine, out, manifest)
            if why:
                rows.append(('BLOCKED', path, None, '; '.join(why)))
            else:
                rows.append(('PORT' if port else kind, path, out,
                             note or ('lite_only: name it to merge it' if port else '')))
    return rows, quiet


def settle(state, dev, path):
    state['ahead'][path] = dev.head


def record(state, dev, path):
    """Shared when Lite now equals dev, otherwise keep / add it under `own`."""
    names = dict((v, k) for k, v in dev.files(dev.head).items())
    source = next((n for n, p in names.items() if p == path), None)
    want = translate(path, dev.read(dev.head, source), state) if source else None
    mine = _read(path)
    if mine is not None and mine == want:
        state['own'].pop(path, None)
        state['shared'][path] = guard.dev_hash(mine)
    else:
        state['shared'].pop(path, None)


def _named(path, paths):
    return any(path == p or path.startswith(p.rstrip('/') + '/') for p in paths)


def run(dev, paths, do_apply, skip):
    state, manifest = load_state(), guard.load_manifest()
    rows, quiet = plan(dev, state, manifest)
    unknown = [p for p in paths if not any(_named(r[1], [p]) for r in rows)]
    if unknown:
        raise SystemExit('sync_from_dev: nothing to do for ' + ', '.join(unknown))
    left = done = clashes = 0
    print('sync_from_dev: dev {} -> {}'.format(state['commit'][:9], dev.head[:9]))
    for kind, path, out, note in rows:
        named = _named(path, paths)
        act = do_apply and out is not None and (
            named if kind in ('NEW', 'PORT') else (named or not paths))
        if skip and named:
            settle(state, dev, path)
            if kind != 'NEW' and path not in state['own'] and not lite_only(path, manifest):
                state['own'][path] = 'dev change skipped'
                state['shared'].pop(path, None)
            mark = 'skipped'
        elif act:
            _write(path, out)
            settle(state, dev, path)
            if not lite_only(path, manifest):
                record(state, dev, path)
                if path not in state['shared']:
                    state['own'].setdefault(path, 'merged, Lite keeps its own lines')
            clashes += 'conflict' in note
            done += 1
            mark = 'written'
        else:
            left += 1
            mark = ''
        print('  {:<8}{}{}{}'.format(kind, path, '  -- ' + note if note else '',
                                     '  [' + mark + ']' if mark else ''))
    if do_apply or skip:
        for path in quiet:
            settle(state, dev, path)
        if not left:
            state['commit'], state['ahead'] = dev.head, {}
        save_state(state)
    print('sync_from_dev: {} written, {} left{}'.format(
        done, left, '' if do_apply or skip else ' (nothing written: add --apply)'))
    if clashes:
        print('  Settle the <<<<<<< marks in {} file(s) before you commit.'.format(clashes))
    if done:
        print()
        return guard.cmd_check(staged=False)
    return 0


def own(path, why):
    state = load_state()
    path = path.replace('\\', '/')
    if path not in state['shared'] and path not in state['own']:
        raise SystemExit('sync_from_dev: {} does not come from dev'.format(path))
    state['shared'].pop(path, None)
    state['own'][path] = why
    save_state(state)
    print('sync_from_dev: {} is Lite\'s own copy now; dev changes will be merged into it'.format(path))
    return 0


def adopt(dev):
    """Compare every file again. Keeps the reasons under `own`."""
    manifest, old = guard.load_manifest(), {'own': {}}
    if os.path.exists(STATE):
        old = load_state()
        waiting = plan(dev, old, manifest)[0]
        if waiting:         # adopting now would mark them as synced
            raise SystemExit('sync_from_dev: {} dev change(s) not brought over yet, e.g. {}. '
                             'Use --apply or --skip first'.format(len(waiting), waiting[0][1]))
    state = {'commit': dev.head, 'ahead': {}, 'raw': [], 'shared': {}, 'own': {}}
    for path, name in sorted(dev.files(dev.head).items()):
        mine = _read(path)
        if mine is None or lite_only(path, manifest):
            continue
        plain = _lf(dev.read(dev.head, name))
        same = translate(path, plain, state) == mine
        if not same and plain == mine:
            state['raw'].append(path)
            same = True
        if same:
            state['shared'][path] = guard.dev_hash(mine)
        else:
            state['own'][path] = old['own'].get(path, 'not sorted yet')
    save_state(state)
    print('sync_from_dev: {} shared ({} without path rewrites), {} own'.format(
        len(state['shared']), len(state['raw']), len(state['own'])))
    return 0


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(errors='replace')
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('dev_dir', nargs='?', help='git checkout of t3lab-revit-api')
    parser.add_argument('paths', nargs='*', help='Lite paths, files or folders')
    parser.add_argument('--ref', default='HEAD', help='dev commit or branch to read (default HEAD)')
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--apply', action='store_true')
    mode.add_argument('--skip', action='store_true')
    mode.add_argument('--adopt', action='store_true')
    mode.add_argument('--own', nargs=2, metavar=('PATH', 'WHY'))
    args = parser.parse_args(argv)
    if args.own:
        return own(*args.own)
    if not args.dev_dir:
        parser.error('dev_dir is needed')
    dev = Dev(args.dev_dir, args.ref)
    if args.adopt:
        return adopt(dev)
    if args.skip and not args.paths:
        parser.error('--skip needs the paths')
    return run(dev, [p.replace('\\', '/') for p in args.paths], args.apply, args.skip)


if __name__ == '__main__':
    sys.exit(main())
