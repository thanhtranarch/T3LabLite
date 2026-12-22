#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Every name lib/ and the ribbon scripts take from a lib/ module exists there.

Catches a caller left behind when a helper moves: `from Snippets.x import gone` and
`x.gone(...)` (2026-12-22: Mana Group still called a helper that had moved). AST only.
Skipped: imports inside `try`, and an alias the file also binds to something else.
"""
import ast
import os
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXT = REPO
LIB = os.path.join(EXT, 'lib')


# core/tools/views.py: its transfer_view_templates is only registered with this module.
NOT_IN_LITE = {('Snippets', 'view_template_transfer')}


def python_files(root):
    for folder, dirs, files in os.walk(root):
        dirs[:] = [d for d in dirs if d not in ('__pycache__', '.git', 'lite_guard', 'tools',
                                                'scratch')]
        for name in files:
            if name.endswith('.py'):
                yield os.path.join(folder, name)


def module_file(dotted):
    """Path of a lib/ module, '' for a package folder without __init__, None if absent."""
    base = os.path.join(LIB, *dotted.split('.'))
    if os.path.isfile(base + '.py'):
        return base + '.py'
    if os.path.isdir(base):
        init = os.path.join(base, '__init__.py')
        return init if os.path.isfile(init) else ''
    return None


class Source(object):
    """Names a file binds. `star`: it star-imports, so the list is not complete."""

    def __init__(self, path):
        with open(path, encoding='utf-8-sig') as fh:
            self.tree = ast.parse(fh.read(), path)
        self.names, self.rebound, self.star = set(), set(), False
        for node in ast.walk(self.tree):
            if isinstance(node, (ast.FunctionDef, ast.ClassDef)):
                self.names.add(node.name)
                if isinstance(node, ast.FunctionDef):
                    self.rebound.update(a.arg for a in ast.walk(node.args)
                                        if isinstance(a, ast.arg))
            elif isinstance(node, (ast.Import, ast.ImportFrom)):
                for a in node.names:
                    self.star = self.star or a.name == '*'
                    self.names.add((a.asname or a.name).split('.')[0])
                    if isinstance(node, ast.Import):
                        self.rebound.add((a.asname or a.name).split('.')[0])
            elif isinstance(node, ast.Name) and isinstance(node.ctx, ast.Store):
                self.names.add(node.id)
                self.rebound.add(node.id)

    def has(self, name):
        return self.star or name in self.names or name.startswith('__')


def problems(path, sources):
    def source(p):
        if p not in sources:
            sources[p] = Source(p)
        return sources[p]

    here = source(path)
    guarded = set(id(n) for t in ast.walk(here.tree) if isinstance(t, ast.Try)
                  for stmt in t.body for n in ast.walk(stmt))
    aliases, found = {}, []
    for node in ast.walk(here.tree):
        if not isinstance(node, ast.ImportFrom) or not node.module or node.level:
            continue
        owner = module_file(node.module)
        if owner is None:
            continue
        for a in node.names:
            child = module_file(node.module + '.' + a.name)
            if child:
                aliases.setdefault(a.asname or a.name, set()).add(child)
            elif (child is None and a.name != '*' and id(node) not in guarded
                    and (node.module, a.name) not in NOT_IN_LITE
                    and not (owner and source(owner).has(a.name))):
                found.append((node.lineno, '%s.%s' % (node.module, a.name)))
    for node in ast.walk(here.tree):
        if (isinstance(node, ast.Attribute) and isinstance(node.value, ast.Name)
                and node.value.id in aliases and node.value.id not in here.rebound
                and not any(source(m).has(node.attr) for m in aliases[node.value.id])):
            found.append((node.lineno, '%s.%s' % (node.value.id, node.attr)))
    return found


class ModuleNames(unittest.TestCase):
    def test_every_name_taken_from_a_lib_module_exists(self):
        sources, bad = {}, []
        for path in python_files(EXT):
            rel = os.path.relpath(path, EXT)
            bad.extend('%s:%d %s' % (rel, line, name) for line, name in problems(path, sources))
        self.assertGreater(len(sources), 100)
        self.assertEqual(bad, [])


if __name__ == '__main__':
    unittest.main()
