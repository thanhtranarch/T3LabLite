# -*- coding: utf-8 -*-
"""Pinned calls on an open, inactive document (server._BACKGROUND_DOC_TOOLS).

Proves by AST that every listed tool's branch in _execute_tool_in_context
(and every T3LabAIServer method or module function it calls) never reads the
UI side: uidoc, uiapp, the active view, the selection or pyRevit's globals,
which would silently mean the ACTIVE document. Also checks turbo-per-document
follows the pinned document. Runs on Linux, no Revit.
"""
from __future__ import print_function

import ast
import os
import sys
import types

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SERVER = os.path.join(REPO, 'lib', 'core', 'server.py')
sys.path.insert(0, os.path.join(REPO, 'lib'))

UI_NAMES = {'uidoc', 'uiapp', 'revit', 'HOST_APP', '__revit__', '_cached_uiapp'}
UI_ATTRS = {'ActiveView', 'ActiveGraphicalView', 'Selection', 'ActiveUIDocument',
            'ShowElements', 'RefreshActiveView', 'PostCommand', '_cached_uiapp',
            '_show_elements_smart'}
NOT_FOLLOWED = {'_execute_tool_in_context'}

FAILED = []


def check(name, ok, detail=''):
    print('  {}  {}{}'.format('ok  ' if ok else 'FAIL', name,
                              '' if ok else '  ' + str(detail)))
    if not ok:
        FAILED.append(name)


with open(SERVER, encoding='utf-8') as f:
    TREE = ast.parse(f.read())
CLS = next(n for n in TREE.body if isinstance(n, ast.ClassDef) and n.name == 'T3LabAIServer')
METHODS = dict((n.name, n) for n in CLS.body if isinstance(n, ast.FunctionDef))
FUNCS = dict((n.name, n) for n in TREE.body if isinstance(n, ast.FunctionDef))


def _class_set(name):
    node = next(n for n in CLS.body if isinstance(n, ast.Assign)
                and any(getattr(t, 'id', None) == name for t in n.targets))
    value = node.value
    while isinstance(value, ast.BinOp):          # `frozenset([...]) | tool_specs...`
        value = value.left
    return set(ast.literal_eval(value.args[0]))


def _ui_refs(node, seen):
    found = set()
    for n in ast.walk(node):
        if isinstance(n, ast.Name) and n.id in UI_NAMES:
            found.add(n.id)
        elif isinstance(n, ast.Attribute):
            if n.attr in UI_ATTRS:
                found.add(n.attr)
            if (isinstance(n.value, ast.Name) and n.value.id == 'self'
                    and n.attr in METHODS and n.attr not in seen | NOT_FOLLOWED):
                seen.add(n.attr)
                found |= {'{}>{}'.format(n.attr, r) for r in _ui_refs(METHODS[n.attr], seen)}
        elif (isinstance(n, ast.Call) and isinstance(n.func, ast.Name)
              and n.func.id in FUNCS and n.func.id not in seen):
            seen.add(n.func.id)
            found |= {'{}>{}'.format(n.func.id, r) for r in _ui_refs(FUNCS[n.func.id], seen)}
    return found


def _branches():
    """{tool: [body stmts]} from the if/elif chain on tool_name."""
    out = {}
    for stmt in METHODS['_execute_tool_in_context'].body:
        node = stmt
        while isinstance(node, ast.If):
            test = node.test
            if any(isinstance(n, ast.Name) and n.id == 'tool_name' for n in ast.walk(test)):
                for c in ast.walk(test):
                    if isinstance(c, ast.Constant) and isinstance(c.value, str):
                        out.setdefault(c.value, node.body)
            node = (node.orelse[0] if len(node.orelse) == 1
                    and isinstance(node.orelse[0], ast.If) else None)
    return out


def _spec_tools_need_only_doc():
    """Spec tools with background_doc=True: their domain module and every lib
    module it imports name nothing that reaches the active view / UI."""
    import importlib
    import inspect
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__))))
    import audit_ipy_compat
    from core import tool_specs
    import core.server as S
    for name in sorted(tool_specs.names(background_doc=True)):
        spec = tool_specs.get(name)
        module = importlib.import_module('core.tools.' + spec.domain)
        run_src = inspect.getsource(spec.run)
        sources = [run_src]
        deps = set()
        for node in ast.walk(ast.parse(run_src.strip() if run_src.startswith(' ') else run_src)):
            if isinstance(node, ast.ImportFrom) and node.module:
                for a in node.names:
                    deps.add(audit_ipy_compat._resolve('{}.{}'.format(node.module, a.name))
                             or audit_ipy_compat._resolve(node.module))
            elif isinstance(node, ast.Import):
                deps.update(audit_ipy_compat._resolve(a.name) for a in node.names)
        for dep in sorted(d for d in deps if d and not d.startswith('core/')):
            sources.append(open(os.path.join(audit_ipy_compat.LIB, dep), encoding='utf-8').read())
        refs = sorted(set(r for src in sources for r in S.T3LabAIServer._ui_code_refs(src)
                          if r not in ('import pyrevit', 'from pyrevit')))
        check('spec {} (+ imports) reads only doc'.format(name), not refs, refs)
        check('spec {} is in _BACKGROUND_DOC_TOOLS'.format(name),
              name in S.T3LabAIServer._BACKGROUND_DOC_TOOLS and module is not None)


def test_branches_need_only_doc():
    print('[server: _BACKGROUND_DOC_TOOLS branches read only doc]')
    tools = _class_set('_BACKGROUND_DOC_TOOLS')
    branches = _branches()
    check('every listed tool has a branch', tools <= set(branches),
          sorted(tools - set(branches)))
    _spec_tools_need_only_doc()
    for tool in sorted(tools & set(branches)):
        refs = set()
        for stmt in branches[tool]:
            refs |= _ui_refs(stmt, set())
        check(tool, not refs, sorted(refs))
    check('no doc-less tool listed', not tools & _class_set('_DOCLESS_TOOLS'))
    check('send_code_to_revit is not in the AST-proved list', 'send_code_to_revit' not in tools)
    code_tools = _class_set('_BACKGROUND_CODE_TOOLS')
    body = ast.get_source_segment(open(SERVER, encoding='utf-8').read(),
                                  METHODS['_execute_tool_in_context'])
    branch = body[body.index("elif tool_name == 'send_code_to_revit':"):]
    check('send_code checks the code for UI names before exec',
          code_tools == {'send_code_to_revit'}
          and branch.index('_ui_code_refs(') < branch.index('exec('))


class _Doc(object):
    def __init__(self, title, app):
        self.Title, self.PathName, self.IsLinked = title, 'C:/P/{}.rvt'.format(title), False
        self.Application = app


def test_turbo_follows_pin():
    print('[server: turbo per document follows the pinned document]')
    import core.server as S
    app = types.SimpleNamespace(Documents=[])
    active, other = _Doc('TRS-0080', app), _Doc('PRJ-A', app)
    app.Documents = [active, other]
    uiapp = types.SimpleNamespace(Application=app,
                                  ActiveUIDocument=types.SimpleNamespace(Document=active))
    seen = []
    fake = types.ModuleType('core.turbo')
    fake.doc_enabled = lambda title, agent: seen.append(title) or title == 'PRJ-A'
    real = sys.modules.get('core.turbo')
    sys.modules['core.turbo'] = fake
    import core
    real_attr = getattr(core, 'turbo', None)
    core.turbo = fake
    try:
        check('pinned turbo document -> turbo', S._doc_turbo(uiapp, 'claude', 'PRJ-A') is True,
              seen)
        check('no pin -> active document decides',
              S._doc_turbo(uiapp, 'claude') is False and seen[-1] == 'TRS-0080', seen)
        check('pin naming no open document -> active decides',
              S._doc_turbo(uiapp, 'claude', 'nothing-open') is False and seen[-1] == 'TRS-0080', seen)
    finally:
        if real is None:
            sys.modules.pop('core.turbo', None)
        else:
            sys.modules['core.turbo'] = real
        if real_attr is None:
            del core.turbo
        else:
            core.turbo = real_attr


def test_pin_state_before_consent():
    print('[server: a pinned call is settled before anyone is asked]')
    import core.server as S
    app = types.SimpleNamespace(Documents=[])
    active, other = _Doc('TRS-0080', app), _Doc('PRJ-A', app)
    app.Documents = [active, other]
    uiapp = types.SimpleNamespace(Application=app,
                                  ActiveUIDocument=types.SimpleNamespace(Document=active))
    srv = object.__new__(S.T3LabAIServer)
    srv._port = 48884

    def state(tool, pin):
        return srv._pin_state(uiapp, S._ToolTask(tool, {}, expect_document=pin))

    check('no pin: nothing to check', state('delete_element', None) == (None, None, False))
    check('pin = the active model', state('delete_element', 'TRS-0080') == (None, 'TRS-0080', False))
    check('doc-only tool: background model', state('delete_element', 'PRJ-A') == (None, 'PRJ-A', True))
    refusal, _title, background = state('revit_get_active_view', 'PRJ-A')
    check('view tool on a background model: refused',
          refusal['reason'] == 'not_active' and refusal['nothing_ran'] and not background, refusal)
    check('closed model: refused', state('delete_element', 'XYZ')[0]['reason'] == 'not_open')
    check('switch_active_document is never refused',
          state('switch_active_document', 'PRJ-A') == (None, None, False))
    def batch(*names):
        return srv._pin_state(uiapp, S._ToolTask(
            'run_batch', {'steps': [{'name': n} for n in names]}, expect_document='PRJ-A'))

    check('run_batch: every step doc-only -> background model',
          batch('create_level', 'set_parameter') == (None, 'PRJ-A', True))
    refusal, _title, _background = batch('create_level', 'create_view')
    check('run_batch: a step that needs the view refuses all, by name',
          refusal['nothing_ran'] and refusal['steps_needing_active_document'] == ['create_view'],
          refusal)
    ran = []
    srv._batch_problem = lambda a: None
    srv._execute_tool_in_context = lambda name, a, uiapp=None, _target=None: \
        ran.append((name, _target)) or {'success': True}
    saved = dict((n, sys.modules.get(n)) for n in ('Autodesk', 'Autodesk.Revit', 'Autodesk.Revit.DB'))
    for n in saved:
        sys.modules[n] = types.ModuleType(n)
    group = types.SimpleNamespace(Start=lambda: None, Assimilate=lambda: None)
    opened = []
    sys.modules['Autodesk.Revit.DB'].TransactionGroup = lambda d, n: opened.append(d) or group
    try:
        srv._run_batch(other, {'steps': [{'name': 'create_level'}]}, uiapp, None)
    finally:
        for n, mod in saved.items():
            if mod is None:
                sys.modules.pop(n, None)
            else:
                sys.modules[n] = mod
    check('run_batch: undo group and steps on the pinned model, not the active one',
          opened == [other] and ran == [('create_level', (other, None))], (opened, ran))
    del srv._batch_problem, srv._execute_tool_in_context

    main, content, expanded = S._confirm_for_model(('Delete 3?', 'An AI app ...', 'x'), 'PRJ-A')
    check('the question names the model', main == 'Delete 3?' and expanded == 'x'
          and content.startswith('Model: PRJ-A\n'), content)

    srv._background_target = other
    result = {'background_document': True, 'document': 'PRJ-A'}
    check('read-back uses the pinned model', srv._verify_doc(uiapp, result) is other)
    check('... and by title once', srv._verify_doc(uiapp, result) is other)


def test_send_code_on_background_doc():
    print('[server: send_code on an inactive pinned document]')
    import core.server as S
    app = types.SimpleNamespace(Documents=[], VersionNumber='2025')
    active, other = _Doc('TRS-0080', app), _Doc('PRJ-A', app)
    app.Documents = [active, other]
    for d in (active, other):
        d.Application = app
    saved = dict((n, sys.modules.get(n)) for n in
                 ('Autodesk', 'Autodesk.Revit', 'Autodesk.Revit.DB', 'pyrevit'))
    for n in saved:
        sys.modules[n] = types.ModuleType(n)
    db = sys.modules['Autodesk.Revit.DB']
    for attr in ('FilteredElementCollector', 'ViewSheet', 'BuiltInCategory', 'Level',
                 'ElementId', 'Transaction', 'ElementLevelFilter'):
        setattr(db, attr, object)
    sys.modules['pyrevit'].revit = types.SimpleNamespace(doc=active, uidoc=object())
    srv = object.__new__(S.T3LabAIServer)
    srv._port, srv._teaching_enabled = 48884, False
    try:
        r = srv._execute_tool_in_context('send_code_to_revit',
                                         {'code': 'result = doc.Title'}, expect_document='PRJ-A')
        check('doc-only code runs on the pinned document',
              r.get('result') == 'PRJ-A' and r.get('background_document') is True, r)
        r = srv._execute_tool_in_context('send_code_to_revit',
                                         {'code': 'ids = uidoc.Selection.GetElementIds()'},
                                         expect_document='PRJ-A')
        check('code using uidoc refused before it ran',
              r.get('error_code') == 'needs_active_document' and r.get('nothing_ran'), r)
        r = srv._execute_tool_in_context('send_code_to_revit',
                                         {'code': 'from pyrevit import revit\nresult = revit.doc.Title'},
                                         expect_document='PRJ-A')
        check('code using pyrevit globals refused', r.get('error_code') == 'needs_active_document', r)
        r = srv._execute_tool_in_context('send_code_to_revit',
                                         {'code': 'result = uidoc is not None'},
                                         expect_document='TRS-0080')
        check('active pinned document: unchanged, uidoc available', r.get('result') == 'True', r)
    finally:
        for n, mod in saved.items():
            if mod is None:
                sys.modules.pop(n, None)
            else:
                sys.modules[n] = mod


def test_no_local_shadow_of_helpers():
    print('[server: module helpers are not re-bound inside the tool dispatcher]')
    import symtable
    st = symtable.symtable(open(SERVER, encoding='utf-8').read(), 'server.py', 'exec')
    cls = [c for c in st.get_children() if c.get_name() == 'T3LabAIServer'][0]
    fn = [c for c in cls.get_children() if c.get_name() == '_execute_tool_in_context'][0]
    # A local import or assignment anywhere in the function makes the name local
    # everywhere in it: send_code / ai_element_filter then raise UnboundLocalError
    # (2026-10-17: send_code broke on elem_name).
    local = sorted(n for n in ('elem_name', 'eid_value', 'make_eid', 'net_list')
                   if n in fn.get_identifiers() and fn.lookup(n).is_local())
    check('elem_name / eid_value / make_eid / net_list stay module-level', not local, local)


if __name__ == '__main__':
    test_no_local_shadow_of_helpers()
    test_branches_need_only_doc()
    test_send_code_on_background_doc()
    test_turbo_follows_pin()
    test_pin_state_before_consent()
    print('\n{} FAILED: {}'.format(len(FAILED), ', '.join(FAILED)) if FAILED else '\nall passed')
    sys.exit(1 if FAILED else 0)
