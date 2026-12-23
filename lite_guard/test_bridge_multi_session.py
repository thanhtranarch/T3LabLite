# -*- coding: utf-8 -*-
"""
CPython 3 test: several chats sharing ONE bridge, several Revit windows.

Run:  python3 lite_guard/test_bridge_multi_session.py
Exit 0 = all pass. Plain checks, mirroring lite_guard/test_mcp_health.py.

Claude Desktop runs one bridge process for every conversation, so the
bridge's "current" port is shared. 2026-10-13: a chat working on TRS-0080 in
the window on 48886 kept moving that default while another chat worked in
the window on 48885 — both of the second chat's commands landed on TRS-0080.
Fix: per-call pins (revit_document / revit_port), checked again by the server
on the Revit main thread, never moving the shared default, plus per-instance
queues so a long call in one window no longer stalls another window.

Two fake Revit windows run on real sockets (no ports in 48884-48892 are
touched — a developer's real Revit stays out of it). The pinned-document
check they apply is the real T3LabAIServer._pinned_document_error.
"""
import io
import json
import os
import sys
import tempfile
import threading
import time
import types
from http.server import BaseHTTPRequestHandler, HTTPServer
from socketserver import ThreadingMixIn

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(REPO, 'lib')
sys.path.insert(0, LIB)

# The bridge caches tools/list into %APPDATA%\T3LabAI — keep that in a temp dir.
os.environ['APPDATA'] = tempfile.mkdtemp(prefix='t3lab_bridge_test_')

import core.bridge as B
import core.server as S

FAILURES = []


def check(name, cond, detail=''):
    if cond:
        print('  ok    {}'.format(name))
    else:
        FAILURES.append(name)
        print('  FAIL  {}  {}'.format(name, detail))


# ── Fake Revit documents (just what _pinned_document_error reads) ───────────

class _App(object):
    def __init__(self):
        self.Documents = []


class _Doc(object):
    def __init__(self, title, path, app):
        self.Title = title
        self.PathName = path
        self.IsLinked = False
        self.Application = app


def _docs(*titles):
    app = _App()
    # Forward slashes: Revit hands out backslash paths, but this test also runs
    # on Linux, where os.path does not split on a backslash. Windows accepts both.
    app.Documents = [_Doc(t, 'C:/Projects/{}.rvt'.format(t), app) for t in titles]
    return app.Documents


def _checker(port):
    """A bare server object: the real _pinned_document_error, no __init__."""
    srv = object.__new__(S.T3LabAIServer)
    srv._port = port
    srv._teaching_enabled = False
    return srv


# ── Fake Revit window: a T3Lab server on a real socket ──────────────────────

class _Threaded(ThreadingMixIn, HTTPServer):
    daemon_threads = True


class FakeRevit(object):
    def __init__(self, titles, active, features=True, delay=0.0):
        self.docs = _docs(*titles)
        self.activate(active)
        self.features = features
        self.delay = delay          # seconds the 'slow' tool takes
        self.ran = []               # [(tool, arguments, start, end)]
        self.httpd = _Threaded(('127.0.0.1', 0), self._handler())
        self.port = self.httpd.server_port
        threading.Thread(target=self.httpd.serve_forever, daemon=True).start()

    def activate(self, title):
        self.active = next(d for d in self.docs if d.Title == title)

    def documents(self):
        return [{'title': d.Title, 'path': d.PathName,
                 'is_active': d is self.active} for d in self.docs]

    def tools(self):
        return [name for name, _a, _s, _e in self.ran]

    def close(self):
        self.httpd.shutdown()
        self.httpd.server_close()

    def _handler(self):
        rev = self

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *args):
                pass

            def _json(self, data):
                body = json.dumps(data).encode('utf-8')
                self.send_response(200)
                self.send_header('Content-Type', 'application/json')
                self.send_header('Content-Length', str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def do_GET(self):
                info = {'status': 'ok', 'port': rev.port}
                if rev.features:
                    info['features'] = ['expect_document']
                self._json(info)

            def do_POST(self):
                length = int(self.headers.get('Content-Length', 0))
                req = json.loads(self.rfile.read(length).decode('utf-8'))
                if req.get('method') == 'tools/list':
                    self._json({'jsonrpc': '2.0', 'id': req.get('id'), 'result': {
                        'tools': [{'name': 'get_x', 'inputSchema': {
                            'type': 'object', 'properties': {'n': {'type': 'integer'}}}}]}})
                    return
                params = req.get('params') or {}
                name = params.get('name')
                args = params.get('arguments') or {}
                payload = None
                if name == 'list_open_documents':
                    payload = {'documents': rev.documents()}
                else:
                    expect = (params.get('_meta') or {}).get('t3lab/expect_document')
                    if (rev.features and expect
                            and name not in S.T3LabAIServer._DOCLESS_TOOLS):
                        payload = _checker(rev.port)._pinned_document_error(
                            rev.active, expect)
                    if payload is None:
                        start = time.time()
                        if name == 'slow':
                            time.sleep(rev.delay)
                        if name == 'switch_active_document':
                            rev.activate(args['path_or_title'])
                        rev.ran.append((name, dict(args), start, time.time()))
                        payload = {'success': True, 'ran': name, 'port': rev.port,
                                   'document': rev.active.Title}
                self._json({'jsonrpc': '2.0', 'id': req.get('id'), 'result': {
                    'content': [{'type': 'text', 'text': json.dumps(payload)}]}})

        return Handler


PORTS = []
_REAL_ALIVE = B._alive_ports


def _fake_alive_ports():
    return [p for p in PORTS if B._port_alive(p, timeout=1)]


B._alive_ports = _fake_alive_ports


def _call(name, args=None, rid=1):
    return {'jsonrpc': '2.0', 'id': rid, 'method': 'tools/call',
            'params': {'name': name, 'arguments': dict(args or {})}}


def _payload(resp):
    return B._tool_payload(resp) or {}


def _windows(a_kwargs=None, b_kwargs=None):
    """The screenshot: PRJ-A in one window, TRS-0080 in another."""
    a = FakeRevit(['PRJ-A'], 'PRJ-A', **(a_kwargs or {}))
    b = FakeRevit(['TRS-0080'], 'TRS-0080', **(b_kwargs or {}))
    PORTS[:] = [a.port, b.port]
    return a, b


# ── Tests ───────────────────────────────────────────────────────────────────

def test_take_pins():
    print('[bridge: _take_pins]')
    req = _call('get_x', {'n': 1, 'revit_document': ' PRJ-A ', 'revit_port': '48885'})
    stripped, doc, port, err = B._take_pins(req)
    check('pins split off the arguments',
          stripped['params']['arguments'] == {'n': 1}, stripped)
    check('document trimmed', doc == 'PRJ-A', doc)
    check('port parsed', port == 48885, port)
    check('no error', err is None, err)
    check('original request untouched',
          'revit_document' in req['params']['arguments'])
    same, doc, port, err = B._take_pins(_call('get_x', {'n': 1}))
    check('unpinned call passes through', doc is None and port is None and err is None)
    _s, doc, port, err = B._take_pins(_call('get_x', {'revit_document': '', 'revit_port': None}))
    check('empty pins are no pins', doc is None and port is None and err is None)
    _s, _d, _p, err = B._take_pins(_call('get_x', {'revit_port': 'abc'}))
    check('bad port is an error', err is not None)


def test_tools_list_offers_pins():
    print('[bridge: tools/list]')
    a, b = _windows()
    try:
        # full toolset: the fake tool get_x is not one of the core tools.
        current = {'port': a.port, 'validated': True, 'toolset': 'full'}
        resp = B._handle({'jsonrpc': '2.0', 'id': 1, 'method': 'tools/list'}, current, '')
        tools = {t['name']: t for t in resp['result']['tools']}
        props = tools['get_x']['inputSchema']['properties']
        check('server tool gets revit_document', 'revit_document' in props, props)
        check('revit_port not repeated on every tool (manifest size)',
              'revit_port' not in props, props)
        check('pin schema stays small', len(json.dumps(props['revit_document'])) < 140,
              props['revit_document'])
        check('server tool keeps its own args', 'n' in props, props)
        check('bridge tools get no pins',
              'revit_document' not in tools['list_revit_instances']['inputSchema']['properties'])
        cached = B._load_cached_tools()
        check('cache stays the verbatim server manifest',
              cached and 'revit_document' not in cached[0]['inputSchema']['properties'],
              cached)
    finally:
        a.close()
        b.close()


def test_pin_beats_shared_default():
    print('[bridge: the 2026-10-13 case — another chat owns the shared default]')
    a, b = _windows()
    try:
        # The other chat moved the shared default to TRS-0080's window.
        current = {'port': b.port, 'validated': True}
        resp = B._handle(_call('get_x', {'n': 1, 'revit_document': 'PRJ-A'}), current, '')
        p = _payload(resp)
        check('pinned call runs in PRJ-A\'s window', p.get('port') == a.port, p)
        check('pins never reach Revit', a.ran and a.ran[-1][1] == {'n': 1}, a.ran)
        check('TRS-0080 untouched', not b.ran, b.ran)
        check('shared default not moved', current['port'] == b.port, current)
        resp = B._handle(_call('get_x', {'n': 2}), current, '')
        check('unpinned call still follows the default',
              _payload(resp).get('port') == b.port, _payload(resp))
        resp = B._handle(_call('get_x', {'revit_port': a.port}), current, '')
        check('revit_port pin runs there', _payload(resp).get('port') == a.port)
        check('revit_port pin leaves the default', current['port'] == b.port)
    finally:
        a.close()
        b.close()


def test_pinned_document_not_active():
    print('[bridge+server: pinned document is open but not active]')
    for features in (True, False):
        label = 'server check' if features else 'bridge pre-check (older server)'
        a = FakeRevit(['PRJ-A', 'PRJ-C'], 'PRJ-C', features=features)
        PORTS[:] = [a.port]
        try:
            current = {'port': a.port, 'validated': True}
            resp = B._handle(_call('get_x', {'revit_document': 'PRJ-A'}), current, '')
            p = _payload(resp)
            check('{}: refused'.format(label), p.get('document_mismatch') is True, p)
            check('{}: reason not_active'.format(label), p.get('reason') == 'not_active', p)
            check('{}: says what IS active'.format(label),
                  p.get('active_document') == 'PRJ-C', p)
            check('{}: nothing ran'.format(label), not a.ran, a.ran)
            # Route-only tools are not checked: switching is how a chat fixes it.
            resp = B._handle(_call('switch_active_document',
                                   {'path_or_title': 'PRJ-A', 'revit_document': 'PRJ-A'}),
                             current, '')
            check('{}: pinned switch_active_document runs'.format(label),
                  a.tools() == ['switch_active_document'], a.ran)
            resp = B._handle(_call('get_x', {'revit_document': 'PRJ-A'}), current, '')
            check('{}: pinned call runs once it is active'.format(label),
                  _payload(resp).get('document') == 'PRJ-A', _payload(resp))
        finally:
            a.close()


def test_pinned_document_unknown():
    print('[bridge: pinned document open nowhere]')
    a, b = _windows()
    try:
        current = {'port': b.port, 'validated': True}
        p = _payload(B._handle(_call('get_x', {'revit_document': 'NOPE'}), current, ''))
        check('refused', p.get('reason') == 'not_open', p)
        check('lists what each window has open',
              p.get('open_documents_by_port', {}).get(str(a.port)) == ['PRJ-A'], p)
        check('nothing ran anywhere', not a.ran and not b.ran)
    finally:
        a.close()
        b.close()


def test_dead_pinned_port_never_fails_over():
    print('[bridge: pinned port gone]')
    a, b = _windows()
    dead = a.port
    a.close()
    try:
        current = {'port': b.port, 'validated': True}
        p = _payload(B._handle(_call('get_x', {'revit_port': dead}), current, ''))
        check('refused', p.get('nothing_ran') is True, p)
        check('reports the alive instances', p.get('alive_ports') == [b.port], p)
        check('did NOT fail over to another window', not b.ran, b.ran)
    finally:
        b.close()


def test_route_follows_document():
    print('[bridge: remembered route goes stale]')
    a = FakeRevit(['PRJ-A'], 'PRJ-A')
    b = FakeRevit(['TRS-0080'], 'TRS-0080')
    PORTS[:] = [a.port, b.port]
    try:
        current = {'port': b.port, 'validated': True}
        B._handle(_call('get_x', {'revit_document': 'PRJ-A'}), current, '')
        check('route remembered', current.get('routes', {}).get('prj-a') == a.port, current)
        # PRJ-A was closed in window A and reopened in window B.
        a.docs = _docs('OTHER')
        a.activate('OTHER')
        b.docs = _docs('TRS-0080', 'PRJ-A')
        b.activate('PRJ-A')
        a.ran.clear()
        p = _payload(B._handle(_call('get_x', {'revit_document': 'PRJ-A'}), current, ''))
        check('re-resolved to the window that has it now', p.get('port') == b.port, p)
        check('nothing ran in the old window', not a.ran, a.ran)
        check('route updated', current['routes'].get('prj-a') == b.port, current)
    finally:
        a.close()
        b.close()


def test_instances_report_shared_default():
    print('[bridge: list_revit_instances]')
    a, b = _windows()
    try:
        current = {'port': a.port, 'validated': True}
        B._handle(_call('switch_revit_instance', {'port': b.port}), current, '')
        p = _payload(B._handle(_call('list_revit_instances'), current, ''))
        check('shared default reported', p.get('current_port') == b.port, p)
        check('note explains the pin', 'revit_document' in p.get('note', ''), p)
    finally:
        a.close()
        b.close()


def _run_main(lines, default_port):
    """Drive bridge.main() with the given request lines; returns the response
    lines in the order they were written."""
    real = sys.stdin, sys.stdout, sys.argv
    out = io.StringIO()
    sys.stdin = io.StringIO(''.join(json.dumps(l) + '\n' for l in lines))
    sys.stdout = out
    sys.argv = ['bridge.py', str(default_port)]
    try:
        B.main()
    finally:
        sys.stdin, sys.stdout, sys.argv = real
    return [json.loads(l) for l in out.getvalue().splitlines() if l.strip()]


def test_parallel_across_windows():
    print('[bridge: main loop — windows in parallel, one call at a time per window]')
    a, b = _windows(a_kwargs={'delay': 1.0}, b_kwargs={'delay': 0.4})
    try:
        t0 = time.time()
        out = _run_main([
            _call('slow', {'revit_port': a.port}, rid=1),
            _call('get_x', {'revit_document': 'TRS-0080'}, rid=2),
            {'jsonrpc': '2.0', 'id': 3, 'method': 'ping'},
        ], default_port=a.port)
        elapsed = time.time() - t0
        ids = [r.get('id') for r in out]
        check('every request answered (main waits for running calls)',
              sorted(ids) == [1, 2, 3], ids)
        check('call in the other window did not wait for the slow one',
              ids.index(2) < ids.index(1), ids)
        check('slow call answered', _payload(out[ids.index(1)]).get('ran') == 'slow')
        check('loop finished in about one slow call', elapsed < 2.5, elapsed)

        b.ran.clear()
        out = _run_main([_call('slow', {'revit_port': b.port}, rid=10 + i)
                         for i in range(2)], default_port=b.port)
        spans = sorted((s, e) for _n, _a, s, e in b.ran)
        check('both calls answered', len(out) == 2, out)
        check('same window: one call at a time',
              len(spans) == 2 and spans[1][0] >= spans[0][1] - 0.01, spans)
    finally:
        a.close()
        b.close()


def test_order_of_pinned_and_unpinned():
    print('[bridge: main loop — an unpinned call never overtakes a pinned one]')
    a, b = _windows(a_kwargs={'delay': 0.5})
    try:
        out = _run_main([
            _call('slow', {'revit_document': 'PRJ-A'}, rid=1),
            _call('get_x', {'revit_document': 'prj-a'}, rid=2),
            _call('get_x', {'n': 5}, rid=3),
        ], default_port=b.port)
        ids = [r.get('id') for r in out]
        check('same model keeps its order, unpinned waits', ids == [1, 2, 3], ids)
        check('slow ran first', a.tools() == ['slow', 'get_x'], a.ran)
    finally:
        a.close()
        b.close()


def test_hub_publish_follows_pin():
    print('[bridge: t3lab_hub publish honours revit_document]')
    a, b = _windows()
    try:
        current = {'port': b.port, 'validated': True}
        for args in ({'action': 'publish', 'options': {'revit_document': 'PRJ-A'}},
                     {'action': 'publish', 'revit_document': 'PRJ-A'}):
            a.ran.clear()
            B._handle(_call('t3lab_hub', args), current, '')
            check('published from the pinned model', a.tools() == ['hub_publish'], (a.ran, b.ran))
            check('pin not sent to Revit', a.ran and a.ran[0][1] == {}, a.ran)
        check('active model of the other window untouched', not b.ran, b.ran)
    finally:
        a.close()
        b.close()


def test_server_pinned_document_error():
    print('[server: _pinned_document_error]')
    srv = _checker(48885)
    docs = _docs('TRS-0080', 'PRJ-A')
    trs, prj = docs
    check('active + exact title passes', srv._pinned_document_error(trs, 'TRS-0080') is None)
    check('file name passes', srv._pinned_document_error(trs, 'trs-0080.rvt') is None)
    check('full path passes',
          srv._pinned_document_error(trs, 'C:/Projects/TRS-0080.rvt') is None)
    r = srv._pinned_document_error(trs, 'PRJ-A')
    check('other open document -> not_active',
          r and r['reason'] == 'not_active' and r['active_document'] == 'TRS-0080', r)
    check('says nothing ran', r and r.get('nothing_ran') is True, r)
    r = srv._pinned_document_error(trs, 'XYZ')
    check('unknown -> not_open', r and r['reason'] == 'not_open', r)
    a, _b = _docs('TRS-0080_A', 'TRS-0080_B')
    r = srv._pinned_document_error(a, 'TRS-0080')
    check('two equal matches -> ambiguous, not guessed',
          r and r['reason'] == 'ambiguous', r)
    check('unique substring passes',
          srv._pinned_document_error(a, 'TRS-0080_A') is None)


def test_server_reads_meta():
    print('[server: _handle_tool_call passes the pin on]')
    seen = {}

    class Stub(object):
        _EXPECT_META_KEY = S.T3LabAIServer._EXPECT_META_KEY
        _tools = {'get_x': {}}

        def _teach_handle_boundary(self, name, args):
            return None

        def _teach_record_step(self, *args):
            pass

        def _read_only_tool_names(self):
            return frozenset(['get_x'])

        def _external_policy_check(self, name, args):
            return 'run', None, None        # policy: own test file

        _tool_call_result = staticmethod(S.T3LabAIServer._tool_call_result)

        def _execute_tool(self, name, args, expect_document=None, **kw):
            seen['expect'] = expect_document
            return {'ok': True}

    S.T3LabAIServer._handle_tool_call(Stub(), {
        'name': 'get_x', 'arguments': {},
        '_meta': {'t3lab/expect_document': 'PRJ-A', 'progressToken': 7}})
    check('_meta pin reaches _execute_tool', seen.get('expect') == 'PRJ-A', seen)
    S.T3LabAIServer._handle_tool_call(Stub(), {'name': 'get_x', 'arguments': {}})
    check('no pin -> None', seen.get('expect') is None, seen)


def test_server_guard_runs_before_tool():
    print('[server: _execute_tool_in_context checks the pin first]')
    trs, prj = _docs('TRS-0080', 'PRJ-A')
    trs.ProjectInformation = types.SimpleNamespace(
        Name='TRS', Number='0080', ClientName='', Address='', Status='')
    prj.ProjectInformation = types.SimpleNamespace(
        Name='PRJ', Number='A', ClientName='', Address='', Status='')
    fake = {}
    for name in ('Autodesk', 'Autodesk.Revit', 'Autodesk.Revit.DB', 'pyrevit'):
        fake[name] = sys.modules.get(name)
        sys.modules[name] = types.ModuleType(name)
    db = sys.modules['Autodesk.Revit.DB']
    for attr in ('FilteredElementCollector', 'ViewSheet', 'BuiltInCategory', 'Level',
                 'ElementId', 'Transaction', 'ElementLevelFilter'):
        setattr(db, attr, object)
    sys.modules['pyrevit'].revit = types.SimpleNamespace(doc=trs, uidoc=None)
    try:
        srv = _checker(48886)
        r = srv._execute_tool_in_context('revit_get_active_view', {},
                                         expect_document='PRJ-A')
        check('UI tool on an inactive pinned document refused before it ran',
              r.get('reason') == 'not_active' and 'name' not in r, r)
        r = srv._execute_tool_in_context('revit_get_project_info', {},
                                         expect_document='PRJ-A')
        check('doc-only tool runs on the inactive pinned document',
              r.get('number') == 'A' and r.get('background_document') is True
              and r.get('document') == 'PRJ-A', r)
        r = srv._execute_tool_in_context('revit_get_project_info', {},
                                         expect_document='XYZ')
        check('pin naming no open document still refused',
              r.get('reason') == 'not_open' and 'number' not in r, r)
        r = srv._execute_tool_in_context('revit_get_project_info', {},
                                         expect_document='TRS-0080')
        check('right document runs the tool', r.get('number') == '0080', r)
        r = srv._execute_tool_in_context('revit_get_project_info', {})
        check('no pin runs as before', r.get('number') == '0080', r)
    finally:
        for name, mod in fake.items():
            if mod is None:
                sys.modules.pop(name, None)
            else:
                sys.modules[name] = mod


def test_server_health_features():
    print('[server: GET /health advertises the pin check]')
    httpd = S._ThreadedHTTPServer(('127.0.0.1', 0), S.MCPRequestHandler)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    try:
        info = B._health_info(httpd.server_port, timeout=3)
        check('features has expect_document',
              'expect_document' in (info or {}).get('features', []), info)
    finally:
        httpd.shutdown()
        httpd.server_close()


if __name__ == '__main__':
    try:
        test_take_pins()
        test_tools_list_offers_pins()
        test_pin_beats_shared_default()
        test_pinned_document_not_active()
        test_pinned_document_unknown()
        test_dead_pinned_port_never_fails_over()
        test_route_follows_document()
        test_instances_report_shared_default()
        test_parallel_across_windows()
        test_order_of_pinned_and_unpinned()
        test_hub_publish_follows_pin()
        test_server_pinned_document_error()
        test_server_reads_meta()
        test_server_guard_runs_before_tool()
        test_server_health_features()
    finally:
        B._alive_ports = _REAL_ALIVE
    if FAILURES:
        print('\n{} FAILED: {}'.format(len(FAILURES), ', '.join(FAILURES)))
        sys.exit(1)
    print('\nall passed')
