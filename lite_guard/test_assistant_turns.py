#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""One Assistant request = one turn on one document (Lite's split window).

A worker that outlives Stop may not act in the next request, and no tool runs
in a model the user switched to. No Revit: the real methods run on a stand-in.

    python lite_guard/test_assistant_turns.py
"""
import ast
import os
import re
import sys
import threading
import types
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB = os.path.join(ROOT, 'lib')
sys.path.insert(0, LIB)
from Intelligence.assistant_policy import RequestPolicy, chat_move  # noqa: E402

GUI = os.path.join(LIB, 'GUI')
WINDOW = os.path.join(GUI, 'T3LabAssistantDialog.py')


def _source(path):
    with open(path, encoding='utf-8-sig') as f:
        return f.read()


def _methods(path, names, scope):
    """The named methods compiled from the shipped source, on a bare class."""
    found = [n for n in ast.walk(ast.parse(_source(path)))
             if isinstance(n, ast.FunctionDef) and n.name in names]
    assert sorted(n.name for n in found) == sorted(names)
    body = ast.Module(body=[ast.ClassDef(name='Bare', bases=[], keywords=[], body=found,
                                         decorator_list=[], type_params=[])], type_ignores=[])
    exec(compile(ast.fix_missing_locations(body), path, 'exec'), scope)
    return scope['Bare']


class Window(object):
    active = 'a'

    def __new__(cls):
        bare = _methods(WINDOW, ['_enter_turn', '_turn_rid', '_turn_over', '_cancelled',
                                 '_new_request_policy', '_turn_policy', '_doc_changed'],
                        {'_get_doc_key': lambda: cls.active})
        win = bare()
        win._turn, win._request_id = threading.local(), 1
        win._cancel_requested, win._ended_rid = False, None
        cls.active = 'a'
        return win


class Turns(unittest.TestCase):

    def test_stopped_worker_stays_stopped_in_the_next_request(self):
        win = Window()
        win._enter_turn(1)
        win._cancel_requested = True
        self.assertTrue(win._cancelled())
        win._request_id, win._cancel_requested = 2, False      # the next request
        self.assertTrue(win._cancelled())
        self.assertTrue(win._turn_over())

    def test_new_worker_is_not_affected(self):
        win = Window()
        win._request_id = 2
        win._enter_turn(2)
        self.assertFalse(win._cancelled())
        self.assertFalse(win._turn_over())


class Documents(unittest.TestCase):

    def _run(self, switch_to=None, policy=True):
        win, ran = Window(), []
        win._enter_turn(1, win._new_request_policy())
        cards = _methods(os.path.join(GUI, 'assistant', 'tool_cards.py'), ['_run_gated_tool'], {})()
        cards.win = win

        def card(*_a, **_k):                    # the user switches while it is open
            Window.active = switch_to or Window.active
            return True
        cards._confirm_tool_blocking = card
        cards._note_model_changed = lambda: None
        srv = types.SimpleNamespace(_execute_tool=lambda n, a: ran.append(n) or {'success': True})
        gate = types.SimpleNamespace(prepare=lambda n, a: (a, 'confirm'), modifies=lambda n, a: True)
        res = cards._run_gated_tool(srv, gate, 'delete_elements', {}, False,
                                    win._turn_policy() if policy else None)
        return res, ran

    def test_tool_runs_in_the_document_of_the_request(self):
        self.assertEqual(self._run(), ({'success': True}, ['delete_elements']))

    def test_nothing_runs_after_the_user_switched(self):
        res, ran = self._run(switch_to='b')
        self.assertEqual(ran, [])
        self.assertIn('error', res)

    def test_policy(self):
        p = RequestPolicy('a')
        self.assertFalse(p.doc_changed('default'))      # could not be read
        self.assertTrue(p.doc_changed('b'))
        p.doc_key = None                                # the model switched itself
        self.assertFalse(p.doc_changed('b'))

    def test_chat_follows_the_model(self):
        self.assertEqual(chat_move('a', 'a'), 'stay')
        self.assertEqual(chat_move('a', 'default'), 'stay')
        self.assertEqual(chat_move('a', 'b'), 'switch')
        self.assertEqual(chat_move('a', 'b', agent_moved=True), 'keep')
        self.assertEqual(chat_move('a', 'b', kept='b'), 'stay')

    def test_plans_and_native_loop_use_the_request_policy(self):
        self.assertIn('approved and self.win._doc_changed()',
                      _source(os.path.join(GUI, 'assistant', 'plans.py')))
        self.assertIn('_run_gated_tool(srv, gate, name, args, viet, policy)', _source(WINDOW))


class Wiring(unittest.TestCase):

    def test_helpers_reach_the_window_through_win(self):
        """`self._turn_over()` in a helper class would be an AttributeError."""
        window = set(n.name for n in ast.walk(ast.parse(_source(WINDOW)))
                     if isinstance(n, ast.FunctionDef))
        folder, bad = os.path.join(GUI, 'assistant'), []
        for name in sorted(os.listdir(folder)):
            if not name.endswith('.py'):
                continue
            text = _source(os.path.join(folder, name))
            for cls in [n for n in ast.parse(text).body if isinstance(n, ast.ClassDef)]:
                own = set(n.name for n in ast.walk(cls) if isinstance(n, ast.FunctionDef))
                used = set(re.findall(r'(?<!\w)self\.(\w+)\(', ast.get_source_segment(text, cls)))
                bad += ['{}: self.{}'.format(name, m) for m in sorted((used - own) & window)]
        self.assertEqual(bad, [])


if __name__ == '__main__':
    unittest.main()
