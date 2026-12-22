# -*- coding: utf-8 -*-
"""One Assistant request is bound to the document it was sent from.

Lite only: T3Lab AI's module of the same name also passes the pin to its MCP
server; Lite checks it in the window (AssistantToolCards._run_gated_tool).
Pure, no Revit. Test: lite_guard/test_assistant_turns.py.
"""
from __future__ import unicode_literals

NO_DOC_KEY = 'default'         # LEGACY_DOC_KEY of the window: no document read


class RequestPolicy(object):
    """The document one user request, plan steps included, may work on."""

    def __init__(self, doc_key=None):
        # None = the model moved to another document on purpose: stop watching
        # (activation is async, so a key read now could be the old one).
        self.doc_key = doc_key or None
        self.told = False              # "the document changed" already shown

    def doc_changed(self, current_key):
        """True when the USER went to another document since sending the request.
        `current_key` None / NO_DOC_KEY = it could not be read, not a change."""
        if not self.doc_key or current_key in (None, '', NO_DOC_KEY):
            return False
        return current_key != self.doc_key


def chat_move(own, current, kept=None, agent_moved=False):
    """What the open chat does now that `current` is the active document's key:
    'stay', 'keep' (the Assistant itself opened that document: same chat goes
    on) or 'switch' (load that document's own chat)."""
    if current in (None, '', NO_DOC_KEY) or current == own or current == kept:
        return 'stay'
    return 'keep' if agent_moved else 'switch'
