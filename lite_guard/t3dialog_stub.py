# -*- coding: utf-8 -*-
"""Names of GUI/T3Dialog.py for tests that exec a dialog class without WPF."""

NAMES = ('choose', 'confirm', 'show_error', 'show_info', 'show_warning')


def t3_dialogs(say):
    """{name: say} for every message helper; `say(message, **kwargs)` answers the
    question for confirm() / choose() and records the message for the others."""
    return dict.fromkeys(NAMES, say)
