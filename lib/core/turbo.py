# -*- coding: utf-8 -*-
"""
Turbo calls: never stop on a Revit warning or dialog (owner's request
2026-10-17; docs/agents/safety.md). Off by default. On for a call when the
bridge stamps t3lab/turbo (person-facing --turbo) or when the owner turned
it on for the active document (turbo_docs.json, any agent incl. OpenClaw).
Turbo changes Revit's warning/dialog handling only, never tiers or approvals.

While one turbo call runs on Revit's main thread, guard() hooks:
  * Application.FailuresProcessing: warnings are deleted; an ERROR rolls the
    transaction back and is reported (with its failure id), so the agent can
    change its approach. Only errors the owner listed in turbo_resolve.json
    are resolved instead ("delete_elements" / "default"); everything resolved
    is reported with the element ids it touched.
  * UIApplication.DialogBoxShowing: answered from the owner's map
    %APPDATA%\\T3LabAI\\turbo_dialogs.json {"<DialogId>": "ok"|"yes"|...},
    else Cancel. Every dialog is reported.
report() goes into the tool result under "turbo".

IronPython 2.7 + CPython 3; Revit types imported inside guard() so the
handlers are testable with fakes (dev/test_mcp_turbo.py).
"""
from __future__ import unicode_literals

import contextlib
import io
import json
import os

ANSWERS = {'ok': 1, 'cancel': 2, 'yes': 6, 'no': 7, 'close': 8, 'retry': 4}
DEFAULT_ANSWER = 'cancel'
DIALOGS_FILE = 'turbo_dialogs.json'
TEXT_CHARS = 300
MAX_ITEMS = 50


DOCS_FILE = 'turbo_docs.json'
RESOLVE_FILE = 'turbo_resolve.json'
RESOLUTIONS = ('delete_elements', 'default')


def _data_path(name):
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.path.join(base, 'T3LabAI', name)


def load_docs(now=None):
    """Unexpired per-document turbo entries set by the owner
    (`bridge.py turbo on --docs ...`): {glob, agents[], expires_at|None}."""
    import time
    now = time.time() if now is None else now
    try:
        with io.open(_data_path(DOCS_FILE), encoding='utf-8') as f:
            entries = json.load(f).get('docs') or []
    except Exception:
        return []
    return [e for e in entries if isinstance(e, dict) and e.get('glob')
            and (not e.get('expires_at') or e['expires_at'] > now)]


def _agent_ok(entry, agent):
    agents = [a.lower() for a in entry.get('agents') or ['*']]
    return '*' in agents or (agent or u'').lower() in agents


def doc_enabled(title, agent):
    """True when the owner turned turbo on for this document and agent."""
    import fnmatch
    title = (title or u'').strip().lower()
    return bool(title) and any(fnmatch.fnmatch(title, e['glob'].lower()) and _agent_ok(e, agent)
                               for e in load_docs())


def agent_has_docs(agent):
    """Any turbo document for this agent (sizes the wait before the doc is known)."""
    return any(_agent_ok(e, agent) for e in load_docs())


def load_resolutions():
    """{failure definition guid (lower): 'delete_elements'|'default'} from the
    owner's turbo_resolve.json (`bridge.py turbo resolve`)."""
    try:
        with io.open(_data_path(RESOLVE_FILE), encoding='utf-8') as f:
            data = json.load(f).get('resolve') or {}
        return dict((k.strip().lower(), v) for k, v in data.items()
                    if isinstance(v, type(u'')) and v in RESOLUTIONS)
    except Exception:
        return {}


def _id_int(eid):
    for attr in ('Value', 'IntegerValue'):       # Value: 2024+, IntegerValue: before
        try:
            return int(getattr(eid, attr))
        except Exception:
            continue
    return None


def load_answers():
    try:
        with io.open(_data_path(DIALOGS_FILE), encoding='utf-8') as f:
            data = json.load(f)
        return dict((k, v.lower()) for k, v in data.items()
                    if isinstance(v, type(u'')) and v.lower() in ANSWERS)
    except Exception:
        return {}


class TurboSession(object):
    """Counts what one turbo call skipped."""

    def __init__(self, answers=None, rollback_result=None, resolutions=None,
                 commit_result=None, delete_type=None):
        self.answers = answers if answers is not None else load_answers()
        self.resolutions = resolutions if resolutions is not None else load_resolutions()
        self.rollback_result = rollback_result     # FailureProcessingResult.ProceedWithRollBack
        self.commit_result = commit_result         # FailureProcessingResult.ProceedWithCommit
        self.delete_type = delete_type             # FailureResolutionType.DeleteElements
        self.warnings = 0
        self.warning_texts = []
        self.errors = []
        self.error_ids = []
        self.resolved = []
        self.dialogs = []

    @staticmethod
    def _failure_id(msg):
        try:
            return u'{}'.format(msg.GetFailureDefinitionId().Guid).lower()
        except Exception:
            return u''

    def _resolve(self, fa, msg, how):
        """True when Revit accepted the owner's resolution for this error."""
        try:
            if how == 'delete_elements':
                if self.delete_type is None or not msg.HasResolutionOfType(self.delete_type):
                    return False
                msg.SetCurrentResolutionType(self.delete_type)
            elif not msg.HasResolutions():
                return False
            fa.ResolveFailure(msg)
            return True
        except Exception:
            return False

    def on_failures(self, sender, args):
        try:
            fa = args.GetFailuresAccessor()
            rolled, resolved = False, []
            for msg in list(fa.GetFailureMessages()):
                text = u'{}'.format(msg.GetDescriptionText() or u'')[:TEXT_CHARS]
                if u'{}'.format(msg.GetSeverity()) == u'Warning':
                    fa.DeleteWarning(msg)
                    self.warnings += 1
                    if len(self.warning_texts) < MAX_ITEMS and text not in self.warning_texts:
                        self.warning_texts.append(text)
                    continue
                fid = self._failure_id(msg)
                how = self.resolutions.get(fid)
                if how and self._resolve(fa, msg, how):
                    try:
                        ids = [_id_int(i) for i in msg.GetFailingElementIds()][:MAX_ITEMS]
                    except Exception:
                        ids = []
                    resolved.append({'text': text, 'failure_id': fid, 'resolution': how,
                                     'element_ids': ids})
                    continue
                rolled = True
                if len(self.errors) < MAX_ITEMS:
                    self.errors.append(text)
                    self.error_ids.append(fid)
            if not rolled and resolved:
                self.resolved.extend(resolved[:MAX_ITEMS - len(self.resolved)])
                if self.commit_result is not None:
                    args.SetProcessingResult(self.commit_result)
            if rolled and self.rollback_result is not None:
                try:
                    opts = fa.GetFailureHandlingOptions()
                    opts.SetClearAfterRollback(True)       # no error dialog after it
                    fa.SetFailureHandlingOptions(opts)
                except Exception:
                    pass
                args.SetProcessingResult(self.rollback_result)
        except Exception:
            pass

    def on_dialog(self, sender, args):
        try:
            dialog_id = u'{}'.format(getattr(args, 'DialogId', u'') or u'')
            message = u'{}'.format(getattr(args, 'Message', u'') or u'')[:TEXT_CHARS]
            answer = self.answers.get(dialog_id, DEFAULT_ANSWER)
            accepted = args.OverrideResult(ANSWERS[answer])
            if len(self.dialogs) < MAX_ITEMS:
                self.dialogs.append({'dialog_id': dialog_id, 'message': message,
                                     'answer': answer, 'accepted': bool(accepted)})
        except Exception:
            pass

    def report(self):
        out = {'warnings_dismissed': self.warnings}
        if self.warning_texts:
            out['warning_texts'] = self.warning_texts
        if self.resolved:
            out['errors_resolved'] = self.resolved
        if self.errors:
            out['errors_rolled_back'] = self.errors
            out['errors_rolled_back_ids'] = self.error_ids
            out['hint'] = ('Revit refused these changes; the transaction was rolled back '
                           '(nothing was auto-deleted). Change the approach and retry. The '
                           'owner can let turbo resolve one kind with '
                           '`bridge.py turbo resolve <failure id> --how=delete_elements`.')
        if self.dialogs:
            out['dialogs'] = self.dialogs
        return out


@contextlib.contextmanager
def failures_guard(uiapp):
    """Failures only, for a headless tool outside turbo: an error rolls back with no
    dialog (several tools force modal failure handling, and a modal dialog would hold
    the server's Revit slot until someone clicks), warnings are dismissed. Dialogs
    and the owner's resolutions stay turbo's."""
    from System import EventHandler
    from Autodesk.Revit.DB import FailureProcessingResult
    from Autodesk.Revit.DB.Events import FailuresProcessingEventArgs
    session = TurboSession(answers={}, resolutions={},
                           rollback_result=FailureProcessingResult.ProceedWithRollBack)
    on_fail = EventHandler[FailuresProcessingEventArgs](session.on_failures)
    app = uiapp.Application
    try:
        app.FailuresProcessing += on_fail
        yield session
    finally:
        try:
            app.FailuresProcessing -= on_fail
        except Exception:
            pass


@contextlib.contextmanager
def guard(uiapp):
    """Hook both events around one call on Revit's main thread."""
    from System import EventHandler
    from Autodesk.Revit.DB import FailureProcessingResult, FailureResolutionType
    from Autodesk.Revit.DB.Events import FailuresProcessingEventArgs
    from Autodesk.Revit.UI.Events import DialogBoxShowingEventArgs
    session = TurboSession(rollback_result=FailureProcessingResult.ProceedWithRollBack,
                           commit_result=FailureProcessingResult.ProceedWithCommit,
                           delete_type=FailureResolutionType.DeleteElements)
    on_fail = EventHandler[FailuresProcessingEventArgs](session.on_failures)
    on_dialog = EventHandler[DialogBoxShowingEventArgs](session.on_dialog)
    app = uiapp.Application
    try:
        # Inside the try: if the second += throws, the finally still removes
        # the first, so it cannot keep rolling back the user's own edits.
        app.FailuresProcessing += on_fail
        uiapp.DialogBoxShowing += on_dialog
        yield session
    finally:
        try:
            app.FailuresProcessing -= on_fail
        except Exception:
            pass
        try:
            uiapp.DialogBoxShowing -= on_dialog
        except Exception:
            pass
