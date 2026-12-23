# `pyrevit.revit` must first be imported on Revit's thread

Two errors that look unrelated are one failure:

```
TypeError: Duplicate type name within an assembly.
ImportError: cannot import name 'revit' from 'pyrevit'
```

Both mean: **the first import of `pyrevit.revit` in an execution died half way,
and something imported it again.** It is not a pyRevit Reload and a Revit
restart does not cure it.

## Why (read in the sources, 2026-11-19)

pyRevit 6.5.5, `pyrevitlib/pyrevit/revit/events.py`:

```python
class FuncAsEventHandler(UI.IExternalEventHandler):     # line 14
    __namespace__ = EXEC_PARAMS.exec_id
...
HANDLER_UNREGISTERER = FuncAsEventHandler(unregister_exec_handlers, purge=False)
HANDLER_UNREGISTERER_EXTEVENT = UI.ExternalEvent.Create(HANDLER_UNREGISTERER)
```

1. The class has a `__namespace__`, so pythonnet emits a real .NET type named
   `<exec id>.FuncAsEventHandler`. The exec id is new for every script run
   (`ScriptRuntime.ExecId`) and constant within one.
2. Still at import, the module calls `UI.ExternalEvent.Create()`. Revit allows
   that only on its own thread, inside an API context (a command or an event).
3. pythonnet never emits a type name twice (`ClassDerived.cs`,
   `moduleBuilder.DefineType`). Its builders are reset when the runtime
   initializes (`Runtime.Initialize` → `ClassDerivedObject.Reset()`), never in
   between, so a restarted runtime is clean and cannot cause this.

An import that starts **on a background thread**, or **from a button of a
modeless window** (no API context), therefore emits the type, fails at step 2
and leaves no module in `sys.modules`. Then, in the same execution:

| Who imports next | What they get |
|---|---|
| any code, after the failed import finished | `events.py` runs again under the same exec id → `Duplicate type name within an assembly` |
| a thread that was waiting for that import | Python hands it the failed module → `cannot import name 'revit' from 'pyrevit'` |

The first error is usually swallowed by a `try/except` around a lazy import,
so only the follow-up is seen.

T3LabLite hit this on every click from 2026-10-08 to 2026-11-19: its usage
tracking worker thread ran `from pyrevit import revit` before the tool did
(T3LabLite #54). This repository has no such thread; the rule and the guard
below are here so it never gets one.

## pyRevit versions

| pyRevit | Type name | `ExternalEvent.Create` at import | Engine shutdown on Reload |
|---|---|---|---|
| 6.5.5 | `<exec id>.FuncAsEventHandler` | yes | `PythonEngine.Shutdown()` — needs `pyrevit_patches` |
| 7.0.0, 7.0.1 | same | yes | interpreter left up |
| 7.1.0 | unique per module execution | no | interpreter left up |

pythonnet is the same build in all four (`pyrevitlabs/pythonnet @ f591d92`).

## The rule

- Never import `pyrevit.revit`, `pyrevit.script`, `pyrevit.output` or
  `pyrevit.forms` on a thread you start, and never read the Revit API there.
  Read what the thread needs on Revit's thread first and pass the values in.
- `_cpython_bootstrap.load_pyrevit_revit()` imports `pyrevit.revit` at the end
  of `init_cpython_paths()`, i.e. at the start of every tool: on Revit's
  thread, inside the API context. Later imports from any thread or modeless
  handler find it in `sys.modules` and run nothing. It tries once per runtime
  and keeps the traceback of a failure in
  `ENGINE_DIAGNOSIS['pyrevit_revit_error']`, which `GUI.ErrorGuard` adds to the
  error report and `bootstrap.log`.

Test: `python lite_guard/test_pyrevit_revit_thread.py` — scans `lib/` for thread
targets that import the Revit side of pyrevit.

## The reload patch and pyRevit 7

`lib/pyrevit_patches.py` rewrites `_clear_running_engines` in pyRevit's
`sessionmgr.py` so a Reload does not shut CPython down. pyRevit 7.0 fixed that
itself, but the function is still letter for letter the 6.5.5 one in 7.0.0,
7.0.1 and 7.1.0, so the text match alone patched pyRevit 7 too.
`pyrevit_patches.FIXED_IN = (7, 0)` decides now: on 7.0+ `ensure()` applies
nothing and takes out a patch an earlier T3Lab left there.
Test: `python lite_guard/test_pyrevit_patches.py`.
