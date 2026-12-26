# lite_guard

T3LabLite is split from t3lab_dev, and code often comes across by copying
whole folders. A copy can overwrite a file that has Lite-only code, or a
"delete then paste" can remove a Lite-only tool. This happened in `5751bd2`:
the dev copies of `lib/_cpython_bootstrap.py` and `lib/core/server.py`
replaced the Lite ones, and the usage dashboard stopped getting ribbon and MCP
rows for a whole release.

`lite_guard` stops that in three places:

| Step | Tool | What it does |
|---|---|---|
| Copy | `sync_from_dev.py` | Brings dev changes over, dry run first: copies shared files, merges into files Lite changed. Never deletes. Blocks a file that would drop a tracking hook or a ribbon layout entry. |
| Commit | `githooks/pre-commit` | Runs `guard.py --staged` and stops the commit on an error. |
| Push / PR | `.github/workflows/lite-guard.yml` | Runs `guard.py` on GitHub, in case the hook is not installed. |

## Where usage tracking lives

All tracking code is in `lib/tracking/` (Lite only, listed under `lite_only`).
See `lib/tracking/README.md`. Only three one-line calls sit in files shared
with t3lab_dev, and `markers` checks each one:

| File | Call | Records |
|---|---|---|
| `startup.py` | `track_session_start(_revit_handle())` | One row per Revit start / pyRevit reload; asks for consent first (`lib/tracking/consent.py`) |
| `lib/_cpython_bootstrap.py` | `init_cpython_paths()` -> `track_ribbon_click()` | Every ribbon button click (every `script.py` calls `init_cpython_paths()`) |
| `lib/core/server.py` | `_handle_tool_call()` -> `_record_mcp_telemetry()` -> `track_mcp_call()` | Every MCP tool call, success and error |

## The weekly auto-update

`startup.py` calls `start_auto_update()` (`lib/core/updater.py`) on every Revit
start; `markers` fails the commit if that call goes. Which start actually
checks GitHub is decided by `lib/core/update_schedule.py` (first start of the
ISO week, retried the next day if GitHub was unreachable). Both files are
Lite only and listed under `lite_only`.

A newer version that the silent update cannot install (local edits block the
pull, no git.exe) is kept as `update_pending`; the user gets one toast per week
asking to run Settings > Check Update (`_ask_to_update`), and the silent retry
goes on the next day.

```
python lite_guard/test_update_schedule.py
```

runs the schedule tests and a stubbed run of `updater.py` (no Revit, no
network). CI runs it with `guard.py`.

## The "What's new" popup

`startup.py` calls `install()` in `lib/core/whats_new.py` (Lite only, under
`lite_only`; `markers` checks the call). On the first Revit start with a new
`version.txt`, the first Idling shows a Revit TaskDialog with that release's
`CHANGELOG.md` section, once per version per Windows user (stored as
`whats_new_seen` in `%APPDATA%\T3LabAI\mcp_paths.json`). After skipped
updates it lists every release since the last one shown. So every release
needs its `## [x.y.z]` section before `version.txt` changes --
`test_repo_changelog_has_the_current_version` fails otherwise.

```
python lite_guard/test_whats_new.py
```

## Setup (once per clone)

```
python lite_guard/guard.py --install-hook
```

This sets `core.hooksPath` to `lite_guard/githooks` for this clone only.
GitHub Desktop and VS Code both run the hook.

## One source: t3lab_dev

A file that exists in both repositories is edited **in dev only** and comes
here through `sync_from_dev.py`. `dev_sync.json` holds the state:

| Key | Meaning |
|---|---|
| `commit` | the dev commit Lite is up to date with |
| `shared` | files equal to dev's (after the path rewrites below), with a hash. `guard.py` fails when one is edited or deleted here |
| `own` | files Lite changes on purpose, each with the reason. Dev changes are merged into them |
| `raw` | shared files whose text still has dev paths (copied before the rewrites existed) |
| `ahead` | files already handled past `commit`, while others still wait |

Files under `lite_only` in `manifest.json` are Lite's: a dev change to one is
only shown (`PORT`).

```
python lite_guard/sync_from_dev.py D:/t3lab_dev                      # what changed in dev
python lite_guard/sync_from_dev.py D:/t3lab_dev --apply              # bring it over
python lite_guard/sync_from_dev.py D:/t3lab_dev --apply lib/new.py   # a NEW or PORT file: name it
python lite_guard/sync_from_dev.py D:/t3lab_dev --skip lib/new.py    # seen, not for Lite
python lite_guard/sync_from_dev.py --own lib/x.py "why it differs"   # Lite's copy goes its own way
```

It reads the committed `HEAD` of the dev checkout (`--ref` for another
commit), never its unsaved edits.

| Row | With `--apply` |
|---|---|
| `UPDATE` | shared file, copied |
| `MERGE` | `own` file: 3-way merge, Lite's lines stay. A conflict leaves `<<<<<<<` marks; `guard.py` fails until they are settled |
| `NEW` / `PORT` | only when named |
| `BLOCKED` | would drop a tracking hook or a ribbon layout entry: merge by hand, then `--skip` it |
| `GONE` | deleted in dev. Never deleted here: remove it by hand or `--skip` it |

A row that is left comes back in the next run. Paths are rewritten on the way:
`T3Lab.extension/` and `T3Lab_Dev.tab` -> Lite's layout, `dev/test_*` ->
`lite_guard/test_*`, `docs/agents/` -> `docs/` (`REWRITES` in the script).
Ribbon icon strips are generated from each repository's icons, so they do not
sync. `--adopt` compares every file again, for example after an `own` file
became equal to dev's.

Tests: `python lite_guard/test_sync_from_dev.py`.

**MCP Control is maintained in Lite only** (owner's decision, 2026-10-24):
`sync_from_dev.py` never copies the MCP stack, so t3lab_dev cannot overwrite
the MCP 2026-07-28 protocol, resources, prompts, toolsets and security work.
Every other tool still comes from dev as before. The Lite-only MCP paths:

| Path | What it is |
|---|---|
| `T3Lab.tab/Support.panel/Settings.pulldown/MCPControl.pushbutton` | the ribbon button |
| `lib/GUI/MCPControlDialog.py`, `lib/GUI/Tools/MCPControl.xaml` | the MCP Control window |
| `lib/Services/mcp_service.py` | start/stop, app setup, bridge deploy |
| `lib/core/server.py`, `bridge.py`, `mcp_ipy_host.py` | the MCP server, stdio bridge, IronPython host |
| `lib/core/mcp_policy.py`, `call_summary.py` | protocol versions, security policy, confirmations |
| `lib/core/mcp_wiki.py`, `mcp_prompts.py` | resources and prompts |
| `lib/core/file_watcher.py`, `teaching.py` | the file task watcher and teaching capture in MCP Control |

`lib/core/server.py` also holds the Revit tools the T3Lab Assistant calls, so
a new tool added in dev must be ported into the Lite `server.py` by hand.
`lib/core/jsonsafe.py` is shared by many tools and still syncs.

Do not copy folders in Explorer: it brings dev paths and drops Lite's own
lines. `guard.py` catches most of it, the sync script avoids it.

## Checks

```
python lite_guard/guard.py            # working tree
python lite_guard/guard.py --staged   # what the next commit records
```

- `markers`: the files in `lib/tracking/` and the three calls above are
  still there, and `GITHUB_REPO` in `lib/core/updater.py` still points at
  T3LabLite.
- `tools`: every ribbon folder in `manifest.json` still exists, every
  button has its `script.py` / `bundle.yaml`, and every `script.py` calls
  `_cpython_bootstrap.init_cpython_paths()` (that call is what tracks the
  click; tool folders hold no tracking code of their own).
- `imports`: ribbon scripts and `lib/` modules only import `lib/` modules
  that exist.
- `xaml`: every `.xaml` file named in Python code exists.
- `dev`: no shared file was edited or deleted here, no conflict marks are left
  (see "One source").

Errors stop the commit. Warnings (for example a layout entry with no folder)
do not.

## Changing what is protected

- Added or removed a tool on purpose: `python lite_guard/guard.py --update`,
  then commit `manifest.json` with the change.
- New Lite-only code in a file shared with dev: `sync_from_dev.py --own`, and a
  `markers` entry when losing it would break Lite.
- New Lite-only file or folder: add it to `lite_only`.
- Skip the hook once: `git commit --no-verify`.
