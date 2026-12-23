# BatchOut PDF, DWG, DGN: how a sheet becomes a file

**Nothing here has run in Revit yet** (2026-12-23).

## Two engines, one delivery

| Step | This session (default) | Second Revit ("Protect this Revit session") |
|---|---|---|
| Model | the open one | a copy of the last saved file, detached; never saved or synced |
| Export | one native call per sheet, also for Combine | the same, in `Services/batchout_worker.py` (IronPython, first `Idling`) |
| A sheet that crashes Revit | takes the user's session down (named on the next open) | takes the second Revit down; it is restarted, the sheet gets one more try, then is left out or offered Safe Mode |
| After Revit | `Services/batchout_delivery.py`: check, shrink, combine with bookmarks, copy into the output folder | the same |

The second Revit is **off by default** (`batchout_job.ISOLATED_DEFAULT`, `ISOLATED_CAD_DEFAULT`); PDF, DWG and DGN
each have their own box. BatchOut offers it, for every ticked format at once, when a selected sheet is in the crash history. It needs a saved model and enough free memory; otherwise it asks before using this session.

## Job folder `%APPDATA%\T3LabAI\batchout\jobs\<id>`

`job.json` (what to export) · `events.jsonl` (append only, the only source of state: `reduce_state`) ·
`control.json` (stop) · `worker.json` (process) · `snapshot\model.rvt` · `out\`. At the end the logs go to
`batchout\logs\<id>` and the folder, model copy included, is deleted. Unfinished jobs are offered again when
BatchOut opens on the same model, and deleted after 7 days.

- `sheet_started` is on disk before the native call: that is how a crash gets its sheet.
- The second Revit is killed only after 120 s without processor time (a dialog nobody can answer), never for being slow.
- 3 crashes per format stop a run; the user can continue.
- One job holds one row per sheet **and format**; `output.folders` gives each format its folder.
- A DWG / DGN is written to `out\<index>\` under its final name, because a DWG refers to its view
  and image files by name; everything in that folder is delivered with it, xrefs first.
- Starting it: `startup.py` sees `T3LAB_BATCHOUT_JOB` and runs nothing else of T3Lab; `hooks/doc-*.py` start no MCP server there.
- T3Lab and T3Lab Lite on one PC: both see the job, the first one takes it (`worker.claim`). Keep both up to date: an older one starts all its tools in the second Revit.

## PDF step (`Services/pdf_post.py`, vendored pypdf 6.17.0, BSD-3)

Runs in an external Python 3 when there is one; without it, in process and without the content rewrite.
Lossless only: Deflate level 9, identical streams stored once, unreferenced objects and repeated
graphics-state operators removed. The result is compared with Revit's file and thrown away when anything
differs or the gain is under 3 %. Coordinate rounding exists but is off (`ROUND_DEFAULT_PT = 0.0`).
Measure on real sheets: `python lite_guard/bench_pdf_post.py <folder> --out <folder>`.

## Switches

| Variable | Effect |
|---|---|
| `T3LAB_BATCHOUT_NATIVE_COMBINE=1` | Revit's own Combine, one call for all sheets |
| `T3LAB_BATCHOUT_NO_PUMP=1` | the window does not repaint during an export in this session |

## MCP

`export_sheets` with `isolated: true` returns `job_id`; call it with only `job_id` to poll until `done`.
Restarts after a crash happen when the agent polls. DWG / DXF / DGN work the same way.
