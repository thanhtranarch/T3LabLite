# Changelog

All notable changes to the T3Lab Lite extension are recorded in this file,
newest release first. The **Check Update** tool reads this file from GitHub
and shows users the "What's new" list before they update.

Format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/):
one `## [x.y.z] - YYYY-MM-DD` heading per release, with `### Added`,
`### Changed`, `### Fixed`, `### Removed` bullet lists underneath.

Releasing a new version:

1. Move the entries from `[Unreleased]` into a new `## [x.y.z] - YYYY-MM-DD`
   heading at the top.
2. Set the same version number in `version.txt`.
3. Commit and push -- Check Update on user machines will pick it up, and the
   first Revit start after the update shows that section in a popup
   (`lib/core/whats_new.py`). Keep the first lines short: they fill the popup.

## [Unreleased]

### Added
- **Review a drawing with AI**: `review_drawing` lists overlapping tags and text, text that is almost aligned, dimension strings that are too close or duplicated, and what a view still lacks (dimensions, tags, sheet). `tidy_annotations` moves tags and text apart in one undo step (dry run first).
- **Sort the layers of a DWG**: `triage_cad_layers` sorts layers into keep / hide / ask for one trade; `hide_cad_layers` hides the chosen ones in one view. Nothing is deleted.
- **CLI**: `bridge.py help` lists every command, `doctor` checks the setup and gives the fix of each problem, `batch` runs several calls from one file (`--dry-run`, `--one-undo` = one Undo step, all or nothing).

### Changed
- CLI: a mistyped command or tool name is answered with the nearest names instead of silence.
- Agent Cursors: captions such as "Autoing dimension" now read "Placing dimensions".
- The audit log writes `[redacted]` for values of keys that look like secrets.

Not tested in Revit yet: the drawing tools and `batch --one-undo`.

## [2.21.2] - 2026-12-29

### Changed
- **FamiGen:** a family is limited to 2,000 forms, so a huge AI design no longer freezes Revit.

### Fixed
- **BatchOut:** never replaces a file you already have, and "skip images" removes only its own images.
- **Assistant:** messages queued for one model no longer run on another; a declined step is not asked again.
- **FamiGen Studio:** stays connected to your AI app during a long build; "patch" changes the family on screen.
- **FamiGen:** parts that differ are no longer merged; materials already in your family keep their look.
- **Point Cloud / CAD to Elements:** short walls are found, corridors are not taken for openings, more rooms close.
- **Batch Link:** only Origin and Shared Coordinates, the two placements Revit accepts.
- **Make Pattern, Wall Adjust Base:** apply again without the Revit error.
- **BVBS Export:** bends over 90 degrees are measured to the outer face. Compare one 135 degree stirrup with your schedule first.
- **MCP Control:** Connect keeps your own Codex settings and finds the Store build of Claude.

## [2.21.1] - 2026-12-28

### Fixed
- **BatchOut PDF:** a sheet with its own size (850 x 600) is no longer forced on A1.
- **Wall Cut Profile:** a second run skips crossings that already have an opening.
- **Mana Schedules:** `05` changed to `5` in a text field is now seen as a change.
- **Undo:** Create Room Plan, Mana Views and Mana Schedules updates are one Ctrl+Z.
- **Rebar check:** the same bar drawn from its other side is no longer a different shape.

### Changed
- **Mana Contains:** opens faster on large models and has a progress bar with Stop.
- **Wall Cut Profile:** faster on many walls, with a progress bar and Stop.
- **IFC-SG:** the parameter check is faster on large models.
- **Tile Layout:** asks before it draws the preview tiles, which are real Generic Models.

### Removed
- **BatchOut DWG:** the "Export views on sheets" box, which did nothing. The external references box covers views and links.

## [2.21.0] - 2026-12-28

### Fixed
- **AI edits:** a change Revit rolled back, a wrong level name or a value Revit cannot read is now an error, not a "success".
- **AI purge:** tags, profiles and view templates that are in use are no longer deleted.
- **Mana Loca:** pinned and grouped elements are skipped; walls are checked by their two ends.
- **Clone Drawing:** when Replace fails part way, the assembly stays as it was.
- **Auto Join:** never accepts a Revit fix that deletes elements.
- **Mana Para:** "values can vary by group instance" is kept when categories change.
- **Purge and Mana Anno:** text types used by schedules are kept; placed rooms with an open boundary are never deleted.
- **Family Loader:** asks before it replaces families already in the project.
- **BVBS Export:** one line per mark in a single file; sets with varying lengths are read bar by bar.
- **AI:** Revit links reload outside a transaction, elements rotate about their own centre, a parameter keeps its categories.
- Not tested in Revit yet.

## [2.20.0] - 2026-12-27

### Changed
- **Agent Studio characters:** thick fluffy fur, a simpler face and calmer colours, so each app is easy to tell apart. T3Lab is a white rabbit with an orange mark.
- **Agent Studio clothes:** white scarf and socks in winter, orange for T3Lab, no hats. No clothes at Tet: only the falling red envelopes and the decorations.
- Not tested in Revit yet; on a slow PC the page draws less fur by itself.

## [2.19.0] - 2026-12-26

### Added
- **Seasonal background on every tool window:** snow now, Tet red envelopes from 1 January, with an on/off button on the title bar. Agent Studio and FamiGen Studio show it too.
- **Agent Studio:** two chats of one app are two characters; each character shows the task it is on and its usage (mana); Tidy up, Export setup and Import setup for the office; a table with seating in the middle of the room; a Neu pole, a candied-fruit box and redrawn Tet objects.
- **Agent Studio characters:** a plush look, a new face with one expression per state, and seasonal clothes (knitted hat, scarf and socks in winter; non la, silk scarf and socks for Tet) in random colours.
- **Agent Studio inbox:** another T3Lab app on the same PC can hand one task to the board as a suggestion you accept or remove.

### Changed
- **Agent Studio:** an agent using Revit works at its own desk; the name tag is shorter; one panel button next to the season button opens the side panel.

## [2.18.0] - 2026-12-25

### Added
- **FamiGen — import a Claude 3D Builds design (MCP tool `famigen_import_3d_build`):** an AI app passes the design's text files and gets a family proposal with native forms, the category's parameters and one nested family per part. Not tested in Revit yet. See `docs/famigen-3d-builds.md`.
- **MCP Control — Python row (Settings tab):** shows which Python AI apps use, whether it is T3Lab's own copy, and what to do when there is none.

### Changed
- **Ribbon icons:** a softer coral and green on every T3Lab icon, and 22 icons redrawn (arrows are now plain triangles, a few small details added). The three cloud-link icons and the T3Lab Assistant icon are unchanged. Not checked in Revit yet.

### Fixed
- **MCP — no Python downloaded on PCs with only the Microsoft Store placeholder:** T3Lab now treats the placeholder as "no Python" at Revit start and on Connect, and downloads its own copy. If an AI app was already connected there, click **Connect** once.

## [2.17.1] - 2026-12-24

### Added
- **Agent Studio:** the characters read a book or a tablet, drink coffee, nap, point at the board, look through a folder, cheer when a task is done and shake their head when one failed.

### Changed
- **The Agent Cursors bar** has the look of the other T3Lab tools, light and dark: same colours, buttons and icons, no colour strips.

### Fixed
- **The Agent Studio button on the Agent Cursors bar** opens Agent Studio again (it said "Bad file descriptor").
- **Agent Studio:** characters no longer walk or sit through furniture.

## [2.17.0] - 2026-12-24

### Changed
- **Agent Studio is now a 3D office:** a desk for each AI app, a meeting room, library, lounge and pantry, with lamps in the evening. It opens in its own window with the look of FamiGen Studio, dark when it is night in the office; if that window cannot start, it opens in Edge.
- **Agent Studio is simpler:** Tasks and Objects are in the title bar. The garden, the snow games and the Activity page are gone.
- **New T3Lab logo** in every tool window.
- **Agent Cursors settings** are grouped rows with a switch for each option.
- **Lists in every tool** are in natural order (Level 2 before Level 10).
- **Tool Hub** runs on t3lab.space. Sign in again: no e-mail is sent, ask the T3Lab owner for your 8-digit code.
- **Usage statistics** are stored on Cloudflare instead of Supabase. What is sent does not change ([privacy notice](https://github.com/thanhtranarch/T3LabLite/blob/main/docs/PRIVACY.md)).

### Fixed
- **Column filter popups** in tables have a solid background, so the list is easy to read over the table.
- **Fami Transfer** tooltip says that you can tick more than one target project.

## [2.16.0] - 2026-12-23

### Added
- **New Agent Studio.** A bright studio room where your AI apps are plush toys with the logo of the app: they sit at the Revit desk, plan at the whiteboard and wave at the gate when they wait for your OK. One button goes to the garden. The light follows the clock of your PC. The side panel stays closed until you open tasks, objects or activity; click an agent to change its colour.
- **Furnish the studio:** place plants, sofas, lamps, trees or a house, or describe an object and let Claude Code or Codex design it with your own plan.
- **Snow theme:** snow falls in T3Lab windows now and then, light or heavy, and slowly piles up. It is on at first and asks once if you want to keep it; change it in BG Theme > Snow. In the garden you can draw, roll snowballs and build snowmen.
- **See how many tokens T3Lab uses.** MCP Control > Tokens shows each AI app for today, 7 days or 30 days, with CLI and MCP apart. Agent Studio shows today. Numbers with `~` are estimates; the app's own prompts and answers are not included. Only sizes are kept, on your PC.
- **CLI or MCP** (MCP Control > Connect): set up Claude Code, Codex, Antigravity and GitHub Copilot to use T3Lab commands in place of the long tool list, which saves many tokens in every chat. Hybrid finds the right way for each app; CLI and MCP fix it.
- **See which way an app came in:** Agent Cursors, Agent Studio and MCP Control say CLI or MCP.

## [2.15.1] - 2026-12-23

### Fixed
- **AI parameter edits with an empty element list change nothing.** `bulk_set_parameter` with `element_ids=[]` and no category used to change every element in the model.

## [2.15.0] - 2026-12-23

### Added
- **View Template Transfer** (Views & Sheets): copy view templates from an open project or a Revit link into one or more open projects; each project is one undo step. AI apps can do it too (`transfer_view_templates`).
- **AI apps can fix text notes:** find and replace text in the view, the picked notes or the whole model, and see each note before and after (`edit_text_notes`).
- **Preview before an AI edit:** parameter changes, renames and text note edits take `dry_run`: T3Lab shows the before and after values and changes nothing.
- **Batches and team recipes can name their model:** a batch runs on an open model without switching to it when none of its steps needs the view; a recipe passes the model to every step.
- **Work on several open models at once.** An AI app can name the model on each call (`revit_document`). The call reaches that model or is refused, so a change no longer lands in another file when you or a second chat switches tabs. About 50 tools also run on a model that is open but not in front, and models in separate Revit windows run at the same time.
- **The question before a delete names the model** when the AI app picked one.

### Fixed
- **Data hub:** publishing with `revit_document` used the active model instead of the one named.

## [2.14.0] - 2026-12-23

### Added
- **Agent Studio:** a 3D page on your PC that shows each AI app at work, with a shared task board. Open it from the Agent Cursors bar, Settings > Agent Cursors or MCP Control > Agents.
- **BatchOut can export in a second Revit** ("Protect this Revit session" in the PDF, DWG and DGN settings, off by default). It works on a copy of the last saved file, so a sheet that crashes Revit no longer closes yours.

### Changed
- **Agent Cursors** follow the model when you pan or zoom, work inside viewports on sheets, and stay out of screenshots. Settings now has only On model, Show bar, Keep bar and Agent Studio.
- **BatchOut PDF:** sheets are exported one by one, checked, made smaller without losing quality, then combined with bookmarks. A combined file with a missing sheet says `(INCOMPLETE)` in its name.
- **Annotation Manager opens faster** on models with thousands of dimensions. Types mode uses the full width, and a new KIND column tells types with the same name apart.

### Fixed
- **A script sent through `task.py` could run half-written** and answer OK without doing its work. It now runs only once the file is complete.
- **Revit crashed, or a tool failed with "Unable to find the specified file"**, after Windows Terminal updated itself while Revit was open. T3Lab windows no longer use its font.
- **Auto Dimension created nothing** in buildings that are not parallel to the project axes, and could not use straight grids in Revit 2026.

## [2.13.0] - 2026-12-22

### Changed
- **More tools ask before they change the model:** Contains Manager, Parameter Manager, Workset Manager, Text to Element, BG Theme on all 3D views, and overwriting a family or pattern file.
- **T3Lab Assistant keeps one conversation per model** and follows the active one.
- **Mana Sheets** shows placeholder sheets. "New set" needs ticked sheets.
- **Nothing is ticked for you** in PDF Import and in "CAD Imports" of Model Auditor.
- **Rebar Wizard** measures the full beam section, so ties are taller where a slab cuts the beam. Cross ties sit next to the long bars.
- **Clone Drawing:** Replace only deletes annotations it can create again.
- **Image to Drafting** traces images without compiling anything on your PC.
- **Feedback** copies the message to the clipboard and never includes the model name.

### Fixed
- **Model Auditor offered items that were in use for deletion:** tag and profile families, placed schedules, sheets with only schedules or notes, room separators and CAD links. Stop works now.
- **FamiGen: Export & Place placed nothing.** Rotated and mirrored blocks and full circles are now right.
- **T3Lab Assistant:** a stopped request no longer comes back during the next one, and a request or approved plan no longer runs on a model you switched to. A damaged chat file is kept aside, not overwritten.
- **Mana Loca** refuses to move elements when another project is active.
- **Workset Manager** never moves elements to a workset it is about to delete. The whole action is one undo.
- **Auto Join, Wall Cut Profile and Wall Adjust Base** use the real geometry and say what was skipped and why.
- **CAD to Elements and Point Cloud to Model:** right elevation in projects with a survey point, and no wrong-size types.
- **IFC-SG** writes every instance, keeps existing values on auto-assign and checks type parameters too.
- **Contains Manager** handles floors, holes, arcs, masses and rotated scope boxes, and doors that belong to two rooms.
- **Clone Drawing:** a mark such as `C-1` no longer changes `C-10`. Dimension text and leaders are copied.
- **Cast Unit, Rebar Check and BVBS Export:** one bad bar no longer loses the others; 135° hooks and locked files are handled.
- **Swapping names or numbers** in Mana Sheets, Mana Views and Mana Styles works in one undo.
- **BatchOut:** file names follow the pattern again and typed names are kept. Combined PDF keeps the sheet order, and a missing DWG setup is reported.
- **Parameter Manager** keeps the GUID, the group and every category of a parameter.
- **Image to Drafting:** Outline was ten times too large and flipped.
- **Tile Layout** subtracts holes and cleans up its preview.
- **Mana Select, Mana Anno, Mana DWG, Mana Sched, Auto Dimension, Finish Floors, View Sync, Family Transfer, Batch Link, Mana Group, Make Pattern:** many smaller fixes, and a clear reason when something cannot be done.
- **Settings** say so when they could not be saved.

## [2.12.0] - 2026-12-22

Includes 2.11.0 (2026-12-18): one list for the whole week.

### Added
- **Parameter Manager: Transfer Parameters between files.** Pick a source (an open project, a loaded link or an .rvt you browse to) and a target, tick the parameters, and copy them with GUID, type, group, binding and categories in one undo. Project parameters are copied as shared parameters. An .rvt you browse to as target must not be workshared.
- **MCP Control: Connect installs every T3Lab MCP.** AutoCAD, Civil 3D, **SketchUp** (2021-2026), **Archicad** (25+), **Tekla Structures** (2023-2026) and the **T3Lab Revit MCP add-in** (2022-2027).
- **MCP Control: Windows Copilot and GitHub Copilot.** Register adds T3Lab to the Windows agent registry (Windows 11 build 26220 or later); register again after a T3Lab update.
- **MCP Control: Agents tab, turbo per document.** AI apps work on that model for 24 hours without stopping at Revit warnings and dialogs. A Revit error rolls the change back. Calls that need your consent are still asked.
- **Stop button** in PDF Import, Batch Link and Parameter Manager; what is already done is kept.

### Changed
- **New look for every tool window (T3Lab Design System v2)**, FamiGen Studio included: one title bar, one icon set, the same buttons, tables, messages and progress. The T3Lab Assistant stays docked and follows Revit's Light / Dark theme.
- **New ribbon icons:** one flat object per tool in slate and coral. They are drawn at the exact size for your screen, so they stay sharp at 125 % and 150 % display scale. To go back to pyRevit's scaling, create the file `%APPDATA%\T3LabAI\ribbon_icons.disabled`. The Autodesk Forma, Autodesk Health, Bluebeam and T3Lab Assistant icons are unchanged.
- **View Sync** replaces Datum Sync and Crop Sync: several target views in one undo; a view that fails is undone alone.
- **Finish Floors** replaces Room To Floor and Door Threshold (Tools > Finishes).
- **Ribbon Tabs** replaces ManaTabs and Ribbon Names (Settings). Tab names and hidden tabs go back to Revit's own when Revit restarts.
- **Point Cloud to Model** moved into Tools > Modify.
- **Batch rename is one window** in Mana Views, Mana Styles and Mana Family: every new name and clash is shown before you apply.
- **Mana Sheets: Import Excel fills the grid first.** Check the yellow cells, then press Apply Changes.
- **Family Transfer copies into several open projects at once** (tick them under TO PROJECTS).
- **Excel is no longer needed for .xlsx files** in Mana Sheets, IFC-SG and Parameter Manager. Only old .xls files still need it.
- **Tools that change many elements ask first** and say how many. Mana Styles says which styles are in use before it deletes them.
- **Rebar Wizard and Clone Drawing** share one preset row; Save asks before it replaces a preset.
- **MCP Control shows what is on this PC, live:** only installed AI apps get a row, and every status refreshes every 3 s. The Settings tab groups "What AI apps may do"; changes apply from the next tool call.
- **The AutoCAD / Civil 3D server is now named `t3lab-cad-mcp`.** Connect replaces the old `t3lab-autocad` entry when it runs the T3LabCAD bridge. The add-in downloads from `thanhtranarch/t3lab_mcp-cad`.

### Fixed
- **Smart Purge listed line patterns, fill patterns and materials that were in use** and ticked them for deletion. Overrides on a single element and phase filters are still not checked; the row says so.
- **BatchOut did not open** ("Failed to parse XAML"). The question about sheets that crashed Revit before offers **Skip Them** again.
- **Mana Views: Excel export and import never worked.** An import now fills the grid and Apply writes it.
- **Mana Sheets** wrote a .csv file when it said Excel, and counted rejected rows as updated.
- **CAD to Elements: walls no longer break at doors and windows** (openings up to 3000 mm), and door jambs no longer turn into small walls.
- **Parameter Manager:**
  - Copy Values and Contains Manager use the project's units ("1200" is 1200 mm, not 1200 ft) and give the reason for each value not written.
  - Copy Values: your picked parameter no longer turns invisible, and searching keeps it.
  - Browse no longer shows a project parameter as **Shared** because of a name in your shared parameter file.
  - Parameter Loader knows which parameters the project already has, and sets your shared parameter file back.
- **Wall Cut Profile, Wall Adjust Base, Rebar Wizard and Text to Element:** after picking in the model, the next click could fail.
- **Family Manager:** a family that Revit did not load was counted as loaded. Reloading keeps the type values edited in the project. The thumbnail view opens again.
- **Property Line:** drawing a parcel and setting the location is one undo, not two.
- **AI apps:** `set_element_workset` says who holds the elements it could not move, and creating a wall, floor, ceiling or roof no longer reports success after Revit rolled it back.

### Removed
- **Split Elements**: its window opened three tools that were no longer part of T3Lab.
- **Wall Cut Profile:** the method "Edit Wall Profile", which did nothing.

## [2.10.0] - 2026-12-03

### Changed
- **AI apps no longer get late, duplicated changes:** a call that cannot start in Revit within 45 s (another call is still running) now comes back at once as "Revit busy, nothing ran", so the AI app can retry safely. Before, it could still run after the app had given up and retried. This used to work only while BIM Harness was in use.

### Fixed
- **MCP Control — "Connected" when the AI app could not start T3Lab:** an app now shows green only when its entry would also start on this PC (its Python and the T3Lab bridge exist). Otherwise the row says **Not working** and why, e.g. "no Python 3 on this PC" or "Python not found at C:\Users\…". **Connect** and **Connect All** read the file back after writing and name the reason for every app that is not ready, such as "Claude Desktop is running".

### Removed
- **BIM Harness** (task board for several AI apps, Harness button, MCP Control > Harness, Harness Studio, `t3lab_harness`): removed from T3Lab Lite.

## [2.9.0] - 2026-12-01

### Changed
- **T3Lab Assistant shows progress, not code:** a chat turn that uses tools now shows one **Steps 3 / 5** card with a T3Lab-orange progress bar. Each step is one line in words ("Place wall from (0, 10) to (5, 10) on L1, height 3") with a short result ("4 created"); no more JSON boxes. Hover a step for the exact request and result. Created elements get one "Select N elements" link.
- **T3Lab Assistant opens only when you click it:** the empty "not loaded yet" panel no longer takes space on the right every time Revit starts.
- **T3Lab Assistant uses its own colour ring** as its picture (it showed a blue "T3" badge), and the "working" line no longer starts with "● ● ●".
- **Agent Cursors bar no longer jumps:** ⚙ options open as a panel above the bar instead of inside it, so the bar's buttons stay where they are. The panel fades away 1.5 s after the click unless the mouse is on it (then 1.5 s after the mouse leaves). The bar also keeps its header in place when its feed gets shorter.
- **Agent Cursors are easier to read and follow** (when "On model" is on): each tag is a light tint of the agent colour with dark text (white text was hard to read on 9 of 16 colours) and names what the agent works on ("Wall 3450 × 200"). A new wall is drawn along its length. Between calls the cursor stays put and says "thinking" (the bar says "Waiting for the agent"). Two agents on one element stand side by side, tags keep clear of the bar, and when the agents stop, each cursor waits beside its last work for 20 s, then leaves. The goal line on the bar says when the last step was.

### Fixed
- **BatchOut — Save V/S Set failed on Revit 2025+** with "'IViewSheetSet' object has no attribute 'IsValidObject'". The set is saved and your print settings are put back.
- **"DialogResult can be set only after Window is created and shown as dialog"** after a second click on OK in a name / pick dialog (e.g. naming a View/Sheet Set).

### Added
- **Agent Cursors · Crew** (Settings > Agent Cursors > Effects, on by default): one call that works on several categories sends a helper cursor per category, named after the work ("Claude · doors"), never a made-up person.

## [2.8.0] - 2026-11-23

### Added
- **AI apps do whole T3Lab jobs without opening the window:** 23 tools for Claude, ChatGPT and the T3Lab Assistant — export sheets to PDF / DWG / DXF / DGN by Revit sheet set, worksets, purge, CAD imports, family transfer, rebar, BVBS, room floors, door thresholds, wall tools, room views, schedules through Excel, auto dimension, point cloud to model. Each one previews first (dry run), destructive steps still ask you in Revit, read-only mode still blocks every change, and a Revit error rolls the change back instead of leaving a dialog waiting for a click.
- **The AI checks its own work:** after a change, T3Lab reads the model back and tells the AI app when Revit does not show what the tool reported, so it does not say "done" by mistake. Exported files are checked too (`t3lab_verify`).
- **T3Lab from the command line:** AI agents with a terminal (Claude Code, Codex) can list T3Lab tools, read their help, call them and check the exported files without loading every tool into the chat; each call meets the same checks and Revit confirmations as from the AI app. Team recipes from Tool Hub now run over MCP too. See `docs/cli.md`.
- **Switch between open models without clicking:** with models A, B and C open in one Revit window, the AI app can bring any of them to the front (`switch_active_document`), Autodesk Docs / BIM 360 models included. `list_open_documents` says which ones can be switched (a model never saved cannot).
- **BIM Harness — several AI apps on one model:** one task board; a lead app (e.g. Claude) splits the work and the others (ChatGPT, Antigravity) take tasks. A write outside your task is refused, Revit calls wait in a fair queue, and the board shows in MCP Control (new Harness tab), on Agent Cursors, and in the new **Harness** button (Support panel) that opens Harness Studio. See `docs/harness.md`.
- **Agent Cursors move like a person:** the cursor glides and walks through the Revit UI (Project Browser, Properties) to what the AI is working on.
- **AI apps connect by themselves:** when Revit starts, T3Lab writes its entry into Claude Desktop, Claude Code, ChatGPT (Codex) and Antigravity if the app is installed and does not have the entry yet. Nobody has to open MCP Control and click Connect. Restart the AI app once so it loads T3Lab. An app that is not installed gets no file, an entry that is already there is not changed, and your other MCP servers stay. Claude Desktop must be closed when Revit starts (it is tried again at the next start). To turn this off, set `"auto_connect_clients": false` in `%APPDATA%\T3LabAI\mcp_paths.json`.
- **Claude Code in MCP Control:** a Claude Code row with Connect / Update, next to Claude Desktop. It writes `~/.claude.json`, so T3Lab is there in every project — no `claude mcp add` line to paste.
- **No Python on the PC? T3Lab gets one:** AI apps need Python 3 to reach Revit. When none is found and an AI app is waiting to be connected, T3Lab downloads the newest official Python (about 17 MB, in the background at Revit start, or when you click Connect) and unpacks it to `%APPDATA%\T3LabAI\python`. It is a private copy for T3Lab only: no installer runs, no admin right is needed, and Windows' PATH and app list are not changed. Delete the folder to remove it; `"auto_install_python": false` in `mcp_paths.json` turns it off.
- **MCP Control — Update downloads the newest AutoCAD / Civil 3D add-in:** with AutoCAD or Civil 3D picked, **Update** (or **Connect**) on an AI app downloads the latest T3LabCAD package and installs it right away — before, at most once every 10 minutes and without a word when nothing changed. The line under the buttons says what happened: installed, already the latest, or not updated (offline).

### Fixed
- **MCP Control — Update failed with "Claude Desktop is running" when nothing had to change:** the add-in is updated and the entry is left as it is.
- **MCP Control — Connect had no effect on Claude Desktop from the Microsoft Store:** that build keeps its settings in `%LOCALAPPDATA%\Packages\Claude_…\LocalCache\Roaming\Claude`, not in `%APPDATA%\Claude`, so Connect wrote a file Claude Desktop never reads and still showed "Connected". Connect now writes the file the installed build reads. If you connected before, click **Connect** once more.
- **MCP Control — the Revit entry disappeared from Claude Desktop:** Claude Desktop saves its settings when it quits, which removed an entry written while it was open. Connect now asks you to quit Claude Desktop first (tray icon → Quit), for Revit as it already did for AutoCAD.
- **T3Lab and T3Lab Lite installed together:** using a tool in one and then in the other no longer stops it with "Duplicate type name within an assembly", and a Lite tool never runs T3Lab's code by mistake.
- **Accented names (Vietnamese, French) over MCP:** saving settings, Excel table links and AI tool results no longer fail on them; CAD import names and Revit 2024+ element ids come through too.
- **BatchOut:** searching in Views mode emptied the list; the PDF24 queue row now shows its state.
- **AI app writes never land on another Revit window** after a time-out.
- **ChatGPT (Codex) entry:** Connect isolates its Python, skips the Microsoft Store placeholder and picks the newest Python.
- **Clone Drawing** stays modal after Pick in model.
- Point Cloud to Model creates roofs again; Room to Floor, Door Threshold and point-cloud elements are no longer reported when Revit rolled them back; Wall Adjust Base keeps both ends of a beam; Manage Worksets works on Revit 2022.0; Room views work on a non-English Revit.

## [2.7.2] - 2026-11-20

### Fixed

- **FamiGen Studio — the AI app still could not listen (2.7.1):** every FamiGen
  tool over MCP stopped with "unexpected token 'from'": the MCP server runs an
  older Python that could not read one line of the FamiGen schema file, and a
  number check it lacks would have failed next. Both fixed; a check now reads
  every file the MCP server loads the way that Python does.

## [2.7.1] - 2026-11-20

### Fixed

- **FamiGen Studio — the AI app could not listen (2.7.0):** "Copy listen
  command" led to a failed `famigen_wait_for_message` call: the MCP server
  could not load the FamiGen schema file. Fixed, with a check that keeps every
  T3Lab file loadable by the MCP server.
- **FamiGen Studio — layout:** the timeline line runs through the centre of
  every dot at any display scaling and the dots line up with the cards; the
  "Copy listen command" button sits on its own line; the links under the
  message box are gone (the listen command is in the chat and on the AI badge,
  "Copy prompt" is in Templates); the empty model list is hidden while an AI
  app over MCP answers; a finished step no longer shows twice.

## [2.7.0] - 2026-11-19

### Added

- **FamiGen Studio — try sizes before Revit:** type a value in the Types tab
  and the 3D model resizes the way Revit will flex it (labelled dimensions,
  locked faces).
- **FamiGen Studio — the right parameters for each category:** the Sizes tab
  grades the family against its category's standard sizes, type or instance,
  and the shared parameters in your Revit shared parameter file. **Apply
  standards** fixes type / instance and makes them shared, without the AI;
  **Make it parametric** asks Claude for the missing sizes. Offices can set
  their own list in `%APPDATA%\T3LabAI\famigen_profiles.json`.
- **FamiGen Studio — your AI app listens:** in Auto, an AI app connected over
  MCP answers first, then your Claude API key. Click **Copy listen command**
  and paste it once in the app: every Studio message is picked up by itself,
  no more "continue in FamiGen".
- **FamiGen Studio — progress you can follow:** the chat column is a timeline
  of what the AI does, step by step, on a glass panel.
- **FamiGen Studio — templates for every category** (56 in all).

### Changed

- **Agent Cursors — the bar shows each step in its action's colour:** the step
  that runs now is a block in the colour of what the agent does (read, create,
  modify, delete, view, export, code) with its icon; a failed step is red, a
  call waiting for your OK is amber. The call that runs and each call that
  waits get their own block. The last steps carry a stripe in the same
  colours, and each app's counts are also one small coloured bar.
- **Agent Cursors — more motion:** a new step slides in, its icon pops when
  the step changes, a failed step shakes, a running call sweeps across its
  block, and cursors fade in and out instead of jumping. The "Less motion"
  option is gone: it was on for everyone, so the cursors never moved.
- **Agent Cursors — the tag on the cursor shows the action as an icon** in
  front of the app's name.
- **Agent Cursors — three more Effects switches:** Trail (the path the cursor
  takes), Ripple (the ring where it clicks) and Labels (names, sizes and
  changed values on the model) can each be turned off, on the bar and in
  Settings. All three are on by default and need "On model".
- **Agent Cursors — Replay** now fills its block step by step and shows which
  step it replays.
- **Settings > Agent Cursors window, redrawn like BatchOut's Format page:** one
  card with the on/off checkbox in its header and, below it, the same groups
  and names as on the bar (Show, View, Selection, Effects, Bar). Unticking
  "On model" greys out what draws on the views. The benefits and drawbacks
  are a second, folded card instead of a long scrolling text. Not tried in
  Revit yet.

### Fixed

- **FamiGen Studio showed no models, no templates, and locked Send after the
  first reply:** the window's first message was lost while the page loaded.
- **FamiGen Studio:** one window border instead of two; Enter sends
  (Shift+Enter for a new line); Front / Right / Plan are flat drawings.
- **Agent Cursors — the bar could stay on "Working" for ever:** when a call
  ended with no view to show it in (the last document closed, a view window
  too small) or its drawing failed, the bar never learned that the call was
  over: it never went idle and Replay was refused. Every call now ends on
  the bar, and a drawing error no longer loses the step.
- **Agent Cursors — Replay filled the step list with copies** that all said
  "now" and pushed the real last steps out. A replay no longer adds to the
  list, and a new call from an AI app ends it.

- **T3Lab Assistant — "Mana Select" could not be opened by name (since 2.6.2):**
  the FamiGen button borrowed a helper from Mana Select, so the Assistant
  listed FamiGen under Mana Select's names as well and, with two matches,
  opened neither. FamiGen now has its own helper.
- **BatchOut — PDF24 printer reported every sheet as failed (since 2.4.2):**
  each page PDF24 had saved was marked "PDF24 saved no file", and after two
  sheets the rest were skipped, although the PDF files were in the folder.
  Saved pages now count as exported. When PDF24 really saves nothing, the run
  stops after two sheets instead of waiting two minutes for every sheet.
  Not tried in Revit with PDF24 Creator yet.

## [2.6.3] - 2026-11-19

Fixes every tool failing with "Duplicate type name within an assembly" or "cannot import name 'revit' from 'pyrevit'".

### Fixed

- **Every tool failed with "Duplicate type name within an assembly" or "cannot
  import name 'revit' from 'pyrevit'", even after restarting Revit:** usage
  tracking loaded a pyRevit module in the background on every click, which
  pyRevit 6.5 and 7.0 only allow on Revit's own thread, and the tool you
  clicked could then not load it either. T3Lab now loads that module itself,
  on Revit's thread, before the tool starts. Only people who had allowed usage
  tracking were affected; it is the likely reason tools were slow to open.
- **The error dialog blamed pyRevit > Reload and asked for a Revit restart:**
  neither was the cause. It now says to run the tool again and shows the first,
  real error in the details and in `%APPDATA%\T3LabAI\errors.log`.
- **pyRevit 7.0 and later — T3Lab edited pyRevit when it did not need to:**
  T3Lab patches pyRevit 6.5 so that Reload does not break its tools. pyRevit 7
  fixed that itself, but T3Lab patched it anyway. It now leaves pyRevit 7
  alone and takes its earlier patch out again.
- **FamiGen Studio (pyRevit 7) — the Studio window could fail to appear:** it
  was handed the silent stand-in T3Lab uses for the pyRevit output window in
  its other tools, which accepts every command and shows nothing. The Studio
  now always gets the real window.
- **Weekly update:** its "update ready" message is now prepared on Revit's
  own thread, so it cannot fail the way the first item did.

## [2.6.2] - 2026-11-19

FamiGen Studio: chat with Claude to create Revit families and review them in 3D (needs pyRevit 7.0+).

### Added

- **FamiGen Studio (needs pyRevit 7.0+; the chat needs 7.1+):** the FamiGen
  button opens a chat-and-3D window. Describe a family or drop a photo / PDF;
  Claude builds it, you review it, then Create Family. Shift+Click opens the
  classic window.
- **FamiGen — families that resize and vary:** family types, reference planes,
  labelled dimensions, locked faces, repeated parts and detail levels. Four
  new categories: Pipe Accessory, Duct Accessory, Sprinkler, Electrical Fixture.
- **FamiGen — closer to your picture:** Claude writes down what it sees, models
  it, then compares a render from the picture's own camera. New **Ref** view.
- **FamiGen — every Revit form:** Extrusion, Blend, Revolve, Sweep, Swept Blend
  and voids, plus a `Tube` form for curved rods and pipes with real elbows.
- **FamiGen — models that make sense:** FamiGen checks that parts really touch,
  joints meet, stairs and slides land at both ends, routes stay clear, and
  pipes and basins are hollow. Claude fixes what it finds before you see it.
- **FamiGen — AI apps over MCP:** Claude Desktop / Code and ChatGPT can work
  with FamiGen; Studio switches to them by itself.

### Changed

- **FamiGen Studio look:** T3 design system, one T3 title bar, and a
  Revit-style Properties panel and parts tree.

### Fixed

- **FamiGen (classic window) — the Family JSON box was one line high:** it now
  fills its panel.
- **MCP Control — "module 'core.paths' has no attribute 'atomic_write'":**
  after an update installed while Revit was open, MCP Control kept an old copy
  of the settings code in memory and could not configure Claude Desktop,
  ChatGPT (Codex) or Antigravity. It now loads the new copy by itself.
- **Model Auditor, Mana Sheets — raw "cannot import name 'revit' from
  'pyrevit'" traceback:** these tools now show the T3Lab error dialog, which
  says to restart Revit, and log the error to `%APPDATA%\T3LabAI\errors.log`.

## [2.6.1] - 2026-11-18

BatchOut no longer fails with "Duplicate type name within an assembly", and the error dialog now tells you when Revit needs a restart.

### Fixed

- **BatchOut — "Duplicate type name within an assembly":** BatchOut's Revit
  event handler now gets a new .NET type name each time it loads, so BatchOut
  no longer fails when its code is loaded a second time in the same Revit
  session.
- When Python in a Revit session was reloaded (pyRevit > Reload, an extension
  switched off and on, or an update without a restart), the error dialog now
  says to restart Revit instead of "Try again". This covers "Duplicate type
  name within an assembly" and "cannot import name 'revit' from 'pyrevit'".

## [2.6.0] - 2026-11-18

Agent Cursors now show only the bar by default, stay on screen beside your AI app, and slow Revit down less.

### Changed

- Agent Cursors show only the bar by default: the agent, its goal and tasks,
  the current step and the last steps. No cursor, boxes or effects on the
  model, and no view switching, zooming, selecting, tiling or Glow. Turn on
  **On model** (options on the bar, or Settings > Agent Cursors) to get them
  back.

### Fixed

- Agent Cursors stay on screen while you work in the AI app next to Revit.
  They hide only when Revit is minimized or another window covers its views,
  and no longer flash up on every step.
- Boxes and the cursor land on the right element after Follow opens a view or
  Tile rearranges the views: Agent Cursors wait for Revit to finish the layout,
  and drop boxes drawn for the old layout.
- The cursor no longer jumps ahead mid-glide when the views change.
- Faster steps with Glow on: the view is redrawn only when the outlined
  elements change, not on every call.

## [2.5.1] - 2026-11-17

Agent Cursors no longer show an extra "Claude" cursor next to the AI app you use.

### Fixed
- **Agent Cursors — an extra "Claude" / "AI app" cursor next to your AI app:** when a step failed, or the AI app listed or switched documents, the T3Lab connection made a check of its own ("Listing open documents") and it was drawn as a second AI app. That check no longer draws a cursor, and every step of your AI app carries its name.

## [2.5.0] - 2026-11-17

Agent Cursors name the AI app you really use, and leave the model when it stops.

### Fixed
- **Agent Cursors — the wrong AI app name ("Claude" while using Antigravity):** a step that came without an app name was labelled "Claude". The name now comes from the app that started the connection (Antigravity, Claude Desktop, ChatGPT / Codex, Cursor), so it is right without connecting again; a step with no name at all reads "AI app". Restart Revit, then restart the AI app.
- **Agent Cursors — they stayed after the AI app stopped:** when the AI app goes quiet, its cursor, the boxes and the orange Glow outline now leave the model; **Keep bar** keeps only the bar (folded). They come back on its next step.

## [2.4.5] - 2026-11-17

Agent Cursors show the right AI app name: Antigravity is no longer shown as Claude.

### Fixed
- **Agent Cursors — the wrong AI app name:** Antigravity showed as "Claude". MCP Control's Connect now writes which app it connects (Claude Desktop, ChatGPT (Codex), Antigravity) into that app's settings, and the cursor and the bar use that name. Apps connected before this update show **Connect** again in MCP Control: click it once. An app that sends no name shows as "AI app" instead of a guess.

## [2.4.4] - 2026-11-17

Agent Cursors show the work on the model: one cursor per AI app, readable names, and the elements it builds highlighted as it goes.

### Changed
- **Agent Cursors — one cursor per AI app:** an app no longer leaves a second, faded cursor behind for each kind of action; its one cursor moves on and the action only tints the left edge of its tag.
- **Agent Cursors — readable names and tags:** Claude Desktop's agent mode shows as "Claude" instead of `local-agent-mode-t…`, other unknown apps get a clean name ("Acme Bot"). A tag flips to the left of or above its pointer near the edge of the view instead of being cut off, and two tags never cover each other.
- **Agent Cursors — the work shows on the model:** elements a call names are framed while it runs and the cursor goes to them. What the AI created or changed — also from code, which reports no ids — is highlighted for a few seconds with a chip ("Walls ×3 created") and a dotted line joining new elements in the order they were made (not with Less motion).
- **Agent Cursors — calmer reads:** a call with no element ("Listing levels") scans next to where the cursor last worked instead of jumping across the view; a new cursor starts in the middle of the view.

### Fixed
- **pyRevit "Routes servers failed activation" (WinError 10013) at Revit start:** pyRevit's Routes server used port 48884, the same port as the T3Lab MCP server. T3Lab now moves Routes to port 48870 when it is switched on, on every pyRevit version (6.x and 7.x); nothing changes when Routes is off.
- **Agent Cursors — boxes in plans and sections:** element boxes could be missing in plan and section views (they were only reliable in 3D).

## [2.4.3] - 2026-11-17

A new Agent Cursors bar with a minimal cursor and a Pause button, and Connect keeps the AutoCAD add-in up to date.

### Changed
- **Agent Cursors — new bar and a minimal cursor:** the cursor is a small pointer with one tag ("Claude · Moving 12 walls") instead of an arrow with two labels. The bar shows each AI app (its pointer is its avatar), a status (Working 8 s, Waiting for your OK, Paused, Idle), the goal with its progress, what runs now and the values it changed, and the last 3 steps; the 7 option chips moved into ⚙ Options. It follows Revit's light or dark theme, can be dragged anywhere (double-click puts it back) and folds to one line after 10 s without a call (the mouse opens it; Allow / Deny show on that line). Many targets get one frame round them all.
- **Agent Cursors — every option on by default:** Follow, Zoom, Select, Tile, Less motion, Glow and Keep bar start switched on. An option you already turned off stays off.
- **Agent Cursors — Pause:** ⏸ on the bar holds every model change until you click ▶; read-only tools keep running and the AI app is told it is paused.
- **Agent Cursors — Glow turns itself off** when Revit cannot draw it, with a note on the bar, instead of failing on every call.
- **Agent Cursors — options in the Settings dialog:** Settings › Agent Cursors now shows a checkbox for each option (Follow, Zoom, Select, Tile, Less motion, Glow, Keep bar) instead of a line of text. Tick what you want and click Turn On; when the cursors are on, the same dialog saves your changes or turns them off.
- **MCP Control — Connect keeps the AutoCAD add-in up to date:** with the add-in already installed, Connect also fetches the latest release (at most every 10 minutes; offline it just connects) and says when it updated it. The add-in's ribbon buttons have new icons that follow AutoCAD's light or dark theme.

## [2.4.2] - 2026-11-17

MCP Control installs the AutoCAD / Civil 3D add-in for you when you click Connect, and BatchOut exports with PDF24 again.

### Added
- **MCP Control — Connect installs the AutoCAD add-in:** pick AutoCAD or Civil 3D and click Connect: MCP Control downloads the T3Lab add-in (T3LabCAD) from GitHub and installs it for every AutoCAD and Civil 3D from 2022 to 2027, then connects your AI app. Restart AutoCAD once after the first install. Step 1 also lists the versions found on this PC. Civil 3D uses the AutoCAD add-in (`t3lab-autocad`).

### Removed
- **MCP Control — Navisworks, 3ds Max and Inventor** are no longer in the app list: only apps whose T3Lab add-in Connect installs in one click are shown (Revit, AutoCAD, Civil 3D).

### Fixed
- **BatchOut — PDF24 printer:** export failed with "The PrintToFile property cannot be set to false while the printer is Virtual". When Revit treats PDF24 as a virtual printer, BatchOut now prints to a file and turns it into a PDF with the Ghostscript that comes with PDF24; your printer's Print to file setting is put back afterwards.

## [2.4.1] - 2026-11-17

MCP fixes: AI-app tool calls no longer hang, Connect never wipes your AI-app config, Vietnamese names reach Revit intact, and read-only mode is enforced everywhere.

### Fixed
- **AI apps — every tool call hung for 2 minutes:** calls from Claude Desktop, ChatGPT (Codex) or Antigravity waited 120 s and then failed with "still running in Revit", and other calls queued behind them. The T3Lab Assistant was not affected.
- **MCP Control — Connect could wipe your AI-app config:** a Claude Desktop or Antigravity config saved with a BOM (Notepad, PowerShell), a comment or a trailing comma, or a Codex `config.toml` with a non-UTF-8 character, was replaced by the T3Lab entry alone, losing your other MCP servers and settings. Such a file is now read (BOM) or left untouched with a message saying what to fix.
- **MCP Control — "App switch failed: no attribute '_configure_all_btn'"** when picking another app in the Connect tab.
- **AI apps — Vietnamese text:** view, sheet and parameter names such as "Tầng 1" or "Đường ống" reached Revit garbled, and some characters closed the connection.
- **AI apps behind a proxy:** with a system or company proxy, Revit showed as "not reachable" and MCP Control showed the server as "Stopped" while it was running. Local calls to Revit no longer go through a proxy.
- **Read-only mode:** AI apps could still call the teaching and training tools (change teaching settings, start a fine-tune) while read-only mode was on. They are now blocked like every other change.
- **T3Lab Assistant — tools missing after turning on MCP read-only mode:** MCP Control's read-only mode and toolsets are for AI apps only; the Assistant now always keeps its full tool list (e.g. `place_wall`).
- **AI apps — placing elements by type name:** `place_wall` with a wall type, placing point-, line- and surface-based families, listing family types and finding title blocks failed with "Name" or "type not found".
- **MCP Control — Antigravity path:** opening MCP Control before Antigravity created its config pinned a path Antigravity never reads, so Connect showed "Connected" with no effect. The live path is now used.
- **MCP settings file:** `mcp_paths.json` (read-only mode, code execution, paths) is written safely, so two writers at once can no longer erase your security settings; a file that cannot be read is kept as `mcp_paths.json.unreadable`.
- **T3Lab and T3Lab Lite on one machine:** they no longer overwrite each other's MCP bridge at every Revit start.
- **AI apps — tool list after a reload:** when Revit answered with an error, AI apps saw only 3 tools until they restarted; they now get the last known list.
- **Agent Cursors — broken icon on the bar:** icons on the bar fall back from Segoe Fluent Icons to Segoe MDL2 Assets, so none shows as an empty box; the "next" mark of a task list uses an icon every Windows version has.

## [2.4.0] - 2026-11-17

Agent Cursors (see what AI apps do and answer them on the bar), a data hub AI apps can read with Revit closed, PDF24 for BatchOut, MCP Control in one Connect tab, and the Assistant asks your name.

### Added
- **Agent Cursors (Settings → Agent Cursors):** see what AI apps do in Revit. One coloured cursor per app and action (Read, Create, Modify, Delete, View, Export, Code) moves to the elements it works on, with an effect per action: new elements grow in, edits pulse, deletes show a red cross, moves leave a ghost. The cursor moves to each element and clicks it, a read or review scans the view, captions say what the AI does in plain English ("Moving elements · 3 elements"), boxes name the element ("Walls · 1200 × 300"), and the bar lists the last 5 steps. New: the AI can show its goal over the model, changed values show as "Mark: A-101 → A-102", long calls say "Working 8 s", a call waiting for your OK pulses amber, two AIs editing the same element flash red, off-screen targets get an edge arrow, and when the AI goes idle the bar shows a summary with **Select touched** and **Replay**. The bar also has **Less motion**, **Speed** (Calm / Normal / Fast) and an experimental **Glow** that outlines the touched elements inside 3D views (off by default). **Follow** opens the views the AI works in, **Zoom** brings off-screen elements into view, **Select** and **Tile** are optional. Off by default; the bar at the bottom of the view switches the options.
- **MCP Control — one Connect tab for Revit and other Autodesk apps:** pick the app (Revit, AutoCAD, Civil 3D, Navisworks, 3ds Max, Inventor), then connect Claude Desktop, ChatGPT (Codex) or Antigravity to it; the manual JSON / TOML / `claude mcp add` entry is folded at the bottom. AutoCAD connects through the T3LabCAD add-in (`t3lab-autocad`); the other apps connect once their T3Lab add-in is installed. The Setup, Manual Config and AutoCAD tabs are merged into this one.
- **BatchOut — Skip image reference files (DWG):** export DWG without the logo/image files Revit writes next to it. Off by default; saved in the profile.
- **Agent Cursors — tasks and your OK on the bar:** an AI app can list its tasks (`t3lab_narrate`); the bar ticks them off and the cursor names the task it is on ("Step 2/4 · Number the risers") instead of the tool name. Code is named by its description or by what the code does ("Editing stairs"), not "Running code in Revit". When an AI app needs your OK (code, deletes, sync…), the question appears on the bar with **Allow** / **Deny** (and **Details** for the code) instead of a Revit dialog, so Revit stays free. With the cursors off, the Revit dialog is used as before, and the first time an AI app works while they are off, T3Lab offers to turn them on (once per session).
- **Agent Cursors — Keep bar:** on by default; the bar and the dimmed cursors stay on screen between calls instead of blinking off and on.
- **Data hub (MCP tool `t3lab_hub`):** ask your AI app to "publish this model to the hub", then ask about it any time, even with Revit closed — counts by category or level, filters on parameters, and what changed since the last publish. Answers are small, so they cost few tokens. Stored on this computer in `%LOCALAPPDATA%\T3Lab\hub`; the hub never changes a model. See [docs/data-hub.md](https://github.com/thanhtranarch/T3LabLite/blob/main/docs/data-hub.md).
- **BatchOut — PDF Engine:** PDF options → Output Settings → PDF Engine: **Revit (built-in)** or **PDF24 printer**. With PDF24 Creator installed, each sheet is printed to PDF24 and saved straight into the output folder under the BatchOut file name; your PDF24 settings are put back afterwards. Combine joins the pages with pdf24-DocTool. Saved in the profile.

### Changed
- **T3Lab Assistant — your name:** the Assistant no longer greets everyone with a built-in name. The first time it opens it asks what to call you (once), or keeps the name you set in an earlier install. Change it in LLMs Setting → General. Saved in its own file, `%APPDATA%\T3LabAI\t3lablite_user.json`.
- **LLMs Setting → Models:** Model Selection is gone — Claude picks Haiku, Sonnet or Opus for each request (General → Auto model). Custom keeps its model name box.
- **MCP bridge kept up to date:** every Revit start refreshes the MCP bridge files AI apps use, so new MCP tools reach them after a restart of the AI app, without opening MCP Control. T3Lab and T3Lab Lite on one computer no longer overwrite each other's bridge.
- **Faster opens:** Visual & Styles opens without reading the whole model (the Color Splasher tab loads when you open it), and CAD to Elements shows its window first, then reads the DWG layers.

## [2.3.0] - 2026-11-04

BatchOut export report and shareable profiles, usage statistics that ask first, and an MCP option to run AI code without the Yes/No dialog.

### Added
- **BatchOut — export report:** after each export, BatchOut saves `BatchOut_Report_<date_time>.xlsx` (or `.csv`) in the output folder, one row per sheet/view and format: number, name, revision, status, why it failed, file path and size. Turn it off or pick CSV in the Queue step → Report.
- **BatchOut — profiles:** the Queue step has a Profile row. Pick a saved profile to apply it, **Save As** to keep the current settings (save to a shared folder for your team), **Import** to load a profile from any folder.
- **MCP — turn off the code dialog:** MCP Control → Advanced → Security has a new "Ask in Revit before each run" box under "Let AI apps run Python code". Untick it and code from AI apps runs with no Yes/No dialog in Revit. The code dialog itself also has a "Don't ask again for AI code" tick box; tick it and click Yes to stop the dialog. Tick "Ask" again to bring it back.

### Changed
- **Usage statistics now ask first:** nothing is sent until you choose **Allow** in a one-time question on the first Revit start (Vietnam's Personal Data Protection Law 91/2025/QH15). What is sent is smaller too: a random install ID instead of one built from your Windows user and computer name, a code instead of the model name, and no prompts, free text, e-mails, phone numbers or user folders. See [docs/PRIVACY.md](https://github.com/thanhtranarch/T3LabLite/blob/main/docs/PRIVACY.md).

## [2.2.0] - 2026-10-25

LLM fixes from `t3lab-revit-api` (no silent switch to another AI vendor, real timeouts and retries, API keys that work in both T3Lab builds), Gemini and Custom providers, project memory shared with Claude, and MCP protocol 2026-07-28.

### Added
- **Project memory shared with Claude:** the T3Lab Assistant and AI apps (Claude Desktop, Claude Code ...) now use one project memory. AI apps search it with the new MCP tool `t3lab_memory` (also the resource `t3lab://memory/project`) and save conventions with `t3lab_memory_save`; the Assistant sees them in its next chat. Claude Code's memory of the folders linked to the project (CLAUDE.md, auto memory) is searched too, read only — switch it off in LLMs Setting → General.
- **T3Lab Assistant — smaller prompts:** a long memory, or one with Claude Code notes, now reaches the prompt as an index (newest facts + counts) and the Assistant looks up the rest with `recall_memory` when the task needs it, instead of carrying every fact in every message.
- **MCP protocol 2026-07-28:** AI apps on the newest MCP version connect without a handshake (`server/discover`), next to apps on 2025-11-25 … 2024-11-05. Both work with Revit closed.
- **MCP resources and prompts:** every wiki page is an MCP resource (`t3lab://wiki/<page>`) you can attach in the AI app, and three prompts start the common jobs: `complete-drawings`, `issue-drawings`, `model-health-check`.
- **MCP toolsets (MCP Control → Advanced → Security):** Full, Standard (no teaching tools) or Documentation (read, views, sheets, annotation, export — nothing that models or deletes). Fewer tools = fewer tokens per request.
- **T3Lab Assistant — remote MCP servers (Claude):** LLMs Setting → Models → Remote MCP servers adds tools from MCP servers on the internet (https), run through Claude's MCP connector. Tokens are stored encrypted like API keys.
- **LLMs Setting — Gemini (Google):** models listed live from your key, vision and tools, Deep reasoning maps to Gemini's reasoning effort.
- **LLMs Setting — Custom (OpenAI-compatible):** OpenRouter, Azure OpenAI, Groq, Mistral, xAI or a company vLLM / LiteLLM server with a Base URL, optional key and model name (Azure `api-key` header detected automatically).
- **Batch Link — link from Autodesk Docs:** Link Models links cloud models straight from Autodesk Docs (path type Cloud), never their Desktop Connector copy — the default when the open model is a cloud model. A Desktop Connector folder narrows the list. **Manage Links → Switch to Cloud** re-points disk / Desktop Connector links to the same cloud model, keeping placement and worksets.
- **Batch Link — View Display → Copy to This View:** copies a view template's RVT link display, Model and Annotation category tabs included, onto the active view, and warns when the view's own template controls its link display.
- **MCP security (MCP Control → Advanced → Security):** read-only mode for AI apps; Revit asks Yes/No before an AI app deletes, purges, ungroups, syncs, saves as or closes without saving; `send_code_to_revit` shows the code and asks first (or can be turned off). The T3Lab Assistant is not affected.
- **MCP `run_batch` tool:** several edits run as one Revit undo step and are all rolled back if one fails.
- **MCP:** tools are listed with `readOnlyHint` / `destructiveHint` annotations; `ping` and protocol versions up to 2025-06-18.
- **Construction wiki & drawing rules for AI apps:** 8 new pages — when a sheet is finished and how to finish it with T3Lab tools, what architectural, structural (rebar notation, bar schedule) and MEP drawings must show, a check before issuing drawings, paper sizes / scales / line weights / symbols / title block, drawing set order and design stages, and a Vietnamese–English–Revit glossary. AI apps read them with the new read-only `t3lab_wiki` tool, and Revit's MCP server now tells them to read the drawing rules before drawing work. The T3Lab Assistant uses the same pages as skills.

### Changed
- **LLMs Setting — Save Key checks the key first:** a key the vendor rejects is never saved. The key box shows only the last 4 characters (`••••••••abcd`), a failure says what failed, where and what to do next, and you are warned if Windows could not encrypt the key. Picking a model saves it (no Save Model button).
- **LLMs Setting — keys from environment variables:** with no key saved, `ANTHROPIC_API_KEY`, `OPENAI_API_KEY` or `DEEPSEEK_API_KEY` is used (read only, never written to settings.json).
- **API keys:** plain keys left by an older build are encrypted once when Revit starts, not on every read.
- **Token usage and cost** are recorded for OpenAI streamed agent turns and for DeepSeek, Ollama and LM Studio too.
- **Tool Hub:** unchanged since 2.1.0 (the LLMs Setting tab and `/toolhub` keep working with the new key handling).
- **OpenAI:** agent replies stream live; GPT-5 / o-series reasoning models get the right token-limit parameter and Deep reasoning → high effort; image, audio and codex models are hidden from the list. A provider that rejects a request parameter is retried without it instead of failing the turn.
- **T3Lab Assistant dead code removed (~400 lines):** the switched-off reply action bar ("Try again", 👍/👎), the unwired Reset Chat handler, and the never-called `parse_command` / `parse_command_local` chain with the local model's old JSON prompt. No visible change.
- **T3Lab Assistant code split:** `T3LabAssistantDialog.py` went from 11,930 to about 6,740 lines; helpers and seven method groups (sessions, projects, commands, documents, plans, spellcheck, tool cards) moved to `lib/GUI/assistant/`. No behaviour change intended. `docs/assistant-request-paths.md` maps every path a chat message can take.
- **MCP:** the server reports the extension version (from `version.txt`) instead of 1.0.0.
- **MCP confirmations say what the AI is doing, not how much code it sends:** `send_code_to_revit` now asks in Revit with the purpose of the code, e.g. *Run AI code in Revit: Add prefix A- to sheet numbers?*, and lists what T3Lab finds in the code: deletes, parameter changes, created elements, categories, transaction names, and file or network access. It no longer shows "N line(s) of IronPython". Other confirmations name the change too (*Delete 3 elements (id …)?*, *Close "Tower A" without saving?*). AI apps now send a one-line `description` with their code. In the T3Lab Assistant, tool cards and approval cards show the same summary instead of raw JSON.
- **File task watcher** (`task.json` / `task.py`) no longer starts on its own: it runs code with no token. Click **Start Watcher** once to turn it on for later sessions. A task file left from before is never run.
- **Usage tracking** no longer sends code, secrets or full paths (paths go as the file name only). README now lists it under Network Traffic.
- **Wall Cut Profile:** new window in the T3 layout. Openings now come from elements of the open model; tick **Include linked models** to add Revit links, and tick as many links as you need (all are ticked at first, **Pick Links** picks them in the view). With it off, links are not used.

### Removed
- **MCP point cloud tools** (`list_point_clouds`, `analyze_point_cloud`, `detect_point_cloud_elements`): no AI app called them since usage tracking began. Scan-to-BIM stays in the **Point Cloud to Model** button.

### Fixed
- **API key shared with t3lab-revit-api no longer fails with 401:** both builds keep keys in `%APPDATA%\T3LabAI\settings.json`. Lite 2.0.0 sent the encrypted `dpapi:` text to the vendor as the key and saved plain keys over encrypted ones. Lite now reads and writes the same Windows-encrypted keys (DPAPI, current Windows user) as t3lab-revit-api, and a key saved on another Windows account says "Saved key can't be read on this Windows account — paste it again" instead of being sent.
- **No silent switch to another AI vendor:** when the chosen provider fails, the Assistant shows the error instead of sending your Revit context to a provider you did not pick. A local model (Ollama, LM Studio) never falls back to a cloud one.
- **Timeouts and retries:** every request has a real timeout; 408 / 429 / 5xx / "overloaded" replies are retried twice with backoff (`Retry-After` honoured). **Stop** in the Assistant aborts the request at once, and the agent's time budget ends a hung request as a timeout.
- **Dropped streams:** an answer cut off mid-stream continues from where it stopped instead of starting again; an agent turn the server ended early shows the "dropped mid-request" warning with Retry.
- **T3Lab Assistant:** when its language module cannot load (a broken install), a message the Assistant cannot answer gets the setup guidance instead of an error bubble (`keyword_parse` was undefined there).
- **T3Lab Assistant:** opening the Assistant no longer logs "Local engine offer failed" every time (it called a method that never existed).
- **MCP:** the port set in MCP Control is used again (48884–48894); the Manual Config snippet is valid JSON and matches the app setup; `tools/list` no longer waits behind a slow tool call; a call that timed out says whether it may still finish; failed tools are flagged `isError`; Claude no longer needs a restart when Revit created the token after it.
- **ManaSched:** text cells with Excel's Accounting format no longer show a stray `_(` … `_)` around the text in Revit. `[Red]`-style colour codes and `\` escapes in text formats are no longer printed either.
- **ManaSched:** Excel / Google Sheets cell borders now show in a schedule. Grid lines stay on (Revit hides every header border when they are off), borders use the line style's category id, and a line Excel saved on only one of two neighbouring cells (e.g. a header row's bottom border) reaches both.

## [2.1.0] - 2026-10-19

ManaSched v2 and the latest T3Lab Assistant, copied from `t3lab-revit-api`, plus the PDF Markup split button.

### Added
- **ManaSched v2 — Excel / Google Sheets tables in Revit** (Annotation & Data › manaData):
  - Import an Excel range as a schedule, drafting view or legend with its formatting (fonts, colours, borders, merged cells, column widths and row heights) and keep it linked to the file.
  - Pick the sheet and the cells in an Excel-like viewer.
  - Paste a Google Sheets link (normal, Publish-to-web or bare id) or browse to a `.gsheet` shortcut. No sign-in: the sheet must be shared "Anyone with the link" or published. Downloads are cached in `%APPDATA%\T3LabAI\gsheets`.
  - **Linked Tables**: see which tables are out of date ("Sheet changed", "Offline"); Update Tables, reload from another file, or unlink.
  - Schedule data round-trip: export schedule values to Excel, edit them, import and review every change, then apply in one undo step.
- **Tool Hub in the Assistant**: sign in with the e-mail link or the 6-digit code, synced tool catalog with offline search, `/toolhub` and `/save-tool` commands, tool recipes, and a `find_tools` search the model can call. LLMs Setting has a new **Tool Hub** tab (sign in, sync, my tools, search in one window).
- **Assistant — model per role**: the newest model of each provider by default; auto model switch (Haiku pre-reads, Sonnet/Opus take complex turns); cost in USD per turn and a daily budget.
- **Assistant — per-chat memory** (Claude Projects-style) and a context window sized to the selected model.
- **What's new popup**: the first Revit start after an update shows what changed in the new version, once per version (after skipped updates, every release since the last one shown). "Open the full changelog" opens this file on GitHub.
- **PDF Markup split button** (Support › Cloud Links): **Bluebeam Status** now shares a split button with the new **T3Lab PDF Markup**, which opens [T3Lab PDF](https://pdf.t3lab.space/) (offline PDF markup for drawings) in the default browser. The button used last stays on top, also after Revit restarts (saved when Revit closes, in `%APPDATA%\T3LabAI\ribbon_state.json`).

### Changed
- **Assistant**:
  - History budget = model window minus the measured fixed part (system prompt + tools), not a fixed share.
  - Large tool results are capped (32k cloud / 4k local) and old results inside a turn are folded; the full result is kept on disk.
  - Cloud answers up to 16k/32k tokens, 10-minute stream timeout, and the agent loop can pause.
  - Claude tool search + `defer_loading` keeps the cloud tool list short.
  - The model chip follows provider changes made outside the pane; no offline answers when Claude is configured.
  - Pure UI updates are posted with `BeginInvoke`, so the pane no longer blocks Revit while it streams.
- **API keys** in `%APPDATA%\T3LabAI\settings.json` (and the Tool Hub session) are now encrypted with Windows DPAPI for the current user. Existing plain keys keep working.
- `Bluebeam Status` moved into `CloudLinks.stack/PDFMarkup.splitbutton`. A copy-over update moves the old `CloudLinks.stack/Bluebeam Status.urlbutton` folder to `_retired_ribbon` on the next Revit start.

## [2.0.0] - 2026-10-09

Major milestone release achieving complete feature, UI, and architectural parity with `t3lab-revit-api`. Consolidates the complete toolset into a streamlined 6-panel ribbon layout, introduces the all-new "T3 Space Line" vector icon standard, brings comprehensive pyRevit engine reload and startup protection, registers the native T3Lab Assistant dockable pane, and enhances stability across all dialogs—all while fully preserving T3Lab Lite's zero-click weekly auto-updater and privacy-first usage tracking.

### Added
- **Full Ribbon Parity with `t3lab-revit-api`**:
  - **Rebar & Assembly Panel**: Complete structural detailing suite containing Cast Unit Manager (assembly grouping & mark sequencing), Clone Drawing (intelligent assembly drawing propagation), Rebar Check (data consistency & host validation), BVBS Export (BF2D machine format generation with checksum verification), and Rebar Wizard (parametric beam, column, and footing reinforcement).
  - **Standards & Families Panel**: Dedicated BIM management suite including ManaStyles (pattern, line, and coordinate management), ManaWorkset (bulk workset rules and automated view filter generation), ManaLoca (real-time XYZ positioning grid), ManaGroup, BatchLink (with staged link-to-workset assignment), ManaFami (batch family/type renamer and loader), Family Transfer (cross-model family copying), FamiGen (generative family authoring), and Model Auditor.
  - **Annotation & Data Panel**: Integrated data suite merging Mana (AutoDimension, ManaDWG, ManaSelect), manaData (ManaContains, ManaPara, ManaSched with display unit sync), ManaAnno (text & dimension management), Make Pattern (vector hatch studio & `.pat` export), and IFC-SG Suite (CORENET X compliance & subtype mapping).
  - **Model & Datum Panel**: Full modeling suite with CAD to Elements, Point Cloud modeling, and Tools stack pulldowns for Finishes (Room To Floor, Door Threshold, Tile Layout), Reference (Image to Drafting, Property Line, Text to Element), and Modify (Auto Join, Split Elements, Wall Cut Profile, DatumSync, Auto Adjust Base Offset).
  - **Views & Sheets Panel**: Comprehensive documentation workflows with BatchOut (batch PDF/DWG/NWC exporter with live progress monitoring and export queue), ManaViews (bidirectional Excel schedule & view sync), ManaSheets, and ViewTools (SheetGen room-to-sheet generator, CropSync, PDF Import).
- **T3Lab Assistant Native Dockable Pane**:
  - Seamlessly registers as a native Revit `DockablePane` at startup using a lightweight IronPython host (`assistant_pane.py`), docking flush next to Revit's Properties pane.
  - Modeless GIL pumping ensures CPython worker threads and streaming LLM responses run smoothly without locking Revit.
- **Dynamic Assistant Greetings & Thread Input Lock**:
  - Non-repeating contextual greetings in both English and Vietnamese based on time of day (`lib/GUI/AssistantGreetings.py`).
  - `ThreadInputLock` utility (`lib/GUI/InputLock.py`) safely disables window interactions during long-running background operations.
- **MCP Server & Intelligence Modules**:
  - Self-healing MCP HTTP server (`mcp_ipy_host.py` / `Services/mcp_service.py`) hosted in IronPython to prevent GIL stalls, with automated bridge deployment to `%APPDATA%\T3LabAI\bridge.py`.
  - Zero-network file-based task watcher (`core/file_watcher.py`) watching `~/T3Lab_AI_Data/task.json`.
  - Advanced intelligence graph, planning, local assistant memory, and office text knowledge extraction.

### Changed
- **Redesigned Ribbon Icons (T3 Space Line Standard - Icon Standard 09)**:
  - All ribbon button icons across all 6 panels completely redesigned and audited against the T3 Space Line standard (52 vector icons, 0 errors, 0 warnings).
  - Features 2px stroke geometry, round caps and joins, integer-aligned paths, and adaptive light/dark palettes (`#000000`/`#F2F2F2` ink, `#666666`/`#A3A3A3` secondary, and `#EA680C`/`#FF8A3D` brand orange accent).
  - Cloud service links (Forma, Autodesk Health, Bluebeam) and T3Lab Assistant mascot icons preserved and locked.
- **Streamlined 6-Panel Ribbon Architecture**:
  - Reorganized panels into a logical workflow order: Support, Standards & Families, Model & Datum, Rebar & Assembly, Annotation & Data, Views & Sheets.
  - Added dedicated Settings pulldown under Support panel housing Feedback, MCP Control, LLMs Setting, ManaTabs, Ribbon Names, BG Theme, and Check Update.
- **Unified Modern UI Design System (`T3Standard`) Across 40+ Dialogs**:
  - Consistent window borders, modern headers, standardized footer bars (`T3.FooterBar`), status pills (`T3.StatusPill`), and callout banners (`T3.Callout`) implemented across all extension WPF windows.
- **Safe pyRevit & Revit Engine Startup**:
  - **Automatic Reload Patch** (`lib/pyrevit_patches.py`): Scans and automatically patches pyRevit `sessionmgr.py` on Revit 2025+ so pyRevit Reload operations no longer shut down the CPython engine ("This property must be set before runtime is initialized").
  - **PYREVIT_CPYVERSION Integer Sanitization** (`startup_fix_cpyversion.py`): Rewrites dotted version strings ("3.12.3" -> "3123") at startup to prevent `FormatException` Command Failure errors on pyRevit < 6.5.0.
  - **Startup Diagnostics & Mismatch Detection**: Validates Revit version compatibility (2022-2027), tests CPython engine DLL loads, and detects Python library vs runtime engine assembly mismatches with clear user instructions.
- **Weekly Auto-Update Preserved (Lite-Only)**:
  - Non-blocking weekly auto-update (`lib/core/updater.py`, `lib/core/update_schedule.py`) runs on first startup of the ISO week in a background thread; opt-out or daily frequency configurable via `%APPDATA%\T3LabAI\mcp_paths.json`.
  - On-demand updates available anytime via **Check Update** button.
  - Automatically retires legacy ribbon folders from copy-over updates to `_retired_ribbon` (`lib/core/ribbon_retire.py`).
- **Telemetry & Guard Rails Preserved (Lite-Only)**:
  - Automated session start, ribbon button click, and MCP tool call tracking (`lib/tracking/`) connecting to T3Lab Space.
  - Continuous regression prevention via `lite_guard` suite.
- **Decoupled User Configurations**:
  - Custom ribbon names, BG themes, and audit history moved out of the extension repository into `%APPDATA%\T3LabAI`, keeping the git working tree clean for seamless automated updates.

### Fixed
- **Check Update Execution**: Resolved issue where update prompts returned false under CPython; now safely requests Revit restart upon completion.
- **Units & Geometry Calculations**:
  - ManaSched: Fixed Excel re-import length conversions reading in project display units instead of raw feet.
  - AutoDimension: Fixed off-axis reference errors causing dimension strings to fail.
  - CAD to Elements: Fixed empty level and type dropdown lists.
  - Tile Layout: Fixed tile generation and CSV export errors.
  - Point Cloud: Fixed roof generation failures.
- **UI & State Bugs**:
  - Make Pattern: Resolved vector canvas hatch creation failures.
  - ManaSelect: Fixed selection category tiles snapping back to Explore and populated Quick Select lists.
  - IFC-SG Suite: Fixed subtype assignments corrupting upon column sort and resolved candidate overflow limits.
  - SheetGen: Fixed selection filtering including hidden search results during batch view/sheet creation.
  - ManaViews & ManaSheets: Fixed Excel I/O without requiring external openpyxl dependencies, and added amber highlight to modified cells.
  - ManaStyles & ManaFami: Fixed double-toggle behavior on window Maximize buttons.
  - BatchOut: Fixed empty sheets issue when opened from docked assistant context.
- **Engine & Import Stability**:
  - Fixed missing module imports causing `NameError` exceptions in file task watcher, MCP queries, View Manager, and Assistant task cards.
  - Resolved assembly duplicate type exceptions across repeated dialog launches in the same Revit session.

### Removed
- Removed unused 40 MB `mutool.exe` binary.
- Removed redundant Close/Cancel buttons in favor of standard title-bar controls.
- Purged obsolete local model audit history files from source control.

## [1.4.3] - 2026-10-02

### Fixed
- **Every CPython tool failing with "The input string '3.12.3' was not in a
  correct format"** (Command Failure for External Command). pyRevit builds
  before 6.5.0 seed `PYREVIT_CPYVERSION` as the dotted string `3.12.3`, then
  `int.Parse()` it on every `#! python3` click (pyRevit bug #3284).
  `startup.py` now rewrites it to the integer engine version (`3123`) first
  thing on every Revit start and pyRevit Reload, via the new
  `startup_fix_cpyversion.py` next to it. No-op on pyRevit 6.5.0+.
- **Anonymous usage statistics for ribbon tools and MCP calls.** 1.4.2
  (commit `5751bd2`) accidentally dropped these calls from
  `_cpython_bootstrap.init_cpython_paths()` and `core/server.py`, so only
  Revit start-ups were counted. Both are back; ribbon clicks are also found
  when pyRevit runs the script from a string (via the script's `__file__`),
  and IronPython falls back to .NET `WebClient` when `urllib2` HTTPS fails.
  Opt-out is unchanged: `"tracking_enabled": false` in settings.

## [1.4.2] - 2026-09-29

### Added
- **Family Transfer (`FamiTransfer`)**: New tool on the Modeling & Datum panel to copy Revit families and selected types between open projects and loaded link models. Features quick search, category filtering, source/target document selectors, conflict resolution (overwrite, rename, skip), and single-transaction undo.
- **Make Pattern**: Vector hatch studio (`patmaker`) for interactive authoring and export of Revit fill pattern (`.pat`) files with tiling controls and real-time preview.
- **Anonymous Telemetry**: Privacy-preserving, non-blocking asynchronous telemetry service (`telemetry_service.py`) for tracking session start, ribbon tool clicks, and MCP invocations with machine/user hash anonymization and opt-out support via settings.
- **Panel Theme Styling**: Added consistent background accent color (`#2CE07B00`) across all six T3Lab ribbon panel bundle configurations.

### Changed
- **Revit 2025+ Compatibility & Stability**: Added `pyrevit_patches.py` for safe pyRevit reload handling, .NET disposal wrappers, and enhanced API compatibility for Revit 2025/2026.
- **MCP Bridge Health**: Added health checks and auto-recovery for the MCP server bridge across Revit session restarts.
- **Dialog Error Handling**: Enhanced `ErrorGuard` protection and UI reliability across CropSync, DatumSync, and management dialogs.

## [1.4.1] - 2026-09-27

### Added
- **Check Update**: Restored the interactive Check Update tool on the Support panel and background daily update check in `startup.py`. Supports git fast-forward (`git pull --ff-only`) and direct zip fallback, changelog "What's new" preview, and pyRevit reload prompt.
- **CropSync**: New tool in Views & Sheets panel to synchronize crop regions, annotation crops, and crop view settings across selected views.
- **DatumSync**: New tool in Modeling & Datum panel to synchronize grid lines, levels, and datums across views.

### Changed
- **CPython 3 Migration**: Migrated scripts across all tools to CPython 3 runtime (`#! python3`) with robust engine path bootstrapping via `_cpython_bootstrap.py`.
- **Panel Renaming**: Renamed `Data & IFC-SG` panel to `Data`.
- **Ribbon Layout Refinement**: Streamlined button layouts across `Data.panel`, `Standards & Settings.panel`, `Modeling & Datum.panel`, `Annotation & Select.panel`, and `Support.panel`.

### Removed
- Removed deprecated/standalone tools from ribbon:
  - **IFC-SG Suite, BCF Reader, Foundation Volume** (from Data panel).
  - **ManaLoca, ManaStyles, ManaWorkset** (from Standards & Settings panel; functionality consolidated into Model Auditor).
  - **ManaFami, FamiGen** (from Modeling & Datum panel).
  - **ManaAnno** (from Annotation & Select panel).
  - Standalone **T3LabAssistant** ribbon pushbutton (now accessible natively via Dockable Pane and right-click context menu in Revit 2025+).

## [1.4.0] - 2026-09-15

### Added
- **ModelAuditor**: Smart Purge and Advanced Purge modules for comprehensive model health cleanup, scanning unreferenced views, unused families, dangerous operations, and worksets.
- **ManaGroup & BatchLink**: New tools for managing Revit/CAD link instances and grouping operations.
- **ManaWorkset, ManaLoca, ManaStyles**: Dedicated management tools for worksets, location coordinates, and object styles.
- **AI Teaching & Learning**: Trajectory capture and exemplar building for training custom assistant behaviors and workflows.
- **UI Themes**: Enhanced Revit Light/Dark mode compatibility and ribbon UI theme customization.
- **Tile Layout & AutoJoin**: Automated element joins and tile layout generation.
- **Sheet Manager & BatchOut**: Improved view placement, custom parameters service, and batch export workflow.

## [1.3.1] - 2026-08-05

### Fixed
- **Ribbon build error after updating to 1.3.0** (`UI build error for
  'T3LabLite': ... exists:Feedback`). 1.3.0 moved the **Feedback** and **MCP
  Control** buttons into the new *Assistant Tools* stack, but Revit keeps
  every ribbon item name for the life of the session -- so rebuilding the
  panel after the in-place update hit the names the old standalone buttons
  had already taken, and the whole T3Lab tab failed to load. The stacked
  buttons now use fresh bundle names (`SendFeedback`, `MCPPanel`); their
  ribbon labels are unchanged.
- **Check Update** now says that ribbon layout changes only take effect after
  a Revit restart, so a reload that leaves the tab looking incomplete is not
  mistaken for a broken update.

## [1.3.0] - 2026-08-05

### Added
- **T3Lab Assistant**: the AI assistant is back, rebuilt around real tool
  calling. It opens from the Support panel, docks as a native Revit pane next
  to Properties / Project Browser, and also sits in the right-click menu
  (Revit 2025+). Chat in Vietnamese or English to ask about the model or
  change it -- the assistant runs Revit tools and opens T3Lab tools for you,
  streams each step, and by default presents a plan and waits for your
  confirmation before it changes the model (deletes always ask; the wait can be
  turned off in LLMs Setting).
  - **Skills** -- reusable markdown instruction packs that activate on what you
    ask. 25 ship built-in (ISO 19650 naming, LOD, worksets, QA checklist, BEP,
    COBie handover, clash coordination, sheet/annotation standards and more).
    Type `/skill-name` to force one, or install extra skills straight from a
    GitHub repo -- Claude's `SKILL.md` format is read as-is.
  - **Knowledge (RAG)** -- index folders of PDF / TXT / MD and get answers with
    citations. Keyword search (BM25) always works offline; semantic search is
    optional and runs on a local Ollama embedding model.
  - **Projects** -- each project keeps its own chat history, custom
    instructions, default provider/model, knowledge folders, remembered facts
    ("remember ..." in chat) and daily scheduled prompts.
  - **Context and attachments** -- the assistant sees the active view and the
    current selection, and accepts attached files and images.
  - **PDF comment resolution** -- reads markup annotations from a PDF, traces
    them to the matching Revit sheet, and proposes a fix per comment that you
    run item by item.
  - **Spell check** -- proofreads every Text Note in the model or just the
    active view.
  - **Specialist routing** -- requests go to a focused agent (read-only data,
    model actions, modeling, QA, export, multi-document, knowledge, comments);
    multi-goal requests are planned as a graph, executed in parallel and
    re-routed when a step fails.
- **LLMs Setting** (Support ▸ Assistant Tools): one settings hub for every
  AI-powered T3Lab tool -- provider (Claude, OpenAI, DeepSeek, Ollama,
  LM Studio), model, API key or local server URL, live connection status per
  provider and a one-click test message; plus display name, "ask before model
  edits", deep-reasoning and maximum-quality toggles, chat detail, and the
  Projects / Knowledge / Skills tabs.
- **Assistant Tools** stack on the Support panel groups Feedback, MCP Control
  and LLMs Setting.
- **Pause / Stop** while a tool is running: Model Auditor, ManaSheets,
  ManaViews, SheetGen, FamiGen, IFC-SG, Tile Layout, Auto Join, Room To Floor,
  Image to Drafting, CAD to Elements (Wall / Floor / Beam) and Bulk Family
  Export now show a progress bar with Pause and Stop, from the shared
  `ProgressPauseMixin`.
- **Auto-update**: the first Revit start of each day checks GitHub for a newer
  release and downloads it in the background. The new version becomes active on
  the next Revit start (or pyRevit reload); a toast says so. Opt out with
  `"auto_update": false` in `%APPDATA%\T3LabAI\mcp_paths.json`.
- **MCP**: 12 new tools -- `manage_view`, `manage_sheet`,
  `manage_view_template`, `manage_document`, `manage_links`, `manage_material`,
  `manage_revision`, `edit_elements`, `create_detail_annotation`,
  `export_model`, `check_bad_geometry`, `collect_spellcheck_text`.

### Changed
- **Check Update**: version lookup, changelog reading and the git/zip update
  strategies moved into `lib/core/updater.py`, shared with the daily automatic
  check. The button behaves as before.
- **Assistant surface** follows Revit's Light/Dark UI theme (Revit 2024+)
  instead of a fixed light window.
- **MCP server / tool layer**: destructive calls are now declared as such so
  the Assistant always asks first; the active document is resolved even when
  Revit has no focused tab (start page, freshly opened session) instead of
  every tool failing; and navigating to an element activates its owner view,
  so view-specific elements (tags, dimensions, text notes) no longer trigger
  Revit's "No good view could be found" dialog.

## [1.2.0] - 2026-07-17

### Added
- `CHANGELOG.md` to track what each release changes.
- **Check Update**: shows a "What's new" summary from this changelog when a
  newer version is found.
- **BG Theme 2.0**: rebuilt as a full theme studio -- HSV colour picker
  (SV square + hue bar) with screen eyedropper, live-apply, named custom
  presets and recent colours for the model background; Sky/Horizon/Ground
  gradient backgrounds for 3D views (active view or all 3D views); Light/Dark
  Revit UI theme switching (Revit 2024+). SHIFT+Click still cycles
  Black → Gray → White.
- **PointCloud**: "Use View Crop" takes the extraction region straight from
  the active view's crop box (safest for large clouds), and custom regions
  are now defined by dragging a rectangle.
- **SheetGen**: title-block header strip setting (right / bottom / none,
  size in mm) so viewports avoid the title block frame.

### Changed
- **PointCloud**: detection engine reworked -- points are extracted in tiles
  with a density cap and progress reporting; walls are swept along project
  grid directions (not just 0°/90°) with checks that reject furniture,
  shelving and low MEP runs; floors and ceilings are detected from horizontal
  surfaces; doors and windows are hosted into their detected wall with the
  insertion point at the threshold / sill.
- **SheetGen**: interior elevations are created with the marker type that
  actually hosts the most views and named from their real view direction;
  the sheet layout preview now uses the true title block paper size and the
  same placement maths as the real viewports, so preview == result.

## [1.1.1] - 2026-07-15

### Added
- **CAD To Elements**: MEP routing support -- create Ducts, Pipes, Cable
  Trays and Conduits directly from CAD lines, with new MEP options in the
  dialog.

### Changed
- **Parameter Selector** dialog improvements.

## [1.0.1] - 2026-07-15

### Changed
- **Tile Layout**: engine refactored into a shared core library for more
  reliable layout generation.
- **BatchOut**: window is now modeless -- you can keep working in Revit
  while it stays open.

### Removed
- Legacy T3Lab Assistant window and unused test files.

## [1.0.0] - 2026-07-08

First tracked release.

### Added
- **Check Update** tool (Support panel): compares the installed version with
  the latest release on GitHub and updates via git or direct download.
- **MCP Control**: multi-instance bridge -- connect to more than one open
  Revit session.

### Removed
- T3Lab Assistant pane (replaced by the MCP-based workflow).
- Unused pushbutton icon assets.
