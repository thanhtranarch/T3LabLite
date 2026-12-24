# Snow theme

Code: `lib/GUI/Snow.py`. Test: `python lite_guard/test_snow.py`.

- On by default. The first T3Lab window that shows it asks once: Keep snow / Turn off.
  Closing the question keeps the snow.
- Switch: Settings > BG Theme > Snow. One file for T3Lab and T3Lab Lite:
  `%APPDATA%\T3LabAI\snow.json` (`{"on": true, "asked": true}`).

| Where | What |
|---|---|
| Every `T3WPFWindow` | flakes fall; snow piles up on the title bar and the bottom edge over about 20 minutes of a Revit session. Never takes a click |

- Snowfall is random (owner, 2026-12-23): it stops and starts, light or heavy; every window gets its own
  flakes and spells (`scatter`, `weather`).
- WPF animates two tiled brushes at 20 frames a second; no Python runs per frame. Over Remote Desktop,
  or with Windows animations off, only the pile shows.
- FamiGen Studio and Agent Studio (web pages) have no snow; the garden with its snow tools was removed 2026-12-24.

**NEEDS VERIFICATION in Revit:** look, speed on large windows, the Assistant pane, the question.
