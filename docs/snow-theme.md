# Snow theme

Code: `lib/GUI/Snow.py` (windows), `lib/core/agent_studio.html` (garden). Test: `python lite_guard/test_snow.py`.

- On by default. The first T3Lab window that shows it asks once: Keep snow / Turn off.
  Closing the question keeps the snow.
- Switch: Settings > BG Theme > Snow, or the snow button in the garden. One file for T3Lab, T3Lab Lite and
  the Studio: `%APPDATA%\T3LabAI\snow.json` (`{"on": true, "asked": true}`).

| Where | What |
|---|---|
| Every `T3WPFWindow` | flakes fall; snow piles up on the title bar and the bottom edge over about 20 minutes of a Revit session. Never takes a click |
| Agent Studio, scene Garden (tree button) | snow covers the island; Draw, Roll, Snowman, Remove, Clear all |

- Snowfall is random (owner, 2026-12-23): it stops and starts, light or heavy; every window gets its own
  flakes and spells (`scatter`, `weather`), the garden also a wind (`weather` in the page).
- WPF animates two tiled brushes at 20 frames a second; no Python runs per frame. Over Remote Desktop,
  or with Windows animations off, only the pile shows. The Studio follows *reduced motion*.
- In the garden snow lies on every face that looks up (roofs, leaves, stones), through one shader
  line in `whiten()`; agents and snowmen keep their colour.
- Snowballs and snowmen stay in that browser; drawings go when the page reloads.
- FamiGen Studio (its own web page) has no snow.

**NEEDS VERIFICATION in Revit:** look, speed on large windows, the Assistant pane, the question.
