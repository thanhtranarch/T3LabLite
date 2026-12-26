# Seasonal background: snow, then Tet

Code: `lib/core/season.py` (the date and the switch), `lib/GUI/Snow.py` (T3 windows),
`dev/build_season_web.py` (the script of the two web pages).
Tests: `python lite_guard/test_snow.py`, `python lite_guard/test_season.py`.

| Season | When | Falls | Switch glyph |
|---|---|---|---|
| Snow | until 2026-12-31 | flakes (`T3.Accent`) | `snow` |
| Tet | from 2027-01-01 (`season.TET_FROM`; owner, 2026-12-26) | li xi envelopes (`T3.Danger.Accent`) and mai petals (`T3.Plot.3`) | `lixi`, red while on |

- The date decides, nothing has to be released on the day: a T3Lab that has this code changes
  by itself on 1 January. Tet has no end date yet; the owner sets one in `season.TET_FROM`'s place
  when the next season is drawn.
- Look at a season before its day: env `T3LAB_SEASON=tet` (or `snow`), then start Revit.
- On by default. No window asks about it (the one-time question was removed 2026-12-26).
- Switch: the button on every title bar, left of the window buttons (`Snow.add_switch`, put there
  by `T3WPFWindow`). Off = the same icon under a grey slash (`slash` glyph in `T3.TextDisabled`; owner, 2026-12-26). A click changes the window at once; other open
  windows follow when they come to the front. `T3Dialog` questions carry no switch.
  Also in Settings > BG Theme, and the same button in Agent Studio and FamiGen Studio.
- One file for T3Lab, T3Lab Lite and both web pages: `%APPDATA%\T3LabAI\snow.json`,
  one key per season (`{"on": true, "tet": true, "asked": true}`), so snow turned off in December
  does not hide Tet. `asked` is only written for a T3Lab Lite that still has the old question.

| Where | What |
|---|---|
| Every `T3WPFWindow` | pieces fall; a drift piles up on the title bar and the bottom edge over about 20 minutes of a Revit session. Never takes a click |
| Agent Studio, FamiGen Studio | pieces fall on a canvas over the page (`T3Season`, no click, 20 frames a second, off with *reduced motion*); no drift |

- The fall is random (owner, 2026-12-23): it stops and starts, light or heavy; every window gets
  its own pieces and spells (`scatter`, `weather`).
- WPF animates two tiled brushes at 20 frames a second; no Python runs per frame. Over Remote Desktop,
  or with Windows animations off, only the drift shows.
- The web script is one block, written into `core/agent_studio.html` and `FamilyGen/studio/studio.js`
  by `python dev/build_season_web.py` (`--check` in the gates). Edit the builder, not the pages.

**NEEDS VERIFICATION in Revit:** look, speed on large windows, the Assistant pane, the title bar switch
(click, tip, a second open window following), the Tet look (`T3LAB_SEASON=tet`), both web pages.
