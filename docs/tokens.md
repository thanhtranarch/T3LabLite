# Token tracking

Code: `lib/core/token_log.py` (same file as t3lab_dev). Test: `python lite_guard/test_token_log.py`.

Where: MCP Control > Tokens (today / 7 / 30 days), Agent Studio, tooltip of "tokens today",
`bridge.py tokens [--days=7]`.

The bridge writes the size of what an app sends and gets, never the text, to
`%APPDATA%\T3LabAI\tokens\<day>.jsonl`. Kept 30 days, never sent anywhere.

| Column | Meaning |
|---|---|
| TOOL LIST | the MCP tool list + instructions, each time the app loads them |
| SENT | the arguments; for the CLI the whole command line |
| RESULTS | what the app got, after shortening |

- `~` = estimate, 4 characters = 1 token; Vietnamese text usually costs more. A picture counts 1,500.
- Not included: the app's own prompts, thinking and answers, the context it reads again on every
  turn, and the `t3lab-cli` skill file (~650 tokens in a chat that uses it).
- Claude Code loads tool definitions on demand, so its TOOL LIST is higher than what the chat gets.
- T3Lab Assistant shows billed tokens from its provider (`Intelligence/telemetry.py`), without `~`,
  and is not part of the total.
- A command typed by a person in a terminal is not counted.

**NEEDS VERIFICATION:** the Tokens tab in Revit.
