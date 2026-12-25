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

## Giảm token của T3Lab Assistant

Ước tính 4 ký tự = 1 token, mỗi con số là cho **một lần gọi model** (mỗi vòng lặp agent gửi lại).

- **Danh sách tool gọn** (cloud không có deferred loading: OpenAI, DeepSeek, Foundry, và Claude khi tắt
  `tool_search` hoặc API đã từ chối): `CORE_TOOLS` của bridge (trừ `send_code_to_revit`, phải tìm mới thấy) + `CLOUD_ESSENTIAL_TOOL_NAMES` + tool của skill
  + 5 tool nội bộ; phần còn lại gọi qua `find_tools`. Trước: toàn bộ schema (~26–27k token). Sau: 21 schema, ~4.5k token
  (`lite_guard/test_tool_sets.py` chặn ở 6000). Specialist có bộ tool riêng không đổi. Claude với deferred loading vẫn ~2.2k.
- **Kết quả tool** cho cloud cắt ở 12k ký tự (trước 32k); phần còn lại đọc bằng `t3lab_result`. Local vẫn 4k.
- **History** nguyên văn gộp vào tóm tắt từ 40k token (trước 150k); `T3LAB_HISTORY_BUDGET` vẫn ghi đè được.
- **Thinking effort** (Claude, khi bật extended thinking): mặc định `medium` (trước `high`); specialist viết code
  (`revit_action`, `modeling`) giữ `high`.

Cài đặt (mục `agents`): `lean_tools` (mặc định bật), `lean_tools_local` (mặc định tắt: model nhỏ có thể chọn
tool kém hơn khi phải tìm, cần `dev/eval_tool_choice.py` trên model local thật trước khi bật).

**NEEDS VERIFICATION:** chưa thử gì trong Revit hay với nhà cung cấp thật.
