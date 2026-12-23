# Agent Studio: vườn 3D và bảng task chung

Chủ extension yêu cầu 2026-12-23. Port từ t3lab_dev; phần khác bản dev ở mục cuối.
**NEEDS VERIFICATION trong Revit**: mới chạy với Revit giả lập (`/health` + log) trong Chromium.

## Mở

- Revit: nút **Agent Studio** trên thanh Agent Cursors, **Settings → Agent Cursors → Open Agent Studio**,
  hoặc **MCP Control → Agents → Open Agent Studio** (rồi đóng cửa sổ: cửa sổ modal giữ Revit).
- Terminal: `python "%APPDATA%\T3LabAI\bridge.py" studio [--studio-port=N] [--no-open] [--idle-exit=<phút>]`

Chạy trong process của bridge, ngoài Revit. Mở lần hai thì dùng lại Studio đang chạy. Mở từ Revit thì
tự tắt sau 10 phút không có trang nào mở. Không tải gì từ internet.

## Trang chỉ hiện điều biết chắc

| Trong vườn | Nguồn |
|---|---|
| Ai đang trong nhà, ai xếp hàng ở cổng | `/health.queue` (`agent`, `tool`, `waiting_agents`) mỗi 0,6 s |
| Ran / Failed, phần nhà mọc lên, số element | `studio\log`, ghi khi lời gọi **xong** (`lib/core/studio_log.py`) |
| Thư viện | `t3lab_hub`; bridge ghi giờ đọc vào `reads.json` khi Studio đang mở |
| Bàn của bạn, đèn đỏ | task cần bạn |
| Hộp bay, cây trong luống | bảng task |

Agent đang tự suy nghĩ thì T3Lab không biết: trang ghi "On task 3" hoặc "Free", không đoán.
Server T3Lab bản cũ chưa gửi `waiting_agents` thì hàng chờ không hiện tên.

## Bảng task: `t3lab_tasks` (`lib/core/task_board.py`)

| action | Việc |
|---|---|
| `take` | task đang giữ → task giao cho mình → task chưa giao cho ai; kèm `results_before` |
| `done` | `task`, `result`, `failed`; trả về task nào làm được tiếp |
| `list` | cả bảng |
| `add` | `tasks=[{title, detail, who, after, key, review}]`; `after` nhận số task hoặc `key` trong cùng lời gọi |

- **App chat không tự thức dậy.** Studio hiện câu cần nhắn ("Take your next T3Lab task.") và nút Copy
  cho agent có task đang sẵn sàng.
- Trạng thái: `proposed → todo → working → review → done`, hoặc `failed` (chờ bạn).
- Một agent giữ một task. App bị tắt giữa chừng: **Take back** trả task về `todo`.
- Hai cửa sổ của **cùng một app** là một agent, nên cùng nhận một task.
- **Bảng không cấp quyền.** Revit vẫn hỏi Allow / Deny như thường. Agent do Studio chạy (nút Start) chỉ được
  **đề xuất** task: bạn bấm Accept thì agent khác mới nhận được.
- Dữ liệu: `%APPDATA%\T3LabAI\studio\tasks.db` (SQLite, mỗi thay đổi một transaction, nhiều process
  cùng ghi được). Tối đa 100 task mở, giữ 200 task đã xong.

## Start: chạy agent dòng lệnh cho một task (`lib/core/agent_runner.py`)

Task đang **Ready** và giao cho Claude Code hoặc GPT (Codex) có nút **Start**. Bấm thì Studio chạy
`claude -p` hoặc `codex exec` một lần cho đúng task đó; **Stop** dừng cả cây process.

- Chỉ người bấm mới chạy, mỗi agent một lần chạy, tối đa 60 phút. Dùng gói / credit của chính bạn.
- Cần có lệnh `claude` / `codex` đã đăng nhập trên máy. Codex phải được Connect trong MCP Control trước.
- Không ai ngồi xem cuộc chat đó, nên bridge từ chối `send_code_to_revit`, kể cả trong `run_batch`
  (`code_not_allowed`, nhận biết qua env `T3LAB_TIER`). Allow / Deny trong Revit vẫn hiện như thường.
- Claude Code: chỉ có server T3Lab, không có tool đọc file hay chạy lệnh. Codex: sandbox `read-only`;
  các MCP server khác trong `config.toml` của bạn vẫn được nạp.
- Prompt chỉ chứa **số task** và đi qua stdin; chữ agent khác viết không vào dòng lệnh.
- Chạy xong mà chưa báo `done`: task về lại **To do**, trang hiện "What it said". Đóng Studio thì dừng
  agent đang chạy; còn agent đang chạy thì Studio không tự tắt.

**NEEDS VERIFICATION**: cờ dòng lệnh đã đối chiếu với `claude` 2.1.357 và `codex` 0.180.0, nhưng chưa
chạy trọn một task thật với hai chương trình này.

## Màu agent dùng chung với Agent Cursors

Một nguồn: `lib/core/agent_faces.py` (tên + màu mặc định) và `%APPDATA%\T3LabAI\agent_colors.json`
(màu bạn chọn). Đổi ở **Studio**: bấm vào agent, rồi bấm chấm màu trên thẻ của nó (cửa sổ Settings bỏ phần màu từ 2026-12-23).

- Studio cập nhật trong khoảng 1 giây. Con trỏ trong Revit đổi ở **lời gọi kế tiếp** của agent.
- File riêng, không nằm trong `mcp_paths.json`: Studio ghi từ process khác, ghi chung có thể làm mất
  cài đặt khác. Mỗi lần ghi chỉ gộp agent vừa đổi.
- Màu khó đọc vẫn chọn được: nền tag tự nhạt tới khi chữ đạt 4.5:1, mũi trỏ tự có viền khi màu gần
  trùng nền. Màu mặc định không đổi (trừ mũi trỏ Copilot trên theme tối, vốn gần như vô hình).
- "Waiting for your OK" (hổ phách) và lỗi (đỏ) là màu trạng thái, không đổi theo agent.

## An toàn

Chỉ nghe ở `127.0.0.1`. Mọi `/api` cần token của lần chạy (nằm sau `#` trong link, không gửi lên server),
kiểm `Host` và `Origin`, CSP chặn mọi nguồn ngoài. Trang chỉ gọi được danh sách việc cố định trong
`Studio.act`: bảng task, Start / Stop (lệnh cố định), giao diện. Chữ do agent viết chỉ đi qua `textContent`.

## Khác bản t3lab_dev

| | Lite | t3lab_dev |
|---|---|---|
| Duyệt thay đổi | Allow / Deny trong Revit; Studio không có mục duyệt | duyệt được trong Studio |
| Log lời gọi | `%APPDATA%\T3LabAI\studio\log`, chỉ ghi khi Studio đang mở, giữ một ngày; không có tham số, code hay kết quả | audit log |
| Hồ sơ agent / tier | không có | có |

Test: `lite_guard/test_task_board.py`, `test_agent_studio.py`, `test_agent_runner.py`, `test_agent_faces.py`,
`test_studio_log.py`.

## Giao diện và 3D (2026-12-23)

- Trang theo T3Lab Design System v2: biến màu ở đầu `agent_studio.html` = token `T3.*` (sáng) và
  `RevitTheme._DARK` (tối). Màu agent là **mảng nền** của thẻ, không bao giờ là thanh màu ở mép;
  chữ tự chọn đen hoặc trắng theo độ tương phản. Test: `LookTests` trong `lite_guard/test_agent_studio.py`.
- 3D: vật liệu PBR (three.js r158 có sẵn), hoa văn gỗ / đá / ngói / lá vẽ ngay trong trang, không tải
  ảnh ngoài. Ánh sáng tự theo giờ máy tính (ngày 6:30–17:00, bình minh / hoàng hôn
  5:30–6:30 và 17:00–18:30, còn lại là đêm; không có nút chọn); bầu trời dùng luôn làm ánh sáng phản chiếu.
- Khung cửa sổ: thanh tiêu đề, rail icon (Tasks · Objects · Activity), sân 3D chiếm hết chỗ còn lại. Panel phải
  đóng sẵn, bấm icon thì mở, bấm lại hoặc bấm X thì đóng; không lặp lại điều sân 3D đã nói (chủ extension,
  2026-12-23: bỏ trang Agents và Look). Icon lấy từ T3 Space Solid của stylesheet (có test so từng path).
- Hai cảnh (nút cây / phòng trên thanh nút của sân 3D), mỗi cảnh có đồ vật riêng:
  - **Studio** (mặc định, theo ảnh mẫu của chủ extension 2026-12-23): phòng trắng nhìn từ trên. Agent đang
    dùng Revit ngồi vào bàn; có task thì đứng ở bảng trắng; đọc data hub thì ở két; chờ đồng ý thì ở cổng.
    Bảng Tasks và tường Model vẽ theo task và số lần sửa thật. Nhãn chỉ ghi điều biết chắc.
  - **Garden**: khu vườn tròn, chơi tuyết ở đây.
- Agent chỉ có một kiểu (chủ extension chọn 2026-12-23; không còn trang Look): thú bông lông ngắn mang màu
  agent, mắt miệng nằm thẳng trên lông, logo app ở bụng và lưng (`plush`, `furry`, `stroll`; thiết kế riêng, không chép nhân vật
  của hãng khác). Mặt đổi theo việc: cười khi rảnh, mở mắt khi làm, "oh" và vẫy tay khi chờ bạn. Logo cũng là avatar trong panel. Logo thuộc về chủ của nó, chỉ dùng để cho biết app nào; hình vẽ từ `@lobehub/icons` (MIT).
  App lạ dùng hình robot. Thêm app: thêm `<symbol id="g-app-<agent id>">`.
- Trong sân 3D chỉ agent có thẻ. Các vị trí không có nhãn: rê chuột mới hiện tên, chấm đỏ = chỗ cần bạn.
- Cây chỉ có một kiểu: tán trong suốt, không có lá rời, nhẹ cho card đồ họa (chủ extension, 2026-12-23).
- Nhường GPU cho Revit: tối đa ~30 khung hình / giây; máy chậm thì `budget()` tự giảm độ phân giải
  và số lần vẽ bóng.
- Tuyết: `docs/snow-theme.md`.

## Đồ vật và nhờ AI làm thêm (`lib/core/garden.py`)

- Trang Objects: bấm một món rồi bấm lên sàn để đặt; kéo để dời; chọn món để xoay (Q / E), phóng to,
  thu nhỏ, nhân đôi, xoá (Delete). Không phần nào của món đồ ra khỏi phòng hay đảo (`fit`).
- **Ask AI**: gõ mô tả, Studio chạy `claude -p` hoặc `codex exec` một lần, không có tool nào
  (`agent_runner.design_command`), bằng gói của chính người dùng, tối đa 5 phút. Đang chọn một món thì AI
  sửa món đó. Câu trả lời chỉ là **dữ liệu** (khối hộp, cầu, trụ... với giới hạn trong `clean_kind`),
  không bao giờ được chạy như code.
- Tool MCP `t3lab_garden` (list / make / add / move / remove) làm việc trên cảnh đang mở, cho AI app không
  có dòng lệnh.
- Lưu ở `garden.db` cạnh `look.json`. Test: `python lite_guard/test_garden.py`.
