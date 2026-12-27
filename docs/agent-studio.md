# Agent Studio: vườn 3D và bảng task chung

Chủ extension yêu cầu 2026-12-23. Port từ t3lab_dev; phần khác bản dev ở mục cuối.
**NEEDS VERIFICATION trong Revit**: mới chạy với Revit giả lập (`/health` + log) trong Chromium.

## Mở

- Revit: nút **Agent Studio** trên thanh Agent Cursors, **Settings → Agent Cursors → Open**,
  hoặc **MCP Control → Agents → Open Agent Studio** (rồi đóng cửa sổ: cửa sổ modal giữ Revit).
- Terminal: `python "%APPDATA%\T3LabAI\bridge.py" studio [--studio-port=N] [--no-open] [--idle-exit=<phút>]`

Hiện trong cửa sổ riêng không viền, một title bar duy nhất do trang tự vẽ (`lib/core/agent_window.ps1`:
Windows PowerShell 5.1 + WebView2 có sẵn trong pyRevit 7, `bin/netfx` và `bin/netcore/isolated`). Cửa sổ chạy
ngoài Revit nên vẫn sống khi Revit bận hoặc đã đóng; vì vậy không dùng cửa sổ output của pyRevit như FamiGen
Studio. Không có WebView2 hay IT chặn script thì `open_window` lùi về Edge / Chrome chế độ `--app`, rồi tới tab
trình duyệt; khi đó cửa sổ đã có tiêu đề của hệ thống nên trang bỏ tên của mình. Địa chỉ có token nên đi qua biến
môi trường, không nằm trên dòng lệnh. Lý do phải dùng trình duyệt nằm ở
`%APPDATA%\T3LabAI\agent_window.log`. 2026-12-24: máy của chủ extension vẫn rơi về Edge với bản đầu; bản sửa thêm
`-IgnoreWarnings` và lấy WebView2 của đúng pyRevit mà Revit đang chạy (`T3LAB_PYREVIT_HOME`), chưa chạy thử trên Windows.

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

## Trang Agents: một bảng cho mọi cửa sổ Revit (`agent_studio.model_board`)

Chủ extension yêu cầu 2026-12-25: thanh Agent Cursors nằm trong từng cửa sổ Revit và chỉ biết việc của
cửa sổ đó, nên làm trên nhiều file thì khó theo dõi. Trang **Agents** gom tất cả: mỗi model một thẻ
(tên, Revit nào, cửa sổ nào), trong đó từng agent có trạng thái, lời gọi đang chạy hoặc lời gọi cuối,
số lời gọi / lỗi / thay đổi, kế hoạch `t3lab_narrate` với từng bước Done / Now / Next, và task của bảng
task mà nó làm ở model đó. Studio tự mở trang này khi có từ hai model đang có agent. **NEEDS VERIFICATION
trong Revit**: mới chạy với dữ liệu mẫu trong trình duyệt và với audit log thật.

| Hiện | Nguồn |
|---|---|
| Model nào, cửa sổ nào, lời gọi, lỗi, thay đổi, task | audit log: `doc_title`, `revit_port`, `revit_pid`, `task` |
| Working / Waiting for Revit | `/health.queue` của từng cửa sổ |
| Kế hoạch và bước hiện tại | `/health.plans` (`agent_cursors.plans_view`) |
| Model đang mở mà chưa agent nào đụng tới | `/health.documents`, `active_document`: ghi lúc server chạy và ở mỗi lời gọi |
| Needs you | approval đang chờ |

- Dòng đầu của thẻ agent nói nó đang làm gì bằng chữ: bước hiện tại của kế hoạch (`Step 3 of 4: …`), không có
  thì task đang `working` của bảng task, không có nữa thì `purpose` của lời gọi `send_code_to_revit` cuối.
  Agent không gọi `t3lab_narrate` thì chỉ có tên tool: T3Lab không đoán.
- Một model = (cổng của cửa sổ, tên file). Cổng được dùng lại, nên lời gọi chỉ tính cho cửa sổ đang mở khi
  cùng `pid`; còn lại nằm trong nhóm **Closed Revit windows**.
- `/health` không nói lời gọi đang chạy hay kế hoạch thuộc model nào: cả hai được xếp vào model của lời gọi
  cuối của agent đó trong cửa sổ, chưa có thì vào model đang active.
- Lời gọi không thuộc model nào (liệt kê cửa sổ…) chỉ được tính khi agent chưa có model nào trong cửa sổ đó.
- Chạy thật 2026-12-25 trên 4 cửa sổ Revit 2026.5 (server bản cũ, chưa có `plans` / `documents`): lời gọi ở hai
  file hiện đúng cửa sổ trong vài giây. Sửa sau lần chạy đó: lời gọi không có agent lẫn session (bridge tự dò
  `list_open_documents`) không tính là việc của ai; lỗi cũ không còn đứng trên việc mới; model không có lời gọi
  nào hơn một giờ gập vào một mục. Kế hoạch từng bước và model đang mở **chưa** thử với server mới.
- Server T3Lab bản cũ chưa gửi `plans` / `documents`: thẻ vẫn hiện từ audit log, không có các bước.

## Bốn trang: Agents · Tasks · Log · Objects (chủ extension, 2026-12-26)

Nút ở title bar và dải nút ở đầu panel phải (`p_tabs`) cùng chuyển trang. **NEEDS VERIFICATION trong Revit**:
mới chạy với dữ liệu mẫu trong Chromium.

| Trang | Có gì |
|---|---|
| Agents | việc cần bạn, **Revit queue** (ai đang giữ từng cửa sổ Revit, tool nào, bao lâu, ai đang chờ: `/health.queue`), bảng model |
| Tasks | mọi task chưa xong, lọc All / Ready / Working / Waiting / Needs you; mỗi task có người làm (đổi được), Start / Take back / Remove, số lời gọi · lỗi · thay đổi còn trong audit log, nút **Show in Log**; bảng "Tasks done" |
| Log | các lời gọi của audit log, mới nhất trên cùng: lọc theo agent, kết quả (Failed / Changed the model), tìm chữ, Copy; trang hỏi phần chưa có bằng `act('log', {after})` (`Studio.log`, chỉ đọc) |

Task do AI app tạo qua `t3lab_tasks`; Studio không có ô tạo task bằng tay (form `#f` vẫn ẩn).

## Hai chat của cùng một app, Tidy up, file setup (chủ extension, 2026-12-26)

**NEEDS VERIFICATION trong Revit**: mới chạy với dữ liệu mẫu trong Chromium.

- **Hai chat của cùng một app = hai nhân vật** (`agent_studio.twins`): trong 15 phút (`TWIN_S`) mà một app có
  lời gọi từ hai session thì session thứ hai hiện là `<agent>/2` ("Claude Code · 2"), có bàn và dòng riêng trên
  trang Agents. Chỉ là cách Studio hiện audit log: bảng task vẫn coi một app là một agent (một task mỗi app),
  lời gọi đang chạy và task đang giữ hiện ở nhân vật thứ nhất. Session cũ im hơn 15 phút thì số được dồn lại.
- **Tên task thay cho tên lệnh**: agent đang giữ một task `working` thì thẻ trên sân 3D và dòng đầu của thẻ ở
  trang Agents ghi tên task, không ghi `Running <tool>`; tên tool vẫn ở dòng phụ.
- **Mana** = token T3Lab đã thêm vào chat của app đó hôm nay (`core/token_log.py`, `~` là ước lượng): hiện trên
  thẻ 3D, thành thanh trên thẻ agent (so với app dùng nhiều nhất hôm nay) và cột Mana của bảng "Tasks done".
  T3Lab không biết hạn mức gói của người dùng nên thanh không phải "còn lại bao nhiêu". Hai chat của một app
  chung một con số.
- **Thanh trên cùng chỉ còn một nút panel** (icon, bên phải, cạnh nút nền theo mùa; chấm đỏ = việc chờ bạn):
  mở / đóng bảng bên phải ở trang xem gần nhất. Bốn trang là tab của chính bảng đó.
- **Làm việc tại bàn riêng**: agent đang dùng Revit ngồi ở bàn của nó, không ra bàn chung giữa phòng. Agent
  đang chờ Revit vẫn đứng ở hàng chờ.
- **Thẻ trên đầu gọn hơn**: dòng 1 tên + mana, dòng 2 việc đang làm (tối đa 200 px, cắt bằng dấu …).
- **Đồ mùa đông** (`dress`, theo công tắc nền): khăn / tất len trắng, riêng T3Lab màu cam, không mũ;
  cố định theo id. Tết không mặc đồ: chỉ bao lì xì rơi và đồ trang trí. Tắt nền thì cởi đồ.
- **Dáng riêng từng app** (`PELT` màu lông, `BUILD` cao / rộng): đầu để trống, chỉ T3Lab có tai thỏ cụp (trắng, chữ cam).
- **Tidy up** (trang Objects, `Garden.tidy`): mọi món trong phòng về lưới 0,5 m và góc 90°; kho không đổi.
- **Export setup / Import setup** (`Studio._setup`): một file `t3lab-studio-setup.json` gồm văn phòng (món có
  sẵn, món AI làm, kho), màu agent và công tắc nền theo mùa. Mang file sang máy khác bằng cách nào cũng được
  (Claude Project, Drive, USB) rồi Import; Import thay cả văn phòng ở máy đó trong một transaction. File là
  dữ liệu: món đi qua `clean_kind` / `_put`, màu qua `ID_RE` và `#RRGGBB`. Bảng task, audit log và cài đặt MCP
  không nằm trong file. T3Lab không tự gửi file đi đâu.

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
  5:30–6:30 và 17:00–18:30, còn lại là đêm; không có nút chọn).
- Cùng kiểu với FamiGen Studio: theme sáng, wordmark + tên + dòng phụ, nút cửa sổ 40 × 32, viền T3.BorderStrong
  (chủ extension, 2026-12-24). Khi văn phòng vào ban đêm thì title bar, viền và panel
  cũng tối theo (`frameTheme`; theo giờ máy, không theo Windows). Không vẽ đường đi dưới chân nhân vật.
- Khung cửa sổ: một title bar chứa hai nút Agents · Objects, không có rail bên trái; sân 3D chiếm hết chỗ còn lại.
  Panel phải đóng sẵn, bấm nút thì mở, bấm lại hoặc bấm X thì đóng; không lặp lại điều sân 3D đã nói (chủ
  extension, 2026-12-23: bỏ trang Agents và Look; 2026-12-24: bỏ rail và trang Activity). Icon lấy từ T3 Space Solid của stylesheet (có test so từng path).
- Sân 3D không có thanh nút nổi, và chỉ có một cảnh: văn phòng (chủ extension, 2026-12-24: bỏ cảnh Garden cùng phần chơi
  tuyết). Bấm đúp vào sân để thấy lại toàn cảnh. Camera trực giao nhìn từ trên nên cạnh đứng luôn thẳng đứng. Mỗi agent
  có bàn và máy riêng (màu + logo ở mặt bàn, `deskPaint`; 8 bàn). Các khu:

  | Khu | Agent tới khi |
  |---|---|
  | Bàn Revit (giữa phòng, 2 màn hình) | đang dùng Revit |
  | Bàn riêng | đang làm task, vừa xong việc |
  | Phòng dữ liệu (két + tủ máy chủ) | đọc data hub |
  | Thư viện | dùng recipe / skill |
  | Phòng họp (tường Tasks + bảng trắng) | vừa gọi `t3lab_tasks` |
  | Cổng | chờ bạn duyệt |
  | Lounge, pantry, ghế đọc | rảnh trên 90 giây, đổi chỗ mỗi 90 giây (`restOf`) |

  Tường Tasks và tường Model vẽ theo task và số lần sửa thật. Đồ cố định gộp theo vật liệu (`still3d`) để nhẹ card
  đồ họa. Thêm đồ to thì thêm ô vào `SOLID` (đường đi vòng) và `TAKEN` của `garden.py`.
  Mỗi chỗ trong `ROOM` là `[x, z, hướng, cao mặt ghế, việc]`. Agent đi tới khoảng sàn trống cạnh ghế (`floorBy`)
  rồi nhảy lên, không đi xuyên lưng ghế; mỗi chỗ chỉ một agent (`pick`), đang đi thì né nhau.

  | Việc | Động tác (`stroll`) |
  |---|---|
  | `book` / `shelf` | đọc sách, lật trang |
  | `tablet` | xem và chạm máy tính bảng |
  | `sip` | uống cà phê, thỉnh thoảng vẫy tay |
  | `nap` | ngủ, Zzz |
  | `point` / `files` / `wait` | chỉ lên bảng / xem hồ sơ / nhìn quanh, nhịp chân |
  | mọi chỗ | gõ máy khi làm, vươn vai, ăn mừng khi xong task, lắc đầu khi lỗi, ôm hồ sơ từ phòng dữ liệu về |

  Sách và máy tính bảng quay mặt trong về phía nhân vật, người xem thấy bìa và mặt lưng (`held`).
  Chiều tối và ban đêm đèn từng khu tự bật và hắt sáng thật (`LIGHTS`, `roomLights`; không đổ bóng để nhẹ máy).
- Agent chỉ có một kiểu (chủ extension chọn 2026-12-23; không còn trang Look): thú bông trơn, không lông (2026-12-24), mang màu
  agent, mắt miệng nằm thẳng trên da, logo app ở bụng và lưng (`plush`, `stroll`; tay nhỏ, gốc loe liền vào thân, uốn theo một đường cong nên không gãy: `bend`; thiết kế riêng, không chép nhân vật
  của hãng khác). Mặt đổi theo việc: cười khi rảnh, mở mắt khi làm, "oh" và vẫy tay khi chờ bạn. Logo cũng là avatar trong panel. Logo thuộc về chủ của nó, chỉ dùng để cho biết app nào; hình vẽ từ `@lobehub/icons` (MIT).
  App lạ dùng hình robot. Thêm app: thêm `<symbol id="g-app-<agent id>">`.
- Trong sân 3D chỉ agent có thẻ. Các vị trí không có nhãn: rê chuột mới hiện tên, chấm đỏ = chỗ cần bạn.
- Món có sẵn chỉ gồm đồ trong nhà (chủ extension, 2026-12-24: bỏ nhà, hàng rào, cây, ao...). Món ngoài trời đã đặt trước đó không còn hiện.
- Nhường GPU cho Revit: tối đa ~30 khung hình / giây; máy chậm thì `budget()` tự giảm độ phân giải
  và số lần vẽ bóng.

## Đồ vật và nhờ AI làm thêm (`lib/core/garden.py`)

- Trang Objects: bấm một món rồi bấm lên sàn để đặt; kéo để dời; chọn món để xoay (Q / E), phóng to,
  thu nhỏ, nhân đôi, xoá (Delete). Không phần nào của món đồ ra khỏi phòng (`fit`).
- **Ask AI**: gõ mô tả, Studio chạy `claude -p` hoặc `codex exec` một lần, không có tool nào
  (`agent_runner.design_command`), bằng gói của chính người dùng, tối đa 5 phút. Đang chọn một món thì AI
  sửa món đó. Câu trả lời chỉ là **dữ liệu** (khối hộp, cầu, trụ... với giới hạn trong `clean_kind`),
  không bao giờ được chạy như code.
- **Kệ đồ** (2026-12-25): 38 món có sẵn chia theo kệ `GROUPS` của `garden.py`: Winter (sự kiện tháng 12–2, 10
  món: người tuyết, thông phủ tuyết, đống tuyết, lều tuyết, xe trượt, đèn lồng, lò sưởi, kẹo gậy, cây thông,
  quà), Tet (sự kiện tháng 1–2, 12 món: cây nêu, đào, mai, quất, bánh chưng, bao lì xì, đèn lồng đỏ, pháo, mâm ngũ
  quả, dưa hấu, câu đối, khay mứt), Furniture, Plants, và "Made for you" cho đồ AI làm. Kệ sự kiện có danh sách tháng: đúng tháng thì đứng
  đầu và ghi "this season", ngoài mùa thì xuống cuối, vẫn dùng được. Thêm sự kiện mới = một dòng trong
  `GROUPS` + tên món trong `GROUP_OF`.
- **Giữa phòng** (2026-12-26, chỗ bàn lớn đã bỏ): bàn tròn chung, ghế cong phía sau, 4 đôn màu theo các khu; là đồ cố
  định (`HUB` trong trang, ô đầu của `TAKEN`), agent chỉ đi vòng. Đồ trên bàn theo mùa và theo nút nền như quần áo
  (`DECOR`, `hubDress`): cây thông nhỏ + hộp quà, từ Tết là chậu đào + khay mứt, tắt nền thì là chậu cây. Cây nêu /
  cây thông lớn đặt ở đây trước đó được gỡ một lần (`data['hub']`), đồ khác đứng trong chỗ bàn dời ra ô trống.
- **Kho** (Storage): nút Store hoặc phím S cất món đang chọn, giữ nguyên hướng và cỡ; bấm món trong kho là
  lấy ra chỗ trống gần nhất. "Store all" cất hết; "Remove all" và "Starting layout" không đụng tới kho.
  Món trong kho là item có `stored: true`, vẫn tính vào giới hạn 90 món.
- **Phím** khi đang chọn một món: mũi tên dời 0,25 m theo hướng nhìn (Shift = 1 m), Q / E xoay 15° (Shift =
  90°), D thêm một cái nữa, S cất kho, Delete xoá.
- **Tab Tasks** (bỏ 2026-12-25, có lại 2026-12-26 cùng trang Log): phần cần bạn duyệt vẫn nằm
  trên trang Agents; số đếm việc cần bạn nằm trên nút Agents. Ô thêm task bằng tay đã bỏ: task do AI
  app tạo qua `t3lab_tasks`.
- **Bảng "Tasks done"** cuối trang Agents (`task_stats`): mỗi agent một dòng với số task xong hôm nay / 7
  ngày / tất cả, lỗi, đang mở, thời gian trung bình (từ lúc nhận đến lúc xong), thêm dòng Total; bên dưới
  là từng task đã xong với agent, model, thời gian làm, lúc xong (rê chuột = kết quả, số lời gọi, số thay
  đổi). Chỉ là số đang có: bảng task giữ 200 task xong gần nhất, và model / lời gọi của một task lấy từ
  audit log còn trong bộ nhớ, task cũ hơn hiện "–".
- Tool MCP `t3lab_garden` (list / make / add / move / store / take / remove) đặt đồ vào cùng văn phòng, cho AI app không
  có dòng lệnh.
- Lưu ở `garden.db`, dòng 2; dòng 1 là khu vườn cũ của người dùng, giữ nguyên, không đọc. Test: `python lite_guard/test_garden.py`.
