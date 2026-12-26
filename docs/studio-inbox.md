# Hộp thư của Agent Studio: nhận việc từ Duet Comm (BIM Assistant)

`lib/core/studio_inbox.py` · test `python lite_guard/test_studio_inbox.py` · phương án `dev/plan/bim-assistant-bridge.md`.
**NEEDS VERIFICATION**: chưa chạy với Duet Comm thật và chưa chạy trong Revit.

Chỉ là file trên cùng một máy, không có mạng. Thư mục: `%APPDATA%\T3LabAI\studio\` (`task_board.studio_dir`).

## Vào: `inbox\<id>.json`

```json
{"source": "duet-comm", "id": "m12-a3", "title": "Update the level 2 door schedule",
 "detail": "", "due": "Friday", "model": "Tower_A.rvt", "meeting": "Weekly coordination"}
```

- `source` phải có trong `studio_inbox.SOURCES`; `id` khớp `[A-Za-z0-9_-]{1,64}`; file tối đa 16 KB, UTF-8.
- Studio đọc thư mục mỗi 5 s khi đang mở. File hợp lệ thành một task **`proposed`** (`by = duet-comm`) và bị xoá;
  nó hiện ở "Needs you", chưa agent nào nhận được cho tới khi người dùng bấm Accept. File không hợp lệ được đổi tên
  thành `*.rejected`, không bị xoá.
- Nội dung là dữ liệu: chỉ đi vào `title` / `detail` của task, cắt độ dài, hiện bằng `textContent`.

## Ra: `outbox\<id>.json`

Khi task đó `done`: `{"id", "task", "title", "status", "result", "ended"}`. Task bị từ chối (xoá khỏi bảng) thì
không có file. Duet Comm đọc rồi tự xoá. `inbox_links.json` giữ cặp số task ↔ id.

## Luật

- Bên gửi chỉ ghi câu việc người dùng đã chọn: không transcript, không tên người (luật riêng tư của Duet Comm).
- T3Lab không gửi gì ra ngoài máy và không tự chạy task: Accept và Start vẫn do người dùng bấm.
