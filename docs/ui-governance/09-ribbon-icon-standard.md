# 09 · Ribbon Icon Standard — T3 Clay

> **T3 Lab Lite:** icon chép nguyên từ t3lab-revit-api (cùng tên thư mục bundle), riêng `CheckUpdate` vẽ ở Lite. Công cụ build/gate (`dev/`) chỉ có ở repo dev.
> Phạm vi: **toàn bộ icon trên ribbon — mọi `*.tab`** (một tab `T3Lab_Dev.tab`; 56 bundle + 4 bị khoá).
> **Khoá** đúng 4 bundle — 3 icon cloud link (logo hãng khác) + mascot T3LabAssistant: không ai được đụng vào (xem §7).
> Ngày: 2026-12-18. Thay chuẩn "T3 Space Line" (2026-10-09 → 2026-12-18) — lịch sử ở §9.
> Hướng do chủ extension chọn qua 3 vòng demo: khối "clay" mềm (tham chiếu: icon app Muse),
> **bỏ ô nền (tile)**, **hơi phẳng** (gradient dọc rất nhẹ, không highlight bóng), hệ màu
> slate / xám xanh / coral / đỏ gạch.

**Trạng thái thực thi**

| Bước | Việc | Trạng thái |
|------|------|-----------|
| 1 | Demo 6 icon → bỏ tile → hệ màu mới → phẳng hơn (chủ extension duyệt) | ✅ xong |
| 2 | Token + gate + build cho chuẩn mới | ✅ xong |
| 3 | Vẽ lại **56/56** icon (gồm icon của pulldown / splitbutton) | ✅ xong |
| — | **QA trong Revit thật** (§8) | ⬜ **chưa làm — cần anh mở Revit** |

Lệnh hằng ngày:

```
python3 dev/build_icons.py           # ghi lại khối defs, sinh dark + render PNG
python3 dev/build_icons.py --check   # không ghi gì, báo file nào lệch
python3 dev/audit_icons.py --quiet   # gate (gồm cả khoá 4 icon)
python3 dev/test_icons_t3clay.py     # test từng luật của gate
```

Tài liệu này nói về **icon trên ribbon** (`icon.svg` / `icon.png` trong mỗi bundle).
Nó **không** thay thế mục "Icon" trong `T3LAB_UI_STANDARD.md` — mục đó nói về glyph
`Segoe MDL2 Assets` **bên trong cửa sổ WPF**.

---

## 1 · Ngôn ngữ hình

- Một **vật** mềm, khối đặc, đứng thẳng trên nền trong suốt — **không** ô nền, không viền khung.
- Khối 3D dùng mặt phẳng nhiều tông (khối iso: mặt trên sáng, hai mặt bên tối dần) —
  cách chồng tông của bảng màu tham chiếu, không phải đổ bóng ảnh thật.
- Mặt lớn dùng **gradient dọc rất nhẹ** từ khối defs chuẩn; không radial, không highlight ellipse.
- **Một** bóng đổ mềm chung cho cả icon (`<g filter="url(#sh)">`).
- Ít nhất một chi tiết **coral** = thứ tool làm ra / tác động lên, hoặc huy hiệu hành động.

## 2 · Luật

### 2.1 File

| Luật | Giá trị | Gate |
|------|---------|------|
| Canvas | `viewBox="0 0 64 64"` (= PNG 64 px, 1:1) | P0 |
| Dấu hiệu | thẻ `<svg>` có `data-icon-style="t3clay"` | P0 |
| Khối defs | đúng khối `T3 CLAY DEFS` sinh từ `tokens.json`; `build_icons.py` tự ghi lại | P1 |
| Bóng | đúng **một** `<g filter="url(#sh)">` bao toàn bộ hình | P1 |
| Tham chiếu | chỉ `url(#g-ink · g-slate · g-mist · g-paper · g-coral · sh)` | P1 |
| Cấm | tự khai gradient / filter / mask / pattern, `opacity`, `<ellipse>`, `<text>`, `<image>`, `<use>` | P1 |
| Coral | ≥ 1 phần tử dùng `coral` / `coral-hi` / `brick` / `g-coral` | P1 |
| Số shape | ≤ 18 | P2 |
| Độ phủ | 12–72 % canvas (alpha, đo trên PNG đã build) | P2 |

### 2.2 Bảng màu — `dev/icons/tokens.json`

| Token | Light | Dark | Dùng cho |
|-------|-------|------|----------|
| `ink` · `ink-hi` | `#1F3135` · `#34484C` | `#8E9C9F` · `#A9B5B8` | khối chính, đậm |
| `slate` · `slate-hi` | `#5C686B` · `#7B878A` | `#7F8C8F` · `#9BA6A8` | dòng chữ, đường gióng |
| `mist` · `mist-hi` | `#B3BCBE` · `#D5DADB` | giữ nguyên | khối sáng: bê tông, khối nguồn |
| `paper` · `paper-lo` · `edge` | `#FFFFFF` · `#ECEFEF` · `#B9C1C2` | giữ · giữ · `#C9D0D1` | giấy, thẻ; `edge` là viền mỏng để giấy không chìm vào ribbon sáng |
| `coral` · `coral-hi` · `brick` | `#D1645F` · `#DE7D78` · `#973834` | `#E2716C` · `#EC8A85` · `#B5473F` | nhấn |
| `shadow` | `#0B1214` | `#000000` | chỉ trong defs |

- Màu ngoài bảng = **P0**. Coral 3.3 : 1 trên `#EFEFEF` → **không tự mang nghĩa**: icon phải
  đọc được ở thang xám.
- Dark = đổi màu theo bảng, **một lượt** (`iconlib.to_dark`), kể cả màu trong defs. Khối
  `ink` sáng lên để không chìm vào nền `#4F4F4F`.
- Revit 2023 không có dark (`resolve_icon_file()` chỉ dùng `icon.dark.png` khi
  `HOST_APP.is_newer_than(2024)`).

### 2.3 Huy hiệu hành động

Đĩa coral bán kính 11–12 ở góc dưới-phải, glyph trắng (`paper`).

| Động từ | Glyph | Mẫu |
|---------|-------|-----|
| Tạo mới | `+` | SheetGen · FamiGen · CastUnit · MakePattern |
| Xuất ra | ↗ | BatchOut · BVBSExport |
| Nhập vào | ↙ | PDF import |
| Kiểm tra | ✓ | IFC-SG · RebarCheck |
| Đồng bộ | hai cung | CropSync |
| Chuyển / chép | mũi tên coral cong nối hai vật | FamiTransfer · CADToElements · PointCloud · Text to Element · ViewTemplateTransfer |

### 2.4 Một vật — một cách vẽ

| Đối tượng | Cách vẽ | Mẫu |
|-----------|---------|-----|
| Sheet / file | giấy gấp góc + dòng `slate` | BatchOut · SheetGen · ManaDWG |
| Family / phần tử | khối iso (`ink` / `mist` / `coral`) | FamiGen · ManaFami · PointCloud |
| Tấm / layer | tấm iso mỏng chồng nhau | ManaWorkset · RoomToFloor · CastUnit |
| Thép | mặt cắt = đĩa tròn; thanh = nét dày | RebarWizard · BVBSExport |
| Bảng | thẻ giấy + header coral | ManaSched |

---

## 3 · Tier và đường ống render

`pyrevit/coreutils/ribbon.py`: `ICON_LARGE = 32`, `ICON_MEDIUM = 24`. Nút top-level
lấy `ICON_LARGE`; nút trong **stack / pulldown** lấy `ICON_MEDIUM`. `create_bitmap()`
giải mã PNG ở `icon_size * 2` rồi WPF thu ½: tier A 64 → 64 → 32 px, tier B 64 → 48 → 24 px.

- Render bằng resvg (`dev/icons/render.js`) — deterministic. Nền trong suốt RGBA, ≤ 96 px.
- `icon.svg` là nguồn **duy nhất**; `icon.dark.svg`, `icon.png`, `icon.dark.png` sinh bằng
  `python3 dev/build_icons.py`. Sửa tay sẽ bị build sau ghi đè, gate báo P0.
- Máy Linux: `node_modules` trong repo chỉ có binding Windows của resvg; cài
  `@resvg/resvg-js` ở thư mục khác rồi chạy build với `NODE_PATH=<thư mục>/node_modules`.

---

## 4 · Hạ tầng

| File | Vai trò |
|------|---------|
| `dev/icons/tokens.json` | bảng màu, gradient, bóng, ngưỡng — **nguồn duy nhất** |
| `dev/icons/iconlib.py` | quét bundle, `style_of`, `clay_defs` / `sync_defs`, `to_dark`, `png_rgba` |
| `dev/icons/render.js` | resvg → PNG |
| `dev/build_icons.py` | ghi lại defs, sinh dark + PNG |
| `dev/audit_icons.py` | gate: `check_clay` (§2.1–2.2) · `check_outputs` · `check_coverage` · `check_frozen` (§7) |
| `dev/test_icons_t3clay.py` | mỗi luật một test |
| `dev/icons/frozen_icons.json` | sha256 của 4 icon bị khoá |

Concept từng icon: dòng comment đầu mỗi `icon.svg`. Ảnh toàn bộ (light / dark, 64 · 32 · 24 px):
`dev/plan/icon-t3clay/preview.png`.

---

## 5 · Rủi ro

| Rủi ro | Xử lý |
|--------|-------|
| Màu khối **nặng hơn** icon nét của Revit bên cạnh | Có chủ đích (nhận diện T3Lab); QA §8 |
| Gradient + bóng nhoè ở 24 px | Gradient rất nhẹ, một bóng blur 1.2; QA tier B |
| Khối `ink` chìm vào ribbon tối | Bản dark nâng `ink` lên `#8E9C9F` |
| Giấy trắng chìm vào ribbon sáng | Viền `edge` 1.2 unit |
| 4 icon bị khoá khác bộ | Chấp nhận — luật khoá (§7) |

---

## 7 · Miễn trừ = KHOÁ — đúng 4 bundle

> **Luật khoá — 2026-10-09, yêu cầu rõ ràng của chủ extension:** không đụng vào icon
> của 3 nút cloud link và icon T3Lab Assistant. Không sửa, vẽ lại, đổi style, thêm
> biến thể (`icon.svg`, `icon.dark.*`) hay xoá file icon của 4 bundle dưới đây — kể cả
> khi thiết kế lại **cả bộ** icon (như đợt T3 Space Line 2026-10-09 và T3 Clay 2026-12-18).
>
> Thực thi bằng máy, không chỉ bằng chữ: `dev/icons/frozen_icons.json` giữ sha256 của
> từng file `icon*` trong 4 bundle; `dev/audit_icons.py` báo **P0** khi một file đổi,
> mất, hoặc có thêm file icon mới. `build_icons.py` bỏ qua 4 bundle này qua
> `iconlib.EXEMPT_BUNDLES`. Chỉ chủ extension được mở khoá — khi đó cập nhật hash trong
> cùng commit với icon mới.

| Bundle | Vì sao |
|--------|--------|
| `Support.panel/CloudLinks.stack/Autodesk Forma.urlbutton` | logo hãng khác (cloud link) |
| `Support.panel/CloudLinks.stack/Autodesk Health.urlbutton` | logo hãng khác (cloud link) |
| `Support.panel/CloudLinks.stack/PDFMarkup.splitbutton/Bluebeam Status.urlbutton` | logo hãng khác (cloud link) — chuyển vào split button 2026-10-12, byte icon giữ nguyên |
| `Support.panel/T3LabAssistant.pushbutton` | mascot sản phẩm |

Khoá theo **tên** thư mục bundle (duy nhất trong cả extension), không theo đường dẫn
panel: nút đổi tab / panel / stack thì khoá vẫn đi theo. Vẽ lại logo hãng là **vừa mất
nhận diện vừa đụng vào nhãn hiệu của họ** — người dùng tìm nút Forma bằng chính logo
Forma. T3LabAssistant là bề mặt trò chuyện, không phải một công cụ Revit — cùng lý do
`T3LabAssistant.xaml` bị khoá UI trong `CLAUDE.md`.

`dev/audit_icons.py` in danh sách 4 bundle này **mỗi lần chạy** (mục `KHOA`), kèm lý do,
và kiểm hash của chúng ở mọi lần chạy, kể cả `--quiet`.

---

## 8 · Checklist QA (cần Revit thật)

Reload pyRevit (Revit 2025+: **khởi động lại Revit**, xem `CLAUDE.md` rule 7) rồi kiểm
trên ribbon. Gate xanh **không** thay được mấy dòng này: audit đọc SVG, nó không biết
pyRevit thu ảnh xuống trông ra sao trên máy thật.

```
[ ] Revit 2023 (light) — cả 6 panel: khối rõ, bóng mềm không thành vệt bẩn
[ ] Revit 2026 (light) — giống 2023
[ ] Revit 2026 (dark)  — khối ink sáng lên #8E9C9F, coral #E2716C nổi rõ trên nền tối
[ ] Icon tier B (stack / pulldown) ở 24 px: còn đọc ra được là cái gì
[ ] Đặt cạnh panel Revit gốc: màu không quá nặng, chấp nhận được?
[ ] Chụp ribbon, chuyển thang xám: vẫn phân biệt được từng tool khi mất coral
[ ] 125% display scaling: không nhoè
[ ] Hover / pressed (nền xanh nhạt): khối + coral vẫn rõ
[ ] Support panel: tool T3Lab đã đổi; 3 logo cloud link + T3LabAssistant KHÔNG đổi (bị khoá, §7)
```

Dòng nào hỏng thì báo tên tool, sửa `icon.svg` rồi chạy lại `python3 dev/build_icons.py`.
Không sửa PNG hay `icon.dark.svg` bằng tay.

---

## 9 · Lịch sử

| Thời kỳ | Chuẩn | Ghi chú |
|---------|-------|---------|
| → 2026-09 | "Direction B" | khối đặc navy `#182A3E` + cam `#D07818`, lưới 64, có `opacity` |
| 2026-09-11 → 2026-10-09 | "Đồng nhất với Revit" | line-art đo từ `UIFrameworkRes.dll` (Revit 2026): nét 1 unit `#000000`, nền `#F3F3F3`, accent amber `#E07B00`, dark kiểu silhouette, góc vuông |
| 2026-10-09 → 2026-12-18 | "T3 Space Line" | nét đen 2 unit trên lưới 32, `#666666` phụ, đúng một chi tiết cam `#EA680C` (style t3lab.space) |
| 2026-12-18 → | **T3 Clay** | chuẩn này |

Toàn văn chuẩn "T3 Space Line" và chuẩn "đồng nhất với Revit" (số đo Revit, bù độ nhạt của nét khi WPF thu ½,
silhouette dark) nằm trong lịch sử git của file này.
