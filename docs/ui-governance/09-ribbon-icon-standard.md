# 09 · Ribbon Icon Standard — T3 Gọn

> Phạm vi: **toàn bộ icon trên ribbon — mọi `*.tab`** (một tab `T3Lab.tab`; 55 bundle + 4 bị khoá).
> **Khoá** đúng 4 bundle — 3 icon cloud link (logo hãng khác) + mascot T3LabAssistant: không ai được đụng vào (xem §7).
> Ngày: 2026-12-21. Thay chuẩn "T3 Clay" (2026-12-18 → 2026-12-21) — lịch sử ở §9.
> Chủ extension chọn qua nhiều vòng demo (duotone slate + coral → phối lại → mix cũ / mới →
> "tươi hơn, nét rõ hơn" → bộ **G · Gọn**): phẳng, ít chi tiết, **không** mũi tên / vòng xoay
> trang trí, nét không dày, đọc được ở 16 px.

**Trạng thái thực thi**

| Bước | Việc | Trạng thái |
|------|------|-----------|
| 1 | Demo các bộ → chọn bộ G (chủ extension duyệt) | ✅ xong |
| 2 | Token + gate + build cho chuẩn mới | ✅ xong |
| 3 | Vẽ lại **56/56** icon (gồm icon của pulldown / splitbutton) | ✅ xong |
| — | **QA trong Revit thật** (§8) | ⬜ **chưa làm — cần anh mở Revit** |

Lệnh hằng ngày:

```
python3 dev/build_icons.py           # sinh dark + render PNG + dải DPI
python3 dev/build_icons.py --check   # không ghi gì, báo file nào lệch
python3 dev/audit_icons.py --quiet   # gate (gồm cả khoá 4 icon)
python3 lite_guard/test_icons_t3gon.py      # test từng luật của gate
```

Tài liệu này nói về **icon trên ribbon** (`icon.svg` / `icon.png` trong mỗi bundle).
Nó **không** thay thế mục "Icon" trong `T3LAB_UI_STANDARD.md` — mục đó nói về glyph
**bên trong cửa sổ WPF**.

---

## 1 · Ngôn ngữ hình

- Một **vật** đặc, phẳng, trên nền trong suốt — không ô nền, không viền khung, không gradient, không bóng.
- Hình khối (khối iso, tấm chồng) dùng **mặt phẳng nhiều tông** `ink` / `slate` / `mist`, không phối cảnh ảnh thật.
- Ít nhất một chi tiết **coral** = thứ tool làm ra / tác động lên; **green** chỉ cho dấu kiểm tra ✓.
- **Không** trang trí bằng mũi tên chuyển / vòng xoay đồng bộ / huy hiệu list · gear · link — ở 16 px chúng
  thành vệt nhoè (lý do chủ extension bỏ bộ F). Khi hướng **là** chức năng (xuất / nhập / chuyển), dùng tam giác đặc
  không đuôi (§2.3, 2026-12-25); không vẽ mới mũi tên có thân, cong hay nét chấm — icon cũ còn đường nối chấm
  (ViewTemplateTransfer) giữ nguyên tới khi vẽ lại.
- Huy hiệu tách khỏi thân bằng một khe hở thật: `<mask>` cắt thân (màu `white` / `black` có tên, không phải
  hex → không bị đổi theo theme), **không** tô màu nền ribbon.

## 2 · Luật

### 2.1 File

| Luật | Giá trị | Gate |
|------|---------|------|
| Canvas | `viewBox="0 0 32 32"` (PNG 64 px = ×2) | P0 |
| Dấu hiệu | thẻ `<svg>` có `data-icon-style="t3gon"` | P0 |
| Màu | chỉ token trong `tokens.json` (ngoài `<mask>`) | P0 |
| Phẳng | cấm gradient / filter / pattern / `<defs>`, `opacity` | P1 |
| Thẻ cấm | `<ellipse>`, `<text>`, `<image>`, `<use>`, `<foreignObject>` | P1 |
| Tham chiếu | `url(#id)` phải trỏ tới `<mask>` / `<clipPath>` có trong file | P1 |
| Nét | `stroke-width` 1.4–2.0 trên lưới 32 (≤ 1 px ở 16 px) | P1 |
| Nhấn | ≥ 1 phần tử `coral` hoặc `green` | P1 |
| Số shape | ≤ 26 | P2 |
| Độ phủ | 8–75 % canvas (alpha, đo trên PNG đã build) | P2 |

### 2.2 Bảng màu — `dev/icons/tokens.json`

| Token | Light | Dark | Dùng cho |
|-------|-------|------|----------|
| `ink` | `#14363E` | `#F3F8F9` | chi tiết đậm: nét, mặt trên khối, đầu trục |
| `mist` | `#B4C6CC` | `#A2B8BF` | thân sáng: giấy, khối, mặt bên |
| `slate` | `#5A7983` | `#4C6A74` | thân thứ hai: mặt bên tối, tấm lót |
| `paper` | `#FFFFFF` | `#232D37` | lỗ / chữ trên đĩa màu |
| `coral` | `#DC6A5E` | `#EC8C80` | nhấn (dịu hơn, 2026-12-25) |
| `green` | `#2E9A62` | `#5CC48A` | chỉ dấu ✓ |

- Màu ngoài bảng = **P0**. Coral ~3 : 1 trên ribbon → **không tự mang nghĩa**: icon phải đọc được ở thang xám.
- Dark = đổi màu theo bảng, **một lượt** (`iconlib.to_dark`); `ink` đảo thành gần trắng để nổi trên `#3B4453`.
- Revit 2023 không có dark (`resolve_icon_file()` chỉ dùng `icon.dark.png` khi
  `HOST_APP.is_newer_than(2024)`).

### 2.3 Huy hiệu và dấu hướng — chỉ những cái này

| Dấu | Hình | Mẫu |
|-----|------|-----|
| Tạo mới | đĩa coral + `+` (`paper`) | MakePattern |
| Kiểm tra | đĩa green + ✓ | IFC-SG · RebarCheck · ModelAuditor |
| Tự động / AI | sao ✦ coral (không vẽ gậy: que mảnh vỡ ở 16 px) | FamiGen · RebarWizard · LLMsSetting |
| Sửa / ghi chú | bút chì đặc nghiêng 45°, rộng 5, đầu `ink`, có khe `<mask>` | PDFMarkup |
| Bình luận | bong bóng thoại coral trên tờ giấy, có khe `<mask>` | T3Lab PDF Markup |
| Hướng: xuất / nhập / chuyển | tam giác đặc không đuôi: coral, có thể thêm một tam giác `slate` nối sau (2026-12-25) | BatchOut · BVBSExport · PDF import · FamiTransfer · Text to Element · CADToElements · Wall_Adjust Base (lên / xuống) |

Đĩa huy hiệu bán kính ~6 ở góc dưới-phải, thân bị cắt bằng `<mask>` rộng hơn đĩa ~1.3.

### 2.4 Một vật — một cách vẽ

| Đối tượng | Cách vẽ | Mẫu |
|-----------|---------|-----|
| Sheet / file | giấy gấp góc + dòng / khối nội dung | BatchOut (hai tờ chồng) · SheetGen (tờ đã xếp view) · ManaDWG · PDFMarkup |
| Family / phần tử | khối iso (`ink` / `mist` / `slate` / `coral`) | ManaFami · FamiGen · FamiTransfer |
| Point cloud | lưới chấm dồn vào nửa khối iso | PointCloud |
| Sửa phần tử | phần tử có grip `ink` + con trỏ coral | Modify |
| Kết nối | hub coral nối ba node | MCPControl |
| Tấm / layer | tấm iso mỏng chồng nhau | ManaWorkset · FinishFloors |
| Thép | đai + thanh đứng + ✦; kính lúp soi thanh gân, ✓ green | RebarWizard · RebarCheck |
| Bảng | lưới ô + header coral | ManaSched |
| Vùng / crop | góc ngoặc coral | ViewSync |
| Chứa | khung `ink` hở đỉnh, bên trong khối vuông coral + chấm tròn | ManaContains |

---

## 3 · Tier và đường ống render

`pyrevit/coreutils/ribbon.py`: `ICON_LARGE = 32`, `ICON_MEDIUM = 24`. Nút top-level
lấy `ICON_LARGE`; nút trong **stack / pulldown** lấy `ICON_MEDIUM`. `create_bitmap()`
giải mã PNG ở `icon_size * 2` rồi WPF thu ½: tier A 64 → 64 → 32 px, tier B 64 → 48 → 24 px.

- Render bằng resvg (`dev/icons/render.js`) — deterministic. Nền trong suốt RGBA, ≤ 96 px.
- `icon.svg` là nguồn **duy nhất**; `icon.dark.svg`, `icon.png`, `icon.dark.png` sinh bằng
  `python3 dev/build_icons.py`. Sửa tay sẽ bị build sau ghi đè, gate báo P0.
- resvg không nằm trong git (từ 2026-12-23): chạy `npm install` một lần ở gốc repo trước khi build icon
  (Windows và Linux như nhau; chỉ gate thì không cần).

### 3.1 · Nét ở mọi display scaling (2026-12-18)

pyRevit **không** cho icon nét ở 125–150 %: 7.x (`IconManager.LoadBitmapSource`) giải mã PNG
đúng 32 / 16 px ở 96 DPI rồi WPF phóng lên 40 / 48 px; 6.5.5 phóng lên `2 × size × scale` rồi WPF
thu ½. `.svg` bị bỏ qua (pyRevit 7.1, "Skipping SVG icon").

- `build_icons.py` render thêm mỗi icon T3 Gọn từ SVG ở **13 cỡ pixel** (16 / 32 × scale
  100–300 %: 16 20 24 28 32 36 40 48 56 64 72 80 96) thành dải ngang
  `lib/GUI/Resources/ribbon_icons/{light,dark}_<px>.png` + `index.json` (tên RibbonItem = tên
  folder bỏ đuôi, digest SVG để `--check` biết dải cũ).
- `lib/ribbon_icons.py` (IronPython, `startup.py` cài): khi ribbon đã dựng, gán `Image` /
  `LargeImage` của nút T3Lab bằng ô đúng cỡ với DPI = 96 × px / (16 | 32) → 1 pixel ảnh = 1 pixel
  màn hình. Mỗi 2 s trên Idling: pyRevit thay ảnh (đổi theme, Reload) hoặc scale / theme đổi thì
  gán lại.
- 4 icon bị khoá (§7) không có trong dải — giữ ảnh của pyRevit.
- Tắt trên một máy: env `T3LAB_NO_CRISP_ICONS=1` hoặc file `%APPDATA%\T3LabAI\ribbon_icons.disabled`;
  lỗi ghi `%APPDATA%\T3LabAI\ribbon_icons.log`. Test: `python3 lite_guard/test_ribbon_icons.py`.

---

## 4 · Hạ tầng

| File | Vai trò |
|------|---------|
| `dev/icons/tokens.json` | bảng màu, ngưỡng nét / độ phủ / số shape — **nguồn duy nhất** |
| `dev/icons/iconlib.py` | quét bundle, `style_of`, `strip_masks`, `to_dark`, `png_rgba` |
| `dev/icons/render.js` | resvg → PNG |
| `dev/build_icons.py` | sinh dark + PNG + dải DPI (§3.1) |
| `lib/ribbon_icons.py` | gán ô dải đúng DPI lên ribbon lúc chạy (§3.1) |
| `dev/audit_icons.py` | gate: `check_gon` (§2.1–2.2) · `check_outputs` · `check_coverage` · `check_frozen` (§7) |
| `lite_guard/test_icons_t3gon.py` | mỗi luật một test |
| `dev/icons/frozen_icons.json` | sha256 của 4 icon bị khoá |

Ảnh toàn bộ (light / dark, 64 · 32 · 24 · 16 px):
`dev/plan/icon-t3gon/preview.png`.

---

## 5 · Rủi ro

| Rủi ro | Xử lý |
|--------|-------|
| Khối màu **nặng hơn** icon nét của Revit bên cạnh | Có chủ đích (nhận diện T3Lab); QA §8 |
| Chi tiết nhỏ dính nhau ở 16 px | Nét ≤ 2.0, ≤ 26 shape, không huy hiệu trang trí; QA tier B |
| `paper` thành tối ở dark → chữ / dấu `+` trên đĩa coral đổi màu | Có chủ đích (đĩa vẫn tương phản); QA §8 |
| 4 icon bị khoá khác bộ | Chấp nhận — luật khoá (§7) |

---

## 7 · Miễn trừ = KHOÁ — đúng 4 bundle

> **Luật khoá — 2026-10-09, yêu cầu rõ ràng của chủ extension:** không đụng vào icon
> của 3 nút cloud link và icon T3Lab Assistant. Không sửa, vẽ lại, đổi style, thêm
> biến thể (`icon.svg`, `icon.dark.*`) hay xoá file icon của 4 bundle dưới đây — kể cả
> khi thiết kế lại **cả bộ** icon (như đợt T3 Space Line 2026-10-09, T3 Clay 2026-12-18 và T3 Gọn 2026-12-21).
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
[ ] Revit 2023 (light) — cả 6 panel: khối rõ, khe hở quanh huy hiệu còn thấy
[ ] Revit 2026 (light) — giống 2023
[ ] Revit 2026 (dark)  — chi tiết ink thành gần trắng #F3F8F9, coral #EC8C80 nổi rõ
[ ] Icon tier B (stack / pulldown) ở 24 px và 16 px: còn đọc ra được là cái gì
[ ] Đặt cạnh panel Revit gốc: màu không quá nặng, chấp nhận được?
[ ] Chụp ribbon, chuyển thang xám: vẫn phân biệt được từng tool khi mất coral
[ ] 125% và 150% display scaling: không nhoè (§3.1 — so với file ribbon_icons.disabled)
[ ] Đổi theme light ↔ dark khi Revit đang mở: icon đổi theo, vẫn nét sau ~2 s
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
| 2026-12-18 → 2026-12-21 | "T3 Clay" | khối clay lưới 64, gradient dọc nhẹ + một bóng mềm, slate `#1F3135` / coral `#D1645F` / brick |
| 2026-12-21 → | **T3 Gọn** | chuẩn này |

Toàn văn chuẩn "T3 Clay", "T3 Space Line" và chuẩn "đồng nhất với Revit" (số đo Revit, bù độ nhạt của nét khi WPF thu ½,
silhouette dark) nằm trong lịch sử git của file này.
