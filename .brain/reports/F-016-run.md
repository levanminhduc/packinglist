# Run report — F-016 Nút đồng bộ và giao diện co giãn
Spec: ../features/F-016-nut-dong-bo-va-co-gian.md
Mode: auto
Started: 2026-12-02 16:38   Finished: 2026-12-02 17:07
Base: 617645b   Dirty at start: .brain/BACKLOG.md, .brain/KNOWLEDGE.md, .brain/REGISTRY.md, .brain/SYSTEM.md, .brain/features/F-015-an-toan-ghi-du-lieu.md, .brain/features/F-016-nut-dong-bo-va-co-gian.md
Result: PASS

## Summary
<!-- Orchestrator viết khi kết thúc: 3–5 dòng cho người đọc lướt -->
Hai nút "Nhập PO từ PDF" / "Xuất danh sách thùng" thành nút thường như mọi nút khác (xóa ButtonKind.Primary).
Lưới size và "Thông tin đóng thùng" nằm trong SplitContainer kéo được, nhớ chiều cao (px logic); MinimumSize 760×727; lưới size tự đổi số cột theo ô 140 px (4 cột ở cửa sổ nhỏ nhất, 12 cột ở 1920).
Trước: lưới size bị ép 0 px ở 760×640 và 1000×720. dotnet test 191/191; verifier PASS vòng 1 (0 blocker).
Còn kiểm tay: đóng/mở lại app giữ vị trí kéo, DPI 125%/150%.

## Steps
<!-- Status: PENDING · RUNNING → kết thúc là DONE · SKIPPED · FAILED · PLAN_ISSUE (leo thang ghi ở bảng Escalations)
     ví dụ: | S1 | Acceptance tests | tester (sonnet) | DONE | 2 | 5 test fail đúng như mong đợi | | -->
| Step | Title | Agent (model) | Status | Files changed | Check | Note |
|---|---|---|---|---|---|---|
| S1 | Test cho AC1–AC8 | tester (sonnet) | DONE | 4 | 191 test, 29 fail đúng mong đợi | đổi thêm SizesFlowFiveToARow… (mâu thuẫn AC6) |
| S2 | Hai nút dùng component thường, xóa Primary | implementer (sonnet) | DONE | 3 | rg Primary rỗng; AC1/AC2 xanh | |
| S3 | SplitContainer, chiều cao tối thiểu, nhớ vị trí | implementer (sonnet) → orchestrator | DONE | 2 (+1 test) | 191/191 xanh | test xếp chồng sửa đo tọa độ; nhớ splitter đổi sang cờ SplitterMoving |
| S4 | Lưới size tự đổi số cột | implementer (sonnet) | DONE | 1 | AC6/AC7 xanh | orchestrator chỉnh bề rộng ô tick/ô số |
| S5 | Update brain | orchestrator (opus) | DONE | .brain/* | — | |

## Step log
<!-- Thêm một khối ngay khi xong mỗi bước. Đây là nhật ký để xem lại và để chạy tiếp khi bị ngắt.
### S1 — <HH:mm> — tester (sonnet) — DONE
- Files: path/a.test.ts
- Check: `<cmd>` → 5 failing as expected
- Notes: PLAN_ISSUE, sửa đổi kế hoạch, quyết định của orchestrator (nếu có)
-->

### S1 — 16:42 — tester (sonnet) — DONE
- Files: csharp/ExcelController.UI.Tests/UiConsistencyTests.cs (f2541d601c2b39de0969c1b118535399f911f1fe), MainFormLayoutTests.cs (f2fbd3c14af43b42d2d121f6ad6f6277484fb21a), SizeListSectionTests.cs (8da31a1a0daf5a589cd0af7a255a4afb646141a9), UiSettingsTests.cs mới (979b1f8d719dc2b2fb8436c4d415f5f69f4e6a04)
- Check: `dotnet test csharp/ExcelController.sln` → 191 test, 29 fail vì thiếu hành vi, test cũ còn xanh
- Notes: orchestrator chốt tên `UiSettings.ClampBoxInfoHeight(requested, available, panel1Min, panel2Min, splitterWidth)` (Amended spec S3 + Contracts). Tester đổi thêm `SizesFlowFiveToARowLikeTheOldWindow` vì cứng 5 cột, trái AC6 — chấp nhận. AC5 khôi phục sau khi mở lại qua MainForm: UNTESTABLE (UiSettings ghi %APPDATA% thật, không seam) → kiểm tay.

### S2–S4 — 17:00 — implementer (sonnet) — DONE (S3 xong ở orchestrator)
- Files: ActionsSection.cs, UiControls.cs, UiTheme.cs, MainForm.cs, UiSettings.cs, SizeListSection.cs
- Check: `dotnet test csharp/ExcelController.sln` → implementer 190/191 (fail `TheSectionsAreStackedTopToBottomWithoutOverlapping`); sau sửa của orchestrator 191/191. `rg -n "Primary" csharp/ExcelController.UI` rỗng (AC2).
- Lệch spec (chấp nhận): lưới là TableLayoutPanel AutoSize trong Panel AutoScroll `_gridHost` (TLP dồn bề rộng thừa vào cột cuối); MinimumSize 760×727; Panel1Min 142, Panel2Min 131 logic px; thêm handler SplitterMoved.
- Orchestrator (test, do tester leo thẳng lên orchestrator): `ScreenTop` trong MainFormLayoutTests đổi từ PointToScreen sang cộng Top theo chuỗi parent (form chưa Show thì PointToScreen sai với control lồng trong SplitContainer); test AC4 lưới đổi sang `IsFullyVisible(cell, section)` vì vùng nhìn thấy giờ là `_gridHost`. Hash mới MainFormLayoutTests.cs: 390a70fb3eca6383cb7ffb9c77f899f8017e74e4.
- Orchestrator (code): BuildCell ô tick 74→62, ô số 56→52 (ảnh render: ô số dính size kế bên, "XXXL" bị cắt ở 54); nhớ vị trí splitter đổi từ `MouseButtons/ContainsFocus` sang cờ `SplitterMoving` — giả lập kéo bằng WM_LBUTTONDOWN/MOVE/UP: kéo 170→250 nhớ 250, thu cửa sổ 164 rồi phóng lại 250, minimize/maximize không lỗi.
- Ảnh: scratchpad/shot/form_760x727.png, form_1000x720.png, form_1400x900.png, form_1920x1040.png

## Verification
<!-- ví dụ: | 1 | test ✅ lint ❌ (2) | FAIL | 3 |   — ghi "skipped: small fix" ở cột Verifier nếu bỏ qua theo chính sách -->
| Round | Runner (haiku) | Verifier (opus) | Blockers |
|---|---|---|---|
| 1 | orchestrator ran directly: dotnet test 191/191, rg Primary rỗng | PASS | 0 |

### Blockers & how they were fixed
- Không có blocker. Sau PASS orchestrator sửa 2 nit trong phạm vi S4: ô tick/ô số/chiều cao hàng lưới scale bằng LogicalToDeviceUnits (SizeListSection.cs BuildCell, PlaceCells); không trừ bề rộng thanh cuộn hai lần khi thanh cuộn đã hiện (GridColumnCount). dotnet test lại 191/191.
<!-- - R1 [S2] path:line — vấn đề → sửa ở R2 bởi implementer-high -->

## Escalations
<!-- ví dụ: | S3 | chore → implementer | NEEDS_SONNET: check failed | -->
| Step | Ladder | Reason |
|---|---|---|
| S3 | implementer → orchestrator | test S1 đo tọa độ bằng PointToScreen trên form chưa Show (lỗi ở test, tester leo thẳng lên orchestrator) |

## Learned & noticed
<!-- Gom từ dòng LEARNED / NOTICED / NITS của các agent. Đánh dấu mục nào đã chép sang KNOWLEDGE.md hoặc BACKLOG.md. -->
- LEARNED (S1): test "không RPC sau resize" phải bơm ~900 ms sau khi gõ (timer tóm tắt 300 ms) và chụp số lần gọi trước khi resize.
- LEARNED (S1): `SetSizes([])` trên AppState mới không vẽ nhãn "Không tìm thấy size nào"; phải đi từ có size sang rỗng.
- LEARNED (S1): MainForm chỉ CreateControl + PerformLayout (không Show) vẫn layout con, đo được kích thước panel/lưới.
- LEARNED (S3): form chưa Show thì PointToScreen của control lồng trong SplitContainer sai → KNOWLEDGE.
- LEARNED (S4): TableLayoutPanel dồn bề rộng thừa vào cột cuối → KNOWLEDGE.
- LEARNED (orchestrator): render MainForm ra PNG + giả lập kéo splitter bằng SendMessage → KNOWLEDGE; SplitterMoving để nhận biết người dùng kéo → KNOWLEDGE.
- NOTICED/NITS (verifier) → BACKLOG "Từ F-016" (6 dòng): kiểm tay reopen + DPI, nhãn cảnh báo layout thiếu chỗ ở Panel1 tối thiểu, _boxHeight lệch khi đổi màn hình DPI, ButtonKind không còn tác dụng, SplitContainer TabStop/Esc, assertion yếu SizeListSectionTests:153.
- NITS đã sửa ngay: cell không scale DPI; trừ thanh cuộn hai lần.

## Retro notes
<!-- /go ghi nhanh nguyên nhân dự đoán cho mỗi lần leo thang, blocker, PLAN_ISSUE; /retro dùng để rút bài học.
     ví dụ: - S3 escalation — tagging: bước có logic định dạng ngày, không nên gắn [haiku] -->
- S3 escalation — project-knowledge: test S1 dùng PointToScreen trên form chưa Show; bẫy này chưa có trong KNOWLEDGE (đã thêm).
- S4 chỉnh sau render — spec-quality: spec không có AC về khoảng cách trực quan giữa ô tick và ô số; chỉ thấy khi xem ảnh render.
- S3 nhớ splitter — agent-prompt/one-off: implementer dùng MouseButtons/ContainsFocus tại SplitterMoved (chuột đã nhả); không test nào bắt được, orchestrator phát hiện khi đọc code.

## Cost check
<!-- /go điền dòng Steps. Dòng Usage do BẠN điền nếu muốn so sánh: gõ /usage trước và sau khi chạy (model không tự chạy được /usage). -->
- Steps by agent: haiku 0 · sonnet 4 (tester 1, implementer 3) · orchestrator 1 (+ sửa test/code sau leo thang)
- Usage (tuỳ chọn, bạn điền): before ...   after ...

## Contract changes
<!-- từ CONTRACT DIFF của verifier. ví dụ: - + GET /reports?from&to -->
- ~ enum ButtonKind: −Primary
- ~ UiControls: −MinPrimaryButtonWidth, −nhánh Primary
- ~ UiTheme: −PrimaryButtonHeight, −PrimaryBack, −PrimaryBorder
- ~ UiSettings: +BoxInfoHeight, +ClampBoxInfoHeight
- ~ MainForm: 6 hàng + SplitContainer (Panel1Min 142, Panel2Min 131 logic), −BoxInfoRowHeight, MinimumSize 760×727
- ~ SizeListSection: −Columns=5, lưới AutoSize trong `_gridHost`, ô 140 px logic, BuildCell 62/52 px logic
- = RPC, = ActionsSection hành vi

## Brain updates
<!-- ví dụ: - REGISTRY: F-012 → DONE · SYSTEM: APIs, Data · DECISIONS: D-004 · KNOWLEDGE: +1 · BACKLOG: +2 -->
- REGISTRY: F-016 → DONE · SYSTEM: ui-csharp, UiControls, UiSettings · DECISIONS: D-016, D-017 · KNOWLEDGE: +5, sửa 1 · BACKLOG: +6, sửa 1

## Open items
- Kiểm tay: kéo đường chia rồi đóng/mở lại app; DPI 125% / 150% (BACKLOG "Từ F-016" dòng 1).
