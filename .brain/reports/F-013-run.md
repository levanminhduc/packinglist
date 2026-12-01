# Run report — F-013 Dọn và đồng bộ UI WinForms
Spec: ../features/F-013-don-va-dong-bo-ui.md
Mode: auto
Started: 2026-12-01 21:11   Finished: 2026-12-01 21:44
Base: 68a8a8a   Dirty at start: .brain/BACKLOG.md, .brain/REGISTRY.md, .brain/features/F-013-don-va-dong-bo-ui.md (chỉ file brain của chính việc này)
Result: PASS

## Summary
- UI WinForms còn 10 nút, 3 dialog, một nền style (`UiTheme`, `UiControls`, `UiMessage`, `DialogBase`); 7 nút ẩn, 3 dialog chết và 11 DTO đã xóa. Python không đổi.
- Phản hồi theo một quy tắc: thành công ghi thanh trạng thái, kết quả Nhập PO / Xuất thùng hiện ngay trong dialog tiến trình; chữ trên UI thuần Việt, có tooltip và phím tắt Alt.
- Gõ số lượng không còn làm nháy form; lưu tự động có chỉ báo (Chưa lưu / Đang lưu / Đã lưu lúc HH:mm / lỗi) và hẹn lại khi gate bận.
- Layout: hàng AutoSize, `AutoScaleMode.Dpi`. Chưa kiểm tay ở 125%/150% và chưa chạy trên Excel thật.
- Kiểm tra: build 0 warning, dotnet test 30 + 85 pass, pytest 519 pass; verifier PASS ở vòng 3 sau 2 lần sửa (lần lưu đang chờ ghi nhầm sau khi nhập PDF; rồi mất lần lưu khi đổi tên sheet).

## Steps
| Step | Title | Agent (model) | Status | Files changed | Check | Note |
|---|---|---|---|---|---|---|
| S1 | (test) Acceptance tests cho mục 3 | tester (sonnet) | DONE | 2 | 22 test mới FAIL đúng mong đợi, 1 PASS sẵn; test cũ xanh | |
| S2 | Xóa chức năng đã bỏ | implementer (sonnet) | DONE | 5 sửa, 3 xóa | build 0 warning; rg rỗng; test cũ xanh, 4 test AC1 xanh, còn 17 đỏ chờ bước sau | đổi luôn chữ 2 nút chính theo AC1 |
| S3 | Nền style | implementer (sonnet) | DONE | 4 mới, 1 sửa | build 0 warning | gộp lượt với S4 |
| S4 | Các section dòng đơn dùng nền style | implementer (sonnet) | DONE | 5 viết lại, 4 sửa | 4 test đích xanh, test cũ xanh | +AppState.HeaderChanged, +SectionBase.OnUiThread (đã Amended trong spec); `Height = 78` để lại cho S7 |
| S5 | Thao tác, dialog, thông tin thùng | implementer (sonnet) | DONE | 5 viết lại | 8 test còn đỏ chuyển xanh; ActionsSection 226 dòng | gộp lượt với S7, chạy sau S6 |
| S6 | SizeListSection: gate im lặng, gom tóm tắt, hẹn lại lưu, chỉ báo | orchestrator | DONE | 2 | 4 SaveIndicatorTests + 10 SizeListSectionTests xanh; UI 77 pass / 8 fail (S5, S7) | làm trước S5 vì không phụ thuộc; sửa UiControls.ToolTips thành ThreadStatic |
| S7 | MainForm, layout, DPI, dọn settings | implementer (sonnet) | DONE | 7 | build 0 warning; Ipc 30 pass, UI 85 pass; rg mục 9 rỗng; app khởi động được | +SectionBase.UseAutoHeight (Amended trong spec) |
| S8 | Update brain | orchestrator | DONE | 7 | — | REGISTRY, SYSTEM, DECISIONS (D-007..D-009), KNOWLEDGE (+7), BACKLOG (đóng 9, thêm 13), SCORECARD, spec |

## Step log
### S1 — 21:16 — tester (sonnet) — DONE
- Files: csharp/ExcelController.UI.Tests/UiConsistencyTests.cs (7ce59528c062e1ba4aef096c93d4cb49cf19d576), csharp/ExcelController.UI.Tests/SaveIndicatorTests.cs (048317ca3062d826d131c4987bb1431d2620479d)
- Check: `dotnet test csharp/ExcelController.sln` → Ipc 30 pass; UI 87 = 65 pass + 22 fail (toàn test mới)
- Notes: UNTESTABLE → kiểm tay / verifier đọc code: AC7 ("Đã lưu lúc", "Lưu tự động lỗi", hẹn lại 1s), AC5 (lỗi việc nền lên status), AC3 (tiêu đề hộp thoại, TaskDialog). Ràng buộc từ test: FileSection đúng 1 Label; ActionsSection đúng 2 Button; CurrentInfo ≥ 2 nhãn "(trống)".

### S2 — 21:20 — implementer (sonnet) — DONE
- Files: sửa Sections/ActionsSection.cs, Sections/ISizeSelection.cs, Sections/SizeListSection.cs, Dto/SessionDto.cs, UI.Tests/BackendContractTests.cs; xóa Dialogs/SizeQuantityInputDialog.cs, PdfReaderDialog.cs, TextInputDialog.cs
- Check: `dotnet build` 0 warning; rg tên đã xóa rỗng (ngoài test); `dotnet test` Ipc 30 pass, UI 68 pass + 17 fail (toàn test mới của bước sau)
- Notes: chữ 2 nút chính đổi sớm thành "Nhập PO từ PDF", "Xuất danh sách thùng" vì test AC1 so chữ — nằm trong spec, không phải thay đổi contract.

### S3 + S4 — 21:23 — implementer (sonnet) — DONE
- Files: mới UiTheme.cs, UiControls.cs, UiMessage.cs, Dialogs/DialogBase.cs; viết lại UiError.cs, Sections/SectionBase.cs, FileSection.cs, SheetSection.cs, FilterConfigSection.cs, CurrentInfoSection.cs; sửa AppState.cs, Dto/SessionDto.cs, Dialogs/SizeFilterConfigDialog.cs, UI.Tests/BackendContractTests.cs (chỉ đổi sang DTO chung)
- Check: build 0 warning; `dotnet test` Ipc 30 pass, UI 71 pass + 14 fail (S5–S7)
- Notes: phát sinh ngoài danh sách contract → Amended trong spec: `AppState.HeaderChanged`, `SectionBase.OnUiThread`. Mnemonic đã dùng: C, T, S, N, I.

### S6 — 21:31 — orchestrator — DONE
- Files: Sections/SizeListSection.cs (viết lại), UiControls.cs (ToolTips → ThreadStatic)
- Check: `dotnet test csharp/ExcelController.sln --blame-hang` → Ipc 30 pass; UI 77 pass + 8 fail (đều của S5/S7)
- Notes: lượt test đầu treo > 5 phút: `UiControls.ToolTips` static dùng chung giữa các luồng STA của xunit → deadlock khi SetToolTip từ luồng khác. Auto-save gọi `quantity.allocate` ngay trước `quantity.auto_save` trong cùng một lease nên allocation phía backend luôn khớp số gửi kèm (đóng nửa phía UI của BACKLOG dòng 13). Tiêu đề khung đổi thành "Size và số lượng" vì chức năng ẩn/hiện dòng đã bỏ. Mnemonic: H, B, L.

### S5 + S7 — 21:36 — implementer (sonnet) — DONE
- Files: Sections/ActionsSection.cs, BoxInfoSection.cs, SectionBase.cs, FileSection.cs, SheetSection.cs, FilterConfigSection.cs, CurrentInfoSection.cs; Dialogs/StepProgressDialog.cs, SheetRenameDialog.cs, SizeFilterConfigDialog.cs; MainForm.cs, UiSettings.cs
- Check: `dotnet build` 0 lỗi 0 warning; `dotnet test` Ipc 30 pass, UI 85 pass; các rg ở mục Verification rỗng (lệnh chữ tiếng Anh chỉ còn trúng tên định danh); chạy app 9 giây, cửa sổ hiện, không exception
- Notes: thêm `SectionBase.UseAutoHeight()` (protected) cho 5 section một dòng → Amended trong spec. Dấu bước trong StepProgressDialog là chữ thường `[ ]`, `[>]`, `[x]`, `[!]` kèm màu. Đổi chữ: khung "Thông tin đóng thùng", lọc file "File PDF", câu xác nhận nhập kết thúc "Nhập vào Excel?". Mnemonic: P, X. Lúc chạy thử có sẵn một ExcelRealtimeController khác (PID 34860, của người dùng) — không đụng tới.

## Verification
| Round | Runner (haiku) | Verifier (opus) | Blockers |
|---|---|---|---|
| 1 | build 0 warning; dotnet 30 + 85 pass; pytest 519 pass; rg của spec rỗng; hash test khớp | FAIL | 1 |
| 2 | orchestrator chạy lại: dotnet 30 + 85 pass | FAIL | 1 (do lần sửa vòng 1 sinh ra) |
| 3 | orchestrator chạy lại: dotnet 30 + 85 pass; pytest 519 pass; hash test khớp | PASS | 0 |

### Blockers & how they were fixed
- Vòng 1 — `SizeListSection.cs` + `ActionsSection.cs` (AC7): lần lưu tự động đang chờ (hẹn lại 1 giây) sống qua cả lượt nhập PDF / mở file, rồi ghi số gõ trước đó đè lên dữ liệu mới; `ShowResult` hiện nút Đóng trước khi tải lại xong. Sửa (orchestrator, vì là code S6): `ResetPendingWork()` ngay đầu `OnWorkbookChangedAsync` / `OnSheetChangedAsync`; `+ISizeSelection.DiscardPendingEdits()` gọi trước `pdf.apply_import`; `WorkbookChanged` chạy trước `ShowResult`; thêm ảnh chụp (file, sheet) lúc gõ.
- Vòng 2 — `SizeListSection.cs`: ảnh chụp theo tên sheet làm mất lần lưu khi đổi tên sheet (rename đổi `State.CurrentSheet` nhưng vẫn là sheet đó). Sửa: bỏ so tên sheet, chỉ giữ so file; thêm dòng trạng thái khi bỏ số chưa lưu lúc nhập PDF.
- Sửa kèm 2 nit: bộ lọc "File Excel", tooltip 3 nút lưới size có "(Alt+H/B/L)".

## Escalations
| Step | Ladder | Reason |
|---|---|---|

## Learned & noticed
- LEARNED (S1): `AppState.SetHeader` không phát `WorkbookChanged`; CurrentInfoSection chỉ vẽ lại qua `SetWorkbook` + BeginInvoke, cần Handle đã tạo.
- LEARNED (S1): BackendConnection chưa Start, gõ số lượng vẫn phát 2 lần BusyChanged trong ~600 ms mà không sập host test.
- LEARNED (S2): file C# trong repo dùng CRLF; sửa bằng script phải giữ kiểu xuống dòng.
- LEARNED (S3/S4): `Dto/SessionDto.cs` là LF, các file UI khác CRLF. `DialogBase` đặt `AutoSize` cho form nên dialog con không tự đặt `ClientSize`.
- LEARNED (S6): component WinForms static (ToolTip) dùng chung giữa các luồng STA làm treo `dotnet test`; dùng `--blame-hang --blame-hang-timeout 60s` để tìm test treo.
- NOTICED (S6): đổi sheet hoặc bấm "Làm mới số liệu" khi đang "Chưa lưu" làm mất số vừa gõ (hành vi có từ trước, `LoadFromExcel` ghi đè).
- NOTICED (S3): nút chính tạo `Font` đậm riêng cho từng nút và không dispose (2 nút, vô hại).

## Retro notes
- Blocker vòng 1 (S6, orchestrator): thêm cơ chế hẹn lại mà không rà lại mọi nơi đổi ngữ cảnh trong lúc lượt lưu còn chờ. Nguyên nhân: spec-quality — AC7 chỉ nói "không mất lượt lưu", không nói "không lưu nhầm chỗ"; cũng là bước [opus] không có test (tester ghi UNTESTABLE).
- Blocker vòng 2 (orchestrator): lần sửa thêm chốt chặn theo tên sheet mà không kiểm đường đổi tên sheet. Nguyên nhân: one-off (sửa vội, chốt thứ hai không cần thiết).
- Test treo ở S6 vì `ToolTip` static của S3 (implementer): project-knowledge — test UI chạy song song trên nhiều luồng STA, nay đã ghi KNOWLEDGE.
- 3 lần phải Amended contract nhỏ sau khi chạy (HeaderChanged, OnUiThread, UseAutoHeight): spec-quality — spec nói "GroupBox AutoSize" và "CurrentInfo vẽ lại" mà không khai thành viên cần thêm.
- Vòng kiểm 2 và 3 bỏ qua runner (orchestrator tự chạy test): lệch quy trình nhỏ, chấp nhận vì chỉ đổi 2 file.

## Cost check
- Steps by agent: haiku 0 · sonnet 6 (tester 1, implementer 5 bước trong 3 lượt) · orchestrator 2 (S6, S8) + 2 lượt sửa blocker; runner 1 lượt, verifier 3 lượt (1 agent, tiếp tục bằng SendMessage)
- Usage (tuỳ chọn, bạn điền): before ...   after ...

## Contract changes
- `+` UiTheme, UiControls (+enum ButtonKind), UiMessage (+enum SaveChoice), DialogBase.
- `~` SectionBase: thông báo bận; `+OnUiThread`, `+UseAutoHeight` (Amended). `~` AppState: `+HeaderChanged` (Amended).
- `~` ISizeSelection: `−StopAutoSave`, `+DiscardPendingEdits` (Amended ở vòng kiểm 1).
- `~` ActionsSection : SectionBase; `~` StepProgressDialog : DialogBase, `+ShowResult(string, bool)`; `~` UiError qua UiMessage.
- `~` SessionDto: `+ConfigResult`, `+SizeFilterValues`, `−` 11 record. `~` UiSettings: `−LastTabIndex`, `−LastFilePath`. `~` BackendContractTests.
- `−` SizeQuantityInputDialog, PdfReaderDialog, TextInputDialog. RPC phía Python: không đổi.

## Brain updates
- REGISTRY: F-013 DONE, contract cuối. SYSTEM: bảng lệnh ↔ nơi gọi, UiSettings, timer, FE components.
- DECISIONS: D-007 (kết quả trong dialog tiến trình), D-008 (quy tắc phản hồi + nền style), D-009 (một gate, việc nền im lặng và hẹn lại).
- KNOWLEDGE: +7 mục (test STA/ToolTip, ràng buộc UiConsistencyTests, HeaderChanged/OnUiThread, DialogBase AutoSize, thứ tự allocate/auto_save/WorkbookChanged, rename sheet, CRLF).
- BACKLOG: đóng 8 mục rà soát UI/UX + mục auto-save mất lượt; thêm 13 mục "Từ F-013".

## Open items
- Kiểm tay: DPI 125%/150%, Nhập PO / Xuất thùng trên Excel thật, thoát chọn "Lưu".
- Chưa commit (chờ `/ship F-013`).
- Các mục "Từ F-013" trong BACKLOG, đáng chú ý: thoát app khi "Chưa lưu" không ghi số vừa gõ; nhập PDF lỗi giữa chừng để lại số cũ trên lưới.
