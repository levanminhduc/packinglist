# F-013 Dọn và đồng bộ UI WinForms
Status: DONE
Related: F-010 extends (UI C# do F-010 dựng) · F-004 extends (auto-save, tóm tắt thùng trên UI)
Complexity: standard
Risk: normal
Session model: opus

## 1. Problem & goal
UI `csharp/ExcelController.UI` chắp vá: 7 nút tạo ra rồi ẩn vĩnh viễn kéo theo 3 dialog chết, không có style chung (cỡ nút, màu, tiêu đề hộp thoại viết cứng từng chỗ), phản hồi mỗi nơi một kiểu, chữ lẫn Anh–Việt, layout viết cứng pixel.
Xong khi: chỉ còn các chức năng đang dùng, mọi nút / nhãn / hộp thoại sinh từ một nền style, một quy tắc phản hồi duy nhất, gõ số lượng không làm nháy form, và người dùng thấy được trạng thái lưu tự động.

## 2. Scope
- In:
  - Xóa 7 nút ẩn `ActionsSection.cs:51-57` cùng handler `ActionsSection.cs:137-231, 306-310, 432-476`, và 3 dialog `Dialogs/SizeQuantityInputDialog.cs`, `Dialogs/PdfReaderDialog.cs`, `Dialogs/TextInputDialog.cs` (người dùng chốt 2026-12-01: không làm nữa).
  - Nền style: `UiTheme`, `UiControls`, `UiMessage`, `DialogBase`; mọi section và dialog còn lại viết lại trên nền đó. Cho phép viết lại toàn bộ file UI.
  - Quy tắc phản hồi, trạng thái bận, chỉ báo lưu tự động, Việt hóa chữ, layout AutoSize + DPI, tooltip, phím tắt.
  - Mục BACKLOG dòng 14 (auto-save mất lượt khi gate bận) — gộp vì cùng chỗ với chỉ báo lưu.
  - Dọn `UiSettings.LastTabIndex`, `UiSettings.LastFilePath`; gom record cấu hình khai báo trùng về `Dto/`.
- Out (cố ý không làm):
  - Không sửa Python. 13 lệnh RPC chỉ các nút đã xóa gọi (`size.hide_rows`, `size.show_all`, `quantity.write`, `quantity.write_dialog`, `quantity.read_current`, `quantity.validate`, `quantity.compute_summary`, `po.update`, `po.validate`, `color.update`, `color.validate`, `pdf.extract_text`, `pdf.check_ocr`) vẫn nằm trong `COMMANDS` (`python/backend/command_registry.py:23-51`) → ghi BACKLOG.
  - BACKLOG dòng 13 (ghi theo allocation cũ, `python/backend/quantity_service.py:257`): lỗi phía backend, để lane fix riêng.
  - Lưới size vẫn 5 cột (test `SizeListSectionTests.cs:102` canh); không làm co giãn số cột.
  - Chuỗi `status` / `message` do backend dựng (ví dụ `quantity_service.py:412` có "✓", "cells") giữ nguyên.
  - Không thêm chức năng "mở lại file gần nhất".

## 3. Acceptance criteria
- AC1 — Chỉ còn chức năng đang dùng
  - Given app mở, Then khung "Thao tác" là một `SectionBase` chứa đúng 2 nút: "Nhập PO từ PDF", "Xuất danh sách thùng".
  - Assembly UI không còn kiểu `SizeQuantityInputDialog`, `PdfReaderDialog`, `TextInputDialog`.
- AC2 — Một nền style
  - Trong `csharp/ExcelController.UI`: `new Button` chỉ có ở `UiControls.cs`; `Color.FromArgb` và `Color.<tên màu>` chỉ có ở `UiTheme.cs`; `MessageBox.Show` và `TaskDialog` chỉ có ở `UiMessage.cs`.
  - Mọi nút thường trên MainForm cùng chiều cao; nút chính cùng một chiều cao khác. Mọi dialog kế thừa `DialogBase`.
- AC3 — Hộp thoại thống nhất
  - Tiêu đề hộp thoại chỉ thuộc: "Thông báo", "Cảnh báo", "Lỗi", "Xác nhận". Lỗi nhập liệu của người dùng luôn là "Cảnh báo" + icon Warning.
  - When đóng app lúc đang mở file, Then hộp thoại có 3 nút mang tên "Lưu", "Không lưu", "Hủy" (không còn dòng giải thích Yes/No/Cancel).
- AC4 — Chữ thống nhất
  - Không còn "Reload", "Copy Sheet", "Settings", "Refresh", "Update", "Lỗi Validation", "Thành Công", "[FULL]" trong chuỗi UI. Nhãn viết hoa kiểu câu. Đơn vị là "pcs" (backend dùng "pcs" ở `quantity_service.py`, `carton_allocation_calculator.py`). Chữ trên nút không có emoji.
- AC5 — Một quy tắc phản hồi
  - Thao tác thành công không cần người dùng quyết định → chỉ ghi thanh trạng thái.
  - When xuất thùng hoặc import PDF xong, Then `StepProgressDialog` ở lại, hiện thông điệp kết quả (kể cả dòng thiếu thùng `ActionsSection.cs:299`) và nút "Đóng"; không bật thêm hộp thoại nào.
  - When bấm một nút lúc app đang bận, Then thanh trạng thái ghi "Đang xử lý, vui lòng thử lại sau giây lát" (trước đây bỏ qua im lặng, `SectionBase.cs:30`).
  - Lỗi của việc chạy nền (tóm tắt thùng, đọc PO/Màu, lưu tự động) hiện trên thanh trạng thái hoặc chỉ báo lưu, không nuốt (`SizeListSection.cs:267,299`, `CurrentInfoSection.cs:60`). Riêng poll 3 giây vẫn im với lỗi tạm thời (`MainForm.cs:221`) để không spam.
- AC6 — Gõ không nháy form
  - Given danh sách size đã hiện, When gõ số lượng hoặc tick size, Then `BusyGate.BusyChanged` không phát (hiện phát vì `SizeListSection.cs:261` dùng `TryEnter`).
  - Tóm tắt thùng gọi sau khi ngừng gõ 300 ms; gate bận thì hẹn lại, không bỏ.
- AC7 — Thấy trạng thái lưu tự động
  - When sửa số lượng hoặc tick, Then chỉ báo ghi "Chưa lưu". When `quantity.auto_save` trả `saved = true`, Then ghi "Đã lưu lúc HH:mm". When lỗi, Then ghi "Lưu tự động lỗi" màu cảnh báo và giữ trạng thái chưa lưu.
  - When đến hạn lưu mà gate bận, Then hẹn lại sau 1 giây (hiện mất lượt, `SizeListSection.cs:285-289`).
- AC8 — Thông tin hiện tại đúng nghĩa
  - Given đã mở file và PO hoặc Màu rỗng, Then nhãn ghi "(trống)"; chỉ khi chưa mở file mới ghi "Chưa mở file" (hiện luôn ghi "Chưa mở file", `CurrentInfoSection.cs:77`).
  - Cảnh báo layout không còn nhắc "trước khi ghi" (`SizeListSection.cs:249`).
- AC9 — Layout
  - Không còn chiều cao hàng viết cứng 78 px (`MainForm.cs:85-88`); 5 hàng trên tự co theo nội dung. Form và dialog đặt `AutoScaleMode.Dpi`.
  - Tên file dài hiện dấu "…" và có tooltip đường dẫn đầy đủ. Mọi nút trên MainForm có phím tắt Alt (`&`) không trùng nhau và có tooltip.
  - `MainFormLayoutTests` (7 test) và `SizeListSectionTests` (11 test) PASS mà không sửa.
- AC10 — Dọn
  - Không còn `LastTabIndex`, `LastFilePath`. Record cấu hình lọc size khai báo đúng một lần trong `Dto/`.
- AC11 — Không hồi quy
  - `dotnet test csharp/ExcelController.sln` xanh; `pytest python/tests -q` vẫn 519 pass (không sửa Python).

## 4. Contracts
- API (JSON-RPC): `=` mọi lệnh UI còn gọi: `session.open_file / reload_sheets / copy_sheet / rename_sheet / prepare_copied_sheet / switch_sheet / get_header_info / poll`, `size.scan / get_column_map / detect_duplicates / delete_duplicate_rows`, `quantity.allocate / auto_save / read_items_per_box`, `box.export`, `pdf.parse / apply_import`, `config.get / set / get_dialog_geometry / save_dialog_geometry / get_last_dir / save_last_dir`, `sidecar.*`. Không thêm, không sửa, không xóa lệnh nào.
- Data: `~ UiSettings` (owner F-010) bỏ `LastTabIndex`, `LastFilePath`. File `ui_settings.json` cũ còn 2 khóa này vẫn đọc được (System.Text.Json bỏ qua khóa lạ).
- Events: `= BusyGate.BusyChanged`, `= progress`, `= Poll timer 3s`, `= Auto-save timer 10s`; `+ timer gom tóm tắt thùng 300 ms` (trong `SizeListSection`).
- FE:
  - `+ UiTheme` (`UiTheme.cs`, static): màu `Muted`, `Value`, `Success`, `Danger`, `Info`, `PrimaryBack`, `PrimaryBorder`; kích thước `ButtonHeight`, `PrimaryButtonHeight`, `RowGap`, `SectionPadding`, `DialogPadding`; `MonoFont`.
  - `+ UiControls` (`UiControls.cs`, static): `Button(string text, string toolTip, ButtonKind kind = ButtonKind.Normal)` với `enum ButtonKind { Normal, Primary, Dialog }` (nút AutoSize + MinimumSize, không đặt Width tay), `Caption(string text)`, `ValueLabel()`, `Row()`, `ToolTips` dùng chung.
  - `+ UiMessage` (`UiMessage.cs`, static): `Info`, `Warn`, `Error`, `bool Confirm(owner, text)`, `SaveChoice AskSaveOnExit(owner)` với `enum SaveChoice { Save, DontSave, Cancel }`.
  - `+ DialogBase` (`Dialogs/DialogBase.cs`, `abstract : Form`): khung FixedDialog, `Body` (TableLayoutPanel), thanh nút, `AddField(string label, Control field)`, `SetButtons(Button accept, Button? cancel)`.
  - `~ SectionBase` (owner F-010): `RunGuardedAsync` / `RunGuarded` báo bận lên thanh trạng thái; GroupBox AutoSize.
  - `~ AppState` (owner F-010): `+ event HeaderChanged`, phát trong `SetHeader`. Amended: 2026-12-01 S4 — `SetHeader` không phát sự kiện nào nên `CurrentInfoSection` không vẽ lại được khi PO/Màu đổi (AC8).
  - `~ SectionBase`: `+ protected OnUiThread(Action)` (BeginInvoke khi đã có Handle, ngược lại chạy thẳng). Amended: 2026-12-01 S4.
  - `~ ISizeSelection`: `+ void DiscardPendingEdits()` — `ActionsSection` gọi ngay trước `pdf.apply_import` để lần lưu tự động đang chờ không ghi số cũ đè lên dữ liệu vừa nhập. Amended: 2026-12-01 vòng kiểm 1 (blocker của verifier).
  - `~ SectionBase`: `+ protected UseAutoHeight()` (AutoSize + GrowAndShrink), 5 section một dòng gọi; `SizeListSection` và `BoxInfoSection` không gọi vì chúng lấp đầy hàng. Amended: 2026-12-01 S7.
  - `~ ActionsSection` (owner F-010): kế thừa `SectionBase`, tiêu đề "Thao tác".
  - `~ ISizeSelection` (owner F-010): bỏ `StopAutoSave()` (chỉ handler đã xóa gọi: `ActionsSection.cs:201,225`).
  - `~ StepProgressDialog` (owner F-006/F-007): `+ ShowResult(string message, bool warning)`; kế thừa `DialogBase`.
  - `~ UiError` (owner F-010): hiển thị qua `UiMessage`.
  - `~ SessionDto.cs`: `+ ConfigResult`, `+ SizeFilterValues`; `−` 11 record không còn ai dùng (đã rg): `HiddenRowsResult`, `InsertedRowsResult`, `FieldValueResult`, `FieldUpdateResult`, `ValidationResult`, `BoxRangesResult`, `WriteResult`, `QuantitiesResult`, `TotalQtyResult`, `ValidationError`, `ValidateQuantitiesResult`.
  - `~ BackendContractTests` (owner F-010): bỏ 2 ca `ValidateQuantities…` (dòng 92-113, DTO bị xóa); danh sách ở dòng 150-161 rút về đúng các lệnh UI còn gọi; `ConfigResult` riêng (dòng 77-80) đổi sang DTO chung.
  - `−` `SizeQuantityInputDialog`, `PdfReaderDialog`, `TextInputDialog`.
  - `=` `AppState`, `BusyGate`, `SectionContext` (chữ ký constructor giữ nguyên, test dùng), `BackendConnection`, `DialogGeometry`, `FilePickerMemory`, `IBoxSummaryView`.

## 5. Overlap check
| Việc liên quan | Chồng ở đâu | Quyết định |
|---|---|---|
| F-003, F-004, F-005, F-007 | Lệnh RPC ẩn/hiện dòng, ghi số lượng, sửa PO/Màu, đọc PDF mất nơi gọi phía C# | Giữ nguyên phía Python (extend không đổi hành vi backend); ghi BACKLOG việc dọn lệnh thừa. `pdf.apply_import` gọi thẳng service Python, không qua các lệnh RPC này nên không ảnh hưởng |
| F-004 (auto-save 10s) | `SizeListSection` timer + gate | Extend: thêm hẹn lại và chỉ báo; payload `quantity.auto_save` không đổi |
| F-006, F-007 (StepProgressDialog) | Cách kết thúc dialog tiến trình | Extend: kết quả hiện trong dialog thay cho MessageBox; `error.Step` / `CanResume` / thử lại giữ nguyên |
| F-009 (DialogGeometry) | Chỉ gắn cho 2 dialog bị xóa (`PdfReaderDialog.cs:78`, `SizeQuantityInputDialog.cs:40`) | `DialogGeometry` và lệnh `config.*_dialog_geometry` giữ lại nhưng không còn nơi gọi → ghi BACKLOG |
| F-010 | Toàn bộ `ui-csharp` | Extend, cùng kiến trúc Section/Dialog |
| D-002, D-001 | UI C# không chứa nghiệp vụ | Tuân thủ: không chuyển validate hay dựng thông báo sang C# |
| KNOWLEDGE [ui] một BusyGate chung | Tóm tắt thùng, auto-save | Giữ một gate; dùng `TryEnterQuiet` + hẹn lại |
| BACKLOG dòng 13 / 14 | Gate bận | 14 gộp vào AC7; 13 để ngoài |
| BACKLOG "Từ rà soát UI/UX" (8 mục) | Chính là phạm vi này | Đóng cả 8 khi DONE |

## 6. Open questions
Không có.

## 7. Plan
Repo không đặt giới hạn số dòng mỗi file cho C#. Hiện tại: `ActionsSection.cs` 477, `SizeListSection.cs` 303, `MainForm.cs` 293, `SheetSection.cs` 214 dòng; sau việc này `ActionsSection.cs` phải dưới 250.

### S1 [sonnet] (test) Acceptance tests cho mục 3
Files: `csharp/ExcelController.UI.Tests/UiConsistencyTests.cs` (mới), `csharp/ExcelController.UI.Tests/SaveIndicatorTests.cs` (mới)
Do: viết theo kiểu `MainFormLayoutTests.cs` (luồng STA, duyệt `Descendants`). Mỗi tiêu chí kiểm được bằng code ít nhất một test:
AC1 (ActionsSection là `SectionBase`, đúng 2 `Button`; `Assembly.GetType` của 3 dialog trả null) · AC2 (chiều cao nút thường bằng nhau; mọi `Form` trong namespace `Dialogs` kế thừa `DialogBase`) · AC4 (không nút nào có ký tự ngoài chữ, số, dấu câu, `&`; không nhãn nào chứa các từ cấm) · AC5 (lớp con thử của `SectionBase` gọi `RunGuardedAsync` lúc gate đang giữ → callback status nhận câu báo bận; `StepProgressDialog.ShowResult` làm thông điệp xuất hiện trong dialog) · AC6 (đặt `Text` của ô số lượng, chờ quá 300 ms với `Application.DoEvents`, `BusyChanged` không phát) · AC7 (sau khi sửa, có `Label` ghi "Chưa lưu") · AC8 (`AppState.SetWorkbook` + `SetHeader("", "")` → nhãn "(trống)"; chưa mở file → "Chưa mở file") · AC9 (mọi nút MainForm có `&`, ký tự sau `&` không trùng; nhãn tên file `AutoEllipsis`) · AC10 (`typeof(UiSettings)` không có 2 property).
Done when: project test build được nhờ chỉ dùng reflection / kiểu đã có cho phần chưa tồn tại, và các test mới FAIL vì thiếu hành vi; test cũ vẫn PASS.

### S2 [sonnet] Xóa chức năng đã bỏ
Files: `Sections/ActionsSection.cs`, `Sections/ISizeSelection.cs`, `Sections/SizeListSection.cs` (chỉ bỏ `StopAutoSave`), `Dto/SessionDto.cs`, `csharp/ExcelController.UI.Tests/BackendContractTests.cs`; xóa 3 file dialog nêu ở mục 2.
Do: xóa `AddHidden` và 7 handler; xóa 11 record ở mục 4 sau khi `rg` xác nhận không còn tham chiếu; sửa `BackendContractTests` như mục 4. Chưa đụng style.
Done when: `dotnet build csharp/ExcelController.sln` không lỗi, không cảnh báo mới; `rg -n "AddHidden|SizeQuantityInputDialog|PdfReaderDialog|TextInputDialog|StopAutoSave" csharp -g "*.cs"` rỗng (AC1); test AC1 PASS.

### S3 [sonnet] Nền style
Files: `UiTheme.cs`, `UiControls.cs`, `UiMessage.cs`, `Dialogs/DialogBase.cs` (mới), `UiError.cs`
Do: đúng chữ ký ở mục 4. Màu: gom các giá trị đang dùng — đỏ `198,40,40`, xanh lá `46,125,50`, xanh dương `21,101,192`, nền nút chính `200,230,201` / `187,222,251`, viền `189,189,189`; `Value` = màu chữ hệ thống (thôi dùng `Color.Blue`), `Muted` = `SystemColors.GrayText`. `AskSaveOnExit` dùng `System.Windows.Forms.TaskDialog` với 3 `TaskDialogButton` có tên. `UiError.Show` giữ bảng mã lỗi → Warning hiện có (`UiError.cs:27-32`).
Done when: build xanh; `rg -n "MessageBox\.Show|TaskDialog" csharp/ExcelController.UI -g "*.cs" -g "!UiMessage.cs"` chỉ còn các chỗ S4–S7 sẽ thay (AC2, AC3).

### S4 [sonnet] Các section dòng đơn dùng nền style
Files: `Sections/SectionBase.cs`, `Sections/FileSection.cs`, `Sections/SheetSection.cs`, `Sections/FilterConfigSection.cs`, `Sections/CurrentInfoSection.cs`
Do: viết lại trên `UiControls`. `SectionBase`: GroupBox AutoSize, câu báo bận (AC5). `FileSection` / `SheetSection`: thay các đoạn lease + `GuardAsync` tự viết (`FileSection.cs:61-64`, `SheetSection.cs:103-106, 180-183, 201-204`) bằng `RunGuardedAsync`; `RenameSheetAsync` gọi `RequireWorkbook`. Nhãn: "Chọn file Excel", "Tải lại", "Sao chép sheet", "Đổi tên", "Cài đặt". Tên file: `AutoEllipsis` + tooltip. `CurrentInfoSection`: AC8, lỗi đọc header lên thanh trạng thái. `FilterConfigSection`: dùng DTO chung, trạng thái rỗng màu `Muted`.
Done when: test AC8 và phần AC9 của các section này PASS; `MainFormLayoutTests` PASS không sửa.

### S5 [sonnet] Thao tác, dialog, thông tin thùng
Files: `Sections/ActionsSection.cs`, `Dialogs/StepProgressDialog.cs`, `Dialogs/SheetRenameDialog.cs`, `Dialogs/SizeFilterConfigDialog.cs`, `Sections/BoxInfoSection.cs`
Do: `ActionsSection : SectionBase`, bỏ 4 helper chép lại. Gom hai khối chạy dialog tiến trình gần giống nhau (`ActionsSection.cs:245-271` và `370-396`) thành một hàm. Kết thúc thành công: `dialog.ShowResult(...)` thay cho `Close()` + MessageBox (`ActionsSection.cs:281-290, 416-421`); giữ nguyên `WorkbookChanged` sau import (`:423`), `FirstWriteStep`, thử lại từ bước lỗi. Xác nhận import dùng `UiMessage.Confirm`. 3 dialog kế thừa `DialogBase`; lỗi nhập liệu dùng `UiMessage.Warn`. `BoxInfoSection`: đơn vị "pcs", "[đủ]" thay "[FULL]".
Done when: test AC1, AC2, AC5 PASS; `ActionsSection.cs` dưới 250 dòng.

### S6 [opus] SizeListSection: gate im lặng, gom tóm tắt, hẹn lại lưu, chỉ báo
Files: `Sections/SizeListSection.cs`
Do: timer gom 300 ms cho `quantity.allocate` qua `TryEnterQuiet`, bận thì khởi động lại timer; auto-save bận thì hẹn 1 giây; nhãn chỉ báo ba trạng thái; lỗi không nuốt; nhãn nút "Chọn tất cả", "Bỏ chọn tất cả", "Làm mới số liệu"; giữ nhãn "Không tìm thấy size nào" và 5 cột. Orchestrator tự làm vì đây là tranh chấp gate giữa poll, tóm tắt và lưu — sai thì mất dữ liệu người dùng gõ.
Done when: test AC6, AC7 PASS; `SizeListSectionTests` PASS không sửa.

### S7 [sonnet] MainForm, layout, DPI, dọn settings
Files: `MainForm.cs`, `UiSettings.cs`
Do: 5 hàng đầu `SizeType.AutoSize`, hàng size `Percent 100`, hàng thông tin thùng chiều cao theo `LogicalToDeviceUnits(170)`; `AutoScaleMode.Dpi` + `AutoScaleDimensions = new SizeF(96, 96)`; hỏi lưu khi đóng qua `UiMessage.AskSaveOnExit`; hộp thoại size trùng qua `UiMessage.Confirm`; bỏ 2 property của `UiSettings` và dòng ghi `MainForm.cs:254`.
Done when: toàn bộ `dotnet test` xanh; các lệnh rg ở mục 8 rỗng.

### S8 [opus] Update brain
Orchestrator cập nhật REGISTRY, SYSTEM (bảng lệnh ↔ nơi gọi, FE components, UiSettings), đóng 8 mục "Từ rà soát UI/UX" và dòng 14 trong BACKLOG, thêm mục: dọn 13 lệnh RPC không còn nơi gọi; `DialogGeometry` không còn nơi gọi.

## 8. Verification
- Commands: `dotnet build csharp/ExcelController.sln` · `dotnet test csharp/ExcelController.sln` · `"$LOCALAPPDATA/miniconda3/python.exe" -m pytest python/tests -q`
- Rủi ro verifier phải soi riêng:
  - Xóa nhầm thứ luồng Import / Xuất còn dùng (`PdfParseResult`, `PdfImportResult`, `BoxExportResult`, `FilePickerMemory`, `ProgressReceived`).
  - Luồng thử lại từ bước lỗi của `StepProgressDialog` sau khi thêm `ShowResult`.
  - `SizeListSection`: không còn đường nào làm mất lượt lưu; timer dừng khi đóng file.
  - Kiểm tay (không tự động hóa được): chạy app ở 100% / 125% / 150%, mở file thật, import PDF, xuất thùng, đóng app chọn "Lưu".
- Truy vết:

| Tiêu chí | Step | Test / Check |
|---|---|---|
| AC1 | S1, S2, S5 | `UiConsistencyTests` (2 nút, 3 kiểu vắng mặt); `rg -n "AddHidden\|Visible = false" csharp/ExcelController.UI/Sections/ActionsSection.cs` rỗng |
| AC2 | S1, S3–S7 | `UiConsistencyTests`; `rg -n "new Button" csharp/ExcelController.UI -g "*.cs" -g "!UiControls.cs"` rỗng; `rg -n "Color\.(FromArgb\|Red\|Blue\|Gray\|Black\|White)" csharp/ExcelController.UI -g "*.cs" -g "!UiTheme.cs"` rỗng |
| AC3 | S3, S5, S7 | `rg -n "MessageBox\.Show\|TaskDialog" csharp/ExcelController.UI -g "*.cs" -g "!UiMessage.cs"` rỗng; `rg -n "Yes: Lưu" csharp/ExcelController.UI` rỗng |
| AC4 | S1, S4–S6 | `UiConsistencyTests`; `rg -n "Reload\|Copy Sheet\|Settings\|Refresh\|Update \|Lỗi Validation\|Thành Công\|FULL" csharp/ExcelController.UI -g "*.cs"` rỗng |
| AC5 | S1, S4, S5 | `UiConsistencyTests` (báo bận, `ShowResult`); `rg -n "catch \(RpcException\)\s*$" -A2 csharp/ExcelController.UI/Sections` không còn khối rỗng |
| AC6 | S1, S6 | `SaveIndicatorTests` (BusyChanged không phát) |
| AC7 | S1, S6 | `SaveIndicatorTests` ("Chưa lưu"); verifier đọc nhánh hẹn lại |
| AC8 | S1, S4, S6 | `UiConsistencyTests`; `rg -n "trước khi ghi" csharp/ExcelController.UI` rỗng |
| AC9 | S1, S4, S7 | `MainFormLayoutTests`, `SizeListSectionTests` không sửa; `rg -n "Absolute, 78\|Height = 78" csharp/ExcelController.UI` rỗng; `rg -n "AutoScaleMode" csharp/ExcelController.UI/MainForm.cs csharp/ExcelController.UI/Dialogs/DialogBase.cs` có kết quả; kiểm tay DPI |
| AC10 | S1, S2, S4, S7 | `UiConsistencyTests`; `rg -n "LastTabIndex\|LastFilePath" csharp -g "*.cs"` rỗng; `rg -c "record ConfigResult" csharp -g "*.cs"` đúng 1 file |
| AC11 | S7 | `dotnet test` xanh; pytest 519 pass |

## Assumptions & dependencies
- Giả định: `AutoScaleMode.Dpi` trên form dựng bằng code co giãn đúng các kích thước đặt trong constructor ở 125% / 150%.   Nếu sai: S7 đổi sang nhân kích thước bằng `LogicalToDeviceUnits` trong `UiTheme`; chỉ kiểm được bằng mắt.
- Giả định: máy chạy test ở 100% DPI như hiện nay (các test layout so pixel).   Nếu sai: test layout cũ đã đỏ từ trước, không phải do việc này.

## Decisions
- Chọn: giữ nguyên 13 lệnh RPC phía Python vì việc này là dọn UI; xóa lệnh là đổi contract backend cùng hàng chục test Python.   Bác bỏ: xóa luôn trong F-013 — phạm vi phình sang nửa Python, rủi ro với `pdf.apply_import`.
- Chọn: kết quả Import / Xuất hiện ngay trong `StepProgressDialog` vì giữ được toàn bộ thông điệp backend mà không bật hộp thoại thứ hai. (durable)   Bác bỏ: chỉ ghi thanh trạng thái — mất dòng cảnh báo thiếu thùng và chi tiết dòng chèn.
- Chọn: thành công ghi thanh trạng thái, hộp thoại chỉ khi cần người dùng quyết định hoặc có lỗi / cảnh báo. (durable)
- Chọn: bỏ emoji trên nút, dùng chữ + tooltip + phím tắt vì emoji hiển thị tùy font máy và không theo theme.   Bác bỏ: giữ emoji cho mọi nút — nút dialog phải thêm emoji cho đồng bộ, vẫn lệ thuộc font.
- Chọn: nút AutoSize với MinimumSize thay vì Width viết tay vì tự vừa chữ tiếng Việt và DPI.
- Chọn: giữ một `BusyGate`, việc nền dùng `TryEnterQuiet` + hẹn lại. (durable)   Bác bỏ: gate riêng cho tóm tắt thùng — sidecar xử lý tuần tự nên gate riêng chỉ đẩy tranh chấp xuống hàng đợi RPC.
