# F-015 An toàn ghi dữ liệu: kiểm trước khi ghi, lưu trước khi rời sheet
Status: DRAFT
Related: F-014 extends (đường ghi số lượng, `quantity.auto_save`) · F-013 extends (`ISizeSelection`, sửa một phần D-009) · F-006, F-007, F-009 extends
Complexity: standard
Risk: normal
Session model: opus

## 1. Problem & goal
Đợt audit 2026-12-01 còn 7 mục "có thể sai hoặc mất dữ liệu" (BACKLOG). Chúng quy về 4 nguyên nhân gốc:

- **A. Backend ghi mù.** Mỗi đường ghi tự tính ô đích rồi ghi luôn, không kiểm gì:
  - ghi thường không có column_map thì chọn cột theo thứ tự size đang tick — `size_quantity_display_manager.py:70-71,118`;
  - ghi phân thùng không có cận trên so với cột Tot QTY — `size_quantity_display_manager.py:190-214`; auto-save không gọi `ensure_box_columns` (chỉ đường nhập PDF gọi, `session/pdf.py:42-50`);
  - size trùng: ghi số lượng lấy dòng đầu (`size_quantity_display_manager.py:58-59`), xuất thùng lấy dòng cuối (`box_list_export_manager.py:215-220`);
  - xóa khối số lượng trước khi ghi, ghi lỗi giữa chừng thì không trả lại — `quantity_service.py:148-149`.
- **B. UI bỏ số đang gõ khi rời ngữ cảnh.** Chỉ có lối thoát app gọi `FlushPendingEditsAsync` (`MainForm.cs:278`); đổi sheet, "Làm mới số liệu", "Tải lại", "Sao chép sheet", "Chọn file Excel", lưu cấu hình lọc đều bỏ số chưa lưu, không hỏi (`SizeListSection.cs:90-100,138`; `SheetSection.cs:112-131,209-224`; `FileSection.cs:57-81`; `FilterConfigSection.cs:62-69`).
- **C. `StepProgressDialog` chạy chồng.** Sau lỗi, nút "Thử lại" và "Đóng" vẫn bấm được trong lúc lượt thử lại đang chạy (`StepProgressDialog.cs:69-70`); lambda ở `ActionsSection.cs:92-93` không bắt lỗi ngoài `RpcException`.
- **D. Config lệch.** `update_config` gán bộ nhớ rồi mới lưu, lưu không atomic (`size_filter_config.py:106-110,48-56`).

"Xong" với người dùng: app không bao giờ ghi vào ô nó không chắc là ô đúng (gặp sheet lạ thì dừng và nói rõ lý do), và số đang gõ không bao giờ mất mà không được lưu hoặc được hỏi.

## 2. Scope
- In:
  - Một lớp "lập kế hoạch ghi → kiểm → chụp lại → ghi → lỗi thì trả lại" cho mọi đường ghi số lượng (`quantity.auto_save`, bước ghi số lượng của `pdf.apply_import`).
  - Bỏ hẳn ghi theo vị trí.
  - Auto-save phân thùng tự chèn cột thùng khi thiếu (dùng lại `ensure_box_columns`).
  - Size trùng: ghi số lượng và xuất thùng cùng từ chối, báo dòng trùng.
  - Quy tắc UI "lưu trước khi rời, lỗi mới hỏi" cho 6 lối rời; "Tải lại" nhận sheet hiện tại đã đổi; nhập PDF lỗi thì lưới đọc lại từ Excel; file bị đóng khi còn số chưa lưu thì cảnh báo.
  - Khóa nút `StepProgressDialog` khi đang chạy; bắt mọi lỗi trong lượt chạy.
  - `SizeFilterConfig`: lưu atomic, lưu xong mới đổi bộ nhớ, sửa copy nông ở `:35`.
- Out (cố ý không làm):
  - Cột trong column_map bị người dùng sắp xếp lại trong Excel giữa hai lần "Làm mới số liệu": chỉ chặn được phần lộ ra qua kiểm cận Tot QTY và ô công thức. Không đọc lại layout trước mỗi lượt ghi, vì làm vậy đổi chế độ ghi từ phân thùng sang thường sau lượt lưu đầu (`quantity_service.py:181`).
  - Poll không đọc `current_sheet` (`MainForm.cs:198-205`): đổi sheet trong Excel vẫn không được nhận ra giữa hai lần bấm "Tải lại".
  - Số gõ cho size chưa tick không được ghi (đúng thiết kế hiện tại, `SizeListSection.cs:420,458`).
  - Ghi phân thùng vẫn xóa cả khối, kể cả size không tick (AC2 của F-014).
  - Chọn "Không lưu" khi thoát vẫn bỏ số (người dùng tự chọn).
  - `DialogConfigManager` (copy nông, không merge mặc định).
  - Các mục BACKLOG cùng file nhưng khác nguyên nhân: nhập PDF gặp gate bận phải chọn lại file (`ActionsSection.cs:156-175`), nút Sao chép sheet chưa khóa khi chờ gate (`SheetSection.cs:126`), hai hộp cảnh báo liên tiếp khi copy sheet.

## 3. Acceptance criteria

### Backend — kiểm trước khi ghi
Mọi trường hợp "từ chối" dưới đây: không ô nào bị ghi hay xóa (`clear_block` chưa được gọi), `quantity.auto_save` trả `saved: false`, `status` là câu tiếng Việt nêu lý do, `reason` là mã tương ứng; bước ghi số lượng của `pdf.apply_import` ném lỗi với cùng câu đó (ra `IMPORT_STEP_FAILED`, các bước trước giữ nguyên, chạy lại được từ bước lỗi).

- AC1 — Cột đích ngoài vùng cột thùng
  - Given column_map trỏ một size đã tick tới cột ≥ cột Tot QTY hoặc ≤ cột size. When auto-save. Then từ chối, `reason = OUT_OF_RANGE`, status nêu size và chữ cột.
- AC2 — Không thấy cột Tot QTY
  - Given `find_total_qty_column` trả `None`. When auto-save (cả hai chế độ) hoặc ghi số lượng từ PDF. Then từ chối, `reason = TOT_QTY_NOT_FOUND` (theo D-011: không đoán cột).
- AC3 — Ô đích đang chứa công thức
  - Given một ô dữ liệu sắp ghi có công thức. When auto-save. Then từ chối, `reason = FORMULA_IN_TARGET`, status nêu địa chỉ ô.
- AC4 — Size trùng
  - Given một size đã tick nằm ở 2 dòng trở lên. When auto-save hoặc ghi từ PDF. Then từ chối, `reason = DUPLICATE_SIZE`, status nêu size và các số dòng.
  - Given size trùng nhưng không được tick. Then lượt ghi chạy bình thường.
- AC5 — Không ghi theo vị trí
  - Given column_map rỗng và không có số pcs mỗi thùng. When auto-save hoặc ghi từ PDF. Then từ chối, `reason = NO_BOX_LAYOUT`, status hướng dẫn kiểm ô G18 hoặc bấm "Làm mới số liệu".
  - Given column_map có dữ liệu nhưng một size đã tick không có trong map hoặc trải nhiều cột. Then size đó bị bỏ qua và nêu trong status như hiện nay (`quantity_service.py:189-191`), các size khác vẫn ghi.
- AC6 — Phân thùng cần nhiều cột hơn chỗ trống
  - Given auto-save ở chế độ phân thùng cần N cột, trước Tot QTY chỉ có M < N cột. When auto-save. Then `ensure_box_columns` chèn đủ cột trước khi ghi; mọi ô ghi nằm bên trái cột Tot QTY; công thức cột Tot QTY còn nguyên.
  - Thất bại: sau khi chèn vẫn không đủ chỗ → từ chối, `reason = NO_ROOM`, khối số lượng chưa bị xóa.
- AC7 — Ghi lỗi giữa chừng thì trả lại
  - Given kế hoạch hợp lệ, COM ném lỗi sau khi đã xóa khối hoặc đã ghi một phần. Then khối số lượng và dòng 15/16 của các cột thùng trở về đúng nội dung trước lượt ghi; lệnh ném `COMMAND_FAILED` với thông báo gốc.
  - Thất bại: việc trả lại cũng lỗi → thông báo thêm câu "Sheet có thể đang dở dang, hãy kiểm tra lại trong Excel".
- AC8 — Hành vi hợp lệ không đổi
  - Ghi theo map một cột; ô trống của size đã tick = xóa ô (D-010); phân thùng ghi From/To Ctn dòng 15/16 và bỏ qua ô công thức ở hai dòng đó (`size_quantity_display_manager.py:218-225`); nhập PDF xóa số cũ rồi ghi. Test hiện có giữ nguyên kết quả; chỉ sửa test dựa vào ghi theo vị trí hoặc fake không có cột Tot QTY, liệt kê trong báo cáo.
- AC9 — Xuất danh sách thùng với size trùng
  - Given cột size trong phạm vi đọc có size trùng. When `box.export`. Then bước đọc dải thùng lỗi (`EXPORT_STEP_FAILED`) với câu nêu size và các dòng; không tạo sheet mới.
- AC10 — Lưu cấu hình
  - Given ghi file config lỗi. When `config.set`. Then lệnh báo lỗi, giá trị trong bộ nhớ và file trên đĩa đều như trước.
  - Given ghi thành công. Then file và bộ nhớ cùng mang giá trị mới; không còn file tạm.
  - Given file config chưa tồn tại. Then tạo từ mặc định mà không dùng chung dict với `DEFAULT_CONFIG`.

### UI — lưu trước khi rời
"Rời" gồm 6 lối: đổi sheet ở combo, "Làm mới số liệu", "Tải lại", "Sao chép sheet", "Chọn file Excel" (sau khi đã chọn file), mở "Cấu hình lọc".

- AC11 — Còn số chưa lưu thì lưu trước
  - Given lưới đang "Chưa lưu". When người dùng rời bằng một trong 6 lối. Then `quantity.allocate` + `quantity.auto_save` được gọi trước lệnh của lối đó (`session.switch_sheet`, `session.reload_sheets`, `session.copy_sheet`, `session.open_file`, mở dialog cấu hình, đọc lại lưới), rồi lối đó chạy tiếp như cũ.
  - Given không có số chưa lưu. Then không có lệnh lưu nào được gọi thêm.
- AC12 — Lưu không được thì hỏi
  - Given lượt lưu ở AC11 thất bại (RPC lỗi, `saved: false` kèm status, hoặc chờ gate quá 15 s). Then hiện hộp Xác nhận: "Số lượng vừa nhập CHƯA được ghi vào Excel. Bỏ số chưa lưu và tiếp tục?".
  - Chọn Không: lệnh của lối rời không được gọi, combo sheet về giá trị cũ, số trên lưới còn nguyên, chỉ báo vẫn là chưa lưu, lưu tự động chạy lại.
  - Chọn Có: số chưa lưu bị bỏ, lối rời chạy tiếp.
- AC13 — Không lưu nhầm sheet
  - Given đã đổi sheet thành công. Then không lượt `quantity.auto_save` nào sau đó mang số gõ cho sheet cũ (`ResetPendingWork` ở `SizeListSection.cs:96-99` giữ nguyên làm chốt chặn).
- AC14 — "Tải lại" nhận sheet hiện tại đã đổi
  - Given `session.reload_sheets` trả `current_sheet` khác sheet UI đang hiện. Then combo chọn sheet đó và lưới size đọc lại.
- AC15 — Nhập PDF lỗi
  - Given `pdf.apply_import` lỗi sau khi đã bỏ số chưa lưu. When đóng hộp tiến trình. Then lưới đọc lại từ Excel, chỉ báo lưu trống.
- AC16 — File bị đóng khi còn số chưa lưu
  - Given lưới "Chưa lưu", poll phát hiện workbook đã đóng. Then hiện một hộp Cảnh báo: "File Excel đã đóng. Số lượng vừa nhập chưa kịp lưu đã mất.". Không có số chưa lưu thì không hiện gì thêm.

### UI — hộp tiến trình
- AC17 — Không chạy chồng
  - Given hộp tiến trình đang báo lỗi. When bấm "Thử lại". Then cả "Thử lại" và "Đóng" bị khóa tới khi lượt chạy kết thúc (`ShowResult` hoặc `ShowError`); bấm thêm không khởi động lượt thứ hai.
- AC18 — Lỗi ngoài `RpcException`
  - Given lượt chạy ném lỗi khác `RpcException`. Then hộp tiến trình hiện lỗi đó, nút "Đóng" bấm được, app không văng.

## 4. Contracts
- API:
  - `~ quantity.auto_save` (owner F-004, F-014): thêm khóa `reason` trong kết quả khi từ chối (`OUT_OF_RANGE`, `TOT_QTY_NOT_FOUND`, `FORMULA_IN_TARGET`, `DUPLICATE_SIZE`, `NO_BOX_LAYOUT`, `NO_ROOM`); không còn ghi theo vị trí; có thể chèn cột thùng. Request không đổi.
  - `~ pdf.apply_import` (owner F-007): bước ghi số lượng từ chối theo cùng bộ kiểm; không còn ghi theo vị trí khi thiếu số pcs mỗi thùng.
  - `~ box.export` (owner F-006): size trùng → `EXPORT_STEP_FAILED`.
  - `~ config.set` (owner F-009): lưu lỗi không đổi bộ nhớ.
  - `= session.switch_sheet / reload_sheets / copy_sheet / open_file`, `= quantity.allocate`: không đổi. Không thêm lệnh RPC, không đổi `COMMANDS` / `LONG_RUNNING_METHODS`.
- Python:
  - `+ excel_automation/quantity/write_plan.py`: `WriteCell`, `WritePlan`, `WritePlanError(code, message)`, hàm dựng và kiểm kế hoạch, chụp / trả lại khối. Thêm vào `hiddenimports` của `python/excel_backend.spec` (hiện có 2 module `quantity` ở `:50,57`).
  - `+ sheet_utils.size_row_index(worksheet, column_index, start_row, end_row) -> Dict[str, List[int]]`: nơi duy nhất dựng size → các dòng.
  - `~ quantity_service.WriteTarget` (owner F-014, `quantity_service.py:102-107`): `+ total_qty_column: Optional[int]`, `+ ensure_box_columns: Optional[Callable[[int], int]]`.
  - `~ SizeQuantityDisplayManager.write_quantities_to_excel / write_allocated_quantities_to_excel` (owner F-004, F-014): nhận kế hoạch đã kiểm; bỏ nhánh vị trí (`:70-71`).
  - `~ SizeFilterConfig.update_config / _save_config / _load_config` (owner F-009).
  - `= ExcelCOMManager.find_total_qty_column` (`excel_com_manager.py:720`), `= ensure_box_columns` (`:648`), `= clear_quantity_columns` (`:762`).
- FE (C#):
  - `~ ISizeSelection` (owner F-013, F-014; `ISizeSelection.cs`): `+ Task<bool> ConfirmLeaveAsync()`.
  - `~ SectionContext` (`SectionContext.cs`): `+ Func<string, bool> Confirm`, `+ Action<string> Warn`, mặc định gọi `UiMessage`; là chỗ thay thế trong test.
  - `~ StepProgressDialog` (owner F-006, F-013): khóa nút khi đang chạy.
  - `= UiMessage`, `= BusyGate`, `= SectionBase.RunGuardedAsync / RunGuardedWaitAsync`, `= FlushPendingEditsAsync`, `= ResumeAutoSave`, `= DiscardPendingEdits`.

## 5. Overlap check
| Việc liên quan | Chồng ở đâu | Quyết định |
|---|---|---|
| F-014 | `quantity.auto_save`, `WriteTarget`, `_write_plain` / `_write_allocated`, `clear_quantity_columns` | Extend: thêm lớp kế hoạch phía trước, giữ D-010, D-011, D-013 |
| F-013 / D-009 | D-009: "số chưa lưu bị bỏ ngay khi ngữ cảnh đổi" | Người dùng chọn "lưu trước, lỗi mới hỏi" (2026-12-02). D-009 giữ phần gate và hẹn lại; phần bỏ số được thay bằng quyết định mới. `ResetPendingWork` sau khi đổi ngữ cảnh vẫn giữ làm chốt chặn |
| F-014 / D-014 | Chờ gate 15 s, hết hạn thì nêu rõ | Reuse: `FlushPendingEditsAsync` đã chờ 15 s (`SizeListSection.cs:390`) |
| F-013 / D-008 | Hộp thoại chỉ cho quyết định, cảnh báo, lỗi | Tuân theo: thêm 1 Xác nhận và 1 Cảnh báo, không thêm hộp báo thành công |
| F-008 | `DuplicateSizeDetector.detect_duplicates` | Không sửa; ghi và xuất thùng dùng helper mới `size_row_index`. Xóa dòng trùng vẫn là luồng của F-008 |
| F-007 | `session/pdf.py:42-71`, `pdf_service.py:96` | Extend: bước ghi đi qua cùng bộ kiểm; `ensure_box_columns` ở bước riêng giữ nguyên |
| F-006 | `box_list_export_manager.py:215-220` | Extend: size trùng thì lỗi thay vì lấy dòng cuối |
| F-009 | `size_filter_config.py` | Extend |
| BACKLOG | 7 mục nhóm "sai / mất dữ liệu", mục "ô trống bị xóa theo vị trí" (hết khi bỏ ghi theo vị trí), mục copy nông của `SizeFilterConfig` | Nằm trong scope. Các mục cùng file nhưng khác nguyên nhân: xem Out |

## 6. Open questions
Không có. Ba điểm phải hỏi đã được trả lời ngày 2026-12-02: lưu trước lỗi mới hỏi; size trùng thì từ chối; không dùng ghi theo vị trí.

## 7. Plan
Repo không đặt giới hạn số dòng mỗi file; số dòng hiện tại ghi để biết chỗ cần tách.

### S1 [sonnet] (test) Test Python cho AC1–AC10
Files: python/tests/test_f015_write_plan.py (mới), python/tests/test_f015_config_atomic.py (mới)
Do: mỗi AC ít nhất một test qua `quantity_service.auto_save_quantities`, `write_imported_quantities`, `BoxListExportManager` và `SizeFilterConfig`. Dùng fake có `Formula` / `HasFormula` theo mẫu `test_f014_data_safety.py:65-181` (`fakes.py` không có). AC7 dùng fake ném lỗi ở lần ghi thứ k. AC10 dùng thư mục tạm, không chạm `data/` (KNOWLEDGE [test]).
Done when: test chạy được và FAIL vì thiếu hành vi; bộ test cũ vẫn xanh.

### S2 [sonnet] (test) Test C# cho AC11–AC18
Files: csharp/ExcelController.UI.Tests/LeaveContextTests.cs (mới), StepProgressDialogTests.cs (mới)
Do: dùng `BackendConnection.ForClient` + transport giả theo mẫu `SizeListFlushTests.cs:16-70`; ghi lại thứ tự lệnh RPC để chứng minh `quantity.auto_save` đi trước lệnh của lối rời; thay `SectionContext.Confirm` / `Warn` bằng delegate giả. Bơm `Application.DoEvents()`, không `.GetAwaiter().GetResult()` (KNOWLEDGE [test-cs]).
Done when: build lỗi đúng vì thiếu member mới (`ConfirmLeaveAsync`, `Confirm`, `Warn`), không vì lý do khác.

### S3 [sonnet] Module kế hoạch ghi
Files: python/excel_automation/quantity/write_plan.py (mới), python/excel_automation/sheet_utils.py (251 dòng), python/excel_backend.spec
Do: `size_row_index`; dựng kế hoạch cho chế độ thường (từ column_map) và phân thùng (từ `plan_box_columns` + dịch cột); kiểm 5 điều kiện của AC1–AC5 và cận `NO_ROOM`; `snapshot` / `restore` khối `[start_row..end_row] × [cột size + 1..Tot QTY − 1]` và dòng 15/16 bằng một lần đọc / ghi `Range.Formula`. Module không tự ghi số lượng.
Done when: test đơn vị của S1 cho phần dựng và kiểm kế hoạch PASS; `test_backend_packaging.py` PASS.

### S4 [opus] Nối kế hoạch vào đường ghi
Files: python/excel_automation/quantity/size_quantity_display_manager.py (240 dòng), python/backend/quantity_service.py (216), python/backend/session/quantity.py (45), python/backend/session/pdf.py (113)
Do: thứ tự bắt buộc: (phân thùng) `ensure_box_columns` → tìm Tot QTY → dựng kế hoạch → kiểm → chụp → `clear_block` → ghi → lỗi thì trả lại rồi ném. Bỏ nhánh vị trí. `auto_save_quantities` đổi `WritePlanError` thành `saved: false` + `status` + `reason`; `write_imported_quantities` để lỗi nổi lên. Orchestrator tự làm vì đây là thứ tự xóa / ghi / trả lại trên dữ liệu thật và chạm 4 module.
Done when: toàn bộ test S1 nhóm AC1–AC8 PASS không sửa test; `pytest python/tests` (bỏ live) xanh; test cũ phải sửa được liệt kê kèm lý do.

### S5 [sonnet] Xuất thùng với size trùng và lưu config atomic
Files: python/excel_automation/box/box_list_export_manager.py (859 dòng), python/excel_automation/config/size_filter_config.py (135)
Do: thay vòng `size_to_row` ở `:215-220` bằng `size_row_index`, size trùng thì ném `RuntimeError` nêu size và dòng. `_save_config` ghi file tạm cùng thư mục rồi `os.replace`; `update_config` dựng bản mới, lưu xong mới gán; `:35` dùng `copy.deepcopy`.
Done when: test S1 nhóm AC9, AC10 PASS; `test_box_list_export_diagnostics.py`, `test_reopen_export_completeness.py` vẫn xanh.

### S6 [sonnet] `ConfirmLeaveAsync` và chỗ thay thế hộp thoại
Files: csharp/ExcelController.UI/Sections/SectionContext.cs (33 dòng), ISizeSelection.cs (16), SizeListSection.cs (464), MainForm.cs (307)
Do: `ConfirmLeaveAsync`: không có số chưa lưu → `true`; `FlushPendingEditsAsync` thành công → `true`; thất bại → `Context.Confirm(...)`: Có → `DiscardPendingEdits`, `true`; Không → `ResumeAutoSave`, `false`. Phải gọi khi chưa giữ gate (`BusyGate` không vào lại được). Nút "Làm mới số liệu" (`SizeListSection.cs:75`) gọi nó trước `ReloadAsync`. `MainForm` nối `Confirm` / `Warn` vào `UiMessage`; khi workbook biến mất mà đang có số chưa lưu thì `Warn` một lần (AC16).
Done when: test S2 của AC11 (lối "Làm mới số liệu"), AC12, AC16 PASS; `UiConsistencyTests` xanh.

### S7 [sonnet] Áp quy tắc cho các lối rời còn lại
Files: csharp/ExcelController.UI/Sections/SheetSection.cs (225 dòng), FileSection.cs (82), FilterConfigSection.cs (70)
Do: gọi `Context.Sizes.ConfirmLeaveAsync()` trước `session.switch_sheet` (`SheetSection.cs:217`; trả `false` thì trả combo về sheet cũ như nhánh lỗi ở `:223`), trước `session.reload_sheets` (`:112`), trước `session.copy_sheet` (`:126`), trước `session.open_file` (`FileSection.cs:73`, sau khi chọn file), trước khi mở dialog (`FilterConfigSection.cs:64`). `ReloadSheetsAsync`: `current_sheet` trả về khác sheet đang hiện thì chọn lại combo và gọi `Context.SheetChanged` (AC14).
Done when: test S2 của AC11 (5 lối còn lại), AC13, AC14 PASS.

### S8 [sonnet] Hộp tiến trình và nhập PDF lỗi
Files: csharp/ExcelController.UI/Dialogs/StepProgressDialog.cs (139 dòng), csharp/ExcelController.UI/Sections/ActionsSection.cs (229)
Do: bấm "Thử lại" khóa cả hai nút, `ShowResult` / `ShowError` mở lại; `RunExportAsync` (`:106-126`) và `RunImportAsync` (`:198-228`) bắt thêm `Exception` và gọi `ShowError(..., canRetry: false)`. Sau khi hộp tiến trình của nhập PDF đóng mà lượt chạy lỗi, gọi `Context.Sizes.ReloadAsync()` (AC15).
Done when: test S2 của AC15, AC17, AC18 PASS; `dotnet test csharp/ExcelController.sln` xanh.

### S9 [opus] Update brain
Orchestrator cập nhật REGISTRY, SYSTEM (contract đổi, module `write_plan`), DECISIONS (3 quyết định durable bên dưới, ghi chú sửa D-009), KNOWLEDGE, đánh dấu các mục BACKLOG đã xử lý và thêm mục kiểm tay.

## 8. Verification
- Commands:
  - `EXCELCTL_SKIP_LIVE=1 "$LOCALAPPDATA/miniconda3/python.exe" -m pytest python/tests -q --deselect python/tests/test_live_excel_e2e.py`
  - `dotnet test csharp/ExcelController.sln`
- Rủi ro verifier phải soi riêng:
  - Thứ tự ở S4: không có đường nào gọi `clear_block` trước khi kiểm xong.
  - `ConfirmLeaveAsync` không bị gọi khi đang giữ gate (sẽ chờ 15 s rồi trả `false`).
  - Kẽ hở giữa lúc lưu xong và lúc lệnh rời chạy: số gõ trong kẽ đó bị `ResetPendingWork` bỏ, không được ghi sang sheet mới (AC13).
  - Chế độ ghi không bị đổi: sheet chưa có map và có số pcs mỗi thùng vẫn phân thùng ở mọi lượt lưu.
- Kiểm tay trên Excel thật (fake COM không mô phỏng được): `Range.Formula` chụp rồi ghi lại giữ đúng số và công thức; chèn cột thùng từ auto-save; đổi sheet khi đang "Chưa lưu".
- Truy vết:

| Tiêu chí | Step | Test / Check |
|---|---|---|
| AC1–AC5 | S1, S3, S4 | `test_f015_write_plan.py` |
| AC6, AC7 | S1, S4 | `test_f015_write_plan.py` |
| AC8 | S4 | toàn bộ `pytest python/tests` (bỏ live); AC5: `rg -n "position" python/excel_automation/quantity/size_quantity_display_manager.py` rỗng |
| AC9 | S1, S5 | `test_f015_write_plan.py` (nhóm box export) |
| AC10 | S1, S5 | `test_f015_config_atomic.py` |
| AC11–AC14 | S2, S6, S7 | `LeaveContextTests.cs` |
| AC15 | S2, S8 | `LeaveContextTests.cs` |
| AC16 | S2, S6 | `LeaveContextTests.cs` |
| AC17, AC18 | S2, S8 | `StepProgressDialogTests.cs` |

## Assumptions & dependencies
- Giả định: đọc `Range.Formula` của một khối rồi gán lại trả đúng cả số lẫn công thức trên Excel thật.   Nếu sai: đổi sang chụp `Formula` cho ô công thức và `Value` cho ô còn lại; chỉ ảnh hưởng `write_plan.snapshot / restore`.
- Giả định: mọi file packing list đang dùng đều có cột "Tot QTY" nhận ra được bằng `find_total_qty_column`.   Nếu sai: file đó sẽ bị từ chối ghi (AC2) cho tới khi sửa nhãn; đây là hành vi mong muốn theo D-011 nhưng người dùng cần biết.

## Decisions
- (durable) Chọn: rời ngữ cảnh thì lưu trước, lưu không được mới hỏi; sửa phần "bỏ ngay" của D-009.   Bác bỏ: luôn hỏi (thêm một lần bấm mỗi lần đổi sheet); giữ D-009 (mất số không báo).
- (durable) Chọn: mọi lượt ghi số lượng đi qua kế hoạch đã kiểm; sai một điều kiện thì từ chối cả lượt.   Bác bỏ: ghi phần hợp lệ, bỏ phần sai (sheet ở trạng thái nửa vời, khó nhận ra).
- (durable) Chọn: bỏ ghi theo vị trí; size trùng thì từ chối ở cả ghi lẫn xuất thùng.   Bác bỏ: giữ ghi theo vị trí kèm chốt chặn; cùng lấy dòng đầu kèm cảnh báo (người dùng đã chọn 2026-12-02).
- Chọn: auto-save phân thùng tự chèn cột thùng khi thiếu, như nhập PDF.   Bác bỏ: từ chối và bắt người dùng tự chèn cột (không có nút nào trong app làm việc đó).
- Chọn: `reason` là khóa thêm trong kết quả `quantity.auto_save`, không thêm mã lỗi RPC.   Bác bỏ: ném `RpcError` (auto-save chạy nền, lỗi sẽ thành "Lưu tự động lỗi - sẽ thử lại" và lặp vô ích).

## Rollback
- Cách lùi: revert commit; không có migration, không đổi định dạng file config.
- Dữ liệu: không có thay đổi nào không lùi được. Cột thùng do auto-save chèn nằm lại trên sheet (vô hại).
- Dấu hiệu phải lùi: file packing list hợp lệ bị từ chối ghi hàng loạt (AC2 / AC3 quá chặt với template thật).
