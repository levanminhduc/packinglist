# F-014 Backend: đúng dữ liệu, bền, gọn code
Status: DONE
Related: F-013 extends (xóa nốt phần backend của các nút đã bỏ) · F-002, F-004, F-007, F-010 (sửa contract của chúng)
Complexity: hard
Risk: normal
Session model: mythos

## 1. Problem & goal
Đợt phân tích backend 2026-12-01 cho thấy backend không chậm (import 0,18 s, đọc Excel theo khối) nhưng có 4 nhóm vấn đề, xếp theo giá trị: (1) sai / mất dữ liệu, (2) lớp RPC và các thao tác COM dễ gãy, (3) code không còn ai gọi, (4) cấu trúc lặp và viết cứng. Người dùng còn hay báo lỗi khi copy sheet; hai nguyên nhân không phụ thuộc template là bước bị bỏ qua khi app bận và tên sheet không hợp lệ.

"Xong" nghĩa là: số trên UI và số trong Excel không lệch nhau vì backend, app không tự đóng / thoát Excel của người dùng, copy sheet không bỏ bước im lặng, sidecar không văng vì message hỏng, và mỗi khái niệm (bulk, layout template, chuẩn hóa giá trị COM, lệnh RPC) chỉ còn một chỗ định nghĩa.

## 2. Scope
- In: `python/backend/`, `python/excel_automation/` (trừ `pdf/` chỉ xóa hàm chết), `python/tests/`, `csharp/ExcelController.Ipc/RpcClient.cs`, `csharp/ExcelController.UI/` (BackendConnection, MainForm đóng app, BusyGate, SectionBase, SheetSection, SheetRenameDialog, SizeListSection, ISizeSelection, UiError, Dto, DialogGeometry), test C# tương ứng, `python/excel_backend.spec` nếu thêm / xóa module.
- Out (cố ý không làm):
  - Tự khởi động lại sidecar khi nó chết; khôi phục `ScreenUpdating` / `Calculation` sau khi sidecar bị kill giữa chừng.
  - Hủy job COM đã bắt đầu khi quá hạn (job vẫn chạy tiếp, lệnh sau xếp hàng).
  - Cache danh sách sheet trong poll (cần cách nhận biết đổi tên trong Excel).
  - Tách `excel_com_manager.py` và `box_list_export_manager.py` thành nhiều file.
  - `DisplayAlerts=False` đặt lên Excel của người dùng; lớp config không đồng nhất; size trùng lấy dòng đầu / dòng cuối; `BoxListExportConfig.size_column`.
  - Kiểm tay trên Excel thật và DPI (ghi ở mục 8).

## 3. Acceptance criteria

### Nhóm 1 — đúng dữ liệu
- AC1 — Xóa trắng ô số lượng trên UI thì ô trong Excel cũng trống.
  - Given session có `size_column_map = {"038": [7], "040": [8]}` và sheet đang có số ở cả hai ô; When `quantity.auto_save` nhận `selected_sizes = ["038","040"]`, `raw_quantities = {"038": "", "040": "12"}`; Then ô của 038 được ghi `None`, ô của 040 = 12, kết quả `saved: true`.
  - Khi mọi size đều trống mà có ít nhất một size có đúng một cột trong map: các ô đó bị xóa, `saved: true`. Size có nhiều cột hoặc không có trong map vẫn bị bỏ qua như cũ (python/excel_automation/quantity/size_quantity_display_manager.py:95-113).
- AC2 — Ghi kiểu phân thùng không để lại số cũ ở cột không còn dùng.
  - Given `size_column_map` rỗng, có `items_per_box`, sheet tìm được cột "Tot QTY"; When ghi phân thùng; Then trước khi ghi, khối từ cột thùng đầu tới cột ngay trước "Tot QTY", từ dòng size đầu tới dòng size cuối được `ClearContents`.
  - Không tìm được "Tot QTY": không xóa khối, vẫn ghi như cũ.
- AC3 — `quantity.auto_save` tự tính phân thùng từ số nó nhận, không dựa vào `quantity.allocate` gọi trước.
  - Given `session.allocation_result` đang là kết quả của một bộ số khác; When `quantity.auto_save` với `raw_quantities` mới; Then số ghi xuống khớp phân thùng của `raw_quantities` mới. `items_per_box` lấy từ session, thiếu thì đọc từ G18.
- AC4 — `session.poll` không ghi gì vào sheet.
  - Given cột size có `38.5`; When `session.poll`; Then không ô nào bị ghi, `sizes` vẫn chứa "039". `size.scan` vẫn làm tròn và ghi lại như cũ.
- AC5 — Mở file thứ hai không đóng file thứ nhất; mở lỗi không thoát Excel.
  - When `session.open_file` lần hai với file khác; Then workbook cũ không bị `Close`.
  - When file cần mở đã đang mở trong Excel (so `FullName`, không phân biệt hoa thường); Then dùng lại workbook đó, không gọi `Workbooks.Open`.
  - When mở lỗi; Then `excel_app.Quit()` không được gọi, không workbook nào bị `Close`.
- AC6 — Nhập PO từ PDF lên sheet đã có số: số cũ bị xóa trước khi ghi (cùng điều kiện "Tot QTY" như AC2), kể cả khi sheet không có `items_per_box`.
- AC7 — Chọn "Lưu" khi thoát mà lưu lỗi thì người dùng được báo.
  - Given `workbook.Save()` ném lỗi; When `sidecar.shutdown {save_changes: true}`; Then kết quả `{shutdown: true, save_error: "<thông báo>"}`, session vẫn nhả workbook. Lưu được hoặc không lưu: `save_error: null`.
  - UI: có `save_error`, hoặc lệnh shutdown lỗi / quá hạn khi đang yêu cầu lưu, thì hiện `UiMessage.Warn` nói file chưa được lưu và vẫn đang mở trong Excel, rồi mới đóng app. Hạn chờ khi lưu là 120 s (trước là 10 s).
- AC8 — Thoát chọn "Lưu" khi chỉ báo đang "Chưa lưu": số vừa gõ được ghi vào Excel trước khi gửi `sidecar.shutdown`.
- AC9 — Phạm vi dòng dữ liệu tính theo cột size, không theo cột A.
  - Given cột A trống từ dòng 21, cột size có dữ liệu tới dòng 30; Then `detect_end_row()` = 30; cập nhật PO và màu (bước 4, 5 của nhập PDF) điền tới dòng 30; xóa số lượng của sheet copy phủ tới dòng 30.
- AC10 — Không còn mặc định "cột 51" khi không thấy "Tot QTY".
  - Dò "Tot QTY" từ cột thùng đầu tới cột cuối có dữ liệu ở các dòng header (14–18), không dừng ở cột 52.
  - Given sheet không có "Tot QTY" và không có công thức `=SUM` ở dòng size đầu; When `session.prepare_copied_sheet`; Then không ô nào bị xóa, `cleared_count = 0`, `warning` là chuỗi tiếng Việt nói không tìm thấy cột Tot QTY; UI ghi cảnh báo đó ra thanh trạng thái. Bình thường `warning = null`.

### Copy sheet
- AC11 — Luồng copy sheet không bỏ bước khi app đang bận.
  - Given gate đang bị việc nền giữ; When tới bước copy, đổi tên hoặc dọn sheet; Then bước đó chờ gate (tối đa 15 s) rồi chạy. Hết hạn: `UiMessage.Warn` nêu rõ bước nào chưa làm.
- AC12 — Tên sheet không hợp lệ bị chặn ngay ở hộp đổi tên.
  - Tên dài hơn 31 ký tự, chứa một trong `: \ / ? * [ ]`, bắt đầu hoặc kết thúc bằng `'`: hộp thoại hiện cảnh báo và không đóng.
  - Backend `session.rename_sheet` với tên như vậy hoặc trùng tên (kể cả sheet ẩn): lỗi `data.code = INVALID_SHEET_NAME`; UI hiện dạng cảnh báo, không phải "Lỗi".

### Nhóm 2 — độ bền
- AC13 — `serve` không văng vì message hỏng: header thiếu `Content-Length` hoặc độ dài không phải số → trả lỗi `-32700`, đọc tiếp; body không phải object, thiếu `method`, `params` không phải object → `-32600` với `id` của request nếu có, ngược lại `null`; request hợp lệ nhưng thiếu `id` → chạy lệnh, không gửi phản hồi. Sau mỗi trường hợp, request hợp lệ kế tiếp vẫn được trả lời.
- AC14 — Mọi lần ghi ra stream giao thức đi qua một khóa: `progress` gọi từ luồng khác không xen vào giữa frame phản hồi.
- AC15 — Hạn chờ hai đầu khớp nhau.
  - `pdf.parse` thuộc `LONG_RUNNING_METHODS` (OCR có thể lâu hơn 100 s).
  - `RpcClient` không cắt hạn với các lệnh dài; danh sách lệnh dài phía C# bằng đúng `LONG_RUNNING_METHODS` của Python (test contract canh). Lệnh thường giữ 120 s.
  - `Task.Delay` chờ hạn bị hủy khi lệnh xong.
- AC16 — `logs/rpc_server.log` xoay vòng: tối đa 2 MB mỗi file, giữ 3 file cũ.
- AC17 — `config.set` hoặc lưu hết hoặc không lưu gì, không phụ thuộc thứ tự key.
  - `{"start_row": 70, "end_row": 90}` khi đang là 19/59 → lưu được. `{"start_row": 5, "nope": 1}` → `UNKNOWN_CONFIG`, file config không đổi. `{"end_row": 10}` khi start_row = 19 → `COMMAND_FAILED`, không đổi.
- AC18 — Xóa dòng size trùng chạy được với số dòng bất kỳ: địa chỉ gửi cho `Range()` không quá 255 ký tự mỗi lần, xóa từ dòng lớn xuống dòng nhỏ.
- AC19 — Tên sheet Box List luôn hợp lệ: bỏ ký tự cấm, cắt còn tối đa 31 ký tự kể cả hậu tố `_N` khi trùng. Đặt tên lỗi thì sheet vừa `Add()` bị xóa, không để lại sheet rỗng.
- AC20 — `copy_to_clipboard` luôn `CloseClipboard` khi đã mở được; copy lỗi thì `message` của `box.export` có thêm dòng báo chưa copy được vào clipboard.

### Nhóm 3 — code thừa
- AC21 — 21 lệnh RPC không có UI gọi bị xóa ở cả hai phía cùng code chỉ chúng dùng: `session.get_sheet_names`, `size.hide_rows`, `size.show_all`, `size.insert_missing_rows`, `quantity.read_current`, `quantity.validate`, `quantity.write`, `quantity.write_dialog`, `quantity.read_total_qty`, `quantity.compute_summary`, `po.get_current`, `po.update`, `po.validate`, `color.get_current`, `color.update`, `color.validate`, `box.read_ranges`, `pdf.extract_text`, `pdf.check_ocr`, `config.get_dialog_geometry`, `config.save_dialog_geometry`.
  - Giữ: `session.close`, `session.detach` (test live dùng để dọn Excel), `sidecar.version`.
  - `BackendContractTests` liệt kê đúng tập lệnh UI gọi và khẳng định tập đó bằng `COMMANDS` trừ 3 lệnh giữ lại ở trên và `sidecar.*`.
  - Chức năng nội bộ mà nhập PDF còn dùng (ẩn dòng, chèn dòng size, ghi PO / màu hàng loạt) vẫn còn và vẫn có test.

### Nhóm 4 — cấu trúc
- AC22 — Chỉ còn một cơ chế bulk: `bulk_mode` lồng nhau được (lớp trong không bật lại `ScreenUpdating`, lớp ngoài cùng mới khôi phục); `SessionCore.bulk`, `box_service`, `clear_quantity_columns`, `format_header_row_no_decimal` đều dùng nó.
- AC23 — Vị trí template nằm ở `template_layout.py`; cột thùng đầu tiên suy từ cột size trong config (cột size + 1). Không còn literal 51, 52, 59 làm số cột trong `python/backend` và `python/excel_automation`.
- AC24 — Chuẩn hóa giá trị `Range.Value` / `.Formula` về danh sách chỉ có trong `sheet_utils`.
- AC25 — Mỗi lệnh ghi đọc cột size một lần; không còn `get_current_quantities`; log từng ô ở mức DEBUG.

## 4. Contracts
- API `~ quantity.auto_save` (owner F-004): ô trống = xóa ô; tự tính phân thùng. Tham số và kết quả giữ nguyên dạng.
- API `~ session.poll` (owner F-001): không còn ghi sheet. Kết quả giữ nguyên.
- API `~ session.open_file` (owner F-001): không đóng workbook cũ, dùng lại workbook đang mở.
- API `~ session.prepare_copied_sheet` (owner F-002): kết quả thêm `warning: string | null`.
- API `~ session.rename_sheet` (owner F-002): thêm mã lỗi `INVALID_SHEET_NAME`.
- API `~ sidecar.shutdown` (owner F-010): kết quả thêm `save_error: string | null`.
- API `~ session.detach` (owner F-001): kết quả thêm `save_error: string | null`.
- API `~ config.set` (owner F-009): nguyên tử.
- API `~ pdf.apply_import` (owner F-007): xóa số cũ trước khi ghi; phạm vi PO / màu theo cột size.
- API `~ box.export` (owner F-006): tên sheet được làm sạch; `message` có thể thêm dòng clipboard.
- API `−` 21 lệnh ở AC21 (owner F-002..F-009).
- Giao thức `~ JSON-RPC serve` (owner F-010): mã lỗi `-32600`; request không `id` không có phản hồi.
- Mã lỗi `data.code`: `+ INVALID_SHEET_NAME`; `−` các mã chỉ lệnh bị xóa dùng (`INVALID_PO`, `INVALID_COLOR`, `NO_SIZE_SELECTED`, `NO_QUANTITY_ENTERED`, `NOT_A_NUMBER`, `OUT_OF_RANGE`, `LAYOUT_NOT_SCANNED`) nếu sau khi xóa không còn chỗ nào phát ra.
- Python `~ PROGRESS_METHODS` (bỏ `pdf.extract_text`), `~ LONG_RUNNING_METHODS` (thêm `pdf.parse`, bỏ `size.insert_missing_rows`).
- Python `~ com_state.bulk_mode` (lồng được), `~ ExcelCOMManager.detect_end_row` (mặc định theo cột size), `~ ExcelCOMManager.detach` (ném lỗi khi lưu hỏng, sau khi đã nhả tham chiếu), `~ ExcelCOMManager.clear_quantity_columns` (trả 0 và không xóa khi không thấy Tot QTY), `+ sheet_utils` hàm chuẩn hóa giá trị COM và dò cột header cuối, `+ template_layout` hằng số mới.
- C# `~ RpcClient` (owner F-010): tham số danh sách lệnh dài. `~ BackendConnection.ShutdownAsync` trả lỗi lưu. `+ BackendConnection.ForClient(RpcClient)` (Amended 2026-12-01: seam để test không cần sidecar thật). `+ BusyGate.WaitEnterAsync(TimeSpan)`. `~ SectionBase` (+ hàm chạy có chờ gate). `~ ISizeSelection` (+ lưu ngay số đang chờ `FlushPendingEditsAsync`; Amended 2026-12-02: + `ResumeAutoSave()` để hẹn lại lưu tự động khi người dùng hủy đóng app sau lần lưu lỗi; `open_file` bỏ luôn cache layout / phiên xuất thùng / phiên nhập PDF của file trước). `~ PrepareCopiedSheetResult` (+warning). `− DialogGeometry`.
- Data `= size_filter_config.json`, `= dialog_config.json` (khóa `dialogs` có sẵn trong file cũ được bỏ qua khi đọc, không xóa).

## 5. Overlap check
| Việc liên quan | Chồng ở đâu | Quyết định |
|---|---|---|
| F-013 | Đã xóa nút UI của 13 lệnh, để lại backend (BACKLOG "Từ F-013") | Xóa nốt ở AC21 |
| F-013 / D-009 | Một `BusyGate`, việc nền tự hẹn lại | Giữ; AC11 chỉ thêm kiểu "chờ gate" cho thao tác người dùng nhiều bước, không thêm gate thứ hai |
| F-013 | `DiscardPendingEdits`, lưu tự động gọi `allocate` rồi `auto_save` trong một lease (KNOWLEDGE [ui]) | Giữ nguyên phía UI; AC3 làm backend không còn phụ thuộc thứ tự đó |
| D-005 | `ExcelSession` ghép mixin, tên method giữ nguyên | Tôn trọng: chỉ xóa method chết, không đổi tên method còn lại |
| D-008 | Hộp thoại chỉ cho cảnh báo / lỗi / quyết định, qua `UiMessage` | AC7, AC11, AC12 dùng `UiMessage.Warn` |
| F-012 | `template_layout.py` 6 hằng số, `sheet_utils` đổi cột | Mở rộng tại chỗ (AC23, AC24) |
| F-006 | Xuất Box List chạy lại từ bước lỗi | Giữ; AC19 xóa sheet rỗng khi đặt tên lỗi để bước 2 chạy lại sạch |
| BACKLOG | 20 mục audit backend + 5 mục "Từ phân tích backend" + 3 mục F-013 (thoát chọn Lưu, tên sheet, BackendContractTests) | Gộp vào các AC; đóng khi xong |

## 6. Open questions
Không có. Các lựa chọn có đánh đổi nằm ở mục Decisions.

## 7. Plan
Repo không có giới hạn kích thước file. Quy tắc chung cho mọi bước code: không viết comment; thông báo cho người dùng bằng tiếng Việt; file C# trong `csharp/ExcelController.UI` là CRLF (riêng `Dto/SessionDto.cs` là LF) — giữ nguyên kiểu xuống dòng; không sửa file test do các bước `(test)` tạo; test cũ khẳng định hành vi bị spec này thay thì được sửa hoặc xóa và phải liệt kê trong báo cáo.

### S1 [sonnet] (test) Test Python cho nhóm 1 và các thao tác COM
Files: `python/tests/test_f014_data_safety.py`, `python/tests/test_f014_com_ops.py` (mới); dùng `python/tests/fakes.py`, có thể thêm fake vào file test.
Do: AC1–AC7 (phần backend), AC9, AC10, AC17–AC20, AC22, qua lệnh của `ExcelSession` hoặc hàm công khai của manager với fake COM ghi lại mọi lần đọc / ghi / `Close` / `Quit` / `ClearContents`.
Done when: test chạy được và FAIL vì thiếu hành vi.

### S2 [sonnet] (test) Test Python cho lớp RPC
Files: `python/tests/test_f014_rpc_robustness.py` (mới).
Do: AC13, AC14, AC15 (phần `LONG_RUNNING_METHODS`), AC16 (handler của logger là loại xoay vòng với 2 MB / 3 file) qua `serve`, `read_message`, `configure_logging`.
Done when: test chạy được và FAIL vì thiếu hành vi.

### S3 [sonnet] (test) Test C#
Files: `csharp/ExcelController.Ipc.Tests/RpcClientLongRunningTests.cs`, `csharp/ExcelController.UI.Tests/BusyGateWaitTests.cs`, `SheetNameRulesTests.cs`, `ShutdownSaveErrorTests.cs` (mới).
Do: AC7 (`BackendConnection.ShutdownAsync` trả lỗi lưu), AC11 (`BusyGate.WaitEnterAsync`: lấy được khi gate nhả trong hạn, `null` khi hết hạn), AC12 (luật tên sheet: một hàm tĩnh công khai `SheetNameRules.Validate(name, existing)` trả thông báo lỗi hoặc `null`), AC15 (lệnh trong danh sách dài không bị `TIMEOUT` sau hạn thường; lệnh thường vẫn bị).
Done when: biên dịch lỗi hoặc test FAIL vì thiếu hành vi.

### S4 [sonnet] Lớp RPC Python
Files: `python/backend/rpc_server.py` (199 dòng), `python/backend/command_registry.py` (102 dòng).
Do: AC13, AC14, AC16; `pdf.parse` vào `LONG_RUNNING_METHODS`. Khóa ghi nằm trong `rpc_server` (một `threading.Lock` bọc `write_message` của một lần `serve`).
Done when: test S2 PASS; `python -m pytest python/tests/test_rpc_framing.py python/tests/test_com_worker.py python/tests/test_command_registry.py -q` PASS.

### S5 [sonnet] Tầng COM: helper dùng chung, layout, bulk, mở / nhả file
Files: `python/excel_automation/sheet_utils.py` (210), `template_layout.py` (6), `com/com_state.py` (70), `com/excel_com_manager.py` (838), `sizes/duplicate_size_detector.py` (92), `box/box_list_export_manager.py` (883), `box/box_column_scanner.py` (257), `po_color/po_update_manager.py` (61), `po_color/color_code_update_manager.py` (62), `python/backend/size_service.py` (134), `python/backend/box_service.py` (173).
Do:
- `sheet_utils`: `column_values(raw) -> list` (một cột), `row_values(raw) -> tuple` (một dòng), `find_last_header_column(worksheet, rows) -> int` (gộp `size_service._detect_scan_end_column` và `BoxListExportManager._detect_last_column`). Thay mọi chỗ tự chuẩn hóa tuple (AC24).
- `template_layout`: thêm hằng số cho dòng header 14–18, dòng carton 18, dòng From/To; bỏ literal 51, 52, 59 (AC23). Cột thùng đầu = cột size + 1 ở những chỗ có config.
- `bulk_mode` lồng được (AC22), dùng cho `clear_quantity_columns`, `format_header_row_no_decimal`, `box_service`.
- `ExcelCOMManager`: AC5 (không `Close` workbook cũ, tìm workbook đang mở theo `FullName`, `_cleanup_on_error` chỉ nhả tham chiếu), AC9 (`detect_end_row` mặc định theo cột size), AC10 (`_detect_protected_column` dò tới cột header cuối; `clear_quantity_columns` trả 0 khi không thấy; thêm cách cho session biết là không thấy), `detach` ném `RuntimeError` khi `Save` lỗi sau khi đã nhả tham chiếu (AC7), `rename_sheet` ném lỗi phân biệt được cho tên không hợp lệ / trùng (AC12).
- AC18, AC19, AC20; PO / màu lấy phạm vi theo cột size của config (AC9).
- Bỏ hai delegate `_column_letter_to_number` / `_number_to_column_letter`, sửa test gọi chúng.
Done when: test S1 của AC5, AC9, AC10, AC18–AC20, AC22 PASS; `python -m pytest python/tests -q` chỉ còn FAIL ở test S1 thuộc S6.

### S6 [opus] Đường ghi số lượng và các lệnh session
Files: `python/backend/quantity_service.py` (526), `python/backend/session/quantity.py` (96), `session/workbook.py` (152), `session/pdf.py` (141), `session/config.py` (59), `session/core.py` (99), `python/backend/command_registry.py`, `python/excel_automation/quantity/size_quantity_display_manager.py` (473), `config/size_filter_config.py` (135).
Do: AC1, AC2, AC3, AC4, AC6, AC7 (kết quả `detach` / `shutdown`), AC10 (`warning`), AC12 (mã `INVALID_SHEET_NAME`), AC17, AC25; `SessionCore.bulk` dùng `bulk_mode`. Orchestrator làm vì đây là chỗ các quy tắc ghi (map cột, phân thùng, xóa trước khi ghi, nhập PDF) chạm nhau và sai là mất số của người dùng.
Done when: toàn bộ test S1 PASS; `python -m pytest python/tests -q` PASS.

### S7 [sonnet] C#: hạn chờ, thoát có lưu, chờ gate, tên sheet
Files: `csharp/ExcelController.Ipc/RpcClient.cs` (223), `csharp/ExcelController.UI/BackendConnection.cs` (56), `MainForm.cs`, `BusyGate.cs` (52), `Sections/SectionBase.cs`, `Sections/SheetSection.cs`, `Sections/SizeListSection.cs`, `Sections/ISizeSelection.cs`, `Dialogs/SheetRenameDialog.cs` (54), `SheetNameRules.cs` (mới), `UiError.cs`, `Dto/SessionDto.cs`.
Do: AC7 (UI), AC8, AC10 (hiện `warning`), AC11, AC12 (UI), AC15 (C#).
Done when: test S3 PASS; `dotnet test csharp/ExcelController.sln` PASS.

### S8 [sonnet] Xóa lệnh và code không còn ai gọi
Amended 2026-12-02: chạy trước S6 (sau S5, S7) để S6 viết lại đường ghi trên phần code còn sống.
Files: `python/backend/command_registry.py`, `python/backend/session/*.py`, `python/backend/quantity_service.py`, `python/excel_automation/po_color/*.py`, `config/dialog_config_manager.py`, `box/box_list_export_manager.py`, `pdf/pdf_text_extractor.py`, `python/tests/*` (test của code bị xóa), `csharp/ExcelController.UI/Dialogs/DialogGeometry.cs`, `Dto/SessionDto.cs`, `UiError.cs`, `csharp/ExcelController.UI.Tests/BackendContractTests.cs`.
Do: AC21. Trước khi xóa một hàm, `rg` tên nó trong `python/` và `csharp/`; còn chỗ gọi ngoài test của chính nó thì giữ. Chạy sau S6 và S7.
Done when: `rg -n "hide_rows\"|show_all\"|write_dialog|read_current|compute_summary|check_ocr|extract_text|dialog_geometry|read_total_qty|read_ranges\"" python/backend/command_registry.py csharp/ExcelController.UI --glob '!bin' --glob '!obj'` không còn dòng nào (AC21); hai bộ test PASS.

### S9 [opus] Rà literal và helper, cập nhật brain
Do: chạy các lệnh `rg` ở mục 8 cho AC22–AC25, sửa chỗ sót; rồi cập nhật REGISTRY, SYSTEM, DECISIONS, KNOWLEDGE, BACKLOG.

## 8. Verification
- Commands: `"$LOCALAPPDATA/miniconda3/python.exe" -m pytest python/tests -q` (đặt `EXCELCTL_SKIP_LIVE=1`: test live `Quit()` Excel của người dùng) · `dotnet test csharp/ExcelController.sln` · `dotnet build csharp/ExcelController.sln`.
- Chưa có test setup cho WinForms end-to-end với Excel thật: AC8 và phần hiển thị của AC7, AC10, AC11 kiểm bằng test đơn vị ở mức có thể và ghi là kiểm tay.
- Kiểm tay (không tự động được): copy sheet trên Excel thật khi poll đang chạy; thoát chọn "Lưu" với file chỉ đọc; nhập PDF lên sheet đã có số; mở file thứ hai khi file thứ nhất có thay đổi chưa lưu.
- Rủi ro verifier phải soi riêng:
  - AC1 / AC2 có xóa nhầm ô nào ngoài khối số lượng không (công thức Tot QTY, dòng TOT QTY, dòng 15/16).
  - AC9 đổi phạm vi dòng: có lệnh nào giờ phủ lên dòng "TOT QTY" không.
  - AC5: tham chiếu workbook cũ còn bị giữ ở đâu không (`_box_export`, `_pdf_import`).
  - AC21: có xóa nhầm thứ nhập PDF / xuất thùng còn dùng không; `python/excel_backend.spec` còn khớp module.
  - AC13: stream có bị lệch frame sau message hỏng không.
- Truy vết:

| Tiêu chí | Step | Test / Check |
|---|---|---|
| AC1, AC2, AC3, AC4, AC6 | S1, S6 | `test_f014_data_safety.py` |
| AC5, AC9, AC10 | S1, S5, S6 | `test_f014_data_safety.py`, `test_f014_com_ops.py` |
| AC7 | S1, S3, S5, S6, S7 | `test_f014_data_safety.py`, `ShutdownSaveErrorTests` |
| AC8 | S7 | kiểm tay + đọc code (`MainForm_FormClosing`) |
| AC11 | S3, S7 | `BusyGateWaitTests` |
| AC12 | S1, S3, S5, S6, S7 | `SheetNameRulesTests`, `test_f014_com_ops.py` |
| AC13, AC14, AC16 | S2, S4 | `test_f014_rpc_robustness.py` |
| AC15 | S2, S3, S4, S7 | `test_f014_rpc_robustness.py`, `RpcClientLongRunningTests`, `BackendContractTests` |
| AC17, AC18, AC19, AC20 | S1, S5, S6 | `test_f014_com_ops.py` |
| AC21 | S8 | lệnh `rg` ở S8; `BackendContractTests` |
| AC22 | S1, S5, S6 | `test_f014_com_ops.py`; `rg -n "ScreenUpdating\s*=" python/backend python/excel_automation` chỉ còn trong `com/com_state.py` |
| AC23 | S5, S9 | `rg -n "\b(51|52|59)\b" python/backend python/excel_automation -g "*.py"` không còn số cột (dòng `end_row: 59` của config mặc định là số dòng, được giữ) |
| AC24 | S5, S9 | `rg -n "isinstance\([a-z_]+, tuple\)" python/backend python/excel_automation -g "*.py"` chỉ còn trong `sheet_utils.py` |
| AC25 | S6 | `rg -n "get_current_quantities" python csharp --glob '!bin' --glob '!obj'` không còn dòng nào |

## Assumptions & dependencies
- Giả định: `Workbooks.Open` trên file đang mở có thể hỏi "mở lại sẽ mất thay đổi" (chưa kiểm trên Excel thật). Vì vậy AC5 tìm workbook đang mở trước và không gọi `Open`. Nếu sai: không ảnh hưởng, cách này vẫn đúng.
- Giả định: mọi sheet packing list có nhãn "Tot QTY" / "Total QTY" ở dòng 14–18 hoặc `=SUM` ở dòng size đầu (đúng với 15/15 sheet packing list trong `python/tests/fixtures/6012.xlsx`). Nếu sai: AC10 khiến copy sheet không xóa số và báo cảnh báo, thay vì xóa mù tới cột 51.
- Giả định: cột A và cột size dài bằng nhau trên sheet bình thường (đúng với 15/15 sheet mẫu), nên AC9 không đổi kết quả ở trường hợp thường.

## Decisions
- Chọn: ô trống trên UI = xóa ô trong Excel (durable) vì UI là nơi người dùng nhập, số còn sót trong Excel là sai số âm thầm. Bác bỏ: giữ nguyên (lỗi hiện tại); hỏi xác nhận mỗi lần xóa (D-008: không modal cho việc thường).
- Chọn: không tìm thấy "Tot QTY" thì không xóa và báo, không đoán cột 51 (durable) vì xóa mù có thể phá công thức. Bác bỏ: giữ mặc định 51.
- Chọn: app không bao giờ `Close` / `Quit` thứ nó không tạo trong luồng mở file (durable) vì nó bám vào Excel đang chạy của người dùng (KNOWLEDGE [run]). Bác bỏ: đóng file cũ có lưu (người dùng không yêu cầu lưu).
- Chọn: phạm vi dòng theo cột size (durable) vì mỗi dòng dữ liệu là một size; cột A (PO) có thể trống trên sheet mới. Bác bỏ: giữ cột A.
- Chọn: xóa 21 lệnh RPC không có UI gọi thay vì giữ "phòng khi cần" vì chúng kéo theo ~40% `quantity_service` và toàn bộ nhánh đọc số hiện tại; còn trong git. Bác bỏ: giữ và đánh dấu deprecated.
- Chọn: thao tác người dùng nhiều bước chờ gate tối đa 15 s; việc nền vẫn bỏ lượt và hẹn lại (bổ sung D-009). Bác bỏ: hàng đợi lệnh.

## Rollback
- Cách lùi: revert commit của F-014. Không có migration dữ liệu; file config không đổi dạng.
- Dấu hiệu phải lùi: lưu tự động xóa ô ngoài khối số lượng; copy sheet thường xuyên báo không tìm thấy Tot QTY trên file thật; app không mở được file đang mở sẵn.
