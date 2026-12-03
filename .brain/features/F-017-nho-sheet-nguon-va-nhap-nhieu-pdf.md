# F-017 Nhớ sheet nguồn theo từng file và nhập nhiều PDF một lần
Status: DONE (APPROVED 2026-12-03 — người dùng duyệt qua câu hỏi của /go; Q1, Q2 theo mặc định: không gộp)
Related: F-002 extends (copy sheet, mở file) · F-007 extends (nhập PDF) · F-006 reuses (xuất danh sách thùng) · F-015 cùng sửa file (DRAFT, chưa chạy)
Complexity: standard
Risk: normal
Session model: opus

## 1. Problem & goal
- Mỗi lần mở lại một file Excel, app chọn sheet theo cấu hình (`sheet_name`, không có thì sheet đầu — `python/excel_automation/com/excel_com_manager.py:137-144`); người dùng phải tự tìm lại sheet gốc đã dùng để sao chép.
- Mỗi PO là một vòng tay: Sao chép sheet → đổi tên → Nhập PO từ PDF → Xuất danh sách thùng. Nhiều PO thì lặp lại từng ấy lần.
- Xong: (1) mở lại file thì combo sheet đứng sẵn ở sheet đã sao chép lần trước, chờ bấm "Sao chép sheet"; (2) một nút chọn nhiều PDF, app tự chạy lần lượt: mỗi PDF một sheet mới sao chép từ sheet đang chọn, đặt tên theo số PO (vd `9013568`), nhập PO và xuất danh sách thùng; file lỗi thì bỏ qua, cuối cùng nêu rõ file nào lỗi ở bước nào.

## 2. Scope
- In:
  - Nhớ sheet nguồn theo đường dẫn file Excel; ghi khi `session.copy_sheet` thành công và khi lô PDF tạo được ít nhất một sheet; `session.open_file` chuyển tới sheet đã nhớ; `session.rename_sheet` đổi tên sheet đã nhớ thì cập nhật theo.
  - Lệnh mới `pdf.import_batch` (toàn bộ trình tự ở backend) và nút "Nhập nhiều PDF" trong khung "Thao tác".
  - `StepProgressDialog` hiện một dòng cho mỗi PDF.
- Out (cố ý không làm):
  - Không đổi nút "Nhập PO từ PDF" (một file, ghi vào sheet đang chọn — `ActionsSection.cs:135-176`) và nút "Sao chép sheet".
  - Không xóa sheet đã tạo của PDF lỗi giữa chừng (không tự xóa dữ liệu trong file của người dùng); sheet được nêu tên trong tổng kết.
  - Không chạy lại riêng từng PDF lỗi từ bước lỗi; người dùng chọn lại các file đó.
  - Không đối chiếu mã hàng của PDF với file Excel (BACKLOG dòng 130) và không kiểm sheet nguồn có phải packing list (BACKLOG dòng 129) — xem mục 6.
  - Không hỏi lưu số đang gõ trước khi chạy lô (thuộc F-015 `ConfirmLeaveAsync`); lô dùng đúng cách bảo vệ hiện có của nhập PDF.

## 3. Acceptance criteria
### Nhớ sheet nguồn
- AC1 — Nhớ khi sao chép
  - Given đã mở `D:/a/6012.xlsx`. When `session.copy_sheet` với `sheet_name = "GOC"` thành công. Then `DialogConfigManager.get_copy_source_sheet("D:/a/6012.xlsx")` trả `"GOC"`, còn nguyên sau khi tạo lại `DialogConfigManager` từ cùng file config; đường dẫn khác chữ hoa/thường hoặc dấu `/` `\\` của cùng file trả cùng kết quả.
- AC2 — Mở lại thì đứng ở sheet đã nhớ
  - Given file có sheet đã nhớ `"9013501"` và sheet đó có trong `get_sheet_names()`. When `session.open_file`. Then `manager.switch_sheet("9013501")` được gọi, kết quả có `current_sheet = "9013501"` và `remembered_sheet = "9013501"`; UI ghi thanh trạng thái có tên sheet đó. Không tự sao chép gì.
- AC3 — Sheet đã nhớ không còn (đường lỗi của AC2)
  - Given sheet đã nhớ đã bị xóa, đổi tên ngoài app hoặc đang ẩn (`get_sheet_names` bỏ sheet ẩn — `excel_com_manager.py:193-197`), hoặc `switch_sheet` ném lỗi. When `session.open_file`. Then mở file thành công như hiện nay (sheet theo cấu hình / sheet đầu), `remembered_sheet = null`, không hộp lỗi.
- AC4 — File chưa từng sao chép: `session.open_file` cho kết quả như hiện nay, `remembered_sheet = null`.
- AC5 — Đổi tên sheet đã nhớ
  - Given sheet đã nhớ của file đang mở là `"GOC"`. When `session.rename_sheet` `GOC → GOC2` thành công. Then sheet đã nhớ là `"GOC2"`. Đổi tên sheet khác thì không đổi gì.
- AC6 — Ghi nhớ lỗi không làm hỏng thao tác (đường lỗi của AC1)
  - Given không ghi được file config. When `session.copy_sheet`. Then lệnh vẫn trả kết quả như cũ; lỗi chỉ vào log.

### Nhập nhiều PDF
- AC7 — Chạy trọn một lô
  - Given sheet nguồn `"GOC"` không có size trùng, 2 PDF hợp lệ có PO `0009013568` và `0009013570`. When `pdf.import_batch {paths, source_sheet: "GOC"}`. Then với từng PDF theo đúng thứ tự: đọc PDF → `copy_sheet("GOC")` → đổi tên sheet mới thành `9013568` / `9013570` (`po_number` đã bỏ số 0 đầu — `pdf_po_parser.py:108-111`) → dọn sheet như `prepare_copied_sheet` (`workbook.py:63-72`) → các bước ghi của `PdfImportSession` → `BoxExportSession` với các size vừa nhập. Kết quả: 2 `items` có `status = "ok"`, `sheet_name`, `box_sheet_name`; `done_count = 2`, `failed_count = 0`; `current_sheet` = sheet packing list tạo sau cùng; `sheet_names` là danh sách mới. Sheet `"GOC"` không bị ghi.
- AC8 — Tiến trình: mỗi lần báo có `step` = vị trí PDF (từ 0), `total` = số PDF, `label` = tên bước đang chạy của PDF đó; `step` không giảm.
- AC9 — PDF lỗi trước khi tạo sheet (đường lỗi của AC7)
  - Given PDF thứ 2 trong 3 không đọc được, không có size nào, hoặc không có số PO. When chạy lô. Then không có sheet nào được tạo cho nó; item đó `status = "failed"`, `failed_step` là tên bước, `error` là câu tiếng Việt; PDF thứ 3 vẫn chạy trọn; `done_count = 2`, `failed_count = 1`; `message` nêu tên file lỗi, bước lỗi và lý do.
- AC10 — PDF lỗi sau khi đã tạo sheet (đường lỗi của AC7)
  - Given một bước ghi hoặc bước xuất thùng của PDF thứ 1 ném lỗi. When chạy lô. Then sheet đã tạo được giữ nguyên; item `failed` có `sheet_name`, `failed_step`, `error`; nếu lỗi ở phần xuất thùng thì `message` nói rõ packing list đã nhập xong, chỉ thiếu danh sách thùng; PDF kế tiếp sao chép lại từ sheet nguồn và chạy trọn.
- AC11 — Cảnh báo không dừng lô: tổng số lượng lệch "Order total" (`quantity_mismatch`), không thấy "Order total", thiếu số thùng (`is_complete = false` và `max_box != 0`), không thấy cột "Tot QTY" khi dọn sheet → item `status = "warning"` kèm `warnings`, vẫn tính vào `done_count`.
- AC12 — Trùng tên sheet: đã có sheet `9013568` (so không phân biệt hoa thường) thì sheet mới tên `9013568 (2)`, rồi `(3)`…; item có cảnh báo nêu tên thật. Hai PDF cùng PO trong một lô cũng theo luật này.
- AC13 — Từ chối cả lô trước khi ghi (đường lỗi)
  - Given `paths` rỗng, hoặc `source_sheet` không có trong workbook, hoặc sheet nguồn có size trùng (`detect_duplicates` — `session/sizes.py:32-35`). When `pdf.import_batch`. Then lỗi `COMMAND_FAILED` với câu tiếng Việt nêu lý do (size trùng: liệt kê size và dòng); chưa PDF nào được đọc, chưa sheet nào được tạo.
- AC14 — Excel hoặc workbook bị đóng giữa lô (đường lỗi)
  - Given sau PDF thứ 1, `self.manager` ném `EXCEL_GONE` / `WORKBOOK_GONE` (`session/core.py:61-70`). Then lô dừng, lỗi giữ nguyên mã đó, câu báo thêm "đã xong 1/3 PDF" và tên các sheet đã tạo; các PDF sau không chạy.
- AC15 — Trạng thái sau lô: `size_column_map` rỗng, `size_column_scan_ok = True`, `_box_export` và `_pdf_import` là `None` (không cho "Thử lại" của lệnh đơn chạy tiếp trên phiên của lô); sheet nguồn được nhớ cho file (AC1) khi có ít nhất một sheet được tạo; không tạo được sheet nào thì `current_sheet` là sheet nguồn.
- AC16 — Nút và luồng UI
  - Khung "Thao tác" có đúng 3 nút: "Nhập PO từ PDF" (Alt+P), "Nhập nhiều PDF" (Alt+U), "Xuất danh sách thùng" (Alt+X); phím tắt không trùng nút nào trên `MainForm`; không nút nào bị cắt ở bề rộng tối thiểu.
  - Bấm "Nhập nhiều PDF": chọn được nhiều file; hộp xác nhận nêu số PDF và tên sheet nguồn (`State.CurrentSheet`); đồng ý thì `Context.Sizes.DiscardPendingEdits()` trước khi gọi `pdf.import_batch` (cùng cách bảo vệ ở `ActionsSection.cs:209`).
  - Hộp tiến trình có một dòng cho mỗi PDF (tên file); dòng đang chạy hiện kèm tên bước, không đổi tên file sang chữ thường; xong thì dòng PDF lỗi mang dấu `[!]` màu `UiTheme.Danger`, `message` của backend hiện ngay trong hộp (D-007), màu cảnh báo khi `failed_count > 0`.
  - Sau lô: `State.SetSheetNames`, `State.SetCurrentSheet`, `Context.WorkbookChanged()` chạy TRƯỚC `ShowResult` (KNOWLEDGE dòng 50); combo sheet đứng ở `current_sheet` trả về.
- AC17 — App bận lúc bắt đầu (đường lỗi của AC16): gate đang bị giữ thì chờ tối đa 15 s (`RunGuardedWaitAsync`, D-014); hết hạn thì cảnh báo nêu bước "nhập nhiều PDF", chưa lệnh ghi nào được gửi.
- AC18 — Lỗi cả lệnh ở UI (đường lỗi của AC16): `pdf.import_batch` ném `RpcException` thì hộp tiến trình hiện câu lỗi, không có nút "Thử lại", vẫn tải lại danh sách sheet và lưới size.
- AC19 — Contract hai phía: `pdf.import_batch` có trong `COMMANDS`, `PROGRESS_METHODS`, `BackendConnection.LongRunningMethods` và `UiCommands` của `BackendContractTests`; module `backend.pdf_batch_service` có trong `hiddenimports`.

## 4. Contracts
- API (JSON-RPC, `python/backend/command_registry.py`):
  - `+ pdf.import_batch` — params `{paths: string[], source_sheet: string}`; kết quả `{items: [{file_name, status: "ok"|"warning"|"failed", po_number?, sheet_name?, box_sheet_name?, failed_step?, error?, warnings: string[]}], done_count, failed_count, status, message, sheet_names, current_sheet}`; có `progress`; lệnh dài. Method: `ExcelSession.import_batch(params: Dict[str, Any], progress: Optional[Callable[[int, int, str], None]] = None) -> Dict[str, Any]` (mixin `PdfCommands`, `session/pdf.py`).
  - `~ session.open_file` (owner F-001, F-014): chuyển tới sheet đã nhớ; kết quả `+ remembered_sheet: string | null`.
  - `~ session.copy_sheet` (owner F-002): thành công thì ghi nhớ sheet nguồn; kết quả không đổi.
  - `~ session.rename_sheet` (owner F-002, F-014): cập nhật sheet đã nhớ khi trùng tên cũ; kết quả không đổi.
  - `~ PROGRESS_METHODS`, `LONG_RUNNING_METHODS` (owner F-010, F-014): `+ pdf.import_batch`.
  - `= pdf.parse`, `pdf.apply_import`, `box.export`, `session.prepare_copied_sheet`, `size.detect_duplicates`: không đổi. `= notification progress {token, step, total, label}`: hình dạng không đổi; với lô, `step` là vị trí PDF.
  - Mã lỗi: không thêm mã mới (`COMMAND_FAILED`, `EXCEL_GONE`, `WORKBOOK_GONE`, `NO_WORKBOOK`).
- Data:
  - `~ data/template_configs/dialog_config.json` (owner F-009): `+ copy_source_sheets: {<đường dẫn đã chuẩn hóa>: <tên sheet>}`; khóa = `os.path.normcase(os.path.abspath(path))`. File cũ không có khóa này vẫn đọc được.
  - `~ DialogConfigManager` (`dialog_config_manager.py`, 163 dòng): `+ get_copy_source_sheet(file_path: str) -> Optional[str]`, `+ save_copy_source_sheet(file_path: str, sheet_name: str) -> None`; cả hai nuốt lỗi và ghi log như `get_last_dir` / `save_last_dir` (`:123-147`).
- Python:
  - `+ backend.pdf_batch_service` (module mới): trình tự lô, dựng `status` / `message`, `unique_sheet_name(base: str, existing: List[str]) -> str`.
  - `= PdfImportSession` (`pdf_service.py:26`), `= BoxExportSession` (`box_service.py:37`), `= _SessionSheetOps` (`session/pdf.py:8`), `= ExcelCOMManager.copy_sheet / rename_sheet / switch_sheet / find_total_qty_column / clear_quantity_columns / format_header_row_no_decimal / show_all_rows`: dùng lại, không sửa.
  - Chỗ thay thế trong test có sẵn ở `SessionCore.__init__` (`session/core.py:33-44`): `manager_factory`, `detector_factory`, `display_manager_factory`, `po_manager_factory`, `color_manager_factory`, `export_manager_factory`, `pdf_parser`, `dialog_config`.
- FE (C#):
  - `~ SessionDto.cs`: `OpenFileResult` `+ string? remembered_sheet = null`; `+ PdfBatchResult(List<PdfBatchItem> items, int done_count, int failed_count, string status, string message, List<string> sheet_names, string? current_sheet)`; `+ PdfBatchItem(string file_name, string status, string? po_number, string? sheet_name, string? box_sheet_name, string? failed_step, string? error, List<string> warnings)`.
  - `~ BackendConnection.LongRunningMethods` (owner F-014): `+ "pdf.import_batch"`.
  - `~ ActionsSection` (owner F-013, F-016): `+` nút "Nhập nhiề&u PDF"; tách phần hiện hộp tiến trình của `RunWithProgress` (`:71-104`) ra khỏi phần lấy gate để lô dùng `RunGuardedWaitAsync`; hai nút cũ giữ nguyên hành vi.
  - `~ StepProgressDialog` (owner F-006, F-013): `+ void StartStep(int index, string detail)`, `+ void FailStep(int index)`; thành viên cũ không đổi.
  - `~ FileSection` (`:77`): thanh trạng thái nêu sheet đã nhớ khi `remembered_sheet` khác null.
  - `~ UiConsistencyTests` (owner F-013, F-016): `ActionsSectionHoldsExactlyTheTwoLiveButtons` (`:79`) và `ThePdfAndExportButtonsLiveInTheActionsSectionWithTheirMnemonics` (`:137`) đổi thành 3 nút. `~ BackendContractTests.UiCommands` (`:49-60`).
  - `= AppState.SetSheetNames / SetCurrentSheet` (`AppState.cs:57-69`), `= FilePickerMemory.Pdf`, `= UiMessage.Confirm`, `= SectionBase.RunGuardedWaitAsync` (`SectionBase.cs:43`), `= ISizeSelection.DiscardPendingEdits`.

## 5. Overlap check
| Việc liên quan | Chồng ở đâu | Quyết định |
|---|---|---|
| F-002 copy / đổi tên sheet | `session/workbook.py:53-95` | Extend: thêm ghi nhớ, kết quả lệnh giữ nguyên |
| F-001, F-014 mở file (D-012 không Close / Quit) | `session/workbook.py:18-37` | Extend: chỉ thêm `switch_sheet` sau khi mở và một trường kết quả |
| F-007 nhập PDF | `pdf_service.py`, `session/pdf.py` | Reuse `PdfImportSession` nguyên vẹn; lô là lớp bọc ngoài |
| F-006 xuất thùng | `box_service.py:37-172` | Reuse `BoxExportSession`; clipboard cuối lô giữ danh sách của PDF sau cùng |
| F-008 size trùng sau copy | `MainForm.cs:223-248` hỏi xóa dòng trùng trên sheet mới | Lô không hỏi giữa chừng: kiểm sheet nguồn một lần, có trùng thì từ chối cả lô (AC13) |
| F-009 `dialog_config.json` | `dialog_config_manager.py` | Extend: thêm một khóa, theo mẫu `last_dirs` |
| F-013 / F-016 khung "Thao tác" (D-016 một kiểu nút) | `ActionsSection.cs:35-53`, `UiConsistencyTests.cs:79,137` | Extend: nút thứ ba cùng kiểu; sửa 2 test đang khóa "đúng 2 nút" |
| D-007 kết quả hiện trong hộp tiến trình | `StepProgressDialog.ShowResult` | Tuân theo |
| D-009, D-014 gate | `SectionBase.cs:31-60` | Tuân theo: lô là thao tác nhiều bước nên chờ gate 15 s |
| D-015 lệnh không có UI gọi thì xóa | — | Lệnh mới có UI gọi và nằm trong `BackendContractTests` |
| F-015 (DRAFT) | Cùng sửa `ActionsSection.cs`, `StepProgressDialog.cs`, `SheetSection.cs`, `FileSection.cs`, `session/pdf.py`; F-015 ghi `= session.open_file / copy_sheet` | Không xung đột contract (chỉ thêm trường). Việc nào chạy sau thì đọc lại số dòng. Nếu F-015 xong trước: lô tự hưởng bộ kiểm ghi qua `PdfImportSession`, và nút mới gọi `ConfirmLeaveAsync` thay cho `DiscardPendingEdits` |
| BACKLOG dòng 84 (gate bận phải chọn lại file) | `ActionsSection.cs:170-175` | Chỉ tránh cho luồng mới (AC17); luồng một file giữ nguyên |
| BACKLOG dòng 129, 130 | nhập PDF không kiểm sheet đích / mã hàng | Không gộp; xem mục 6 |

## 6. Open questions
Không có điều chặn thiết kế. Hai mục BACKLOG cùng vùng, mặc định KHÔNG gộp vào việc này:
- Q1: Có gộp BACKLOG dòng 130 (PDF khác mã hàng vẫn ghi vào file) không? Với lô, chọn nhầm PDF sẽ tạo nhiều sheet sai. Mặc định: không, làm việc riêng.
- Q2: Có gộp BACKLOG dòng 129 (sheet nguồn không phải packing list) không? Mặc định: không; hộp xác nhận đã nêu tên sheet nguồn.

## 7. Plan
### S1 [sonnet] (test) Test Python cho AC1–AC15, AC19
Files: python/tests/test_copy_source_memory.py (mới), python/tests/test_pdf_batch.py (mới), python/tests/test_command_registry.py, python/tests/test_backend_packaging.py
Do: gọi qua contract công khai: `DialogConfigManager(config_file=<file tạm>)` theo mẫu `test_last_dir_config.py`; `ExcelSession(...)` với các chỗ thay thế ở `session/core.py:33-44` và các fake có sẵn trong `python/tests/test_excel_session.py` (`FakeComManager` `:40`, `FakeDuplicateDetector` `:578`, `RecordingDisplayManager` `:640`, `FakeFieldManager` `:768`, `FakeExportManager` `:803`, `FakePdfParser` `:939`) — import lại, không chép. Parser giả trả dữ liệu khác nhau theo đường dẫn. Luôn truyền `dialog_config` trỏ file tạm: mặc định `DialogConfigManager()` đọc và GHI `data/template_configs/dialog_config.json` thật.
Done when: test chạy được và FAIL vì thiếu hành vi; `python -m pytest python/tests -q` không có lỗi import ở các file cũ.

### S2 [sonnet] (test) Test C# cho AC16 (phần tự động được), AC19
Files: csharp/ExcelController.UI.Tests/UiConsistencyTests.cs, BackendContractTests.cs, StepProgressDialogBatchTests.cs (mới), PdfBatchDtoTests.cs (mới)
Do: đổi 2 test "đúng 2 nút" thành 3 nút + phím tắt U; thêm `pdf.import_batch` vào `UiCommands`; test `StartStep(int, string)` giữ nguyên chữ hoa thường của tên bước và `FailStep` đặt `[!]` + `UiTheme.Danger`; test giải mã JSON mẫu của `PdfBatchResult` và `OpenFileResult` có / không có `remembered_sheet`. Bơm `Application.DoEvents()`, không `.GetAwaiter().GetResult()` (KNOWLEDGE [test-cs]).
Done when: test mới FAIL hoặc không biên dịch vì thiếu thành viên nêu ở mục 4; test cũ không bị sửa ngoài 2 test đã nêu.

### S3 [sonnet] Nhớ sheet nguồn ở backend
Files: python/excel_automation/config/dialog_config_manager.py (163 dòng), python/backend/session/workbook.py (169 dòng), python/tests/test_excel_session.py (chỉ `open_session` `:164` và các `setUp` tạo `ExcelSession`: truyền `dialog_config` file tạm)
Do: hai method ở mục 4; `copy_sheet` ghi tên sheet nguồn thật (`params.get("sheet_name")` hoặc `manager.current_sheet` lấy TRƯỚC khi copy) sau khi copy thành công; `open_file` sau `open_excel_file`: sheet đã nhớ có trong `get_sheet_names()` thì `switch_sheet`, lỗi thì log và giữ mặc định, trả thêm `remembered_sheet`; `rename_sheet` cập nhật khi `old_name` là sheet đã nhớ của `manager.current_file`.
Done when: test AC1–AC6 PASS không sửa test; `git status` không thấy `data/template_configs/dialog_config.json` đổi sau khi chạy `pytest python/tests`.

### S4 [sonnet] Lệnh `pdf.import_batch`
Files: python/backend/pdf_batch_service.py (mới), python/backend/session/pdf.py (113 dòng), python/backend/command_registry.py (83 dòng), python/excel_backend.spec, python/tests/test_backend_packaging.py (danh sách module `:74-93`)
Do: trình tự AC7; kiểm trước AC13 (chuyển sang sheet nguồn rồi `self.detect_duplicates({})`); mỗi PDF trong `self.bulk()`; bước dọn sheet dùng lại `self.prepare_copied_sheet`; lỗi từng PDF bắt lại thành item (`RpcError.step` của `IMPORT_STEP_FAILED` / `EXPORT_STEP_FAILED` đổi ra tên bước qua `IMPORT_STEPS` / `EXPORT_STEPS`), sau mỗi lỗi gọi `self.manager` để phát hiện AC14; `unique_sheet_name` thuần Python trên `get_sheet_names()`; kết thúc theo AC15. Không sửa `pdf_service.py`, `box_service.py`.
Done when: test AC7–AC15, AC19 (phần Python) PASS không sửa test; `python -m pytest python/tests -q` xanh.
Amended: 2026-12-03 — thêm file `python/tests/test_com_worker.py` (`:293`): test cũ khóa đúng 5 lệnh dài, thêm `"pdf.import_batch"` vào tập mong đợi (hệ quả của `~ LONG_RUNNING_METHODS` ở mục 4, không đổi contract).

### S5 [sonnet] DTO, lệnh dài và hộp tiến trình
Files: csharp/ExcelController.UI/Dto/SessionDto.cs (112 dòng), BackendConnection.cs (80 dòng), Dialogs/StepProgressDialog.cs (139 dòng), Sections/FileSection.cs (82 dòng)
Do: các thành viên ở mục 4; `FileSection` ghi `"Đã mở {file} - sheet '{remembered_sheet}' (sheet đã sao chép lần trước)"` khi có.
Done when: `PdfBatchDtoTests`, `StepProgressDialogBatchTests`, `BackendContractTests` PASS.

### S6 [sonnet] Nút "Nhập nhiều PDF"
Files: csharp/ExcelController.UI/Sections/ActionsSection.cs (235 dòng, đang có sửa chưa commit — đọc lại trước khi sửa)
Do: AC16–AC18. `OpenFileDialog { Multiselect = true }` + `FilePickerMemory.Pdf` như `:140-153`; `UiMessage.Confirm`; lấy gate bằng `RunGuardedWaitAsync("nhập nhiều PDF", …)` bọc phần hiện hộp tiến trình đã tách khỏi `RunWithProgress`; tiến trình: `dialog.StartStep(e.Step, e.Label)`, `CompleteStep(e.Step - 1)` khi `e.Step` tăng; xong: `ShowResult(message, failed_count > 0)` rồi `FailStep` cho từng item `failed`; không nối `RetryRequested`.
Done when: `dotnet test csharp/ExcelController.sln` xanh (gồm `UiConsistencyTests`, `MainFormLayoutTests`).
Amended: 2026-12-03 — khi `State.CurrentSheet` rỗng, nút cảnh báo "Vui lòng chọn sheet nguồn trước!" và không mở hộp chọn file (chi tiết cục bộ, không đổi contract).

### S7 [opus] Update brain
Orchestrator cập nhật REGISTRY, SYSTEM (lệnh mới, khóa config, 3 nút), KNOWLEDGE, BACKLOG (kiểm tay còn lại), DECISIONS (các mục durable).

## 8. Verification
- Commands: `"$LOCALAPPDATA/miniconda3/python.exe" -m pytest python/tests -q` · `dotnet test csharp/ExcelController.sln` · lint / typecheck: chưa có.
- Không tự động được (ghi BACKLOG kiểm tay trên Excel thật): luồng bấm nút → chọn file → xác nhận → hộp tiến trình (AC16–AC18, cần hộp chọn file và hộp modal); lô 3 PDF thật trên một file mẫu; mở lại file sau khi sao chép.
- Rủi ro verifier phải soi riêng:
  - Test nào tạo `ExcelSession` mà không truyền `dialog_config` sẽ ghi vào config thật.
  - Thứ tự `WorkbookChanged` trước `ShowResult`, và `DiscardPendingEdits` trước lệnh ghi (KNOWLEDGE dòng 50).
  - Sau lô không còn `_pdf_import` / `_box_export` của PDF cuối.
  - Sheet nguồn không bị ghi; `copy_sheet` luôn nhận tên sheet nguồn, không dựa vào sheet hiện tại (đã đổi sau PDF đầu).
  - Hai nút cũ không đổi hành vi sau khi tách `RunWithProgress`.
- Amended: 2026-12-03 (vòng sửa 1 của verifier) — `message` của `pdf.import_batch` phải nêu từng item `warning` (tên file, tên sheet, từng câu cảnh báo); thêm lớp `TestWarningsReachTheSummaryMessage` (7 test) vào `test_pdf_batch.py`, git hash-object mới 4c4781452886bb291e3d1b1d5aa4e9083a322695. Nhánh lỗi của nút lô gọi `session.reload_sheets` (lệnh có sẵn) trừ các mã NO_WORKBOOK / EXCEL_GONE / WORKBOOK_GONE / SIDECAR_GONE.
- Truy vết:

| Tiêu chí | Step | Test / Check |
|---|---|---|
| AC1, AC6 | S1, S3 | `test_copy_source_memory.py` |
| AC2, AC3, AC4 | S1, S3 | `test_copy_source_memory.py`; `PdfBatchDtoTests` (`remembered_sheet`) |
| AC5 | S1, S3 | `test_copy_source_memory.py` |
| AC7, AC8 | S1, S4 | `test_pdf_batch.py` |
| AC9, AC10, AC11, AC12 | S1, S4 | `test_pdf_batch.py` |
| AC13, AC14, AC15 | S1, S4 | `test_pdf_batch.py` |
| AC16 | S2, S5, S6 | `UiConsistencyTests` (3 nút, phím tắt, `EveryMainFormButtonHasAUniqueAltMnemonic`), `MainFormLayoutTests` (`NoSectionIsClippedAtTheNarrowestAllowedWidth`, `EveryButtonIsFullyVisibleInsideItsSection`), `StepProgressDialogBatchTests`; phần luồng: kiểm tay |
| AC17, AC18 | S6 | kiểm tay (ghi BACKLOG) |
| AC19 | S1, S2, S4, S5 | `test_command_registry.py`, `test_backend_packaging.py`, `BackendContractTests`; `rg -n "pdf.import_batch" python/backend/command_registry.py csharp/ExcelController.UI/BackendConnection.cs csharp/ExcelController.UI.Tests/BackendContractTests.cs` |

## Assumptions & dependencies
- Giả định: tên sheet người dùng muốn = `po_number` của parser (`0009013568` → `9013568`; người dùng xác nhận 2026-12-03). Nếu sai: đổi một chỗ trong `pdf_batch_service`.
- Giả định: `BoxExportSession` chạy được ngay sau `PdfImportSession` trên cùng sheet mà không cần UI quét lại (luồng tay hiện có UI tải lại ở giữa). Nếu sai: S4 thêm bước quét size trước khi xuất; kiểm tay trên Excel thật sẽ lộ.
- Phụ thuộc: F-015 đang DRAFT cùng sửa 5 file — không chạy song song hai việc.

## Decisions
- Chọn: trình tự lô nằm ở backend trong một lệnh RPC, vì UI không chứa nghiệp vụ, giữ gate suốt lô và test được bằng fake COM. Bác bỏ: UI gọi lần lượt 6 lệnh có sẵn cho từng PDF (luật đặt tên và bỏ qua khi lỗi rơi vào C#, poll chen giữa các bước). (durable)
- Chọn: nút riêng "Nhập nhiều PDF". Bác bỏ: bật chọn nhiều file trên nút "Nhập PO từ PDF" (một file thì ghi vào sheet đang chọn, hai file thì tạo sheet mới — cùng một nút hai nghĩa). (durable)
- Chọn: mỗi PDF một sheet sao chép từ sheet đang chọn, tên = số PO, trùng thì thêm `(2)`; người dùng quyết 2026-12-03. (durable)
- Chọn: PDF lỗi thì bỏ qua, chạy tiếp, giữ sheet đã tạo và nêu file / bước / lý do; người dùng quyết 2026-12-03. Bác bỏ: tự xóa sheet dở (xóa sheet trong Excel không hoàn tác được). (durable)
- Chọn: không hỏi xác nhận từng PDF (mỗi PDF ghi vào sheet mới nên không đè dữ liệu cũ); một hộp xác nhận cho cả lô. Bác bỏ: đọc trước tất cả rồi liệt kê PO để duyệt (thêm một vòng chờ, lệch tổng đã thành cảnh báo trong tổng kết).
- Chọn: sheet nguồn có size trùng thì từ chối cả lô. Bác bỏ: hỏi xóa dòng trùng trên từng sheet mới như luồng tay (dừng lô giữa chừng).
- Chọn: nhớ sheet nguồn trong `dialog_config.json` ở backend, khóa theo đường dẫn file. Bác bỏ: `UiSettings` phía C# (mở file và copy đều do backend làm; thêm một vòng RPC).

## Rollback
- Cách lùi: revert commit. Khóa `copy_source_sheets` còn lại trong `dialog_config.json` vô hại với bản cũ (bản cũ không đọc khóa này).
- Dữ liệu: sheet do lô tạo trong file Excel của người dùng không tự lùi; xóa tay trong Excel.
