# F-018 Đối chiếu mã hàng PDF với file Excel đang mở khi nhập PO
Status: DONE
Related: F-007 extends (pdf.parse) · F-017 extends (pdf.import_batch)
Complexity: standard
Risk: normal
Session model: opus

## 1. Problem & goal
Người dùng mở file Excel có tên là mã hàng (vd `4230.xlsx`) rồi nhập PO từ PDF. Hiện app không so mã hàng: PDF của mã 4230 vẫn ghi được vào `6225.xlsx` (BACKLOG dòng 130). Mã hàng của PDF là 4 số đầu Article No. (`4230` trong `42306604003`), hiện parser bỏ qua (`python/excel_automation/pdf/pdf_po_parser.py:114-122` chỉ lấy `article_no[4:8]` làm màu).

Xong khi: nhập một PDF lệch mã thì bị chặn kèm thông báo nêu rõ hai mã; nhập nhiều PDF thì app đọc trước, liệt kê file lệch mã và hỏi một lần (bỏ các file đó / vẫn nhập hết / hủy) trước khi tạo sheet nào.

## 2. Scope
- In: lấy mã hàng từ PDF; so với tên file Excel đang mở; chặn ở nhập đơn; hỏi trước ở nhập lô; backend tự bỏ PDF lệch mã khi lô không nói gì.
- Out (cố ý không làm): so với cột D (Style) trong sheet; kiểm sheet đích có phải packing list (BACKLOG dòng 129); hiện mã hàng trong hộp xác nhận nhập đơn; nút "vẫn nhập" ở nhập đơn (người dùng chọn chặn hẳn); xử lý riêng khi cả lô đều lệch mã và người dùng chọn bỏ (lô vẫn chạy và báo 0/N).

## 3. Acceptance criteria
- AC1 — Parser trả mã hàng
  - Given text có dòng `000010 42306604003 AW HV Toolvest CL1 10 33.586 335.86 USD` When parse Then `PDFPOData.style_code == "4230"`; với `62183104046` thì `"6218"`, `color_code` vẫn `"3104"`.
- AC2 — Cache cũ không được dùng lại
  - Given cache ghi bởi bản trước (khóa `v2|...`, không có `style_code`) When parse lại cùng file Then PDF được đọc lại; khóa mới bắt đầu bằng `v3|`.
- AC3 — Mã hàng của file Excel = dãy chữ số đầu tiên trong tên file không đuôi
  - `D:/x/4230.xlsx` → `"4230"`; `6012 (1).xlsx` → `"6012"`; `packing.xlsx` → `""`.
- AC4 — Nhập đơn lệch mã thì bị chặn
  - Given đang mở `6225.xlsx`, PDF có mã 4230 When gọi `pdf.parse {path}` Then lỗi `RpcError` code `STYLE_MISMATCH`, message nêu tên PDF, mã 4230, tên file Excel, mã 6225.
  - UI: hộp lỗi hiện message đó, không hiện hộp xác nhận, không gọi `pdf.apply_import`.
- AC5 — Khớp mã thì như cũ
  - Given đang mở `4230.xlsx`, PDF mã 4230 When `pdf.parse` Then kết quả giữ 8 khóa cũ và thêm `style_code="4230"`, `workbook_style="4230"`, `style_mismatch=false`.
- AC6 — Không đối chiếu được thì không chặn
  - Given chưa mở workbook, hoặc tên file không có chữ số, hoặc PDF không có `style_code` When `pdf.parse` Then không ném lỗi (kể cả `NO_WORKBOOK`), `style_mismatch=false`.
- AC7 — `pdf.parse {path, allow_style_mismatch: true}` không chặn
  - Given lệch mã When gọi kèm `allow_style_mismatch=true` Then trả kết quả với `style_mismatch=true`.
- AC8 — Kiểm trước cả lô
  - Given đang mở `6225.xlsx`, 3 PDF: mã 6225, mã 4230, một file hỏng When `pdf.check_batch {paths}` Then trả `workbook_style="6225"`, `mismatched=[{file_name, style_code:"4230"}]` (theo thứ tự đầu vào), `matched_count=1`, `message` liệt kê file lệch mã; file hỏng không nằm trong `mismatched` và không làm lệnh lỗi; không có lệnh ghi nào vào Excel.
  - Lỗi: chưa mở workbook → `NO_WORKBOOK`; `paths` rỗng → `COMMAND_FAILED`.
- AC9 — Lô mặc định bỏ PDF lệch mã
  - Given lô có PDF lệch mã When `pdf.import_batch` không có `style_mismatch` hoặc `"skip"` Then item đó `status="failed"`, `failed_step` = bước đọc PDF (`IMPORT_STEPS[0]`), `error` = câu lệch mã, `sheet_name=None`, không gọi `copy_sheet` cho nó; PDF khác vẫn chạy; `message` có dòng của file đó.
- AC10 — Lô "vẫn nhập hết"
  - Given như trên When `style_mismatch="import"` Then PDF lệch mã vẫn được nhập, item `status="warning"`, `warnings` có câu lệch mã, câu đó có trong `message`.
- AC11 — Giá trị lạ
  - `style_mismatch` khác `"skip"` / `"import"` → `COMMAND_FAILED` trước khi ghi gì.
- AC12 — UI nhập lô hỏi một lần
  - Given đã chọn file PDF When có file lệch mã Then hiện hộp 3 nút "Bỏ file lệch mã" / "Vẫn nhập hết" / "Hủy" với `message` của backend; chọn nút 1 → tiếp tục với `style_mismatch="skip"`, nút 2 → `"import"`, "Hủy" hoặc đóng hộp → dừng, không gọi `pdf.import_batch`. Không có file lệch mã → luồng như hiện tại.
- AC13 — Đường lỗi của bước kiểm trước
  - Given `pdf.check_batch` lỗi (Excel đã đóng, sidecar chết, app đang bận) Then hiện lỗi theo `UiError`, không gọi `pdf.import_batch`, không sheet nào được tạo. File Excel bị đổi giữa lúc kiểm và lúc nhập thì backend vẫn tự so lại từng PDF (AC9, AC10).
- AC14 — Contract hai phía khớp
  - `pdf.check_batch` có trong `COMMANDS`, `LONG_RUNNING_METHODS`, `BackendConnection.LongRunningMethods`, danh sách của `BackendContractTests`; `backend.pdf_style_check` có trong `hiddenimports`.

## 4. Contracts
- ~ `PDFPOData` (F-007): + `style_code: str = ""` đặt sau `quantity_mismatch`.
- + `PDFPOParser._extract_style_code(full_text: str) -> str` (static; `article_no[:4]`, dùng chung regex với `_extract_color_code`).
- ~ `_PARSE_CACHE_VERSION` 2 → 3 (`pdf_po_parser.py:16`).
- + module `python/backend/pdf_style_check.py`:
  - `file_style_code(file_path: str) -> str`
  - `is_style_mismatch(pdf_style: str, file_style: str) -> bool` (true chỉ khi cả hai khác rỗng và khác nhau)
  - `build_style_mismatch_message(pdf_name: str, pdf_style: str, workbook_name: str, file_style: str) -> str`
  - `open_workbook_path(session: Any) -> str` (`""` khi `session._manager` là None hoặc `workbook` là None; không ném lỗi)
  - `check_batch(session: Any, paths: List[str]) -> Dict[str, Any]`
- ~ `pdf.parse` (F-007): param mới tùy chọn `allow_style_mismatch: bool = false`; kết quả + `style_code`, `workbook_style`, `style_mismatch`; lỗi mới `STYLE_MISMATCH`.
- + `pdf.check_batch {paths}` → `{workbook_style, mismatched: [{file_name, style_code}], matched_count, message}`; method `PdfCommands.check_batch(params)`; lệnh dài, không progress.
- ~ `pdf.import_batch` (F-017): param mới tùy chọn `style_mismatch: "skip" | "import" = "skip"`.
- ~ `PdfBatchRunner.__init__` (F-017): + `style_mismatch: str = "skip"` sau `progress`.
- + mã lỗi `data.code = STYLE_MISMATCH`.
- ~ `SessionDto.cs`: `PdfParseResult` + `style_code`, `workbook_style`, `style_mismatch` (có giá trị mặc định); + `PdfStyleMismatchItem(file_name, style_code)`; + `PdfBatchCheckResult(workbook_style, mismatched, matched_count, message)`.
- + `UiMessage.AskStyleMismatch(IWin32Window owner, string text) : StyleMismatchChoice`; + enum `StyleMismatchChoice { SkipMismatched, ImportAll, Cancel }` (mẫu: `AskSaveOnExit`, `UiMessage.cs:26-44`).
- ~ `BackendConnection.LongRunningMethods`, `LONG_RUNNING_METHODS`, `COMMANDS`, `BackendContractTests`, `excel_backend.spec` hiddenimports.
- = `AppState.MaHang`, `get_header_info.ma_hang` (tên file không đuôi, chỉ để hiển thị) — không đổi.

## 5. Overlap check
| Hit | Ở đâu | Loại | Xử lý |
|---|---|---|---|
| pdf.parse | F-007, `session/pdf.py:81-93` | extend | thêm khóa và lỗi mới; khóa cũ giữ nguyên. Nơi gọi: `ActionsSection.cs:277-281`, `pdf_batch_service.py:174` |
| pdf.import_batch | F-017, `session/pdf.py:131-146` | extend | param tùy chọn; mặc định `skip` đổi hành vi với PDF lệch mã (trước đây vẫn nhập) — đúng mục tiêu |
| D-018 (trình tự lô ở backend) | DECISIONS.md:101 | reuse | UI chỉ thêm một lệnh kiểm và một hộp chọn; luật so mã ở backend |
| D-019 (bác bỏ hỏi từng PDF) | DECISIONS.md:106 | reuse | hỏi một lần cho cả lô, không hỏi từng PDF |
| D-020 (cảnh báo nằm trong `message`) | DECISIONS.md:111 | reuse | chế độ `import` đưa câu lệch mã vào `warnings` → `message` |
| D-005 (file mixin dưới 160 dòng) | DECISIONS.md:34 | reuse | `session/pdf.py` đang 152 dòng → logic nằm ở module mới |
| Mã hàng = tên file không đuôi | SYSTEM.md:127, `workbook.py:131-141`, `AppState.cs:21-23` | reuse | khái niệm hiển thị giữ nguyên; phép so dùng dãy số đầu để chịu được `6012 (1).xlsx` |
| BACKLOG dòng 130 | BACKLOG.md:130 | — | chính là việc này; phần so cột D không làm |
| BACKLOG dòng 129 | BACKLOG.md:129 | — | cùng file, ngoài phạm vi |

## 6. Open questions
Không có. (Đã chốt với người dùng 2026-12-04: nhập đơn chặn hẳn; nhập lô hỏi trước khi chạy.)

## 7. Plan
### S1 [sonnet] (test) Test Python cho AC1–AC11, AC14
Files: python/tests/test_pdf_po_parser.py (237), python/tests/test_pdf_parse_cache.py, python/tests/test_pdf_style_check.py (mới), python/tests/test_excel_session.py (1340, lớp `TestPdfCommands` :981), python/tests/test_pdf_batch.py (842)
Do: mỗi AC ít nhất một test qua contract ở mục 4. Fake hiện có trả dữ liệu parse không có `style_code` (`FakePdfParser` test_excel_session.py:952-965; `pdf_data` test_pdf_batch.py:~30-42): thêm `style_code` vào fake, mặc định khớp với tên file của fake workbook để test cũ không đổi nghĩa. Dùng `temp_dialog_config()` khi test gọi `import_batch` (KNOWLEDGE.md:70). AC14 phần Python: `pdf.check_batch` trong `COMMANDS` và `LONG_RUNNING_METHODS`; `test_backend_packaging.py` tự bắt module thiếu trong hiddenimports.
Done when: test mới chạy được và FAIL vì thiếu hành vi; test cũ không liên quan vẫn PASS.

### S2 [sonnet] Parser trả `style_code`, cache v3
Files: python/excel_automation/pdf/pdf_po_parser.py (230 dòng, không có giới hạn)
Do: thêm field, `_extract_style_code`, gán trong `parse()` (:213-222), đổi `_PARSE_CACHE_VERSION` thành 3.
Done when: test AC1, AC2 PASS mà không sửa test; `pytest python/tests/test_pdf_po_parser.py python/tests/test_pdf_parse_cache.py -q` xanh.

### S3 [sonnet] Backend: so mã, chặn ở pdf.parse, pdf.check_batch, chế độ lô
Files: python/backend/pdf_style_check.py (mới), python/backend/session/pdf.py (152 dòng, giới hạn < 160 theo D-005), python/backend/pdf_batch_service.py (292), python/backend/command_registry.py (84), python/excel_backend.spec (132)
Do:
- `pdf_style_check.py` theo mục 4. `check_batch` lấy file đang mở qua `session.manager.current_file` (ném `NO_WORKBOOK` khi chưa mở), parse từng path bằng `session._pdf_parser.parse`, bỏ qua file parse lỗi, dựng `message` tiếng Việt nêu file Excel đang mở, mã của nó và từng PDF lệch mã.
- `parse_pdf`: sau khi parse, tính `workbook_style` từ `open_workbook_path(self)`; lệch mã và không có `allow_style_mismatch` → `RpcError("STYLE_MISMATCH", build_style_mismatch_message(...))`; trả thêm 3 khóa.
- `PdfBatchRunner`: `_read_pdf` gọi `parse_pdf` với `allow_style_mismatch = (style_mismatch == "import")`; chế độ `skip` thì lỗi tự thành item failed qua `_call` (:197-203), trước `_make_sheet`. `_collect_pdf_warnings` thêm câu lệch mã khi `data["style_mismatch"]`.
- `import_batch`: đọc `style_mismatch`, kiểm giá trị trong `_check_batch_request` (trước mọi lệnh ghi), truyền vào runner. Thêm `check_batch` 1–2 dòng gọi sang module mới.
- `session/pdf.py` phải dưới 160 dòng; nếu vượt thì chuyển thân `_check_batch_request` sang `pdf_batch_service.py` thành hàm nhận `session`.
- `COMMANDS` + `"pdf.check_batch": "check_batch"`; `LONG_RUNNING_METHODS` + `"pdf.check_batch"` (không vào `PROGRESS_METHODS`); hiddenimports + `'backend.pdf_style_check'`.
Done when: toàn bộ test S1 PASS mà không sửa test; `pytest python/tests -q` xanh; `wc -l python/backend/session/pdf.py` < 160.

### S4 [sonnet] (test) Test C# cho DTO và contract (AC14)
Files: csharp/ExcelController.UI.Tests/PdfBatchDtoTests.cs (165), csharp/ExcelController.UI.Tests/BackendContractTests.cs (:58 danh sách lệnh)
Do: giải JSON mẫu thành `PdfBatchCheckResult` / `PdfStyleMismatchItem`; `PdfParseResult` từ JSON cũ (thiếu 3 khóa mới) vẫn đọc được; thêm `"pdf.check_batch"` vào danh sách lệnh và kiểm nó thuộc `BackendConnection.LongRunningMethods`.
Done when: test không biên dịch được hoặc FAIL vì thiếu DTO / tên lệnh.

### S5 [sonnet] UI: DTO, hộp 3 nút, luồng nhập lô
Files: csharp/ExcelController.UI/Dto/SessionDto.cs (132), csharp/ExcelController.UI/UiMessage.cs (44), csharp/ExcelController.UI/BackendConnection.cs (81, :12-14), csharp/ExcelController.UI/Sections/ActionsSection.cs (356, `ImportBatchAsync` :121-160, `RunBatchAsync` :178-211)
Do: DTO và `AskStyleMismatch` theo mục 4 (TaskDialog, `AllowCancel = true`, đóng hộp = `Cancel`). Trong `ImportBatchAsync`, sau `RememberAsync` và trước hộp xác nhận hiện có: gọi `pdf.check_batch` qua `RunGuardedAsync`; `mismatched` rỗng → `style_mismatch = "skip"` và đi tiếp; khác rỗng → `AskStyleMismatch(this, result.message)`. Truyền `style_mismatch` xuống `ShowBatchProgress` / `RunBatchAsync` và vào tham số `pdf.import_batch`. Nhập đơn không sửa: `STYLE_MISMATCH` đi qua `UiError.Show` thành hộp lỗi (`UiError.cs:24-31`). UI không tự lọc danh sách file và không tự dựng câu cảnh báo.
Done when: test S4 PASS mà không sửa test; `dotnet test csharp/ExcelController.sln` xanh.

### S6 [opus] Update brain
Orchestrator cập nhật REGISTRY, SYSTEM (lệnh mới, mã lỗi, module pdf-style-check, lệnh dài), DECISIONS, BACKLOG (đóng dòng 130, ghi phần chưa làm), KNOWLEDGE.

## 8. Verification
- Commands: `"$LOCALAPPDATA/miniconda3/python.exe" -m pytest python/tests -q` · `dotnet test csharp/ExcelController.sln`
- Rủi ro verifier phải soi riêng: cache v2 còn dùng lại được không; `pdf.parse` có ném `NO_WORKBOOK` khi chưa mở file không; chế độ `skip` có lỡ tạo sheet trước khi phát hiện lệch mã không; UI có tự lọc file hay dựng câu chữ không; `session/pdf.py` < 160 dòng.
- Kiểm tay (không có test cho `ActionsSection`; dùng `4230.xlsx`, `6225.xlsx` và 3 PDF 999189 ở gốc repo): AC4 phần UI, AC12, AC13.
- Truy vết:

| Tiêu chí | Step | Test / Check |
|---|---|---|
| AC1 | S1, S2 | test_pdf_po_parser.py |
| AC2 | S1, S2 | test_pdf_parse_cache.py |
| AC3 | S1, S3 | test_pdf_style_check.py |
| AC4 | S1, S3 | test_excel_session.py (`TestPdfCommands`); UI: kiểm tay |
| AC5 | S1, S3 | test_excel_session.py |
| AC6 | S1, S3 | test_excel_session.py, test_pdf_style_check.py |
| AC7 | S1, S3 | test_excel_session.py |
| AC8 | S1, S3 | test_pdf_style_check.py, test_excel_session.py |
| AC9 | S1, S3 | test_pdf_batch.py |
| AC10 | S1, S3 | test_pdf_batch.py |
| AC11 | S1, S3 | test_pdf_batch.py hoặc test_excel_session.py |
| AC12 | S5 | kiểm tay |
| AC13 | S5 | kiểm tay; phần backend tự so lại: test_pdf_batch.py (AC9) |
| AC14 | S1, S3, S4, S5 | BackendContractTests, test_backend_packaging.py, PdfBatchDtoTests |

## Assumptions & dependencies
- Giả định: mã hàng luôn là 4 số đầu Article No. và tên file Excel bắt đầu bằng đúng mã đó (thấy ở 4230, 6012, 6051, 6225, 6371 và 3 PDF 999189; chưa có tài liệu của khách).   Nếu sai: nhập đơn bị chặn nhầm và không có nút bỏ qua — phải sửa luật trong `pdf_style_check.py`.

## Glossary
- Mã hàng (style): 4 số đầu Article No. trong PDF; phía Excel là dãy chữ số đầu tiên trong tên file không đuôi.
- Lệch mã: cả hai mã đều đọc được và khác nhau. Thiếu một trong hai thì coi như không đối chiếu được, không chặn.

## Decisions
- Chọn: nhập đơn chặn hẳn bằng lỗi `STYLE_MISMATCH` ngay ở `pdf.parse` vì người dùng muốn chặn và UI không cần thêm nhánh.   Bác bỏ: cảnh báo trong hộp xác nhận rồi vẫn cho nhập (người dùng không chọn). (durable)
- Chọn: nhập lô hỏi một lần trước khi chạy qua lệnh `pdf.check_batch`; backend mặc định `skip` nên an toàn cả khi UI không hỏi.   Bác bỏ: tự bỏ không hỏi; vẫn nhập rồi cảnh báo sau (sheet sai phải xóa tay). (durable)
- Chọn: so với dãy chữ số đầu trong tên file để `6012 (1).xlsx` vẫn khớp; không đọc được mã thì không chặn.   Bác bỏ: so nguyên tên file không đuôi (chặn nhầm bản sao); so cột D trong sheet (người dùng nêu tên file).
- Chọn: tăng phiên bản cache thay vì chấp nhận `style_code` rỗng từ cache cũ, vì rỗng nghĩa là bỏ qua phép so.

## Rollback
- Cách lùi: revert commit. Cache `data/cache/pdf_parse_cache.json` tự đọc lại theo phiên bản khóa.
- Dữ liệu: không đổi dữ liệu người dùng.
- Dấu hiệu phải lùi: PDF đúng mã bị chặn ở nhập đơn.
