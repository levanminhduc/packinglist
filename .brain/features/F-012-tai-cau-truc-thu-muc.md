# F-012 Tái cấu trúc thư mục và dọn code (không đổi hành vi)
Status: IN_PROGRESS
Related: F-010 extends (đổi cách C# tìm sidecar ở chế độ dev) · F-011 bị gỡ bỏ
Complexity: hard
Risk: normal
Session model: mythos

## 1. Problem & goal
Repo lẫn 4 project C#, 2 gói Python, code tkinter/CLI đời đầu không ai chạy, dữ liệu khách và tài liệu cũ ở cùng một tầng; `excel_automation/` là 26 file phẳng, trong đó 8 file sidecar không dùng. Người (và agent) mới không biết file nào còn sống, thêm tính năng không biết đặt ở đâu.

Xong nghĩa là: gốc repo chia hai nửa `csharp/` và `python/`, code chết bị xóa, `excel_automation/` chia gói con theo nghiệp vụ, mỗi tiện ích chỉ còn một bản. App chạy y như trước: cùng bộ lệnh RPC, cùng kết quả trên Excel, cùng vị trí file config.

## 2. Scope
- In:
  - Xóa code cũ: viewer tkinter, module Excel/pandas chung, CLI + scripts, test và dữ liệu chỉ phục vụ chúng (người dùng đã chọn "Xóa hết").
  - Dời C# vào `csharp/`, Python vào `python/`; sửa mọi chỗ canh đường dẫn.
  - Chia `excel_automation/` thành gói con; tách `RpcError`, `ComWorker` khỏi `rpc_server.py`; tách `ExcelSession` thành mixin theo nhóm lệnh.
  - Gộp 6 bản đổi chữ cột → số về một hàm; gom 6 hằng số template có tên về một module.
  - Sửa fake để 6 test đang fail xanh lại (chỉ sửa trong `tests/`).
  - Viết lại phần kiến trúc/lệnh trong `CLAUDE.md`.
- Out (cố ý không làm):
  - Mọi mục `bug?` trong BACKLOG (allocation cũ, auto-save, `Quit()`, import PDF, poll ghi sheet…) — sửa sau bằng `/fix`.
  - Hợp nhất cơ chế bulk (`ExcelSession.bulk` backend/excel_session.py:153, toggle tay excel_com_manager.py:714-773, box_service.py:59,88): đổi thứ tự bật/tắt ScreenUpdating/Calculation là đổi hành vi.
  - Sửa copy nông `DEFAULT_CONFIG` (size_filter_config.py:35, dialog_config_manager.py:69,74), `POUpdateManager` bỏ qua config, số template viết thẳng trong thân hàm (chưa có danh sách file:line đầy đủ).
  - Gộp đoạn dựng dòng "SIZE …" lặp 3 lần, xóa `export_box_list` một phát: chưa chứng minh được tương đương.
  - Đổi tên project C#, namespace, tên exe, tên lệnh RPC, thư mục `%APPDATA%/ExcelRealtimeController`.
  - Thêm lint/format/typecheck.

## 3. Acceptance criteria
- AC1 — Là người bảo trì, tôi muốn gốc repo chỉ còn hai nửa code và phần dùng chung để biết ngay cái gì ở đâu
  - Given nhánh sau khi xong When chạy `git ls-files | awk -F/ '{print $1}' | sort -u` Then thư mục code chỉ gồm `csharp`, `python`; không còn `backend`, `excel_automation`, `config`, `ui`, `scripts`, `tests`, `ExcelController.*`, `main.py`, `excel_viewer.py`, `test_*.py`, `excel_backend.spec`, `requirements.txt` ở gốc.
- AC2 — Là người bảo trì, tôi không muốn nuôi code không ai chạy
  - Given `python/` When `rg -n "tkinter|ExcelReader|ExcelWriter|ExcelProcessor|ExcelFormatter|DataValidator|SizeFilterManager|extract_text_from_pdf" python/ -g '*.py' -g '*.spec'` Then chỉ còn các dòng `excludes`/lọc tkinter trong `excel_backend.spec` và test canh tkinter.
  - Given `python/requirements.txt` Then mỗi gói đều có ít nhất một `import` trong `python/backend` hoặc `python/excel_automation` (pandas, openpyxl, xlsxwriter, xlrd, xlwt, xlutils, fastexcel, python-calamine bị gỡ nếu không còn ai import).
- AC3 — Là người dùng app, tôi muốn mọi chức năng chạy như cũ
  - Given danh sách `sorted(command_names())` chụp trước S2 When chụp lại sau bước cuối Then hai danh sách giống hệt.
  - Given `python -m pytest python/tests -q` Then 0 fail; số test = 556 trừ đúng số test của `test_reader.py`, `test_size_filter.py`, `test_pdf_reader.py` và các test viewer bị xóa ở S2 (ghi con số vào báo cáo).
  - Given `dotnet test csharp/ExcelController.sln` Then 0 fail, không ít hơn 94 test.
- AC4 — Là dev, tôi muốn `dotnet run --project csharp/ExcelController.UI` vẫn tự bật sidecar
  - Given thư mục bin của UI nằm dưới `csharp/` When `BackendLocator.Locate` đi ngược lên Then trả `python -m backend` với `WorkingDirectory = <repo>/python`; `PythonSidecarTests` và `BackendContractTests` (bật sidecar thật) pass.
- AC5 — Là người phát hành, tôi muốn `.\build_csharp.ps1` vẫn ra bản chạy được
  - Given chạy `.\build_csharp.ps1` Then có `dist/ExcelController/ExcelRealtimeController.exe` và `dist/ExcelController/backend/excel_backend.exe`; sau đó `PackagedBackendTests` và `PublishedAppLaunchTests` pass (hai lớp này tự bỏ qua khi chưa có `dist/`, nên phải chạy sau build).
- AC6 — Là người dùng đang có config, tôi không muốn mất cấu hình
  - Given chạy script Then config vẫn đọc/ghi ở `<repo>/data/template_configs/*.json`, log ở `<repo>/logs/rpc_server.log`.
  - Given chạy exe Then vẫn `%APPDATA%/ExcelRealtimeController` (test `test_a_frozen_backend_keeps_using_the_shared_appdata_folder`).
- AC7 — Là người thêm tính năng, tôi muốn mỗi tiện ích chỉ có một bản và mỗi nghiệp vụ một gói
  - Given `rg -n "ord\(char\) - ord\('A'\)" python/backend python/excel_automation` Then đúng 1 kết quả.
  - Given `ls python/excel_automation` Then chỉ có `__init__.py`, `template_layout.py`, `sheet_utils.py` và các gói `com/ sizes/ quantity/ box/ pdf/ po_color/ config/`.
  - Given `rg -n "class RpcError|class ComWorker" python/backend` Then nằm ở `errors.py` và `com_worker.py`, không ở `rpc_server.py`.
- AC8 — Là người dùng, tôi muốn kiểm chứng trên Excel thật
  - Given máy có Excel When `python -m pytest python/tests/test_live_excel_e2e.py -v` Then pass, không skip.

## 4. Contracts
- API (JSON-RPC): `= toàn bộ COMMANDS` trong backend/command_registry.py — không thêm, bớt, đổi tên, đổi tham số hay kết quả. `= progress`, `= error.data.{code,step}`.
- Launch contract: `~ BackendLocator` (owner F-010) — chế độ dev tìm `python/backend/rpc_server.py` thay cho `backend/rpc_server.py` (ExcelController.Ipc/BackendLocator.cs:10-36), `WorkingDirectory` = thư mục `python`. Chế độ đóng gói `= <publish>/backend/excel_backend.exe`.
- Data: `= data/template_configs/{size_filter_config,box_list_export_config,dialog_config}.json` tại gốc repo (script) và `%APPDATA%/ExcelRealtimeController` (exe). `- config/ui_config.json`, `- data/validation_rules/`, `- data/templates/`, `- data/template_configs/packing_list_mapping.json` (chỉ code bị xóa đọc: ui/ui_config.py:44, scripts/validate_data.py:25, scripts/create_packing_list_template.py:14; `packing_list_mapping` không ai đọc).
- Build: `~ excel_backend.spec` chuyển vào `python/`, `~ build_csharp.ps1` (đường dẫn sln/csproj/spec). Tên output `=`.
- Python import path: `~` mọi `excel_automation.<module>` thành `excel_automation.<gói>.<module>`; `~ backend.rpc_server.RpcError` → `backend.errors.RpcError`. Chỉ code trong repo dùng.
- FE/C#: `= AppState, BusyGate, SectionContext, SessionDto`.

## 5. Overlap check
| Việc liên quan | Chồng ở đâu | Quyết định |
|---|---|---|
| F-010 (IN_PROGRESS) | Cùng nhánh, cùng `BackendLocator`, spec, build script | Extend: chỉ đổi đường dẫn dev; giao thức giữ nguyên |
| F-011 viewer tkinter | Bị xóa toàn bộ (`excel_viewer.py`, `ui/`) | Người dùng đã đồng ý xóa; REGISTRY ghi `SUPERSEDED(by F-012)` |
| F-009 config | `path_helper`, `SizeFilterConfig`, `DialogConfigManager` đổi gói | Reuse: chỉ dời file, vị trí file config giữ nguyên |
| D-001 | Không import tkinter/UI trong backend/excel_automation | Tôn trọng; giữ test canh |
| D-002 | C# + sidecar JSON-RPC | Tôn trọng |
| D-003 | Trỏ tới docs/superpowers/specs/2026-05-28-liteparse… | Giữ nguyên `docs/superpowers/` |
| KNOWLEDGE [test] packaging | `test_backend_packaging.py` assert trên văn bản spec | S2–S5 phải sửa test này cùng lúc với spec |
| BACKLOG "Code chết và vệ sinh repo" | 5 mục debt + 2 mục doc trùng phạm vi | Gộp vào đây; đánh dấu [x] F-012 khi xong |
| BACKLOG "Cấu trúc" | Gộp đổi chữ cột, `RpcError` ở tầng transport | Gộp 2 mục này; các mục còn lại ở ngoài (xem Out) |
| BACKLOG (test) 6 test fail | Baseline đỏ | Gộp: S1 |

## 6. Open questions
- Q1 (đã chốt 2026-12-01: dùng mặc định): Dữ liệu khách đang được git track ở gốc (`0009013439.pdf`, `6012.xlsx`, `Book1.xlsx`, `Book2.xlsx`, `Test.pdf`, một PO PDF). `6012.xlsx` là nguồn của test e2e (tests/test_live_excel_e2e.py:11), `Test.pdf` là nguồn của một test parser (tests/test_pdf_po_parser.py:204).
  Mặc định nếu không ai trả lời: dời `6012.xlsx` và `Test.pdf` vào `python/tests/fixtures/`; 4 file còn lại `git rm --cached` (vẫn nằm trên đĩa) và thêm `/*.xlsx`, `/*.pdf` vào `.gitignore`.
- Q2 (đã chốt 2026-12-01: dùng mặc định): Tài liệu cũ. Mặc định: xóa 5 file ở gốc mô tả viewer/validation (`DEMO_SCRIPT.md`, `EXCEL_VIEWER_VALIDATION_GUIDE.md`, `IMPLEMENTATION_SUMMARY.md`, `QUICK_START_VALIDATION.md`, `VALIDATION_INTEGRATION_SUMMARY.md`), `docs/SIZE_FILTER_GUIDE.md`, `docs/VALIDATION_ENGINE.md` và `.superpowers/` (2 file trạng thái) — sau khi đọc xác nhận chúng chỉ nói về code đã xóa; giữ nguyên `README.md`, `kehoachpackinglist.md`, `docs/Book1.md`, `docs/superpowers/`, `.agents/`.

## 7. Plan
Mỗi bước kết thúc bằng một commit riêng để lùi được từng bước. Lệnh Python: `"$LOCALAPPDATA/miniconda3/python.exe"`.

### S1 [sonnet] (test) Đưa baseline về xanh
Files: tests/fakes.py, tests/test_quantity_service.py, tests/test_size_service.py, tests/test_excel_session.py
Do: sửa fake COM cho 6 test đang fail (`TestReadTotalQty` ×3, `TestScanWindow` ×2, `TestQuantityReadCommands::test_read_total_qty_finds_the_total_row`): fake phải hỗ trợ `UsedRange.Column` và `End(xlToLeft)` trên dòng 14–18 mà `read_total_qty` / `_detect_scan_end_column` hiện dùng. Không sửa file nào ngoài `tests/`. Nếu một test fail vì code sản phẩm sai thật thì dừng và báo, không sửa code.
Rồi chụp `sorted(command_names())` vào báo cáo (mốc cho AC3).
Done when: `pytest tests/ -q` = 556 pass, 0 fail; `git diff --stat` chỉ có `tests/`.

### S2 [sonnet] Xóa code cũ
Files xóa: `excel_viewer.py`, `main.py`, `ui/` (6 file), `scripts/` (8 file), `excel_automation/{reader,writer,formatter,processor,validator,validation_rules,size_filter,pdf_reader}.py`, `test_excel_viewer_validation.py`, `test_validation_import.py`, `tests/{test_reader,test_size_filter,test_pdf_reader}.py`, `config/ui_config.json`, `data/validation_rules/`, `data/templates/`, `data/template_configs/packing_list_mapping.json`, `data/{input,output,backup}/.gitkeep`.
Files sửa:
- `excel_automation/__init__.py` (62 dòng): bỏ `_LAZY_EXPORTS` và `__getattr__`; để file rỗng. Trước đó `rg "from excel_automation import "` trong code còn lại phải rỗng (hiện chỉ code bị xóa và tests/test_pdf_parse_cache.py:… `from excel_automation import pdf_po_parser`, tests/test_pdf_text_extractor.py — hai dòng này là import module con, vẫn chạy).
- `excel_automation/utils.py` (425 dòng): xóa `setup_logging`, `get_timestamp`, `create_backup`, `list_excel_files`, `validate_file_path`, `ensure_directory`, `get_file_size`, `clean_old_backups`, `convert_index_to_column_letter` — sau khi `rg` xác nhận từng hàm không còn ai gọi.
- `config/settings.py` (83 dòng): giữ các thuộc tính còn người đọc (`rg "settings\.\w+" backend excel_automation`), bỏ phần còn lại và `validate()` tạo thư mục `data/input|output|templates|backup`.
- `excel_backend.spec`: bỏ hiddenimports của module đã xóa và của pandas/openpyxl/xlsxwriter/xlrd/xlwt/xlutils nếu không còn import; bỏ datas `data/validation_rules`, `data/templates`.
- `requirements.txt`: theo AC2.
- `tests/test_shared_config.py`: xóa `test_the_viewer_entry_point_is_still_present`, `test_the_viewer_no_longer_reaches_for_the_retired_app`, `test_the_ui_package_still_imports_without_the_retired_app`; đổi tên lớp; giữ test cấm tkinter trong backend.
- `.gitignore`: bỏ các dòng `data/input|output|backup|templates`.
Done when: `pytest tests/ -q` 0 fail; lệnh rg của AC2 đúng; `python -c "import backend.rpc_server"` chạy được với gói đã gỡ không cài cũng được (kiểm bằng `rg` import, không gỡ gói khỏi máy).

### S3 [opus] Dời hai nửa: `csharp/` và `python/`
Files: `git mv` 4 project + `ExcelController.sln` → `csharp/`; `backend/`, `excel_automation/`, `config/`, `tests/`, `requirements.txt`, `excel_backend.spec` → `python/` (Amended S3: `.env.example` ở lại gốc vì `.env` được đọc ở gốc repo). `data/`, `logs/`, `docs/`, `build_csharp.ps1` ở lại gốc.
Do (vì sao orchestrator: contract đường dẫn xuyên C#, Python, PyInstaller và build script, sai một chỗ là app không bật được sidecar):
- `ExcelController.Ipc/BackendLocator.cs` (45 dòng): thứ tự dò mỗi cấp = `<dir>/backend/excel_backend.exe` rồi `<dir>/python/backend/rpc_server.py`; khi trúng script trả `WorkingDirectory = <dir>/python`. Bỏ dò `<dir>/backend/rpc_server.py`.
- `BackendLocatorTests.cs` (dòng 29-78 dùng `Touch("backend","rpc_server.py")`), `PythonSidecarTests.cs:14`, `BackendContractTests.cs:16`: dò `python/backend/rpc_server.py`.
- `path_helper.py:22,39`, `settings.py:13`, `rpc_server.py:240`: gốc ở chế độ script phải vẫn là gốc repo (thêm một cấp `parent`); `.env` vẫn đọc ở gốc repo — xác minh `load_dotenv()` tìm thấy, nếu không thì truyền đường dẫn tường minh.
- `excel_backend.spec`: datas `../data/template_configs`, `config`, `excel_automation`, `backend` tính từ `python/`. `build_csharp.ps1:20,33`: chạy PyInstaller trong `python/` với `--distpath ../dist --workpath ../build`; `dotnet publish csharp/ExcelController.UI/...`.
- `tests/test_backend_packaging.py:39` (`user_data == PROJECT_ROOT`) và `test_shared_config.py`: gốc repo = `parents[2]`.
- Fixture theo Q1; `tests/test_live_excel_e2e.py:11`, `tests/test_pdf_po_parser.py:204` trỏ `python/tests/fixtures/`.
Done when: `pytest python/tests -q` 0 fail; `dotnet test csharp/ExcelController.sln` 0 fail; `.\build_csharp.ps1` xong rồi chạy lại `dotnet test` có `PackagedBackendTests`, `PublishedAppLaunchTests` pass (AC4, AC5, AC6).

### S4 [sonnet] Chia `excel_automation/` thành gói con
Files: mọi file trong `python/excel_automation/`, import trong `python/backend/`, `python/tests/`, `excel_backend.spec`.
Do: `git mv`, không đổi tên file, không sửa thân hàm:
- `com/`: excel_com_manager, com_state
- `sizes/`: duplicate_size_detector
- `quantity/`: size_quantity_display_manager, carton_allocation_calculator, box_column_planner
- `box/`: box_list_export_manager, box_list_export_config, box_column_scanner
- `pdf/`: pdf_po_parser, pdf_text_extractor
- `po_color/`: po_update_manager, color_code_update_manager
- `config/`: size_filter_config, dialog_config_manager, path_helper, settings (từ `python/config/`, xóa gói `config` cũ)
- `utils.py` → `sheet_utils.py` (giữ 5 hàm còn lại)
Sửa mọi import và chuỗi hiddenimports/datas trong spec; `test_pdf_parse_cache.py` vá `pdf_po_parser.get_config_path` nên module vẫn phải `from …path_helper import get_config_path`. `path_helper` sâu thêm một cấp: chỉnh số `parent` để gốc vẫn là gốc repo.
Done when: `rg -n "excel_automation\.(utils|excel_com_manager|path_helper)\b|^from config|^import config" python/` rỗng; `pytest python/tests -q` 0 fail; `ls python/excel_automation` đúng AC7 (chưa có `template_layout.py`).

### S5 [sonnet] Tách tầng transport của sidecar
Files: `python/backend/rpc_server.py` (299 dòng), `+ errors.py`, `+ com_worker.py`, import trong `box_service.py`, `pdf_service.py`, `quantity_service.py`, `excel_session.py`, `command_registry.py`, các test, `excel_backend.spec`, `test_backend_packaging.py:74-83`.
Do: `RpcError` (rpc_server.py:117) và `SIDECAR_VERSION` (:233) → `errors.py`; `ComWorker` + `_is_busy_error` (:29-110) → `com_worker.py`. `rpc_server.py` giữ framing, `serve`, `main`. `BackendLocator` vẫn nhận diện bằng file `rpc_server.py` nên không đổi tên file này. Khối `__main__` import lại chính nó (:296) chỉ bỏ khi test `TestSidecarProcess` vẫn pass.
Done when: `rg -n "class RpcError|class ComWorker" python/backend` đúng AC7; `pytest python/tests -q` và `dotnet test` 0 fail.

### S6 [sonnet] Tách `ExcelSession` theo nhóm lệnh
Files: `python/backend/excel_session.py` (650 dòng, 64 method) → `python/backend/session/` gồm `core.py` (state, `manager`, `bulk`, `domain_errors`, `_SessionSheetOps`) và một mixin mỗi nhóm lệnh: `workbook.py`, `sizes.py`, `quantity.py`, `po_color.py`, `box.py`, `pdf.py`, `config.py`. `excel_session.py` còn lại là `class ExcelSession(...)` ghép các mixin.
Do: cắt-dán nguyên văn method, không đổi tên, chữ ký hay thân hàm; `COMMANDS` và test không sửa (trừ hiddenimports + `test_backend_packaging`). Không file nào trong `session/` quá 250 dòng.
Done when: `git diff` của `python/tests/test_excel_session.py` rỗng và file đó pass; danh sách `command_names()` khớp mốc S1.

### S7 [sonnet] Một bản cho tiện ích cột và hằng số template
Files: `python/excel_automation/sheet_utils.py`, `+ template_layout.py`, và các nơi dùng.
Do:
- Thay 5 bản riêng `_column_letter_to_number` / `_column_to_number` (excel_com_manager.py:775, size_quantity_display_manager.py:327, box_list_export_manager.py:889, po_update_manager.py:62, color_code_update_manager.py:63) bằng `convert_column_letter_to_index` (utils.py:393). Trước khi thay, so từng bản về `upper()/strip()` và xử lý chuỗi rỗng; bản nào khác thì giữ phần chuẩn hóa tại chỗ gọi. Hai bản số → chữ trong box_list_export_manager.py:881,896 gộp làm một nếu cùng kết quả cho 1…16384, không thì để nguyên và báo.
- `template_layout.py` nhận 6 hằng: `BOX_START_ROW=15`, `BOX_END_ROW=16` (excel_com_manager.py:20-21), `ITEMS_PER_BOX_ROW=18`, `ITEMS_PER_BOX_COLUMN=7` (quantity_service.py:14-15), `DEFAULT_SCAN_END_COLUMN=38` (size_service.py:12), `DEFAULT_BOX_START_COLUMN=7` (box_column_planner.py:10). Module cũ import lại từ đây; tên và giá trị giữ nguyên.
Done when: lệnh rg AC7 ra đúng 1 dòng; `pytest python/tests -q` 0 fail.

### S8 [sonnet] Dọn tài liệu và dữ liệu khách
Files: theo Q1, Q2; `.gitignore`.
Do: đọc từng file .md trước khi xóa, chỉ xóa file chỉ nói về code đã bị xóa; file nào còn nội dung về app hiện tại thì giữ và báo.
Done when: `git ls-files '*.xlsx' '*.pdf'` chỉ còn file trong `python/tests/fixtures/`; AC1 đúng.

### S9 [opus] Viết lại CLAUDE.md và Update brain
`CLAUDE.md`: Project Overview, Commands, Architecture, Key Patterns theo bố cục mới; bỏ "Main UI Module" và mọi nhắc tới `excel_realtime_controller.py`, `main.py`, `excel_viewer.py`; điền "Project commands". SYSTEM.md (bảng Modules, đường dẫn), REGISTRY (F-012 DONE, F-011 SUPERSEDED), KNOWLEDGE (đường dẫn bằng chứng), DECISIONS, BACKLOG.

## 8. Verification
- Commands:
  - `"$LOCALAPPDATA/miniconda3/python.exe" -m pytest python/tests -q`
  - `dotnet test csharp/ExcelController.sln`
  - `.\build_csharp.ps1` rồi `dotnet test csharp/ExcelController.sln` lần nữa
  - `"$LOCALAPPDATA/miniconda3/python.exe" -m pytest python/tests/test_live_excel_e2e.py -v` (cần Excel)
  - Lint/typecheck: repo chưa có.
- Rủi ro verifier phải soi riêng:
  - Bản đóng gói: module thiếu trong `hiddenimports` chỉ lộ khi chạy exe — phải chạy bước build, không chỉ pytest.
  - `path_helper` / `settings` / log: sai số cấp `parent` thì config ghi nhầm vào `python/data`; kiểm bằng AC6 và `git status` sau khi chạy test (không được sinh `python/data`, `python/logs`).
  - S6, S7: diff phải là dời/đổi import; bất kỳ thay đổi thân hàm nào là ngoài phạm vi.
  - Không tự động hóa được: thao tác UI thật (mở file, ghi số lượng, xuất Box List, import PDF) — người dùng chạy thử một lượt trên bản build trước khi `/ship`.
- Truy vết:

| Tiêu chí | Step | Test / Check |
|---|---|---|
| AC1 | S3, S8 | `git ls-files \| awk -F/ '{print $1}' \| sort -u` |
| AC2 | S2 | lệnh rg trong AC2; đối chiếu `requirements.txt` với `rg "^\s*(import\|from) "` |
| AC3 | S1–S7 | mốc `command_names()`; `pytest python/tests -q`; `dotnet test` |
| AC4 | S3 | `BackendLocatorTests`, `PythonSidecarTests`, `BackendContractTests` |
| AC5 | S3, S4, S5, S6 | `.\build_csharp.ps1`; `PackagedBackendTests`, `PublishedAppLaunchTests` |
| AC6 | S3, S4 | `test_shared_config.py`, `test_backend_packaging.py::TestFrozenUserDataPath`; `git status` sạch sau test |
| AC7 | S4, S5, S7 | ba lệnh rg/ls trong AC7 |
| AC8 | S3–S7 | `pytest python/tests/test_live_excel_e2e.py -v` |

## Assumptions & dependencies
- Giả định: 6 test fail chỉ do fake lỗi thời (suy từ đọc code, chưa chứng minh).   Nếu sai: S1 dừng, mở `/fix` riêng trước khi làm tiếp.
- Giả định: `load_dotenv()` không tham số vẫn tìm được `.env` ở gốc repo khi `settings.py` nằm sâu hơn.   Nếu sai: truyền đường dẫn tường minh (đã ghi ở S3).
- Giả định: bản exe không đọc `data/` đóng gói kèm (`get_app_path` chỉ được định nghĩa ở path_helper.py:12, không ai gọi).   Nếu sai: `PackagedBackendTests` fail ở S3, giữ lại datas tương ứng.
- Phụ thuộc: máy có Excel + miniconda + .NET 8 SDK + PyInstaller — trạng thái: đang có (app đang build và chạy).

## Decisions
- Chọn: tách `csharp/` và `python/`, `data/` + `logs/` ở gốc vì cả hai nửa và bản đóng gói cùng tham chiếu; config của dev không phải di chuyển.   Bác bỏ: `python/data` vì đổi vị trí config đang dùng. (durable)
- Chọn: chia gói con nhưng giữ nguyên tên file module, để diff là dời + sửa import và `git log --follow` còn dùng được.   Bác bỏ: đổi tên theo quy ước mới trong cùng đợt vì không tách nổi lỗi dời với lỗi đổi tên.
- Chọn: `ExcelSession` ghép từ mixin, tên method giữ nguyên để `COMMANDS` và 1543 dòng test không đổi.   Bác bỏ: handler rời nhận `session` làm tham số — sạch hơn nhưng phải sửa registry và test, không còn là "không đổi hành vi". (durable)
- Chọn: xóa viewer tkinter và module chung thay vì gom vào `legacy/` (người dùng quyết). (durable)
