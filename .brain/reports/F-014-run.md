# Run report — F-014 Backend: đúng dữ liệu, bền, gọn code
Spec: ../features/F-014-backend-dung-ben-gon.md
Mode: auto (/goal — spec tự duyệt: APPROVED (auto: /goal))
Started: 2026-12-01   Finished: 2026-12-02
Base: 1e631e6   Dirty at start: .brain/BACKLOG.md
Result: PASS

## Summary
- Ghi số lượng đúng: ô trống trên UI xóa ô trong Excel, lưu tự động tự tính phân thùng từ số vừa gõ, nhập PDF xóa số cũ trước khi ghi, poll không còn ghi vào sheet, phạm vi dòng theo cột size, không thấy "Tot QTY" thì không xóa mù.
- Bền hơn: frame / request hỏng không làm chết sidecar, ghi stdout có khóa, lệnh dài không bị cắt ở 120 s, log xoay vòng, mở file không Close / Quit Excel của người dùng, lưu khi thoát báo lỗi và cho hủy đóng.
- Copy sheet: các bước chờ gate tối đa 15 s thay vì bị bỏ im lặng, tên sheet được kiểm ở cả UI và backend (`INVALID_SHEET_NAME`), đổi tên lỗi vẫn xóa số.
- Gọn: xóa 21 lệnh RPC và code chỉ chúng dùng (`quantity_service` 526 → ~230 dòng, bỏ `session/po_color.py`, `DialogGeometry`), một cơ chế bulk, helper tuple COM và hằng số template về một chỗ.
- Kết quả: pytest 573 passed (13 test live bỏ qua), dotnet test 35 + 121, verifier PASS ở vòng 2. Còn 5 mục kiểm tay trên Excel thật (BACKLOG).

## Steps
| Step | Title | Agent (model) | Status | Files changed | Check | Note |
|---|---|---|---|---|---|---|
| S1 | (test) Test Python nhóm 1 và thao tác COM | tester (sonnet) | DONE | 2 | 76 failed / 33 passed (33 test canh hành vi phải giữ) | 109 test |
| S2 | (test) Test Python lớp RPC | tester (sonnet) | DONE | 1 | 24 failed / 0 passed, đúng lý do | |
| S3 | (test) Test C# | tester (sonnet) | DONE | 4 | build lỗi đúng vì thiếu member (CS1729, CS1061, CS0103, CS0117) | 27 test; seam `BackendConnection.ForClient` |
| S4 | Lớp RPC Python | implementer (sonnet) | DONE | 2 | 4 file test yêu cầu PASS; cả bộ 527 passed | |
| S5 | Tầng COM: helper chung, layout, bulk, mở / nhả file | implementer (sonnet) | DONE | 11 + 1 test | pytest: 591 passed, 45 failed (cả 45 thuộc S6) | sửa test cũ trong test_excel_com_manager.py |
| S6 | Đường ghi số lượng và các lệnh session | orchestrator | DONE | 9 + 4 test | pytest 571 passed (13 live bỏ); dotnet 35 + 116 | sửa test cũ theo API mới |
| S7 | C#: hạn chờ, thoát có lưu, chờ gate, tên sheet | implementer (sonnet) | DONE | 11 | dotnet test: Ipc 35/35, UI 118/118 | 1 test layout chập chờn ở lần chạy đầu |
| S8 | Xóa lệnh và code không còn ai gọi | implementer (sonnet) | DONE | ~25 | pytest 516 passed / 45 failed (đều thuộc S6); dotnet 35 + 116 | chạy trước S6 |
| S9 | Rà literal và helper, cập nhật brain | orchestrator | DONE | brain | AC22–AC25 rg đạt | không còn sót literal / helper |

## Step log
### S9 — 03:30 — orchestrator — DONE
- Check: AC22 `ScreenUpdating\s*=` chỉ trong com/com_state.py; AC23 chỉ còn `end_row: 59` của config mặc định; AC24 `isinstance(x, tuple)` chỉ trong sheet_utils.py; AC25 không còn `get_current_quantities`.
- Brain: REGISTRY, SYSTEM, DECISIONS (D-010..D-015), KNOWLEDGE, BACKLOG, SCORECARD.
### S6 — 02:10 — orchestrator — DONE
- Files: excel_automation/quantity/size_quantity_display_manager.py (viết lại), backend/quantity_service.py, backend/session/core.py, quantity.py, workbook.py, config.py, pdf.py, backend/command_registry.py; test cũ: test_quantity_service.py, test_size_quantity_display_manager.py, test_excel_session.py, test_command_registry.py
- Check: pytest python/tests (bỏ live) → 571 passed; `dotnet test` → Ipc 35/35, UI 116/116. Hash 3 file test F-014 không đổi (fb62435e, ffa39b07, 7de6acb5).
- Notes: bỏ `get_current_quantities`, `perform_write`, state `session.allocation_result` (auto-save tự tính phân thùng từ số vừa gõ; nhập PDF giữ `allocation` trong ops của nó). Tên mới: `quantity_service.WriteTarget`, `build_allocation`, `blank_sizes`. `write_quantities_to_excel` mất tham số `current_quantities`; cột thùng đầu = cột size + 1. `detach` / `sidecar.shutdown` trả thêm `save_error`; `prepare_copied_sheet` trả thêm `warning`; `set_config` gộp rồi kiểm một lần qua `update_config`.
### S8 — 01:20 — implementer (sonnet) — DONE
- Files: backend/command_registry.py, excel_session.py, session/* (xóa session/po_color.py), quantity_service.py (526 → 226 dòng), size_service.py, config/dialog_config_manager.py, box/box_list_export_manager.py, po_color/*, excel_backend.spec, csharp Dialogs/DialogGeometry.cs (xóa), UiError.cs, BackendContractTests.cs, các test cũ (test_quantity_service, test_excel_session, test_command_registry, test_com_worker, test_backend_packaging, test_live_excel_e2e — file cuối chỉ sửa, không chạy)
- Check: pytest → 516 passed / 45 failed (cả 45 là test F-014 mức session, thuộc S6); dotnet 35 + 116 PASS
- Notes: xóa 21 lệnh khỏi `COMMANDS`; `PROGRESS_METHODS = {box.export, pdf.apply_import}`; `LONG_RUNNING_METHODS` = open_file, prepare_copied_sheet, box.export, pdf.apply_import, pdf.parse. `BackendContractTests` giờ chạy Python để so lệnh UI gọi với `COMMANDS` (trừ `session.close` / `session.detach`) và `LongRunningMethods` với `LONG_RUNNING_METHODS`. Giữ `pdf_text_extractor.py`, mã lỗi `NO_SIZE_SELECTED`.
### S5 — 00:35 — implementer (sonnet) — DONE
- Files: excel_automation/sheet_utils.py, template_layout.py, com/com_state.py, com/excel_com_manager.py, sizes/duplicate_size_detector.py, box/box_list_export_manager.py, box/box_column_scanner.py, po_color/po_update_manager.py, po_color/color_code_update_manager.py, backend/size_service.py, backend/box_service.py, tests/test_excel_com_manager.py
- Check: pytest python/tests (bỏ live) → 591 passed, 45 failed; 45 test đỏ đều ở tầng session (S6)
- Notes: tên công khai mới: `sheet_utils.column_values/row_values/block_values/find_last_header_column`, `ExcelCOMManager.find_total_qty_column`, `InvalidSheetNameError`, hằng số `HEADER_*`, `CARTON_COUNT_ROW`, `TOT_QTY_LABELS`. Test cũ đã sửa: bỏ delegate đổi cột, `test_fallback_to_51...` → `test_clears_nothing_when_protected_col_not_found`, setUp thêm `config.get_column`. `get_data_range` của PO / màu mất tham số cột.
- Orchestrator: đổi thứ tự — S8 chạy trước S6 (dọn code chết trong quantity_service trước khi viết lại đường ghi). Thay đổi cục bộ, không đổi contract.
### S1 — 00:12 — tester (sonnet) — DONE
- Files: python/tests/test_f014_data_safety.py (fb62435e), python/tests/test_f014_com_ops.py (ffa39b07)
- Check: pytest hai file → 76 failed vì thiếu hành vi, 33 passed (canh hành vi giữ nguyên)
- Notes: 17 giả định về tên / dạng kết quả đã chuyển cho S5, S6 (detach ném RuntimeError sau khi nhả tham chiếu; `warning` chứa "Tot QTY"; hậu tố Box List `_1`..`_10`; message clipboard chứa "clipboard"; bulk lồng không ép Calculation về Automatic). UNTESTABLE: AC8 và phần UI (kiểm tay).
### S7 — 00:05 — implementer (sonnet) — DONE
- Files: Ipc/RpcClient.cs, UI/BackendConnection.cs, BusyGate.cs, SheetNameRules.cs (mới), Dialogs/SheetRenameDialog.cs, UiError.cs, Dto/SessionDto.cs, Sections/SectionBase.cs, SheetSection.cs, SizeListSection.cs, ISizeSelection.cs, MainForm.cs
- Check: `dotnet test csharp/ExcelController.sln` → PASS ở lần chạy thứ hai; lần đầu `MainFormLayoutTests.TheSectionsAreStackedTopToBottomWithoutOverlapping` lệch 1 px (chạy riêng thì qua)
- Notes: member công khai thêm: `BackendConnection.LongRunningMethods`, `ISizeSelection.FlushPendingEditsAsync`, `SectionBase.RunGuardedWaitAsync` (protected). Không sửa test cũ. `Dto/SessionDto.cs` thực tế là CRLF.
### S4 — 23:58 — implementer (sonnet) — DONE
- Files: python/backend/rpc_server.py, python/backend/command_registry.py
- Check: pytest test_f014_rpc_robustness + test_rpc_framing + test_com_worker + test_command_registry → PASS; cả bộ 527 passed
- Notes: `serve` tách thành read_frame / decode_body / read_request / invalid_request_reason / handle_request / run_handler; khóa ghi qua `make_sender`. Method lạ không có id vẫn trả -32601 id null (hành vi cũ, spec không yêu cầu đổi).
### S2 — 23:53 — tester (sonnet) — DONE
- Files: python/tests/test_f014_rpc_robustness.py (7de6acb5)
- Check: pytest file đó → 24 failed vì thiếu hành vi, không treo
- Notes: giữ chữ ký `serve(instream, outstream, handlers, worker, direct, long_running)`, `base_path()` cấp module, `configure_logging()` gắn đúng một RotatingFileHandler; header hỏng phải đọc hết tới `

`; request không id mà lỗi cũng không phản hồi.
### S3 — 23:50 — tester (sonnet) — DONE
- Files: csharp/ExcelController.Ipc.Tests/RpcClientLongRunningTests.cs (8d1e2b71), csharp/ExcelController.UI.Tests/BusyGateWaitTests.cs (0b713b38), SheetNameRulesTests.cs (2e8d4cb8), ShutdownSaveErrorTests.cs (d6038a37)
- Check: `dotnet build csharp/ExcelController.sln` → lỗi biên dịch chỉ vì member chưa có
- Notes: chữ ký giả định: `RpcClient(IRpcTransport, TimeSpan? timeout = null, IReadOnlyCollection<string>? longRunningMethods = null)`; `Task<IDisposable?> BusyGate.WaitEnterAsync(TimeSpan)`; `static string? SheetNameRules.Validate(string, IEnumerable<string>)`; `Task<string?> BackendConnection.ShutdownAsync(bool saveChanges = false)`; seam mới `public static BackendConnection.ForClient(RpcClient)` (spec đã Amended). UNTESTABLE: phần hiển thị AC7/AC11/AC12, AC8 (đã ghi kiểm tay ở spec mục 8).

## Verification
| Round | Runner (haiku) | Verifier (opus) | Blockers |
|---|---|---|---|
| 1 | orchestrator chạy trực tiếp: pytest 571 passed, dotnet test 35 + 116, build 0 lỗi | FAIL | 3 |
| 2 | orchestrator chạy trực tiếp: pytest 573 passed, dotnet test 35 + 121 | PASS | 0 |

### Blockers & how they were fixed
- B1 [S4] AC13: header hỏng kèm body làm lệch frame vĩnh viễn (`rpc_server.py`, phần body thừa dính vào header kế tiếp).
- B2 [S7] AC8: flush khi thoát lỗi mà vẫn báo thành công (`SizeListSection.FlushPendingEditsAsync`), app lưu và đóng không có số vừa gõ.
- B3 [S7] AC11: đổi tên sheet thất bại / hết hạn chờ thì bỏ luôn bước xóa số của sheet copy (`SheetSection.cs`), cảnh báo không nêu bước bị bỏ.
- Vòng sửa 1 (implementer-high): B1 → `parse_content_length` lấy `Content-Length` cuối cùng trong vùng header (`CONTENT_LENGTH_PATTERN`), test mới `test_rpc_framing.py:204`. B2 → `SaveCoreAsync` trả bool, `FlushPendingEditsAsync` trả kết quả thật, không hẹn lại timer khi đang thoát; `MainForm` hỏi "Vẫn đóng ứng dụng?" và cho hủy; test mới `SizeListFlushTests.cs` (5 test). B3 → đổi tên không xong thì giữ tên cũ và vẫn chạy bước xóa số; cảnh báo liệt kê bước chưa làm (không có test: luồng mở dialog modal, cần seam mới). Orchestrator thêm `ISizeSelection.ResumeAutoSave()` (spec Amended) để hủy đóng thì lưu tự động chạy lại. Check: pytest 573 passed, dotnet 35 + 121.
- Nit AC5 (orchestrator sửa luôn): `open_file` chưa bỏ `_box_export`, `_pdf_import`, `size_column_map`, `items_per_box` của file trước → đã reset sau khi mở, thêm test.

## Escalations
| Step | Ladder | Reason |
|---|---|---|
| S4, S7 (vòng sửa 1) | implementer → implementer-high | 3 blocker của verifier |

## Learned & noticed
- NOTICED [S8] `dialog_config_manager.get_dialog_size / save_dialog_size / get_main_window_geometry / save_main_window_geometry` không còn ai gọi.
- NOTICED [S8] `box_list_export_manager.generate_header / get_po_number / get_color_code` có thể đã chết; `FakeFieldManager.validate_po / validate_color_code` trong test không còn dùng.
- NOTICED [S6] Thông báo `AUTO_SAVE_LAYOUT_MESSAGE` còn nhắc nút "🔄 Refresh Số Liệu" (chữ cũ trước F-013).
- NOTICED [S6] Đọc công thức dòng 15 / 16 lỗi cả dải lẫn từng ô thì coi là không có công thức và ghi đè (giữ hành vi cũ).
- NOTICED [S4] Method lạ không có id vẫn trả `-32601` với id null.
- LEARNED [S5] File Python trong working tree là CRLF (autocrlf, index LF): script sửa file phải đọc / ghi với `newline=""`.
- NOTICED [S5] `box_list_export_manager._resolve_size_location` vẫn dò dòng cuối theo cột A (test `test_finds_size_below_configured_end_row` phụ thuộc) — ngoài AC9.
- NOTICED [S5] `insert_missing_size_rows` và `_update_total_row_formulas` giờ phủ tới cột header cuối thay cho 51 / 59.
- NOTICED [S1] Đường ghi số lượng (`SizeQuantityDisplayManager._detect_end_row`) vẫn lấy dòng cuối theo cột A → S6 đổi sang cột size cho khớp AC9.
- LEARNED [S1] `BoxListExportConfig()` và `DialogConfigManager()` đọc / tạo file dưới `data/` của repo: test phải truyền stub.
- NOTICED [S7] `MainFormLayoutTests.TheSectionsAreStackedTopToBottomWithoutOverlapping` chập chờn (lệch 1 px) khi chạy cả bộ.
- NOTICED [S7] `BackendContractTests` chưa so `BackendConnection.LongRunningMethods` với `LONG_RUNNING_METHODS` (làm ở S8).
- LEARNED [S7] `Dto/SessionDto.cs` là CRLF trong working tree (KNOWLEDGE ghi LF là sai).
- LEARNED [S2] pytest gắn lại handler vào root logger mỗi test: test `logging.basicConfig` phải xóa handler trong thân test.

## Retro notes
- B1 (AC13 lệch frame khi header hỏng có body): spec-quality + test — test của tester chỉ thử header hỏng không có body; AC nên nêu rõ "frame hợp lệ kế tiếp vẫn được trả lời".
- B2 (AC8 flush lỗi im lặng): agent-prompt / spec-quality — spec chỉ tả đường thành công của "lưu ngay trước khi thoát", không nói phải làm gì khi lưu lỗi; AC8 lại UNTESTABLE nên không có test canh.
- B3 (AC11 bỏ bước xóa số khi đổi tên lỗi): one-off — implementer thêm `return` sớm, đổi hành vi gốc mà spec không khai báo; luồng UI không có seam để test.
- Hai subagent (S5, S7) để lại một lệnh `python -` rỗng treo ở nền dù prompt đã cấm: agent-prompt.
- S8 chạy trước S6 và S6 đổi từ implementer sang orchestrator: tagging — bước viết lại đường ghi cần nhìn cả ba tầng.

## Cost check
- Steps by agent: haiku 0 · sonnet 7 (tester 3, implementer 4) + 1 vòng sửa implementer-high · orchestrator 2 (S6, S9) · verifier 2 vòng
- Usage (tuỳ chọn, bạn điền): before ...   after ...

## Contract changes
- RPC: −21 lệnh; `quantity.auto_save` (ô trống = xóa ô), `session.prepare_copied_sheet` (+warning), `session.rename_sheet` (+INVALID_SHEET_NAME), `sidecar.shutdown` / `session.detach` (+save_error), `config.set` (gộp, kiểm một lần), `serve` (-32700 / -32600, không phản hồi khi thiếu id).
- C#: `RpcClient` (+longRunningMethods), `BackendConnection` (+LongRunningMethods, +ForClient, `ShutdownAsync` → `Task<string?>`), +`BusyGate.WaitEnterAsync`, +`SectionBase.RunGuardedWaitAsync`, +`SheetNameRules`, `ISizeSelection` (+FlushPendingEditsAsync, +ResumeAutoSave), `PrepareCopiedSheetResult` (+warning), −`DialogGeometry`.
- Python nội bộ: xem dòng F-014 trong REGISTRY.md.

## Brain updates
- REGISTRY: F-014 DONE với contract cuối. SYSTEM: modules, bảng lệnh RPC, mã lỗi, dữ liệu, component, 2 luật kiến trúc mới.
- DECISIONS: D-010..D-015. KNOWLEDGE: sửa 11 mục đã cũ, thêm 6 mục. BACKLOG: đóng 25 mục, ghi chú 6 mục, thêm 19 mục "Từ F-014".

## Open items
- Kiểm tay trên Excel thật (5 tình huống, BACKLOG "Từ F-014" dòng đầu).
- Ghi phân thùng không chặn ở cột Tot QTY (có từ trước, BACKLOG).
- Chưa commit: chạy `/ship F-014` khi muốn.
