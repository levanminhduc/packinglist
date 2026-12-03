# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Excel Automation for textile/garment packing lists. Windows-only desktop app: a C# WinForms UI drives a Python sidecar over JSON-RPC, and the sidecar controls a live Microsoft Excel instance through COM. Domain: apparel export — PO numbers, size ranges (numeric 044–060 or letter XS–XXXL), color codes, carton allocation.

Two halves, one process each:
- `csharp/` — WinForms app `ExcelRealtimeController.exe` (project `ExcelController.UI`), the only entry point users run
- `python/` — sidecar `python -m backend` (packaged as `backend/excel_backend.exe`), spawned by the UI

## Commands

```bash
# Setup
pip install -r python/requirements.txt
copy .env.example .env

# Run the app (dev) — spawns the sidecar itself
dotnet run --project csharp/ExcelController.UI

# Run the sidecar alone (debug giao thuc RPC): JSON-RPC on stdin, logs on stderr
cd python && python -m backend

# Tests
python -m pytest python/tests                       # All Python tests
python -m pytest python/tests/test_size_service.py -v   # Single test file
python -m pytest python/tests/test_size_service.py -k ten_test -v   # Single test
python -m pytest python/tests/test_live_excel_e2e.py -v # Needs a real Excel; EXCELCTL_SKIP_LIVE=1 skips it
dotnet test csharp/ExcelController.sln              # All C# tests
dotnet test csharp/ExcelController.sln --filter "FullyQualifiedName~BackendContractTests"   # One class

# Build the C# app + backend together
.\build_csharp.ps1                       # -SkipBackend: reuse dist/excel_backend; -FrameworkDependent: no bundled .NET
# Output: dist/ExcelController/ExcelRealtimeController.exe
#         dist/ExcelController/backend/excel_backend.exe
```

`EXCELCTL_PYTHON` tro toi interpreter dung cho sidecar khi chay o che do dev.
Mac dinh: `%LOCALAPPDATA%\miniconda3\python.exe`, neu khong co thi dung `python` tren PATH.
Repo khong co venv: chay pytest bang chinh interpreter do.
Khong co file cau hinh pytest (ini/toml), khong co lint hay typecheck.
Mot so test C# (`PythonSidecarTests`, `BackendContractTests`, `BackendConnectionTests`) spawn sidecar Python that, nen `dotnet test` can interpreter co du `requirements.txt`.

`README.md` mo ta ban Tkinter/pandas cu (`excel_realtime_controller.py`, `main.py`, `scripts/`) da bi xoa: khong dung lam nguon su that.

## Architecture

```
csharp/
  ExcelController.sln
  ExcelController.Ipc/        # Transport: framing, RpcClient, PythonSidecar, BackendLocator
  ExcelController.UI/         # WinForms: MainForm, Sections/, Dialogs/, Dto/
  ExcelController.*.Tests/    # xUnit
python/
  backend/                    # Sidecar JSON-RPC — NO UI imports
    rpc_server.py             #   framing, serve loop, main
    errors.py, com_worker.py  #   RpcError, COM worker thread + busy retry
    command_registry.py       #   COMMANDS: ten lenh -> handler
    excel_session.py          #   ExcelSession = cac mixin trong session/
    session/                  #   core, workbook, sizes, quantity, box, pdf, config
    *_service.py              #   quantity, size, box, pdf
  excel_automation/           # Business logic on COM — NO UI imports
    sheet_utils.py            #   normalize_size_value, doi chu cot <-> so
    template_layout.py        #   hang so dong/cot cua template packing list
    com/                      #   ExcelCOMManager, com_state (bulk_mode)
    sizes/ quantity/ box/ pdf/ po_color/
    config/                   #   size_filter_config, dialog_config_manager, path_helper, settings
  tests/                      # pytest + unittest; fixtures/ chua file mau
  excel_backend.spec          # PyInstaller
  requirements.txt
data/template_configs/        # JSON configs (size_filter, dialog, box_list)
logs/
build_csharp.ps1
```

**UI and business logic live in different processes.** The C# side never touches Excel; everything goes through an RPC command registered in `python/backend/command_registry.py`. Adding or renaming a command is a contract change on both sides (`ExcelController.UI/Dto`, `BackendContractTests`).

### RPC protocol

- Framing kieu LSP tren stdin/stdout cua sidecar: `Content-Length: N\r\n\r\n` + body JSON-RPC 2.0 UTF-8 (`MessageFraming.cs` <-> `rpc_server.py`). Stdout chi danh cho giao thuc (`take_protocol_stdout` doi `sys.stdout` sang stderr); log ra stderr va `logs/rpc_server.log`.
- Sidecar xu ly tung request tuan tu. Handler chay tren `ComWorker` (tu thu lai khi Excel ban), tru `DIRECT_METHODS` (`sidecar.ping`, `sidecar.version`).
- Timeout: Python 100 s, C# 120 s. Lenh chay lau khong co timeout va phai khai o ca hai phia: `LONG_RUNNING_METHODS` (`command_registry.py`) va `BackendConnection.LongRunningMethods`.
- Lenh trong `PROGRESS_METHODS` nhan them `progress` va gui notification `progress` (token = id request) -> `RpcClient.ProgressReceived` -> `StepProgressDialog`.
- Loi: `RpcError(code, message, step)` -> `error.data.code` -> `RpcException.Code` ben C# (vi du `NO_WORKBOOK`). Message tieng Viet hien thang cho nguoi dung.

Them lenh moi: method trong mixin o `python/backend/session/` + dong trong `COMMANDS` + DTO trong `Dto/SessionDto.cs` + ten lenh trong `BackendContractTests`.

### UI shell (C#)

- `MainForm` giu `BackendConnection`, `AppState` (state + event cho cac Section) va mot `BusyGate` chung cho ca app. Section ke thua `SectionBase` va goi RPC qua `RunGuardedAsync` / `RunGuardedWaitAsync` (lay gate, hien loi qua `UiError`).
- UI khong chua nghiep vu: validate, tinh thung, dung thong bao deu o backend.
- `UiControls` la noi duy nhat tao `Button`, `UiMessage` la noi duy nhat goi `MessageBox`/`TaskDialog`, mau va kich thuoc lay tu `UiTheme`; dialog ke thua `DialogBase`.

### Key Patterns

- **Manager pattern**: one class per domain concern (`ExcelCOMManager`, `POUpdateManager`, `ColorCodeUpdateManager`, `SizeQuantityDisplayManager`, `BoxListExportManager`)
- **Session mixins**: `ExcelSession` composes one mixin per command group from `backend/session/`; shared state lives in `SessionCore`
- **JSON config persistence**: each config class has `DEFAULT_CONFIG`, `_load_config()`, `_save_config()`, `_merge_with_defaults()`. Configs live in `data/template_configs/`
- **Dual-mode paths**: `excel_automation/config/path_helper.py` detects `sys.frozen` — script mode uses the repo root, `.exe` mode uses `%APPDATA%/ExcelRealtimeController` for user data
- **COM automation**: all COM calls run on the `ComWorker` thread. Bulk operations turn `ScreenUpdating` off/on, mostly through `com_state.bulk_mode` (`SessionCore.bulk` and a few manual toggles still exist)
- **Size normalization**: `sheet_utils.normalize_size_value()` handles COM float returns (38.0 -> "038"), rounds half-sizes, preserves letter sizes
- **Packaging**: a new Python module must be added to `hiddenimports` in `python/excel_backend.spec`; `test_backend_packaging.py` checks the `backend` modules

### Key Constants

- Data rows start at row 19 (rows 1–18 are header/info in packing list template)
- Default size column: F, default row range: 19–59 (configurable via `size_filter_config.json`)
- Template rows/columns shared between modules: `python/excel_automation/template_layout.py`
- Auto-save delay: 10 seconds; auto-refresh polling: 3 seconds (`MainForm.PollIntervalMs`)

## Agent & Subagent Rules

- **Codebase discovery**: Khi cần tìm hiểu codebase (tìm file, hiểu kiến trúc, tìm symbol, class, function), luôn ưu tiên dùng `mcp__auggie-local__codebase-retrieval` thay vì đọc từng file thủ công. Áp dụng cho cả main agent và tất cả subagent (superpowers, Plan, Explore, general-purpose).

## Conventions

- **Language**: Always reply in Vietnamese. All user-facing text and error messages are in Vietnamese
- **No code comments**: Do not add comments in code
- **No markdown documentation**: Do not create markdown documentation files
- **Type hints**: Used throughout all Python modules
- **Logging**: Every Python module uses `logging.getLogger(__name__)`; logs go to `logs/` directory
- **Error handling**: Public methods use try/except with `logger.error()` and re-raise as `RuntimeError` with Vietnamese messages; the sidecar maps them to `RpcError`
- **C# UI**: one section or dialog per file under `Sections/` and `Dialogs/`
- **Python tests**: fake COM trong `python/tests/fakes.py`; test cần Excel thật chỉ có `test_live_excel_e2e.py`

## Dependencies

Python: `pywin32` (COM), `pdfplumber`, `pdf2image`, `pytesseract`, `Pillow`, `liteparse`, `python-dotenv`. Full list in `python/requirements.txt`. C#: .NET 8 (`net8.0-windows`).

Requires Windows with Microsoft Excel installed for COM automation features.

When you need to read a specific file but don't know the exact line range, use the file-retrieval MCP tool instead of reading the entire file. Describe what information you need and it returns only the relevant snippets with line numbers. Use the Read tool with the returned line ranges (expanded as needed) to get current content before making edits.

# --- Repo brain (dán vào cuối CLAUDE.md của repo) ---

## You are the orchestrator of this repo
`.brain/` is this repo's shared memory; you are its only writer. A snapshot of it is injected at the start of each session.

**Route every request before acting.** Pick one lane, say it in one line, then follow it. The full table and rules are in `.claude/commands/do.md`.

| Lane | When | Procedure |
|---|---|---|
| ask | the user wants to understand | answer from the brain, confirm in code with `Explore` |
| quick | ≤ 2 code files, no shared contract, obvious | do it, run the narrowest check |
| fix | something is broken | `/fix` |
| feature | new or changed behaviour, any contract change, refactor, migration | `/feature` → approval → `/go` |
| doc | a document or diagram | `doc-writer` (existing behaviour) or the feature lane stopped at DRAFT (future behaviour) |
| review | judge a diff, branch or PR | `/check` |
| spike | a decision is needed first | `researcher` + `Explore`, then record the decision |
| brain | status, backlog, sync, retro | `/brain` · `/sync` · `/retro` |

Rules that always hold:
- Escalate the lane the moment the work outgrows it. Never shrink a lane to avoid an approval.
- Before creating any API, table, event or shared component, grep `.brain/SYSTEM.md` for an existing one.
- Before touching a module, grep `.brain/KNOWLEDGE.md` and `.brain/DECISIONS.md` for it. Do not contradict an `Active` decision without asking.
- Keep your context for decisions. Searching → `Explore` (Haiku). Long command output → `runner` (Haiku). Outside reading → `researcher`. Never read raw logs yourself.
- Small models only where mistakes are cheap to catch: `chore` needs an Example and a Check. Code that needs judgement stays with `implementer` or you.
- A failing step climbs the ladder in `/go` one rung at a time (`chore` → `implementer` → `implementer-high` → you), always carrying the failure text. Do not jump straight to doing it yourself.
- Never switch `/model` mid-session. Start a new session with the model the spec asks for.
- After any lane, leave the brain better: learned → KNOWLEDGE, noticed-not-done → BACKLOG, decided → DECISIONS, map wrong → SYSTEM. One line each.

## Autonomy  <!-- chỉnh bảng này theo ý bạn -->
| Việc | Trước khi sửa code |
|---|---|
| ask · review · spike · status | không cần duyệt (không sửa code) |
| quick | làm luôn, rồi báo lại |
| fix nhỏ (≤ 2 file, không đụng contract, Risk normal) | làm luôn sau khi nêu nguyên nhân gốc |
| fix lớn · feature · thay đổi khó | DỪNG, chờ `Status: APPROVED` trong spec |
| commit · push · mở PR | chỉ khi người dùng yêu cầu (`/ship <ID> [push|pr]`, hoặc `/ship quick "…" [push]` cho sửa nhỏ) |
| sửa agent, command, hook, settings | chỉ qua `/retro apply`, và luôn hỏi lại |

## Project commands
- Install:   `"$LOCALAPPDATA/miniconda3/python.exe" -m pip install -r python/requirements.txt` · `dotnet restore csharp/ExcelController.sln`
- Test:      `"$LOCALAPPDATA/miniconda3/python.exe" -m pytest python/tests -q` · `dotnet test csharp/ExcelController.sln`
- Lint:      chưa có
- Typecheck: chưa có (C#: trình biên dịch khi `dotnet build`)
- Build:     `.\build_csharp.ps1` (PyInstaller cho backend + `dotnet publish` cho UI, ra `dist/ExcelController/`)

