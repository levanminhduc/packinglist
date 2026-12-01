# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Excel Automation for textile/garment packing lists. Windows-only Python app using tkinter GUI and COM automation to control live Microsoft Excel instances. Domain: apparel export — PO numbers, size ranges (numeric 044–060 or letter XS–XXXL), color codes, carton allocation.

Three entry points:
- `excel_realtime_controller.py` — Main GUI app (tkinter + COM)
- `excel_viewer.py` — Read-only Excel viewer with validation
- `main.py` — CLI interactive menu for batch scripts

## Commands

```bash
# Setup
python -m venv venv && venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env

# Run apps
python excel_realtime_controller.py   # Main GUI (tkinter, dang duoc thay the)
python excel_viewer.py                # Viewer
python main.py                        # CLI menu

# Run the C# app (dev)
dotnet run --project ExcelController.UI    # tu spawn sidecar bang `python -m backend`

# Run the sidecar alone (debug giao thuc RPC)
python -m backend                     # doc JSON-RPC tren stdin, log ra stderr

# Tests
pytest tests/                              # All Python tests
pytest tests/ --cov=excel_automation       # With coverage
pytest tests/test_reader.py -v             # Single test file
dotnet test ExcelController.sln            # All C# tests

# Build to .exe
pyinstaller excel_realtime_controller.spec --clean --noconfirm
# Output: dist/ExcelRealtimeController/ExcelRealtimeController.exe

# Build the C# app + backend together
.\build_csharp.ps1
# Output: dist/ExcelController/ExcelRealtimeController.exe
#         dist/ExcelController/backend/excel_backend.exe
```

`EXCELCTL_PYTHON` tro toi interpreter dung cho sidecar khi chay o che do dev.
Mac dinh: `%LOCALAPPDATA%\miniconda3\python.exe`, neu khong co thi dung `python` tren PATH.

## Architecture

```
excel_automation/   # Core business logic — NO tkinter/UI imports
backend/            # Sidecar JSON-RPC: rpc_server, excel_session, *_service — NO tkinter/UI imports
ExcelController.Ipc/    # C# transport: framing, RpcClient, PythonSidecar, BackendLocator
ExcelController.UI/     # C# WinForms: MainForm, Tabs/ (mot tab = mot file), Dialogs/
ui/                 # All tkinter GUI code (legacy, dang duoc thay the)
config/             # Settings from .env via python-dotenv
scripts/            # Standalone automation scripts
tests/              # pytest + unittest
data/
  template_configs/ # JSON configs (size_filter, dialog, box_list)
  validation_rules/ # JSON validation rule definitions
  templates/        # Excel template files
```

**Business logic and UI are strictly separated.** `excel_automation/` contains zero GUI imports; `ui/` handles all tkinter code.

### Key Patterns

- **Manager pattern**: Each domain concern has a dedicated manager class (`ExcelCOMManager`, `SizeFilterManager`, `POUpdateManager`, `ColorCodeUpdateManager`, `SizeQuantityDisplayManager`, `BoxListExportManager`)
- **JSON config persistence**: Each manager has its own config class with `DEFAULT_CONFIG`, `_load_config()`, `_save_config()`, `_merge_with_defaults()`. Configs live in `data/template_configs/`
- **Dual-mode paths**: `excel_automation/path_helper.py` detects `sys.frozen` — script mode uses project root, `.exe` mode uses `%APPDATA%/ExcelRealtimeController` for user data
- **COM automation**: `excel_com_manager.py` uses `win32com.client` to control a live Excel instance. Bulk operations wrap with `ScreenUpdating = False/True` for performance
- **Size normalization**: `utils.normalize_size_value()` handles COM float returns (38.0 -> "038"), rounds half-sizes, preserves letter sizes

### Key Constants

- Data rows start at row 19 (rows 1–18 are header/info in packing list template)
- Default size column: F, default row range: 19–59 (configurable via `size_filter_config.json`)
- Auto-save delay: 10 seconds (`AUTO_SAVE_DELAY_MS = 10000`)
- Auto-refresh polling: 3 seconds

### Main UI Module

`ui/excel_realtime_controller.py` (~63KB) contains the primary `ExcelRealtimeController` class with all main window logic: file open, sheet selection, size scanning, checkbox controls, PO/color/quantity dialogs, auto-save, auto-refresh.

## Agent & Subagent Rules

- **Codebase discovery**: Khi cần tìm hiểu codebase (tìm file, hiểu kiến trúc, tìm symbol, class, function), luôn ưu tiên dùng `mcp__auggie__codebase-retrieval` (Context Engine) thay vì đọc từng file thủ công. Áp dụng cho cả main agent và tất cả subagent (superpowers, Plan, Explore, general-purpose).

## Conventions

- **Language**: Always reply in Vietnamese. All user-facing text and error messages are in Vietnamese
- **No code comments**: Do not add comments in code
- **No markdown documentation**: Do not create markdown documentation files
- **Type hints**: Used throughout all modules
- **Logging**: Every module uses `logging.getLogger(__name__)`; logs go to `logs/` directory
- **Error handling**: Public methods use try/except with `logger.error()` and re-raise as `RuntimeError` with Vietnamese messages
- **Callback pattern**: UI dialogs accept `on_save_callback: Callable` parameters

## Dependencies

Key libraries: `pandas`, `openpyxl`, `xlsxwriter`, `pywin32` (COM), `pdfplumber`, `pytesseract`, `Pillow`. Full list in `requirements.txt`.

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

## Project commands  <!-- ĐIỀN cho từng repo; /brain-init sẽ đề xuất -->
- Install:   <pnpm i | go mod download | composer install>
- Test:      <pnpm test | go test ./... | vendor/bin/phpunit | ctest --test-dir build>
- Lint:      <pnpm lint | golangci-lint run | vendor/bin/phpstan>
- Typecheck: <pnpm tsc --noEmit | vue-tsc --noEmit>
- Build:     <pnpm build | go build ./... | cmake --build build>

## Conventions  <!-- ĐIỀN: quy ước đặt tên, xử lý lỗi, cấu trúc thư mục, style test -->
