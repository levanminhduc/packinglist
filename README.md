# Excel Realtime Controller

Ứng dụng desktop Windows hỗ trợ làm packing list hàng may mặc xuất khẩu trên một file Excel đang mở: quét size, nhập số lượng, chia thùng, xuất box list, nhập PO từ PDF.

Gồm hai tiến trình:

- `csharp/` — giao diện WinForms `ExcelRealtimeController.exe` (.NET 8), là thứ duy nhất người dùng chạy.
- `python/` — sidecar `python -m backend` (đóng gói thành `backend/excel_backend.exe`), do giao diện tự khởi động, điều khiển Excel qua COM.

Hai bên nói chuyện bằng JSON-RPC 2.0 qua stdin/stdout. Giao diện không chạm vào Excel.

## Tính năng

- Mở file Excel, chọn, sao chép và đổi tên sheet.
- Quét size theo cột và khoảng dòng cấu hình được; phát hiện và xóa dòng size trùng.
- Nhập số lượng theo size, tự lưu vào sheet, tự chia thùng nguyên và thùng ghép.
- Xuất box list ra sheet mới.
- Đọc PO từ file PDF và ghi vào packing list.

## Yêu cầu

- Windows có cài Microsoft Excel.
- .NET 8 SDK.
- Python với các gói trong `python/requirements.txt`. Repo không dùng venv.
- Tùy chọn, cho PDF dạng scan: Tesseract OCR và Poppler.

## Cài đặt

```powershell
pip install -r python/requirements.txt
dotnet restore csharp/ExcelController.sln
copy .env.example .env
```

File `.env` không bắt buộc; nó chỉ chứa cấu hình đọc PDF (xem `.env.example`).

Giao diện tìm interpreter cho sidecar theo thứ tự: biến môi trường `EXCELCTL_PYTHON`, rồi `%LOCALAPPDATA%\miniconda3\python.exe`, rồi `python` trên PATH.

## Chạy

```powershell
dotnet run --project csharp/ExcelController.UI
```

Chạy riêng sidecar để gỡ lỗi giao thức (JSON-RPC trên stdin, log ra stderr):

```powershell
cd python
python -m backend
```

## Test

```powershell
python -m pytest python/tests
python -m pytest python/tests/test_size_service.py -v
dotnet test csharp/ExcelController.sln
```

`python/tests/test_live_excel_e2e.py` cần Excel thật; đặt `EXCELCTL_SKIP_LIVE=1` để bỏ qua. Một số test C# khởi động sidecar Python thật nên cần interpreter đã cài đủ gói.

## Đóng gói

```powershell
.\build_csharp.ps1
```

Kết quả nằm ở `dist/ExcelController/`: `ExcelRealtimeController.exe` và `backend/excel_backend.exe`, chạy được trên máy không cài Python hay .NET.

- `-SkipBackend`: dùng lại backend đã đóng gói ở `dist/excel_backend`.
- `-FrameworkDependent`: không kèm runtime .NET.

## Cấu trúc

```
csharp/
  ExcelController.Ipc/     Kết nối sidecar: framing, RpcClient, PythonSidecar
  ExcelController.UI/      WinForms: MainForm, Sections/, Dialogs/, Dto/
  ExcelController.*.Tests/ xUnit
python/
  backend/                 Sidecar JSON-RPC: rpc_server, command_registry, session/
  excel_automation/        Nghiệp vụ trên COM: sizes, quantity, box, pdf, po_color, config
  tests/                   pytest
  excel_backend.spec       PyInstaller
data/template_configs/     Cấu hình JSON (lọc size, dialog, box list)
logs/                      Log của sidecar (rpc_server.log)
build_csharp.ps1
```

## Dữ liệu và log

- Chạy từ mã nguồn: cấu hình ở `data/template_configs/`, log ở `logs/`.
- Bản đóng gói: cấu hình của người dùng ở `%APPDATA%\ExcelRealtimeController`, log ở thư mục `logs` cạnh `excel_backend.exe`.
