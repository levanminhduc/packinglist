## Purpose

Đóng gói backend Python thành thứ mà bản build C# tìm thấy và chạy được, ở cả chế độ dev lẫn bản `.exe` giao cho người dùng.

## ADDED Requirements

### Requirement: Backend đóng gói riêng, không kèm tkinter

`excel_backend.spec` sinh ra backend đứng độc lập. `tkinter` và `ui.*` không nằm trong hiddenimports cũng không nằm trong datas.

#### Scenario: Kiểm tra bản build
- **WHEN** dựng backend bằng `excel_backend.spec`
- **THEN** thư mục kết quả không chứa `tcl/`, `tk/`, hay `_tkinter.pyd`

### Requirement: Đường dẫn backend giải được ở cả hai chế độ

C# tìm ra backend mà không cần cấu hình tay, dù đang chạy từ Visual Studio hay từ bản đã đóng gói.

#### Scenario: Chạy chế độ dev
- **WHEN** app C# chạy từ thư mục build dev
- **THEN** nó chạy `python backend/rpc_server.py` bằng interpreter chỉ định trong biến môi trường hoặc file cấu hình cạnh bản build

#### Scenario: Chạy bản đóng gói
- **WHEN** app C# chạy từ thư mục đã cài
- **THEN** nó chạy `backend/excel_backend.exe` nằm cạnh nó, không cần Python trên máy người dùng

#### Scenario: Không tìm thấy backend
- **WHEN** thiếu backend ở cả hai chỗ
- **THEN** app hiện lỗi tiếng Việt nói rõ đã tìm ở đường dẫn nào, rồi thoát sạch thay vì crash

### Requirement: Dữ liệu người dùng dùng chung chỗ với bản tkinter

Backend giữ nguyên logic `path_helper.py`: chế độ script dùng thư mục gốc project, chế độ `.exe` dùng `%APPDATA%/ExcelRealtimeController`.

#### Scenario: Người dùng đã có config từ bản tkinter
- **WHEN** người từng chạy bản tkinter mở bản C#
- **THEN** cấu hình lọc size, cấu hình dialog và cấu hình xuất box list của họ vẫn còn, đọc từ đúng chỗ cũ

### Requirement: Hai bản chạy song song được trong lúc chuyển đổi

Bản tkinter và bản C# cùng cài được và cùng dùng được cho tới khi việc chuyển hoàn tất.

#### Scenario: Chạy cả hai trên cùng một máy
- **WHEN** người dùng cài bản C# trong lúc bản tkinter vẫn còn đó
- **THEN** cả hai chạy được — không cùng lúc, vì chỉ một tiến trình được điều khiển một Excel instance — và dùng chung file config mà không làm hỏng của nhau
