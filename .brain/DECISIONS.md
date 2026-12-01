# Decisions — vì sao hệ thống như hiện tại
<!-- ADR rút gọn.
     GHI khi: chọn thư viện, kiến trúc hoặc pattern; có đánh đổi chủ ý; đặt quy ước mới; hoặc bác bỏ một hướng mà sau này dễ có người đề xuất lại.
     KHÔNG ghi: chi tiết triển khai, thứ đọc code là thấy.
     Trước khi thiết kế: grep file này theo module. Muốn làm trái một quyết định Active thì nêu rõ và hỏi người dùng.
     Đổi quyết định: thêm mục mới, sửa mục cũ thành "Status: Superseded by D-NNN". Không xoá.
     Ví dụ:
     ### D-001 Dùng cursor pagination cho mọi API danh sách
     Date: 2026-11-14 · Status: Active · Scope: api · From: F-012
     Why: offset chậm trên bảng orders hơn 5 triệu dòng.
     Rejected: offset/limit (chậm); keyset tự viết cho từng endpoint (không nhất quán).
-->

### D-001 Tách nghiệp vụ khỏi UI: `python/excel_automation/` và `python/backend/` không import tkinter/UI
Date: 2026-12-01 (ghi lại) · Status: Active · Scope: toàn repo · From: CLAUDE.md "Architecture"
Why: ghi trong CLAUDE.md ("Business logic and UI are strictly separated"); có test canh ở python/tests/test_shared_config.py và python/tests/test_backend_packaging.py.
Rejected: ? (không có tài liệu)

### D-002 UI chính là C# WinForms, nói chuyện với sidecar Python qua JSON-RPC trên stdin/stdout
Date: 2026-12-01 (ghi lại) · Status: Active · Scope: ui-csharp, ipc-csharp, rpc-server · From: F-010, CLAUDE.md
Why: CLAUDE.md ghi tkinter "đang được thay thế"; lý do gốc chưa có tài liệu — cần người dùng bổ sung.
Rejected: ?

### D-003 Trích text PDF qua adapter liteparse
Date: 2026-05-28 · Status: Active · Scope: pdf · From: docs/superpowers/specs/2026-05-28-liteparse-pdf-adapter-design.md
Why: xem spec (brain-init chưa đọc nội dung).
Rejected: xem spec.

### D-004 Repo chia hai nửa `csharp/` và `python/`; `data/`, `logs/`, script build ở gốc
Date: 2026-12-01 · Status: Active · Scope: toàn repo, build · From: F-012
Why: cả hai nửa và bản đóng gói cùng tham chiếu `data/` và `logs/`; config của dev không phải di chuyển. Sidecar dev chạy với thư mục làm việc `python/`.
Rejected: `python/data` (đổi vị trí config đang dùng); giữ mọi thứ phẳng ở gốc (không biết cái gì thuộc nửa nào).

### D-005 `ExcelSession` ghép từ mixin theo nhóm lệnh, tên method giữ nguyên
Date: 2026-12-01 · Status: Active · Scope: excel-session, command-registry · From: F-012
Why: `COMMANDS` và test của session không phải đổi; mỗi nhóm lệnh một file dưới 160 dòng.
Rejected: handler rời nhận `session` làm tham số — sạch hơn nhưng phải sửa registry và test, không còn là tái cấu trúc không đổi hành vi.

### D-006 Code cũ (viewer tkinter, khung Excel/pandas chung, CLI, scripts) bị xóa hẳn, không gom vào `legacy/`
Date: 2026-12-01 · Status: Active · Scope: toàn repo · From: F-012 (người dùng quyết)
Why: không ai chạy; còn trong git history nếu cần. F-011 vì thế chuyển SUPERSEDED.
Rejected: thư mục `legacy/` (vẫn phải nuôi import, spec, requirements).

### D-007 Kết quả Nhập PO / Xuất danh sách thùng hiện ngay trong `StepProgressDialog`
Date: 2026-12-01 · Status: Active · Scope: ui-csharp (ActionsSection, StepProgressDialog) · From: F-013
Why: trước đây dialog tiến trình đóng rồi bật thêm MessageBox "Thành Công" — hai cửa sổ cho một việc; dòng thiếu thùng cần nằm cạnh các bước vừa chạy.
Rejected: MessageBox sau khi đóng dialog (thừa một lần bấm); chỉ ghi status bar (cảnh báo thiếu thùng dễ bị bỏ sót).

### D-008 Quy tắc phản hồi UI: thành công ghi thanh trạng thái, hộp thoại chỉ cho quyết định, cảnh báo và lỗi
Date: 2026-12-01 · Status: Active · Scope: ui-csharp · From: F-013
Why: người dùng làm lặp nhiều lần mỗi ngày; modal báo thành công chỉ làm chậm. Mọi hộp thoại đi qua `UiMessage` (4 tiêu đề: Thông báo, Cảnh báo, Lỗi, Xác nhận), mọi nút qua `UiControls`, mọi màu qua `UiTheme`, mọi dialog kế thừa `DialogBase` — `UiConsistencyTests` và các lệnh rg trong spec F-013 canh việc này.
Rejected: toast tự tắt (WinForms không có sẵn, thêm phụ thuộc); giữ MessageBox thành công cho việc "quan trọng" (không có ranh giới rõ).

### D-009 Một `BusyGate` cho cả app; việc nền dùng `TryEnterQuiet` và tự hẹn lại khi bận
Date: 2026-12-01 · Status: Active · Scope: ui-csharp (SizeListSection, MainForm, BusyGate) · From: F-013
Why: COM chỉ chạy một lệnh một lúc nên một gate là đủ; việc nền (poll 3s, tóm tắt thùng 300 ms, lưu tự động 10s) không được làm nháy form nên không announce, và không được mất lượt nên hẹn lại (tóm tắt: khởi động lại timer; lưu: 1 giây). Vì có hẹn lại, số chưa lưu phải bị bỏ ngay khi ngữ cảnh đổi (mở file, đổi sheet, bắt đầu nhập PDF, đóng file) chứ không chờ tải lại xong; không so theo tên sheet vì đổi tên sheet không đổi ngữ cảnh.
Rejected: gate riêng cho việc nền (hai lệnh COM chen nhau); hàng đợi lệnh (phức tạp hơn nhu cầu); bỏ lượt khi bận như trước (mất lần lưu — BACKLOG audit).

Các spec thiết kế cũ khác nằm ở `docs/superpowers/specs/` (13 file, 2026-03-28 → 2026-07-28); chưa được đọc để rút quyết định.
