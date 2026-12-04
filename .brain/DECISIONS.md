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

### D-010 Ô số lượng để trống trên UI = xóa ô đó trong Excel
Date: 2026-12-02 · Status: Active · Scope: quantity-service, quantity-writer, ui-csharp (SizeListSection) · From: F-014
Why: UI là nơi người dùng nhập; số còn sót trong Excel sau khi xóa trên UI là sai số âm thầm. Chỉ áp dụng cho size đã tick; chữ không phải số thì để nguyên ô.
Rejected: giữ nguyên ô (lỗi cũ); hỏi xác nhận mỗi lần xóa (trái D-008).

### D-011 Không tìm thấy cột "Tot QTY" thì không xóa gì và báo cảnh báo, không đoán cột
Date: 2026-12-02 · Status: Active · Scope: com-manager, excel-session (prepare_copied_sheet) · From: F-014
Why: xóa mù tới cột 51 có thể phá công thức; `clear_quantity_columns` trả 0 và lệnh trả `warning` để UI hiện qua `UiMessage.Warn`.
Rejected: giữ mặc định cột 51.

### D-012 App không bao giờ `Close` / `Quit` thứ nó không tạo trong luồng mở file
Date: 2026-12-02 · Status: Active · Scope: com-manager · From: F-014
Why: app bám vào Excel đang chạy của người dùng (KNOWLEDGE [run]); file đang mở thì dùng lại workbook đó, mở lỗi chỉ bỏ tham chiếu.
Rejected: đóng file cũ có lưu (người dùng không yêu cầu lưu); `Quit()` khi lỗi (đóng luôn file khác của người dùng).

### D-013 Phạm vi dòng dữ liệu tính theo cột size, không theo cột A
Date: 2026-12-02 · Status: Active · Scope: com-manager, po-color, quantity-writer, duplicates · From: F-014
Why: mỗi dòng dữ liệu là một size; cột A (PO) có thể trống trên sheet mới. Dòng "TOT QTY" có nhãn ở cột E nên không bị phủ.
Rejected: giữ cột A.

### D-014 Thao tác người dùng nhiều bước chờ gate tối đa 15 s; hết hạn thì nêu rõ bước chưa làm (bổ sung D-009)
Date: 2026-12-02 · Status: Active · Scope: ui-csharp (BusyGate, SectionBase, SheetSection, MainForm) · From: F-014
Why: bỏ lượt im lặng khi poll đang giữ gate làm copy sheet thiếu bước xóa số và thoát app mất số vừa gõ. Việc nền vẫn theo D-009. Một bước lỗi không được kéo theo bỏ bước sau (đổi tên lỗi vẫn xóa số); lưu trước khi thoát lỗi thì hỏi "Vẫn đóng ứng dụng?" và cho hủy.
Rejected: hàng đợi lệnh (phức tạp hơn nhu cầu); chờ vô hạn (treo UI khi Excel bận).

### D-015 Lệnh RPC không có UI gọi thì xóa, không giữ "phòng khi cần"
Date: 2026-12-02 · Status: Active · Scope: command-registry, excel-session, quantity-service · From: F-014
Why: 21 lệnh chết kéo theo ~40% `quantity_service` và cả nhánh đọc số hiện tại; code còn trong git. `BackendContractTests` giờ so đúng tập lệnh UI gọi với `COMMANDS` (trừ `session.close`, `session.detach`).
Rejected: giữ và đánh dấu deprecated.

Các spec thiết kế cũ khác nằm ở `docs/superpowers/specs/` (13 file, 2026-03-28 → 2026-07-28); chưa được đọc để rút quyết định.

### D-016 Màn hình chính chỉ có một kiểu nút
Date: 2026-12-02 · Status: Active · Scope: ui-csharp (UiControls, UiTheme, ActionsSection) · From: F-016 (người dùng quyết)
Why: người dùng muốn "Nhập PO từ PDF" / "Xuất danh sách thùng" giống mọi nút khác; `UiConsistencyTests` giờ đòi mọi Button trên MainForm cùng chiều cao, FlatStyle, nền hệ thống, không đậm.
Rejected: giữ nút chính xanh cao 40 px; dời hai nút lên thanh của khung size (người dùng chọn giữ chỗ).

### D-017 Lưới size và "Thông tin đóng thùng" chia bằng SplitContainer, nhớ chiều cao khung dưới theo px logic
Date: 2026-12-02 · Status: Active · Scope: ui-csharp (MainForm, UiSettings, SizeListSection) · From: F-016 (người dùng quyết)
Why: hàng cố định 170 px làm lưới size bị ép còn 0 px ở cửa sổ ≤ 720 px cao. Khung dưới cố định khi đổi cửa sổ (`FixedPanel = Panel2`), chỉ nhớ khi chính người dùng kéo (cờ `SplitterMoving`); số cột lưới = bề rộng / ô 140 px logic.
Rejected: tỉ lệ % cố định; đặt khung thùng cạnh lưới khi cửa sổ rộng (phức tạp hơn nhu cầu).

### D-018 Trình tự nhập nhiều PDF nằm trọn ở backend trong một lệnh RPC (`pdf.import_batch`)
Date: 2026-12-03 · Status: Active · Scope: pdf-batch, excel-session, ui-csharp (ActionsSection) · From: F-017
Why: UI không chứa nghiệp vụ; một lệnh giữ gate suốt lô (poll không chen giữa các bước) và test được bằng fake COM.
Rejected: UI gọi lần lượt 6 lệnh có sẵn cho từng PDF (luật đặt tên và bỏ qua khi lỗi rơi vào C#).

### D-019 Nhập nhiều PDF là nút riêng; mỗi PDF một sheet sao chép từ sheet đang chọn, tên = số PO
Date: 2026-12-03 · Status: Active · Scope: ui-csharp (ActionsSection), pdf-batch · From: F-017 (người dùng quyết)
Why: nút "Nhập PO từ PDF" ghi vào sheet đang chọn; bật chọn nhiều file trên cùng nút sẽ khiến một nút có hai nghĩa. Tên sheet = `po_number` đã bỏ số 0 đầu, trùng (không phân biệt hoa thường) thì thêm `(2)`, `(3)`. Sheet nguồn có size trùng thì từ chối cả lô, không hỏi giữa chừng.
Rejected: Multiselect trên nút cũ; hỏi xác nhận từng PDF.

### D-020 PDF lỗi trong lô: bỏ qua, chạy tiếp, giữ sheet đã tạo; mọi lỗi và cảnh báo nêu trong `message` tổng kết
Date: 2026-12-03 · Status: Active · Scope: pdf-batch, StepProgressDialog · From: F-017 (người dùng quyết; verifier vòng 1)
Why: xóa sheet trong Excel không hoàn tác được nên app không tự xóa sheet dở. Không có bước xác nhận từng PDF, nên cảnh báo (lệch tổng, thiếu thùng, không thấy "Tot QTY", tên `(2)`) phải hiện trong hộp tiến trình (D-007) qua `message`.
Rejected: tự xóa sheet dở; dừng cả lô ở PDF lỗi đầu tiên.

### D-021 Nhớ sheet nguồn theo đường dẫn file trong `dialog_config.json` ở backend
Date: 2026-12-03 · Status: Active · Scope: configs (DialogConfigManager), excel-session (workbook) · From: F-017
Why: mở file và copy sheet đều do backend làm; khóa = `normcase(abspath(path))`; ghi nhớ lỗi không làm hỏng thao tác; sheet đã nhớ không còn / ẩn thì mở như cũ.
Rejected: lưu ở `UiSettings` phía C# (thêm một vòng RPC).

### D-022 Nhập một PDF lệch mã hàng với file Excel đang mở thì chặn hẳn, không có nút bỏ qua
Date: 2026-12-04 · Status: Active · Scope: pdf (pdf.parse), pdf-style-check, ui-csharp (ActionsSection) · From: F-018 (người dùng quyết)
Why: tránh ghi PO của mã khác vào file đang mở. Mã PDF = 4 số đầu Article No.; mã file = dãy chữ số đầu trong tên file (để `6012 (1).xlsx` vẫn khớp); thiếu một trong hai thì không chặn. Lỗi `STYLE_MISMATCH` ném ngay ở `pdf.parse` nên UI không cần nhánh mới.
Rejected: cảnh báo trong hộp xác nhận rồi vẫn cho nhập; so nguyên tên file; so cột D (Style).

### D-023 Nhập nhiều PDF: đọc trước cả lô (`pdf.check_batch`) và hỏi một lần; backend mặc định bỏ PDF lệch mã
Date: 2026-12-04 · Status: Active · Scope: pdf-batch, pdf-style-check, ui-csharp (ActionsSection, UiMessage) · From: F-018 (người dùng quyết)
Why: không tạo sheet sai rồi bắt xóa tay (D-020 không tự xóa sheet). Hộp 3 nút Bỏ file lệch mã / Vẫn nhập hết / Hủy; `import_batch` tự so lại từng PDF với `style_mismatch` = skip (mặc định) hoặc import, nên vẫn an toàn khi file đổi giữa lúc kiểm và lúc nhập.
Rejected: tự bỏ không hỏi; vẫn nhập rồi chỉ cảnh báo trong tổng kết; hỏi từng PDF (D-019).
