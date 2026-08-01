## Context

Ràng buộc cứng do khảo sát code hiện tại đặt ra:

- **COM không qua được ranh giới tiến trình.** `ExcelCOMManager` giữ `excel_app` / `workbook` / `worksheet` sống xuyên suốt phiên. Các manager nhận chúng làm tham số — `SizeQuantityDisplayManager.write_quantities_to_excel(excel_app, worksheet, ...)`, `POUpdateManager.update_po_bulk(worksheet, ...)`, `BoxListExportManager.paste_and_format_to_excel(workbook, worksheet, ...)`. Đây là lý do quyết định đầu tiên phải là kiến trúc tiến trình chứ không phải kiểu binding.
- **Excel COM đòi STA.** Mọi thứ chạm workbook phải ở trên một luồng có `CoInitialize`.
- **`excel_automation/` phải đứng yên.** Người dùng đã nêu rõ logic Python không đổi.
- **Có sẵn ba nhịp đồng hồ.** Auto-save 10 giây, auto-refresh size 3 giây, auto-refresh sheet 3 giây (có bộ đếm tick). Chúng sinh ra lưu lượng RPC nền và phải nhường đường cho thao tác người dùng.
- **Có sẵn kiểu chạy nhiều bước.** `run_export_steps(start_from)`, `run_write_steps(start_from)`, `_copy_sheet_continue` / `_copy_sheet_retry`. Đây là thao tác dài đã sẵn hình dạng nối lại được, và giao thức phải giữ được hình dạng đó.

## Goals / Non-Goals

**Goals:**
- Mỗi tab UI đúng một file, không designer sinh code, để sửa một chức năng là mở một file.
- Toàn bộ logic nghiệp vụ nằm phía Python, kể cả phần đang mắc kẹt trong `ui/`.
- `excel_automation/` không đổi một dòng.
- Bản tkinter vẫn chạy được suốt quá trình chuyển.

**Non-Goals:**
- `excel_viewer.py` và `main.py` — không đụng.
- Đổi hành vi, đổi chữ trong thông điệp, hay thêm chức năng. Đây là chuyển tầng UI, không phải làm mới sản phẩm.
- Chạy nhiều workbook cùng lúc.
- Hỗ trợ hệ điều hành khác Windows.

## Decisions

### Sidecar Python + JSON-RPC trên stdio

**Chọn cái này** thay vì pythonnet (nhúng Python trong tiến trình C#) hay HTTP cục bộ.

pythonnet bị loại vì GIL và STA của Excel COM cùng tồn tại trong một tiến trình là chỗ rất dễ sinh deadlock, và một lỗi Python sẽ kéo sập luôn UI. HTTP cục bộ bị loại vì phải chọn cổng, phải nghĩ tới xung đột cổng và tường lửa — đúng loại rắc rối vừa xảy ra với context-engine của chính máy này. Stdio không cần cổng, không cần quyền, và tự chết theo tiến trình cha.

Đánh đổi: phải tự viết khung `Content-Length` và tự chuyển hướng stdout của Python. Đó là công việc đã biết, làm một lần.

### Facade là lớp mới, không phải `excel_automation/` sửa đổi

`backend/excel_session.py` sở hữu `ExcelCOMManager` và là chỗ duy nhất chạm state COM. Nó dịch giữa lệnh JSON phẳng và các manager nhận COM object.

Phương án khác — sửa chữ ký manager để nhận tên sheet thay vì COM object — sẽ sạch hơn về lâu dài nhưng vi phạm ràng buộc "Python không đổi" và làm hỏng 17 file test đang chạy.

### Ba thứ trong header, không phải tab

Chọn file, chọn sheet và bảng Mã Hàng / PO / Màu là tiền đề của cả năm tab. Nhét chúng vào một tab "File" nghĩa là người dùng phải rời tab đang làm để đổi sheet rồi quay lại — đúng thao tác họ làm nhiều nhất. Nên chúng neo trên đỉnh và luôn hiện.

Đây cũng là chỗ bản kế hoạch này lệch khỏi layout tkinter cũ nhiều nhất, và là lệch có chủ ý.

### Layout viết tay, không dùng designer

WinForms designer sinh ra `Tab.Designer.cs` cộng `Tab.resx` cho mỗi control. Ba file cho một tab thì phá đúng thứ người dùng yêu cầu. Layout viết trong constructor bằng `TableLayoutPanel` / `FlowLayoutPanel` giữ một tab đúng một file và diff đọc được.

Đánh đổi: dựng layout ban đầu chậm hơn, và không kéo thả được. Đổi lại là file đọc được, review được, và merge được.

### State chia sẻ đọc-một-chiều

`AppState` là nguồn sự thật cho những gì nhiều tab cùng cần: file, danh sách sheet, sheet đang chọn, danh sách size, `size_column_map`, số lượng hiện có, kết quả phân thùng. Tab đọc nó và phát sự kiện lên shell; tab không viết thẳng vào state của tab khác.

Bản tkinter hiện gom 37 thuộc tính vào một `__init__`, ai cũng sửa được. Đó chính là thứ khiến file 2317 dòng khó lần.

### Một cổng bận, timer nhường thao tác người dùng

Một cờ bận duy nhất ở shell. Khi bận, timer bỏ qua lần chạm chứ không xếp hàng. Không có cái này, một lần xuất thùng 8 giây sẽ tích lại vài lần poll 3 giây rồi bắn hết cùng lúc khi xong.

### Tiến độ báo bằng notification, lỗi mang chỉ số bước

Notification `progress` mang `token` khớp `id` yêu cầu. Lỗi mang chỉ số bước đã hỏng. Điều này giữ nguyên khả năng thử lại từ giữa mà `run_export_steps(start_from)` và `_copy_sheet_retry` đang có — mất nó là bắt người dùng chạy lại từ đầu một thao tác đã đi được nửa đường trên workbook thật.

### Thứ tự chuyển: cầu trước, tab mỏng nhất trước

Xây cầu RPC và facade trước, rồi làm tab Xuất Thùng đầu tiên. Nó là tab mỏng nhất về UI nhưng lại dùng đủ cả ba thứ khó — thao tác nhiều bước, tiến độ, và thử lại từ giữa. Nếu kiến trúc sai, nó lộ ra ở tab đầu chứ không phải tab cuối.

Tab Số Lượng làm sau cùng: nó nặng nhất, giữ nhiều state nhất, và là nơi phần lớn logic nghiệp vụ đang mắc kẹt.

### `ui/` chỉ bỏ khi bản C# đã dùng thật

Bản tkinter vẫn dựng và chạy được suốt quá trình. `ui/excel_viewer_window.py` vẫn sẽ nằm lại vì `excel_viewer.py` cần nó.

## Risks / Trade-offs

**Sidecar chết giữa thao tác Excel.** Chuyện xấu nhất: workbook thật ở trạng thái nửa vời với `ScreenUpdating = False`. Đã có sẵn khuôn `restore_screen_updating()` trong `_export_box_list` — facade phải bọc mọi thao tác dài bằng `try/finally` tương đương, và C# phải hiện lỗi rõ ràng chứ không âm thầm khởi động lại.

**Logic nghiệp vụ chuyển sai chỗ.** `_write_quantities_to_excel` dài 158 dòng với nhiều nhánh và ba loại thông điệp tiếng Việt riêng. Chuyển nó xuống backend là chỗ dễ sai nhất trong cả kế hoạch. Giảm rủi ro bằng cách viết test Python cho `quantity_service` **trước khi** làm tab Số Lượng, chốt hành vi bằng test rồi mới đụng UI.

**Không còn lưới an toàn nào cho tầng UI.** Hai file test tkinter hiện có sẽ không phủ được C#. Thay đổi này không dựng hạ tầng test UI cho .NET; nó bù lại bằng cách đẩy logic xuống Python để phần Python test được, còn C# mỏng đi thì kiểm bằng tay.

**Chi phí RPC của việc poll.** Hai đồng hồ 3 giây nghĩa là ~40 lượt gọi mỗi phút lúc nhàn rỗi. Stdio đủ nhanh cho mức đó, nhưng nếu đo thấy lệch thì phương án là gộp `session.poll` thành một lệnh trả cả size lẫn sheet, thay vì hai lệnh.

**Ước lượng phình.** ~4000 dòng C# viết tay là con số suy ra từ 5836 dòng Python UI, chứ không phải đo. Layout viết tay có xu hướng tốn dòng hơn tkinter `pack`. Nhóm task 6 (dialog, 14 cái) là chỗ dễ vỡ ước lượng nhất.
