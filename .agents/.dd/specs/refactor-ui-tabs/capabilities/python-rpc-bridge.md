## Purpose

Vận chuyển giữa UI C# và tiến trình Python giữ Excel COM: khung message, tuần tự hóa yêu cầu trên đúng một luồng STA, báo tiến độ cho thao tác dài, hủy, và xử lý khi sidecar chết.

## ADDED Requirements

### Requirement: Khung message JSON-RPC 2.0 trên stdio

Sidecar đọc yêu cầu từ stdin và ghi phản hồi ra stdout theo JSON-RPC 2.0, mỗi message có header `Content-Length: <n>\r\n\r\n` đứng trước phần thân UTF-8. stderr dành riêng cho log và không bao giờ được parse như giao thức.

#### Scenario: Gọi lệnh hợp lệ
- **WHEN** C# gửi `{"jsonrpc":"2.0","id":7,"method":"session.get_sheet_names","params":{}}` với header độ dài đúng
- **THEN** sidecar trả về đúng một message có `"id":7` và trường `result` là mảng chuỗi

#### Scenario: Phần thân không parse được
- **WHEN** phần thân nhận được không phải JSON hợp lệ
- **THEN** sidecar trả lỗi `-32700` với `id` là `null` và tiếp tục chạy thay vì thoát

#### Scenario: Python ghi ra stdout ngoài giao thức
- **WHEN** một module `excel_automation` gọi `print()` trong lúc xử lý yêu cầu
- **THEN** ký tự đó không lọt vào stdout — sidecar chuyển hướng `sys.stdout` sang stderr ngay khi khởi động và giữ handle gốc riêng cho việc ghi giao thức

### Requirement: Mọi lệnh chạm COM đều thực thi trên một luồng STA duy nhất

Excel COM yêu cầu apartment single-threaded. Sidecar khởi tạo `pythoncom.CoInitialize()` trên đúng một luồng worker và mọi lệnh chạm workbook đều xếp hàng vào luồng đó, theo đúng thứ tự nhận được.

#### Scenario: Hai lệnh đến trong lúc lệnh trước chưa xong
- **WHEN** C# gửi `session.scan_sizes` rồi gửi `session.hide_rows` trước khi lệnh đầu trả về
- **THEN** cả hai chạy tuần tự trên luồng COM và phản hồi mang đúng `id` của yêu cầu tương ứng

#### Scenario: Lệnh không chạm COM đến trong lúc thao tác dài đang chạy
- **WHEN** UI hỏi `sidecar.ping` trong lúc `box.export` đang chạy
- **THEN** `sidecar.ping` trả lời ngay trên luồng đọc mà không phải chờ `box.export` xong

### Requirement: Thao tác dài báo tiến độ bằng notification

Lệnh nhiều bước (xuất danh sách thùng, ghi số lượng, nhập PDF) gửi notification `progress` không có `id` trong lúc chạy, mang `token` khớp với `id` của yêu cầu, chỉ số bước, tổng số bước và nhãn tiếng Việt.

#### Scenario: Xuất danh sách thùng đang chạy
- **WHEN** `box.export` (id 12) đi tới bước 3 trên 6
- **THEN** sidecar gửi `{"jsonrpc":"2.0","method":"progress","params":{"token":12,"step":3,"total":6,"label":"..."}}` trước khi gửi kết quả cuối của id 12

#### Scenario: Một bước lỗi giữa chừng
- **WHEN** bước 4 của `box.export` ném lỗi
- **THEN** phản hồi lỗi ghi kèm chỉ số bước đã hỏng, để UI chào lại nút thử tiếp từ bước đó thay vì bắt chạy lại từ đầu

### Requirement: Sidecar chết được phát hiện và báo cho người dùng

C# giám sát tiến trình con. Khi tiến trình thoát trong lúc còn yêu cầu chờ, mọi yêu cầu đang treo bị hủy kèm lỗi tiếng Việt và UI chuyển sang trạng thái ngắt kết nối thay vì treo vô hạn.

#### Scenario: Tiến trình Python crash
- **WHEN** tiến trình sidecar thoát trong lúc `session.write_quantities` đang chờ
- **THEN** lời gọi C# ném ra lỗi có thông điệp tiếng Việt, tất cả tab bị vô hiệu hóa, và header hiện trạng thái mất kết nối kèm nút khởi động lại backend

#### Scenario: Sidecar không trả lời trong hạn
- **WHEN** một yêu cầu không có phản hồi cũng không có notification tiến độ nào trong 120 giây
- **THEN** lời gọi kết thúc bằng timeout và UI vẫn thao tác được thay vì đơ

### Requirement: UI không bao giờ chặn luồng giao diện khi chờ RPC

Mọi lời gọi RPC từ C# đều `async`. Handler của control `await` kết quả và cập nhật giao diện trên luồng UI sau đó.

#### Scenario: Người dùng bấm nút chạy thao tác dài
- **WHEN** người dùng bấm "Xuất Danh Sách Thùng" và lệnh mất 8 giây
- **THEN** cửa sổ vẫn vẽ lại, di chuyển được, và dialog tiến độ cập nhật theo từng notification nhận được
