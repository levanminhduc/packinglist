## Purpose

Cửa sổ chính WinForms: thanh header workbook luôn hiện, `TabControl` chứa các tab, state chia sẻ mà mọi tab đọc, và vòng đời app từ lúc khởi động sidecar tới lúc lưu geometry và tắt.

## ADDED Requirements

### Requirement: Header workbook luôn hiện, không nằm trong tab

Chọn file, combobox sheet, Reload, Copy Sheet, cùng ba nhãn Mã Hàng / PO / Màu nằm trong một `WorkbookHeaderControl` neo phía trên `TabControl` và luôn nhìn thấy dù đang ở tab nào.

#### Scenario: Chuyển tab
- **WHEN** người dùng chuyển từ tab Lọc Size sang tab Xuất Thùng
- **THEN** header giữ nguyên vị trí, vẫn hiện đúng file, sheet, Mã Hàng, PO và Màu hiện tại

#### Scenario: Chưa mở file
- **WHEN** app vừa khởi động và chưa có file nào mở
- **THEN** cả năm tab bị vô hiệu hóa, header hiện "Chưa mở file nào", và chỉ nút chọn file là bấm được

### Requirement: State chia sẻ nằm ở một chỗ và tab chỉ đọc

`AppState` giữ file đang mở, danh sách sheet, sheet đang chọn, danh sách size quét được, `size_column_map`, số lượng đang có, và kết quả phân thùng. Tab không giữ bản sao riêng của những thứ này.

#### Scenario: Quét size ở tab Lọc Size
- **WHEN** tab Lọc Size quét xong và cập nhật danh sách size vào `AppState`
- **THEN** tab Số Lượng dựng lại ô nhập theo danh sách mới ngay lần hiển thị kế tiếp mà không cần tự quét lại

#### Scenario: Đổi sheet ở header
- **WHEN** người dùng chọn sheet khác trên header
- **THEN** `AppState` bị xóa các giá trị phụ thuộc sheet và cả năm tab nạp lại từ trạng thái rỗng

### Requirement: Đúng một thao tác Excel chạy tại một thời điểm

Shell giữ một cổng bận. Khi một thao tác đang chạy, các thao tác Excel khác không khởi động được.

#### Scenario: Bấm nút trong lúc thao tác dài đang chạy
- **WHEN** đang xuất danh sách thùng và người dùng bấm "Ghi vào Excel" ở tab khác
- **THEN** nút đó không phản hồi và thanh trạng thái nói rõ thao tác nào đang chạy

#### Scenario: Bộ đếm tự động chạm vào lúc bận
- **WHEN** timer auto-refresh 3 giây hoặc auto-save 10 giây chạm lúc cổng đang bận
- **THEN** lần chạm đó bị bỏ qua và hẹn lại, chứ không xếp hàng chồng lệnh

### Requirement: Vòng đời sidecar gắn với vòng đời cửa sổ

Cửa sổ khởi động sidecar khi mở và tắt sidecar khi đóng, kể cả khi đóng bất thường.

#### Scenario: Đóng cửa sổ bình thường
- **WHEN** người dùng đóng cửa sổ chính
- **THEN** C# gửi lệnh tắt, chờ tối đa 5 giây, rồi kill tiến trình nếu nó chưa thoát

#### Scenario: App C# bị kill
- **WHEN** tiến trình C# bị kết thúc mà không chạy được đường đóng bình thường
- **THEN** sidecar tự thoát khi phát hiện stdin đóng, không để lại tiến trình mồ côi

### Requirement: Geometry cửa sổ và tab đang chọn được nhớ lại

Kích thước cửa sổ, vị trí, và tab cuối cùng đang mở được lưu khi đóng và khôi phục khi mở, dùng lại chỗ lưu mà `DialogConfigManager` đang dùng.

#### Scenario: Mở lại app
- **WHEN** người dùng đóng app lúc đang ở tab Số Lượng, cửa sổ 1400x900 tại một vị trí cụ thể
- **THEN** lần mở kế tiếp cửa sổ hiện đúng kích thước và vị trí đó, với tab Số Lượng đang chọn
