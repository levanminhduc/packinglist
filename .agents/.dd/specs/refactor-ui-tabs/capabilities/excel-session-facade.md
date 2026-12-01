## Purpose

Lớp Python sở hữu toàn bộ state COM (`excel_app`, `workbook`, `worksheet`) và phơi thao tác Excel thành lệnh nhận/trả JSON thuần, để không con trỏ COM nào cần vượt ranh giới tiến trình.

## ADDED Requirements

### Requirement: `excel_automation/` không bị sửa

Facade chỉ gọi vào `excel_automation/`. Không method nào trong 25 module đó đổi chữ ký, đổi hành vi, hoặc bị xóa trong thay đổi này.

#### Scenario: Bộ test hiện có chạy lại
- **WHEN** chạy `pytest tests/` sau khi thêm xong `backend/`
- **THEN** 17 file test chỉ chạm `excel_automation/` đều pass không cần sửa

#### Scenario: Facade cần một thứ mà manager chưa có
- **WHEN** một lệnh cần hành vi chưa manager nào phơi ra
- **THEN** hành vi đó được viết trong `backend/`, không phải bằng cách thêm method vào `excel_automation/`

### Requirement: Không có con trỏ COM nào trong tham số hay giá trị trả về của lệnh

Mọi lệnh nhận và trả nguyên thủy JSON, mảng, hoặc dict. Facade tự lấy `worksheet` từ state nội bộ của mình khi cần truyền vào manager.

#### Scenario: Cập nhật PO
- **WHEN** UI gọi `po.update` với `{"po":"PO-12345"}`
- **THEN** facade tự truyền `self._com.worksheet` vào `POUpdateManager.update_po_bulk` và trả về `{"rows_updated": 41}`

#### Scenario: Gọi lệnh khi chưa mở workbook
- **WHEN** UI gọi bất kỳ lệnh nào cần worksheet mà chưa có file nào mở
- **THEN** trả lỗi có mã ổn định `NO_WORKBOOK` và thông điệp tiếng Việt, không phải `AttributeError` trên `None`

### Requirement: Logic nghiệp vụ hiện nằm trong `ui/` được chuyển xuống facade

Các phần sau rời khỏi tầng UI và sống trong `backend/`, giữ nguyên hành vi từng chữ, gồm cả thông điệp tiếng Việt và các nhánh xử lý:

| Nguồn | Đích |
|---|---|
| `excel_realtime_controller._write_quantities_to_excel` | `quantity_service.write_quantities` |
| `excel_realtime_controller._extract_items_per_box` | `quantity_service.read_items_per_box` |
| `excel_realtime_controller._validate_quantities` | `quantity_service.validate_quantities` |
| `excel_realtime_controller._update_box_count_display` (phần tính toán) | `quantity_service.compute_box_summary` |
| `size_quantity_input_dialog._read_total_qty_from_excel` | `quantity_service.read_total_qty` |
| `size_quantity_input_dialog._extract_divisor_from_formula` | `quantity_service.read_items_per_box` |
| `size_quantity_input_dialog._calculate_box_count` | `quantity_service.compute_box_summary` |

#### Scenario: Ghi số lượng khi đã có kết quả phân thùng
- **WHEN** `quantity.write` được gọi lúc phiên đang giữ một `AllocationResult`
- **THEN** nó đi nhánh phân bổ đúng như `_write_quantities_to_excel` đang làm, và trả về ba danh sách riêng — đã ghi, bị bỏ qua, và số liệu cũ — kèm thông điệp tiếng Việt y hệt

#### Scenario: Ghi số lượng khi chưa phân thùng
- **WHEN** `quantity.write` được gọi mà phiên chưa có kết quả phân bổ
- **THEN** nó đi nhánh ghi thẳng, giống hệt hành vi hiện tại

#### Scenario: Đọc số cái mỗi thùng
- **WHEN** `quantity.read_items_per_box` chạy trên sheet có công thức chia ở `Cells(18,7)`
- **THEN** nó trả về đúng số chia mà `_extract_items_per_box` đang trả về, và trả `null` khi ô không chứa công thức chia

### Requirement: Phiên giữ đúng một workbook và một sheet đang chọn

Facade nắm rõ file nào đang mở và sheet nào đang chọn. Đổi sheet thì mọi lệnh sau đó tác động lên sheet mới.

#### Scenario: Đổi sheet
- **WHEN** UI gọi `session.switch_sheet` với tên sheet hợp lệ
- **THEN** các lệnh sau đó đọc và ghi trên sheet đó, và phiên báo lại thông tin Mã Hàng / PO / Màu của sheet mới

#### Scenario: Người dùng đóng Excel bên ngoài app
- **WHEN** người dùng đóng Excel thủ công rồi UI gọi một lệnh
- **THEN** facade phát hiện COM đã hỏng, trả mã `EXCEL_GONE` kèm thông điệp tiếng Việt, và tự dọn state phiên

### Requirement: Lỗi mang mã ổn định kèm thông điệp tiếng Việt

Mọi lỗi facade ném ra đều có `code` dạng chuỗi mà C# so khớp được, và `message` tiếng Việt hiển thị thẳng cho người dùng.

#### Scenario: Số lượng không hợp lệ
- **WHEN** `quantity.validate` gặp giá trị âm
- **THEN** lỗi trả về mang `code: "INVALID_QUANTITY"` và thông điệp tiếng Việt, để C# không phải so khớp chuỗi để biết chuyện gì xảy ra
