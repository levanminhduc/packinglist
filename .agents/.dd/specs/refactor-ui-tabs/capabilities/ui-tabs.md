## Purpose

Hợp đồng chung cho mọi tab và hành vi riêng của từng tab trong năm tab, cùng ràng buộc về tổ chức file khiến việc bảo trì về sau rẻ đi.

## ADDED Requirements

### Requirement: Một tab là đúng một file

Mỗi tab là một `UserControl` sống trong đúng một file `.cs` dưới `ExcelController.UI/Tabs/`. Không dùng file designer sinh tự động, không tách partial class, không file `.resx` đi kèm — layout viết tay trong constructor của chính file đó.

#### Scenario: Thêm một tab mới về sau
- **WHEN** ai đó cần thêm chức năng mới thành tab thứ sáu
- **THEN** việc đó là thêm một file dưới `Tabs/` và một dòng đăng ký trong `MainForm`, không đụng file tab nào đang có

#### Scenario: Một file tab phình to
- **WHEN** một file tab vượt 600 dòng
- **THEN** phần bị tách ra là dialog hoặc service phía backend, không phải tab thứ hai đại diện cùng một chức năng

### Requirement: Mọi tab dùng chung một vòng đời

Mỗi tab hiện thực `ITabPage` với `OnActivated`, `OnWorkbookChanged`, `OnSheetChanged`, và `SetBusy(bool)`. Shell gọi chúng; tab không tự đăng ký lấy sự kiện toàn cục.

#### Scenario: Sheet đổi trong lúc tab đang ẩn
- **WHEN** sheet đổi trong lúc người dùng đang ở tab khác
- **THEN** tab ẩn nhận `OnSheetChanged` và đánh dấu cần nạp lại, rồi mới nạp thật ở lần `OnActivated` kế tiếp thay vì gọi RPC ngay

### Requirement: Tab Lọc Size

Quét size, checkbox chọn/bỏ chọn, ẩn dòng ngay, hiện tất cả dòng, mở cấu hình lọc, và tự làm mới danh sách size mỗi 3 giây.

#### Scenario: Danh sách size trong Excel đổi khi app đang mở
- **WHEN** người dùng sửa ô size trực tiếp trong Excel và 3 giây trôi qua
- **THEN** tab dựng lại danh sách checkbox và giữ nguyên lựa chọn của những size vẫn còn

#### Scenario: Ẩn dòng theo size đã chọn
- **WHEN** người dùng chọn một tập size rồi bấm "Ẩn dòng ngay"
- **THEN** Excel ẩn đúng những dòng đó và số lượng dòng bị tác động hiện ở thanh trạng thái

### Requirement: Tab Số Lượng

Nhập số lượng theo size, tự lưu sau 10 giây nghỉ nhập, hiện tổng số cái, số thùng và bảng phân bổ, và ghi vào Excel.

#### Scenario: Nhập rồi ngừng
- **WHEN** người dùng gõ số lượng rồi không gõ gì thêm trong 10 giây
- **THEN** giá trị được ghi tự động và thanh trạng thái ghi rõ đã tự lưu lúc nào

#### Scenario: Vẫn đang gõ
- **WHEN** người dùng gõ tiếp trước khi hết 10 giây
- **THEN** đồng hồ đếm lại từ đầu và chưa có gì được ghi

#### Scenario: Ghi khi có size bị bỏ qua
- **WHEN** ghi vào Excel mà một số size không có cột tương ứng trong sheet
- **THEN** kết quả hiện ba mục riêng — đã ghi, bị bỏ qua, số liệu cũ — bằng đúng thông điệp tiếng Việt hiện có

### Requirement: Tab PO & Màu

Xem PO và mã màu hiện tại, sửa hàng loạt, và làm nổi nút khi giá trị bị đổi mà chưa ghi.

#### Scenario: Đổi PO
- **WHEN** người dùng nhập PO mới và xác nhận
- **THEN** mọi dòng trong vùng dữ liệu nhận PO đó, số dòng đã đổi được báo lại, và nhãn PO trên header cập nhật theo

### Requirement: Tab Nhập PDF

Chọn file PDF, parse ở luồng nền, xem trước PO / màu / số lượng size đọc được, rồi ghi vào Excel theo nhiều bước có tiến độ và thử lại được.

#### Scenario: Parse PDF
- **WHEN** người dùng chọn một PDF đơn hàng
- **THEN** giao diện vẫn thao tác được trong lúc parse và bảng xem trước hiện lên khi xong

#### Scenario: Một bước ghi bị lỗi
- **WHEN** bước ghi thứ ba lỗi giữa chừng
- **THEN** dialog tiến độ chào nút thử lại đúng từ bước đó, không bắt làm lại từ đầu

### Requirement: Tab Xuất Thùng

Đọc dải thùng, phát hiện size ghép, sinh danh sách thùng, tạo sheet mới và dán vào đó, theo nhiều bước có tiến độ.

#### Scenario: Xuất thành công
- **WHEN** người dùng chạy xuất danh sách thùng trên sheet hợp lệ
- **THEN** một sheet mới được tạo với tên sinh theo quy tắc hiện có, và bảng tổng kết hiện số thùng cùng danh sách size ghép

### Requirement: Dialog giữ nguyên hành vi hiện tại

14 dialog trong `ui/` chuyển sang `Form` C# một-đổi-một, mỗi dialog một file dưới `ExcelController.UI/Dialogs/`, giữ nguyên nhãn tiếng Việt, thứ tự trường, và ghi nhớ kích thước qua `DialogConfigManager`.

#### Scenario: Mở lại một dialog
- **WHEN** người dùng thay đổi kích thước một dialog, đóng, rồi mở lại
- **THEN** nó hiện ra ở đúng kích thước và vị trí đó, đọc từ cùng file config mà bản tkinter đang dùng
