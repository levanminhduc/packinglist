# F-016 Nút đồng bộ và giao diện co giãn khi đổi kích thước
Status: DONE
Related: F-013 extends (bỏ kiểu nút chính, đổi `UiConsistencyTests`) · F-015 (DRAFT) cùng đụng ActionsSection, SizeListSection, MainForm nhưng khác vùng code
Complexity: standard
Risk: normal
Session model: opus

## 1. Problem & goal
Hai nút "Nhập PO từ PDF" và "Xuất danh sách thùng" dùng kiểu riêng (`ButtonKind.Primary`: cao 40, nền xanh, phẳng, chữ đậm — csharp/ExcelController.UI/UiControls.cs:22-40, Sections/ActionsSection.cs:35-38), khác mọi nút còn lại. Người dùng muốn chúng là cùng một component với các nút khác.

Khi đổi kích thước cửa sổ, đo bằng cách render MainForm thật (12 size, 96 DPI):
- 760×640 (= `MinimumSize`, MainForm.cs:49): khung "Size và số lượng" bị ép còn ~0 px, không thấy thanh nút lẫn ô size.
- 1000×720: chỉ còn thanh nút, lưới size cao ~0 px.
- 1920×1040: lưới vẫn 5 cột chia đều theo % (SizeListSection.cs:12,64-67), ô số lượng cách ô tick ~300 px, nửa dưới lưới trống.
Nguyên nhân: 5 khung trên AutoSize, hàng "Thông tin đóng thùng" cố định 170 px (MainForm.cs:10,88-90), lưới size chỉ nhận phần còn lại và không có chiều cao tối thiểu; số cột lưới cố định.

Xong là: mọi nút trên màn hình chính trông như nhau; ở mọi kích thước từ tối thiểu tới toàn màn hình, lưới size luôn thấy ít nhất 2 hàng ô, số cột tự theo bề rộng, và người dùng kéo được đường chia giữa lưới size và "Thông tin đóng thùng", app nhớ vị trí.

## 2. Scope
- In:
  - Hai nút trong "Thao tác" dùng `UiControls.Button(...)` kiểu thường, giữ nguyên chỗ, chữ, phím tắt (Alt+P, Alt+X), tooltip, hành vi. Xóa `ButtonKind.Primary` và mọi thứ chỉ nó dùng (`UiTheme.PrimaryButtonHeight`, `PrimaryBack`, `PrimaryBorder`, `UiControls.MinPrimaryButtonWidth`, nhánh `if (primary)` tạo font đậm) — không còn ai dùng, theo tinh thần D-015.
  - `SplitContainer` ngang giữa SizeListSection (trên) và BoxInfoSection (dưới), thay hàng cố định 170 px; khung dưới giữ chiều cao khi đổi kích thước cửa sổ (`FixedPanel = Panel2`), mỗi khung có chiều cao tối thiểu; chiều cao khung dưới lưu trong `UiSettings` (đơn vị logic 96 DPI) và khôi phục khi mở app.
  - Lưới size tự tính số cột theo bề rộng (cột rộng cố định theo ô), xếp lại ô khi đổi kích thước mà không tạo lại control.
  - Nâng `MinimumSize` chiều cao vừa đủ cho các tiêu chí trên, không quá 728 px (màn 1366×768 trừ taskbar).
- Out (cố ý không làm):
  - Dời hai nút sang chỗ khác hoặc bỏ khung "Thao tác" (người dùng chọn giữ chỗ, chỉ đồng bộ component).
  - Xếp "Thông tin đóng thùng" sang cạnh lưới khi cửa sổ rộng.
  - Cho các hàng nút ở khung trên tự xuống dòng: ở bề rộng tối thiểu chúng đã vừa (`MainFormLayoutTests.NoSectionIsClippedAtTheNarrowestAllowedWidth` đang xanh).
  - Dialog (`ButtonKind.Dialog`) giữ nguyên.
  - BACKLOG có thể gộp nếu bạn muốn (mặc định không gộp): test chập chờn 1 px `TheSectionsAreStackedTopToBottomWithoutOverlapping` (BACKLOG dòng 113 — test này vẫn phải sửa sang tọa độ màn hình ở S1, có thể hết chập chờn nhưng không cam kết); kiểm tay DPI 125%/150% (dòng 80 — đưa vào mục 8 làm bước kiểm tay).

## 3. Acceptance criteria
- AC1 — Là người dùng, tôi muốn hai nút "Nhập PO từ PDF" và "Xuất danh sách thùng" trông như mọi nút khác để giao diện đồng bộ.
  - Given MainForm đã layout, When so mọi Button trên form, Then tất cả cùng một chiều cao, cùng `FlatStyle`, cùng màu nền (`UseVisualStyleBackColor = true`) và không nút nào chữ đậm; hai nút vẫn nằm trong ActionsSection với chữ "Nhập PO từ PDF", "Xuất danh sách thùng", mnemonic P và X.
- AC2 — enum `ButtonKind` không còn giá trị `Primary`; `UiTheme` không còn `PrimaryButtonHeight`, `PrimaryBack`, `PrimaryBorder`.
- AC3 — Là người dùng, tôi muốn kéo đường chia giữa lưới size và "Thông tin đóng thùng".
  - Given MainForm, Then SizeListSection và BoxInfoSection nằm ở hai panel của cùng một `SplitContainer` ngang (size ở trên), mọi khung khác vẫn xếp trên xuống không chồng nhau (so theo tọa độ màn hình), thanh trạng thái vẫn ở dưới cùng.
  - When cửa sổ cao thêm hoặc thấp đi, Then khung "Thông tin đóng thùng" giữ chiều cao, lưới size nhận phần chênh.
- AC4 — Không khung nào bị ép mất ở kích thước nhỏ nhất.
  - Given form ở `MinimumSize` và 12 size, Then vùng hiển thị của lưới size chứa trọn ít nhất 2 hàng ô, ô nhập của "Thông tin đóng thùng" cao ít nhất 48 px (logic), và `MinimumSize.Height ≤ 728`.
  - Given người dùng kéo đường chia sát mép, Then không khung nào nhỏ hơn chiều cao tối thiểu của nó (Panel1MinSize / Panel2MinSize).
- AC5 — App nhớ vị trí đường chia.
  - Given người dùng kéo khung dưới cao 250 px logic rồi đóng app, When mở lại, Then khung dưới cao 250 px logic (±splitter) nếu cửa sổ đủ chỗ.
  - Failure path: giá trị đã lưu không hợp lệ (âm, 0, lớn hơn chỗ có, file thiếu khóa) thì dùng giá trị kẹp vào khoảng hợp lệ hoặc mặc định 170, không ném lỗi, không bị ép khung trên dưới chiều cao tối thiểu. Lưu thất bại giữ hành vi hiện có của `UiSettings.Save` (nuốt lỗi, UiSettings.cs:33-45).
- AC6 — Là người dùng, tôi muốn lưới size dùng hết bề rộng mà ô tick và ô số đứng sát nhau.
  - Given 12 size, When lưới rộng đủ cho N ô (N = bề rộng vùng khách trừ thanh cuộn chia bề rộng một ô), Then lưới có min(N, 12) cột, tối thiểu 1; ô xếp theo thứ tự size từ trái sang phải, trên xuống dưới; mỗi cột rộng đúng một ô (không chia % dàn trải).
  - Ở bề rộng tối thiểu vẫn ≥ 4 cột; ở 1920 px ≥ 10 cột (96 DPI).
- AC7 — Đổi kích thước không đụng dữ liệu đang nhập.
  - Given đã tick vài size và gõ số (chưa lưu), When đổi kích thước làm số cột thay đổi, Then các CheckBox/TextBox vẫn là đúng các instance cũ, giữ trạng thái tick và chữ, chỉ báo lưu không đổi, không có lần `OnInputChanged` nào (không đặt hẹn lưu mới, không gọi `quantity.allocate`).
  - Given lưới đang trống hoặc đang hiện "Không tìm thấy size nào", When đổi kích thước, Then không lỗi, nhãn vẫn hiện.
- AC8 — Hành vi khác giữ nguyên: mọi test hiện có của Sections, BusyGate, lưu khi thoát, `NoSectionIsClippedAtTheNarrowestAllowedWidth`, `EveryButtonIsFullyVisibleInsideItsSection`, `EveryButtonHasRoomForVietnameseMarksBelowTheBaseline`, `EveryMainFormButtonHasAUniqueAltMnemonic` vẫn xanh (test chỉ được đổi đúng chỗ ghi ở S1).

## 4. Contracts
- RPC: không đổi.
- FE:
  - `~ UiControls.Button` / `~ enum ButtonKind` (−Primary) — owner F-013
  - `~ UiTheme` (−PrimaryButtonHeight, −PrimaryBack, −PrimaryBorder) — owner F-013
  - `~ UiSettings` (+`BoxInfoHeight` int, logic px, mặc định 170; +`ClampBoxInfoHeight` static thuần — Amended ở S1) — owner F-009/F-013; file `ui_settings.json` cũ thiếu khóa vẫn đọc được (System.Text.Json để mặc định)
  - `~ MainForm` bố cục: 5 hàng AutoSize + 1 hàng Percent 100 chứa `SplitContainer`; `−BoxInfoRowHeight`; `MinimumSize` mới — owner F-013
  - `~ SizeListSection` lưới: số cột động thay hằng `Columns = 5` — owner F-004/F-013
  - `= ActionsSection` hành vi; chỉ đổi kiểu nút (ActionsSection.cs:35-38)
- Test: `~ UiConsistencyTests.OrdinaryButtonsShareOneHeightAndPrimaryButtonsShareAnother` (đổi thành mọi nút một chiều cao), `~ MainFormLayoutTests.TheSectionsAreStackedTopToBottomWithoutOverlapping` (tọa độ màn hình vì hai khung cuối giờ khác parent).

## 5. Overlap check
| Việc liên quan | Chồng ở đâu | Quyết định |
|---|---|---|
| F-013 | Đặt ra kiểu nút chính + test đòi nút chính khác chiều cao; KNOWLEDGE dòng 29 ghi "nút chính là 2 nút trong ActionsSection" | extend — người dùng yêu cầu bỏ; sửa test và dòng KNOWLEDGE ở bước brain |
| D-008 | "mọi nút qua `UiControls`, mọi màu qua `UiTheme`" | Giữ: hai nút vẫn qua `UiControls.Button` |
| D-015 | Xóa thứ không ai dùng | Áp dụng cho `ButtonKind.Primary` và màu/cỡ đi kèm |
| F-015 (DRAFT) | Sửa ActionsSection.cs:92-93 (lambda thử lại), SizeListSection (ConfirmLeaveAsync, flush), MainForm (Confirm/Warn vào SectionContext) | Khác vùng code (F-016: ctor ActionsSection, `BuildSections`, lưới size). Chạy thứ tự nào cũng được; việc chạy sau đọc lại file |
| BACKLOG dòng 92 | Font đậm tạo riêng cho từng nút chính không dispose | Tự hết phần nút chính khi xóa nhánh Primary; phần CurrentInfoSection / MonoFont / ToolTip để nguyên |
| BACKLOG dòng 80, 113 | Kiểm tay DPI; test chồng khung chập chờn | Không gộp (xem mục 2 Out); dòng 80 thành bước kiểm tay ở mục 8 |

## 6. Open questions
Không có. (Người dùng đã chọn: hai nút "giống components" các nút khác, giữ chỗ; chia khung bằng thanh kéo, nhớ vị trí.)

## 7. Plan
### S1 [sonnet] (test) Test cho AC1–AC8
Files: csharp/ExcelController.UI.Tests/UiConsistencyTests.cs (336 dòng), csharp/ExcelController.UI.Tests/MainFormLayoutTests.cs, csharp/ExcelController.UI.Tests/SizeListSectionTests.cs, csharp/ExcelController.UI.Tests/UiSettingsTests.cs (mới)
Do:
- AC1: thay `OrdinaryButtonsShareOneHeightAndPrimaryButtonsShareAnother` bằng test "mọi Button trên MainForm cùng chiều cao, cùng FlatStyle, UseVisualStyleBackColor = true, không Bold"; giữ `ActionsSectionHoldsExactlyTheTwoLiveButtons`.
- AC2: reflection — `Enum.GetNames(typeof(ButtonKind))` không chứa "Primary"; `typeof(UiTheme)` không có member `PrimaryButtonHeight`/`PrimaryBack`/`PrimaryBorder`.
- AC3: tìm `SplitContainer` trên form, `Orientation.Horizontal`, Panel1 chứa SizeListSection, Panel2 chứa BoxInfoSection, `FixedPanel = Panel2`; sửa `TheSectionsAreStackedTopToBottomWithoutOverlapping` sang tọa độ màn hình (`PointToScreen`), giữ nguyên thứ tự 7 khung; khung dưới giữ chiều cao khi đổi form 900 → 1000 px cao.
- AC4: form ở `MinimumSize`, đặt 12 size qua `AppState.SetSizes` (lấy `_state` bằng reflection như cách test hiện có tạo form, hoặc qua seam sẵn có), bơm `Application.DoEvents()`; khẳng định 2 hàng ô đầu nằm trọn trong `ClientRectangle` của lưới, TextBox của BoxInfoSection cao ≥ `LogicalToDeviceUnits(48)`, `MinimumSize.Height ≤ 728`; đặt `SplitterDistance` sát 0 và sát đáy rồi khẳng định panel không nhỏ hơn MinSize.
- AC5: UiSettings — `BoxInfoHeight` mặc định 170; JSON thiếu khóa → 170; một hàm kẹp thuần (tên do implementer đặt, public static, không đụng file) trả giá trị trong [Panel2MinSize, chỗ có − Panel1MinSize − splitter] cho đầu vào âm/0/quá lớn. Không ghi `%APPDATA%` thật trong test.
- AC6/AC7: SizeListSection độc lập (theo mẫu SizeListSectionTests.cs / SizeListFlushTests.cs), 12 size; đặt bề rộng ứng với 760 và 1920 → số cột ≥ 4 và ≥ 10, mỗi cột cùng bề rộng; thứ tự ô theo `GetPositionFromControl`; tick + gõ số, đổi bề rộng → cùng instance, giữ chữ, chỉ báo lưu không đổi; lưới trống / "Không tìm thấy size nào" đổi bề rộng không ném lỗi.
Trap: tạo control trên STA, bơm `Application.DoEvents()`, không `.GetAwaiter().GetResult()` (KNOWLEDGE [test-cs] dòng 26, 28).
Done when: `dotnet test csharp/ExcelController.sln` build được; test mới/đổi FAIL vì thiếu hành vi, phần còn lại xanh.

### S2 [sonnet] Hai nút dùng component thường, xóa kiểu Primary
Files: csharp/ExcelController.UI/Sections/ActionsSection.cs (229 dòng), csharp/ExcelController.UI/UiControls.cs (72), csharp/ExcelController.UI/UiTheme.cs (30)
Do: ActionsSection.cs:35-38 bỏ đối số `ButtonKind.Primary`; UiControls bỏ `MinPrimaryButtonWidth`, biến `primary`, nhánh `if (primary)`; enum còn `Normal`, `Dialog`; UiTheme bỏ 3 member Primary. Không đổi chữ, mnemonic, tooltip, margin hàng nút.
Done when: test AC1, AC2 xanh; `rg -n "Primary" csharp/ExcelController.UI` không còn kết quả (AC2).

### S3 [sonnet] SplitContainer, chiều cao tối thiểu, nhớ vị trí
Files: csharp/ExcelController.UI/MainForm.cs (307), csharp/ExcelController.UI/UiSettings.cs (46)
Do:
- `BuildSections`: 5 hàng AutoSize + 1 hàng Percent 100; hàng cuối là `SplitContainer` (Dock Fill, Horizontal, `FixedPanel = Panel2`), SizeListSection Dock Fill trong Panel1, BoxInfoSection Dock Fill trong Panel2; `_sections` vẫn có đủ 7 section (ISection) theo thứ tự cũ để `ApplyBusy` / thông báo đổi workbook không đổi. Xóa `BoxInfoRowHeight`.
- Panel1MinSize = thanh nút + 2 hàng ô + khung GroupBox; Panel2MinSize = 2 nhãn + 48 px ô nhập + khung; tính bằng `LogicalToDeviceUnits`.
- `MinimumSize` = (760, chiều cao vừa đủ cho AC4, ≤ 728).
- `UiSettings.BoxInfoHeight` (logic px, mặc định 170) + hàm kẹp thuần cho AC5. Amended (S1): tên cố định `public static int UiSettings.ClampBoxInfoHeight(int requested, int available, int panel1Min, int panel2Min, int splitterWidth)` — kết quả trong [panel2Min, available − panel1Min − splitterWidth]; requested ≤ 0 → 170 rồi kẹp; khoảng rỗng → panel2Min. Khôi phục sau khi form có kích thước thật (Load/Shown hoặc HandleCreated + layout), lưu trong `SaveGeometry` (MainForm.cs:243) theo đơn vị logic.
Trap (đã biết của WinForms, chưa đo trên repo này): gán `Panel1MinSize`/`Panel2MinSize`/`SplitterDistance` khi SplitContainer còn nhỏ hơn tổng min sẽ ném `InvalidOperationException` hoặc bị bỏ qua — gán sau khi container có kích thước thật và luôn kẹp.
Done when: test AC3, AC4, AC5 xanh; render thử 760×min, 1000×720, 1920×1040 thấy lưới size có ô.

### S4 [sonnet] Lưới size tự đổi số cột
Files: csharp/ExcelController.UI/Sections/SizeListSection.cs (464 dòng; thêm ~40 dòng, repo không đặt giới hạn kích thước file)
Do: bỏ hằng `Columns` cố định (SizeListSection.cs:12) và ColumnStyles % (64-67); bề rộng ô = `LogicalToDeviceUnits(140)` (CheckBox 74 + 4 + TextBox 56 + margin, BuildCell 221-255); khi `_grid` đổi kích thước hoặc sau `RebuildRows`, tính số cột = max(1, min(số size, (ClientSize.Width − thanh cuộn dọc) / bề rộng ô)); chỉ khi số cột đổi mới xếp lại bằng `SetCellPosition` + đặt lại ColumnStyles (Absolute) / RowStyles, trong `SuspendLayout`/`ResumeLayout`, không tạo lại control, không gọi `OnInputChanged`; nhãn "Không tìm thấy size nào" giữ ở ô (0,0). Không đụng `ResetPendingWork`, `FlushPendingEditsAsync`, `SaveCoreAsync` (F-015 sẽ sửa các chỗ đó).
Done when: test AC6, AC7 xanh; `SizeListSectionTests`, `SizeListFlushTests`, `SaveIndicatorTests` vẫn xanh.

### S5 [opus] Update brain
REGISTRY, SYSTEM (UiControls/UiTheme/UiSettings/MainForm bố cục), KNOWLEDGE dòng 29 (bỏ "nút chính"), thêm KNOWLEDGE về SplitContainer/render form ra PNG để soi layout; BACKLOG dòng 92 ghi phần đã hết.

## 8. Verification
- Commands: `dotnet test csharp/ExcelController.sln` (hiện 156 test). Không đụng Python.
- Kiểm bằng ảnh: render MainForm ra PNG ở 760×MinimumSize.Height, 1000×720, 1920×1040 với 12 size (cách làm: project console tham chiếu ExcelController.UI, gỡ handler Load để không spawn sidecar, `Show()` rồi `DrawToBitmap`) và xem lại ảnh.
- Kiểm tay AC5 (UNTESTABLE ở S1 — UiSettings ghi %APPDATA% thật, không seam): kéo khung dưới, đóng rồi mở lại app, chiều cao giữ nguyên.
- Kiểm tay (BACKLOG dòng 80): chạy app ở DPI 125% và 150%, kéo đường chia, đóng mở lại app, kéo cửa sổ hẹp/rộng.
- Rủi ro verifier phải soi riêng: thứ tự `_sections` và `SetBusy` sau khi dời hai khung vào SplitContainer; ngoại lệ của SplitContainer khi form thu nhỏ / minimize (kích thước 0) và khi khôi phục `Maximized`; xếp lại lưới không làm mất focus ô đang gõ và không đánh dấu "Chưa lưu".

| Tiêu chí | Step | Test / Check |
|---|---|---|
| AC1 | S1, S2 | UiConsistencyTests (mọi nút một kiểu), `ActionsSectionHoldsExactlyTheTwoLiveButtons`, `EveryMainFormButtonHasAUniqueAltMnemonic` |
| AC2 | S1, S2 | test reflection ButtonKind/UiTheme; `rg -n "Primary" csharp/ExcelController.UI` rỗng |
| AC3 | S1, S3 | MainFormLayoutTests (SplitContainer, xếp chồng theo tọa độ màn hình, khung dưới giữ chiều cao) |
| AC4 | S1, S3 | MainFormLayoutTests ở MinimumSize; ảnh render |
| AC5 | S1, S3 | UiSettingsTests (mặc định, thiếu khóa, hàm kẹp); kiểm tay đóng/mở |
| AC6 | S1, S4 | SizeListSectionTests (số cột theo bề rộng, thứ tự) |
| AC7 | S1, S4 | SizeListSectionTests (cùng instance, giữ chữ, chỉ báo không đổi, lưới trống) |
| AC8 | S2–S4 | `dotnet test csharp/ExcelController.sln` toàn bộ xanh |

## Decisions
- Chọn: một component nút thường cho mọi nút trên màn hình chính, xóa `ButtonKind.Primary` (durable) vì người dùng muốn đồng bộ và không còn ai dùng kiểu đó. Bác bỏ: giữ Primary "phòng khi cần" (D-015).
- Chọn: `SplitContainer` có nhớ vị trí, khung dưới cố định khi đổi kích thước (durable) vì người dùng chọn kéo được. Bác bỏ: tỉ lệ % cố định; đặt cạnh nhau khi rộng (phức tạp hơn nhu cầu).
- Chọn: số cột lưới size theo bề rộng ô cố định thay 5 cột chia %. Bác bỏ: giữ 5 cột (dàn trải ở màn rộng, chật ở màn hẹp).
