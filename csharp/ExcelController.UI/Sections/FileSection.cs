using ExcelController.UI.Dialogs;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class FileSection : SectionBase
{
    private const string EmptyText = "Chưa mở file nào";

    private readonly Button _openButton = UiControls.Button(
        "&Chọn file Excel", "Chọn file Excel để làm việc (Alt+C)");
    private readonly Label _fileLabel = new()
    {
        Text = EmptyText,
        ForeColor = UiTheme.Muted,
        AutoSize = false,
        AutoEllipsis = true,
        TextAlign = ContentAlignment.MiddleLeft,
        Dock = DockStyle.Fill,
        Margin = new Padding(12, 0, 0, 0),
    };

    public FileSection(SectionContext context) : base(context, "File Excel")
    {
        UseAutoHeight();

        var row = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
        };
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        row.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        row.Controls.Add(_openButton, 0, 0);
        row.Controls.Add(_fileLabel, 1, 0);
        Controls.Add(row);

        _openButton.Anchor = AnchorStyles.Left;
        UiControls.ToolTips.SetToolTip(_fileLabel, EmptyText);

        _openButton.Click += async (_, _) => await OpenFileAsync();
        State.WorkbookChanged += (_, _) => OnUiThread(RefreshLabel);
    }

    private void RefreshLabel()
    {
        var empty = string.IsNullOrEmpty(State.FileName);
        _fileLabel.Text = empty ? EmptyText : State.FileName;
        _fileLabel.ForeColor = empty ? UiTheme.Muted : UiTheme.Value;
        UiControls.ToolTips.SetToolTip(_fileLabel, empty ? EmptyText : State.FilePath ?? State.FileName);
    }

    private async Task OpenFileAsync()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Chọn file Excel",
            Filter = "File Excel (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|Tất cả (*.*)|*.*",
        };
        await FilePickerMemory.ApplyLastDirAsync(
            dialog, Context.Backend.Client, FilePickerMemory.Excel);
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        await FilePickerMemory.RememberAsync(
            dialog.FileName, Context.Backend.Client, FilePickerMemory.Excel);

        await RunGuardedAsync(async () =>
        {
            var result = await Context.Backend.Client.CallAsync<OpenFileResult>(
                "session.open_file", new { path = dialog.FileName });

            State.SetWorkbook(result.file_path, result.sheet_names, result.current_sheet);
            SetStatus(result.remembered_sheet is null
                ? $"Đã mở {result.file_name}"
                : $"Đã mở {result.file_name} - sheet '{result.remembered_sheet}' (sheet đã sao chép lần trước)");

            if (Context.WorkbookChanged is not null) await Context.WorkbookChanged();
        });
    }
}
