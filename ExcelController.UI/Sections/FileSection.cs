using ExcelController.UI.Dialogs;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class FileSection : SectionBase
{
    private readonly Button _openButton = new()
    {
        Text = "📂 Chọn File Excel",
        Width = 170,
        Height = 30,
    };
    private readonly Label _fileLabel = new()
    {
        Text = "Chưa mở file nào",
        ForeColor = Color.Gray,
        AutoSize = true,
        Padding = new Padding(12, 7, 0, 0),
    };

    public FileSection(SectionContext context) : base(context, "File Excel")
    {
        Height = 78;

        var row = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
        };
        row.Controls.Add(_openButton);
        row.Controls.Add(_fileLabel);
        Controls.Add(row);

        _openButton.Click += async (_, _) => await OpenFileAsync();
        State.WorkbookChanged += (_, _) => BeginInvoke(RefreshLabel);
    }

    private void RefreshLabel()
    {
        var name = State.FileName;
        _fileLabel.Text = string.IsNullOrEmpty(name) ? "Chưa mở file nào" : name;
        _fileLabel.ForeColor = string.IsNullOrEmpty(name) ? Color.Gray : Color.Blue;
    }

    private async Task OpenFileAsync()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Chọn file Excel",
            Filter = "Excel Files (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|Tất cả (*.*)|*.*",
        };
        await FilePickerMemory.ApplyLastDirAsync(
            dialog, Context.Backend.Client, FilePickerMemory.Excel);
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        await FilePickerMemory.RememberAsync(
            dialog.FileName, Context.Backend.Client, FilePickerMemory.Excel);

        using var lease = Gate.TryEnter();
        if (lease is null) return;

        await UiError.GuardAsync(this, async () =>
        {
            var result = await Context.Backend.Client.CallAsync<OpenFileResult>(
                "session.open_file", new { path = dialog.FileName });

            State.SetWorkbook(result.file_path, result.sheet_names, result.current_sheet);
            SetStatus($"Đã mở {result.file_name}");

            if (Context.WorkbookChanged is not null) await Context.WorkbookChanged();
        });
    }
}
