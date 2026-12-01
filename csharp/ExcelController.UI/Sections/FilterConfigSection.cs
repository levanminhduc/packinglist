using ExcelController.Ipc;
using ExcelController.UI.Dialogs;

namespace ExcelController.UI.Sections;

public sealed class FilterConfigSection : SectionBase
{
    private sealed record ConfigResult(SizeFilterSection size_filter);

    private sealed record SizeFilterSection(
        string column, int start_row, int end_row, string sheet_name);

    private readonly Label _infoLabel = new()
    {
        Text = "Chưa đọc cấu hình",
        ForeColor = Color.Blue,
        AutoSize = true,
        Padding = new Padding(0, 7, 0, 0),
    };
    private readonly Button _settingsButton = new()
    {
        Text = "⚙ Settings",
        Width = 130,
        Height = 30,
        Anchor = AnchorStyles.Top | AnchorStyles.Right,
    };

    public FilterConfigSection(SectionContext context) : base(context, "Cấu hình Lọc")
    {
        Height = 78;

        var row = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
        };
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 140));
        row.Controls.Add(_infoLabel, 0, 0);
        row.Controls.Add(_settingsButton, 1, 0);
        Controls.Add(row);

        _settingsButton.Click += async (_, _) => await EditConfigAsync();
    }

    public async Task RefreshAsync()
    {
        try
        {
            var config = await Context.Backend.Client.CallAsync<ConfigResult>(
                "config.get", new { });
            _infoLabel.Text = $"Cột: {config.size_filter.column}  |  "
                + $"Dòng: {config.size_filter.start_row}-{config.size_filter.end_row}";
        }
        catch (RpcException)
        {
            _infoLabel.Text = "Không đọc được cấu hình";
        }
    }

    private async Task EditConfigAsync()
    {
        using var dialog = new SizeFilterConfigDialog(Context.Backend.Client);
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        await RefreshAsync();
        if (Context.Sizes is not null) await Context.Sizes.ReloadAsync();
    }
}
