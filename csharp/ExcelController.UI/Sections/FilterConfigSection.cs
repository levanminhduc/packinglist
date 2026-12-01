using ExcelController.Ipc;
using ExcelController.UI.Dialogs;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class FilterConfigSection : SectionBase
{
    private const string UnknownText = "Chưa đọc cấu hình";

    private readonly Label _infoLabel = new()
    {
        Text = UnknownText,
        ForeColor = UiTheme.Muted,
        AutoSize = true,
        TextAlign = ContentAlignment.MiddleLeft,
        Anchor = AnchorStyles.Left,
    };
    private readonly Button _settingsButton = UiControls.Button(
        "Cà&i đặt", "Cài đặt cột và dòng đọc size (Alt+I)");

    public FilterConfigSection(SectionContext context) : base(context, "Cấu hình lọc")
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
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        row.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        row.Controls.Add(_infoLabel, 0, 0);
        row.Controls.Add(_settingsButton, 1, 0);
        _settingsButton.Anchor = AnchorStyles.Right;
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
            _infoLabel.ForeColor = UiTheme.Value;
        }
        catch (RpcException)
        {
            _infoLabel.Text = "Không đọc được cấu hình";
            _infoLabel.ForeColor = UiTheme.Muted;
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
