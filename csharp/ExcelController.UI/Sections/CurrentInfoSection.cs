using ExcelController.Ipc;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class CurrentInfoSection : SectionBase
{
    private readonly Label _maHang = UiControls.ValueLabel();
    private readonly Label _po = UiControls.ValueLabel();
    private readonly Label _color = UiControls.ValueLabel();

    public CurrentInfoSection(SectionContext context) : base(context, "Thông tin hiện tại")
    {
        UseAutoHeight();

        var row = UiControls.Row();
        row.Controls.Add(UiControls.Caption("Mã hàng:"));
        row.Controls.Add(_maHang);
        row.Controls.Add(UiControls.Caption("PO:"));
        row.Controls.Add(_po);
        row.Controls.Add(UiControls.Caption("Màu:"));
        row.Controls.Add(_color);
        Controls.Add(row);

        State.WorkbookChanged += (_, _) => OnUiThread(RefreshLabels);
        State.HeaderChanged += (_, _) => OnUiThread(RefreshLabels);

        RefreshLabels();
    }

    public override Task OnWorkbookChangedAsync() => ReloadAsync();

    public override Task OnSheetChangedAsync() => ReloadAsync();

    public async Task ReloadAsync()
    {
        if (!State.HasWorkbook)
        {
            RefreshLabels();
            return;
        }

        try
        {
            var info = await Context.Backend.Client.CallAsync<HeaderInfo>(
                "session.get_header_info", new { });
            State.SetHeader(info.po, info.color);
        }
        catch (RpcException error)
        {
            SetStatus("Không đọc được PO/Màu: " + error.Message);
        }

        RefreshLabels();
    }

    private void RefreshLabels()
    {
        Fill(_maHang, State.MaHang);
        Fill(_po, State.Po);
        Fill(_color, State.Color);
    }

    private void Fill(Label label, string value)
    {
        if (!State.HasWorkbook)
        {
            Show(label, "Chưa mở file", UiTheme.Muted, FontStyle.Regular);
        }
        else if (string.IsNullOrEmpty(value))
        {
            Show(label, "(trống)", UiTheme.Muted, FontStyle.Regular);
        }
        else
        {
            Show(label, value, UiTheme.Value, FontStyle.Bold);
        }
    }

    private void Show(Label label, string text, Color color, FontStyle style)
    {
        label.Text = text;
        label.ForeColor = color;
        if (label.Font.Style != style) label.Font = new Font(Font, style);
    }
}
