using ExcelController.Ipc;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class CurrentInfoSection : SectionBase
{
    private readonly Label _maHang = new() { AutoSize = true, Padding = new Padding(0, 7, 0, 0) };
    private readonly Label _po = new() { AutoSize = true, Padding = new Padding(0, 7, 0, 0) };
    private readonly Label _color = new() { AutoSize = true, Padding = new Padding(0, 7, 0, 0) };

    public CurrentInfoSection(SectionContext context) : base(context, "Thông Tin Hiện Tại")
    {
        Height = 78;

        var row = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
        };
        row.Controls.Add(Caption("Mã Hàng:"));
        row.Controls.Add(_maHang);
        row.Controls.Add(Caption("PO:", 32));
        row.Controls.Add(_po);
        row.Controls.Add(Caption("Màu:", 32));
        row.Controls.Add(_color);
        Controls.Add(row);

        State.WorkbookChanged += (_, _) => BeginInvoke(RefreshLabels);

        RefreshLabels();
    }

    private static Label Caption(string text, int left = 0) => new()
    {
        Text = text,
        AutoSize = true,
        Padding = new Padding(left, 7, 6, 0),
    };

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
        catch (RpcException)
        {
        }

        RefreshLabels();
    }

    private void RefreshLabels()
    {
        Fill(_maHang, State.MaHang);
        Fill(_po, State.Po);
        Fill(_color, State.Color);
    }

    private static void Fill(Label label, string value)
    {
        var empty = string.IsNullOrEmpty(value);
        label.Text = empty ? "Chưa mở file" : value;
        label.ForeColor = empty ? Color.Gray : Color.Blue;
    }
}
