using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class BoxInfoSection : SectionBase, IBoxSummaryView
{
    private readonly Label _totalLabel = new()
    {
        Dock = DockStyle.Top,
        Height = 22,
        Text = "Tổng số lượng đã nhập: 0 pcs",
        ForeColor = UiTheme.Muted,
    };
    private readonly Label _boxCountLabel = new()
    {
        Dock = DockStyle.Top,
        Height = 26,
        Text = "Số thùng cần đóng: 0 thùng",
        ForeColor = UiTheme.Muted,
        Font = new Font(SystemFonts.DefaultFont, FontStyle.Bold),
    };
    private readonly TextBox _allocationBox = new()
    {
        Dock = DockStyle.Fill,
        Multiline = true,
        ReadOnly = true,
        ScrollBars = ScrollBars.Vertical,
        Font = UiTheme.MonoFont,
        BackColor = SystemColors.Window,
    };

    public BoxInfoSection(SectionContext context) : base(context, "Thông tin đóng thùng")
    {
        Controls.Add(_allocationBox);
        Controls.Add(_boxCountLabel);
        Controls.Add(_totalLabel);
    }

    public void Clear()
    {
        _totalLabel.Text = "Tổng số lượng đã nhập: 0 pcs";
        _totalLabel.ForeColor = UiTheme.Muted;
        _boxCountLabel.Text = "Số thùng cần đóng: 0 thùng";
        _boxCountLabel.ForeColor = UiTheme.Muted;
        _allocationBox.Clear();
    }

    public void Show(BoxSummaryResult summary)
    {
        _totalLabel.Text = $"Tổng số lượng đã nhập: {summary.total_qty:N0} pcs";
        _totalLabel.ForeColor = summary.total_qty > 0 ? UiTheme.Value : UiTheme.Muted;

        _boxCountLabel.Text = summary.items_per_box is null
            ? "Số thùng cần đóng: chưa biết số pcs mỗi thùng"
            : $"Số thùng cần đóng: {summary.total_boxes} thùng "
              + $"({summary.full_boxes} nguyên + {summary.combined_boxes} ghép), "
              + $"{summary.items_per_box} pcs/thùng";
        _boxCountLabel.ForeColor = summary.total_boxes > 0 ? UiTheme.Value : UiTheme.Muted;

        var lines = new List<string>();
        foreach (var alloc in summary.allocations)
        {
            lines.Add(alloc.remainder > 0
                ? $"  {alloc.size}: {alloc.total_pcs} pcs -> {alloc.full_boxes} thùng + {alloc.remainder} dư"
                : $"  {alloc.size}: {alloc.total_pcs} pcs -> {alloc.full_boxes} thùng");
        }

        if (summary.combined_cartons.Count > 0)
        {
            lines.Add("");
            lines.Add("Thùng ghép:");
            for (var i = 0; i < summary.combined_cartons.Count; i++)
            {
                var carton = summary.combined_cartons[i];
                var detail = string.Join(" + ",
                    carton.quantities.Select(q => $"{q.Key}({q.Value})"));
                var marker = carton.is_full ? " [đủ]" : "";
                lines.Add($"  Thùng {i + 1}: {detail} = {carton.total_pcs} pcs{marker}");
            }
        }

        _allocationBox.Lines = lines.ToArray();
    }
}
