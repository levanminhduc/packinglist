using ExcelController.Ipc;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Dialogs;

public sealed class SizeQuantityInputDialog : Form
{
    private readonly RpcClient _client;
    private readonly IReadOnlyList<string> _sizes;
    private readonly Dictionary<string, TextBox> _entries = new();
    private readonly Label _summaryLabel = new()
    {
        Dock = DockStyle.Bottom,
        Height = 48,
        Font = new Font(SystemFonts.DefaultFont, FontStyle.Bold),
    };
    private readonly Button _okButton = new() { Text = "Ghi vào Excel", Width = 150, Height = 30, DialogResult = DialogResult.OK };
    private readonly Button _cancelButton = new() { Text = "Hủy", Width = 100, Height = 30, DialogResult = DialogResult.Cancel };

    private int? _itemsPerBox;

    public SizeQuantityInputDialog(
        RpcClient client,
        IReadOnlyList<string> sizes,
        IReadOnlyDictionary<string, object?> currentQuantities)
    {
        _client = client;
        _sizes = sizes;

        Text = "Nhập số lượng theo size";
        FormBorderStyle = FormBorderStyle.Sizable;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(420, Math.Min(620, 160 + sizes.Count * 32));
        MinimumSize = new Size(380, 260);

        BuildLayout(currentQuantities);

        AcceptButton = _okButton;
        CancelButton = _cancelButton;
        DialogGeometry.Attach(this, client, "size_quantity_input_dialog");
        Shown += async (_, _) => await LoadBoxSizeAsync();
    }

    public Dictionary<string, int?> Quantities { get; } = new();

    private void BuildLayout(IReadOnlyDictionary<string, object?> currentQuantities)
    {
        var grid = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            AutoScroll = true,
            Padding = new Padding(12),
        };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160));

        for (var row = 0; row < _sizes.Count; row++)
        {
            var size = _sizes[row];
            var entry = new TextBox { Width = 140 };
            if (currentQuantities.TryGetValue(size, out var value) && value is not null)
            {
                entry.Text = value.ToString();
            }
            entry.TextChanged += async (_, _) => await RefreshSummaryAsync();

            grid.Controls.Add(new Label
            {
                Text = size,
                AutoSize = true,
                Padding = new Padding(0, 6, 0, 0),
            }, 0, row);
            grid.Controls.Add(entry, 1, row);
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));

            _entries[size] = entry;
        }

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 46,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(8),
        };
        buttons.Controls.Add(_okButton);
        buttons.Controls.Add(_cancelButton);

        _okButton.Click += async (_, _) => await AcceptAsync();

        Controls.Add(grid);
        Controls.Add(_summaryLabel);
        Controls.Add(buttons);
    }

    private async Task LoadBoxSizeAsync()
    {
        try
        {
            var result = await _client.CallAsync<ItemsPerBoxResult>(
                "quantity.read_items_per_box", new { });
            _itemsPerBox = result.items_per_box;
            await RefreshSummaryAsync();
        }
        catch (RpcException)
        {
        }
    }

    private Dictionary<string, string> RawQuantities() =>
        _entries.ToDictionary(pair => pair.Key, pair => pair.Value.Text);

    private async Task RefreshSummaryAsync()
    {
        try
        {
            var summary = await _client.CallAsync<BoxSummaryResult>(
                "quantity.compute_summary",
                new { raw_quantities = RawQuantities(), items_per_box = _itemsPerBox });

            _summaryLabel.Text = summary.items_per_box is null
                ? $"Tổng: {summary.total_qty:N0} pcs - chưa biết số cái mỗi thùng"
                : $"Tổng: {summary.total_qty:N0} pcs → {summary.total_boxes} thùng " +
                  $"({summary.full_boxes} nguyên + {summary.combined_boxes} ghép)";
        }
        catch (RpcException)
        {
        }
    }

    private async Task AcceptAsync()
    {
        try
        {
            var validation = await _client.CallAsync<ValidateQuantitiesResult>(
                "quantity.validate", new { raw_quantities = RawQuantities() });

            if (validation.error is not null)
            {
                DialogResult = DialogResult.None;
                MessageBox.Show(this, validation.error.message,
                    "Lỗi Validation", MessageBoxButtons.OK, MessageBoxIcon.Error);
                if (_entries.TryGetValue(validation.error.size, out var entry)) entry.Focus();
                return;
            }
        }
        catch (RpcException error)
        {
            DialogResult = DialogResult.None;
            UiError.Show(this, error);
            return;
        }

        Quantities.Clear();
        foreach (var pair in _entries)
        {
            var text = pair.Value.Text.Trim();
            if (text.Length == 0) continue;
            Quantities[pair.Key] = int.TryParse(text, out var parsed) ? parsed : null;
        }

        DialogResult = DialogResult.OK;
        Close();
    }
}
