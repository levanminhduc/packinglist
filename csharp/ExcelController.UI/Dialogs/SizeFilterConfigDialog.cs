using ExcelController.Ipc;

namespace ExcelController.UI.Dialogs;

public sealed class SizeFilterConfigDialog : Form
{
    private readonly RpcClient _client;
    private readonly TextBox _column = new() { Width = 100 };
    private readonly NumericUpDown _startRow = new() { Minimum = 1, Maximum = 100000, Width = 100 };
    private readonly NumericUpDown _endRow = new() { Minimum = 1, Maximum = 100000, Width = 100 };
    private readonly TextBox _sheetName = new() { Width = 200 };
    private readonly Button _okButton = new() { Text = "Lưu", Width = 110, Height = 30 };
    private readonly Button _cancelButton = new() { Text = "Hủy", Width = 100, Height = 30, DialogResult = DialogResult.Cancel };

    public SizeFilterConfigDialog(RpcClient client)
    {
        _client = client;

        Text = "Cấu hình lọc size";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(400, 220);

        var body = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            Padding = new Padding(14),
        };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        AddRow(body, 0, "Cột size:", _column);
        AddRow(body, 1, "Dòng bắt đầu:", _startRow);
        AddRow(body, 2, "Dòng kết thúc:", _endRow);
        AddRow(body, 3, "Tên sheet mặc định:", _sheetName);

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 46,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(8),
        };
        buttons.Controls.Add(_okButton);
        buttons.Controls.Add(_cancelButton);

        _okButton.Click += async (_, _) => await SaveAsync();

        Controls.Add(body);
        Controls.Add(buttons);

        AcceptButton = _okButton;
        CancelButton = _cancelButton;
        Shown += async (_, _) => await LoadAsync();
    }

    private static void AddRow(TableLayoutPanel body, int row, string label, Control field)
    {
        body.Controls.Add(new Label
        {
            Text = label,
            AutoSize = true,
            Padding = new Padding(0, 6, 0, 0),
        }, 0, row);
        body.Controls.Add(field, 1, row);
        body.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
    }

    private sealed record ConfigResult(SizeFilterSection size_filter);

    private sealed record SizeFilterSection(
        string column, int start_row, int end_row, string sheet_name);

    private async Task LoadAsync()
    {
        try
        {
            var config = await _client.CallAsync<ConfigResult>("config.get", new { });
            _column.Text = config.size_filter.column;
            _startRow.Value = config.size_filter.start_row;
            _endRow.Value = config.size_filter.end_row;
            _sheetName.Text = config.size_filter.sheet_name;
        }
        catch (RpcException error)
        {
            UiError.Show(this, error);
        }
    }

    private async Task SaveAsync()
    {
        if (_endRow.Value < _startRow.Value)
        {
            MessageBox.Show(this, "Dòng kết thúc phải lớn hơn hoặc bằng dòng bắt đầu",
                "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            await _client.CallAsync<object>("config.set", new
            {
                section = "size_filter",
                values = new
                {
                    column = _column.Text.Trim().ToUpperInvariant(),
                    start_row = (int)_startRow.Value,
                    end_row = (int)_endRow.Value,
                    sheet_name = _sheetName.Text.Trim(),
                },
            });

            DialogResult = DialogResult.OK;
            Close();
        }
        catch (RpcException error)
        {
            UiError.Show(this, error);
        }
    }
}
