using ExcelController.Ipc;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Dialogs;

public sealed class SizeFilterConfigDialog : DialogBase
{
    private readonly RpcClient _client;
    private readonly TextBox _column = new() { Width = 100 };
    private readonly NumericUpDown _startRow = new() { Minimum = 1, Maximum = 100000, Width = 100 };
    private readonly NumericUpDown _endRow = new() { Minimum = 1, Maximum = 100000, Width = 100 };
    private readonly TextBox _sheetName = new() { Width = 200 };

    public SizeFilterConfigDialog(RpcClient client) : base("Cấu hình lọc size")
    {
        _client = client;

        AddField("Cột size:", _column);
        AddField("Dòng bắt đầu:", _startRow);
        AddField("Dòng kết thúc:", _endRow);
        AddField("Tên sheet mặc định:", _sheetName);

        var ok = UiControls.Button("Lưu", "Lưu cấu hình lọc size", ButtonKind.Dialog);
        var cancel = UiControls.Button("Hủy", "Đóng mà không lưu", ButtonKind.Dialog);
        cancel.DialogResult = DialogResult.Cancel;
        ok.Click += async (_, _) => await SaveAsync();
        SetButtons(ok, cancel);

        Shown += async (_, _) => await LoadAsync();
    }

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
            UiMessage.Warn(this, "Dòng kết thúc phải lớn hơn hoặc bằng dòng bắt đầu");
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
