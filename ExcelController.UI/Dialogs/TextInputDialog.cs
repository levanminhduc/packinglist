using ExcelController.Ipc;

namespace ExcelController.UI.Dialogs;

public sealed class TextInputDialog : Form
{
    private readonly RpcClient _client;
    private readonly string _validateMethod;
    private readonly string _paramName;
    private readonly TextBox _input = new() { Width = 300 };
    private readonly Label _currentLabel = new() { AutoSize = true, ForeColor = Color.Blue };
    private readonly Button _okButton = new() { Text = "Đồng ý", Width = 110, Height = 30 };
    private readonly Button _cancelButton = new() { Text = "Hủy", Width = 100, Height = 30, DialogResult = DialogResult.Cancel };

    private TextInputDialog(
        RpcClient client,
        string title,
        string prompt,
        string currentValue,
        string validateMethod,
        string paramName)
    {
        _client = client;
        _validateMethod = validateMethod;
        _paramName = paramName;

        Text = title;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(400, 170);

        var body = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            Padding = new Padding(14),
        };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        body.Controls.Add(new Label { Text = "Hiện tại:", AutoSize = true, Padding = new Padding(0, 6, 0, 0) }, 0, 0);
        body.Controls.Add(_currentLabel, 1, 0);
        body.Controls.Add(new Label { Text = prompt, AutoSize = true, Padding = new Padding(0, 6, 0, 0) }, 0, 1);
        body.Controls.Add(_input, 1, 1);

        _currentLabel.Text = string.IsNullOrEmpty(currentValue) ? "Chưa có" : currentValue;
        _currentLabel.ForeColor = string.IsNullOrEmpty(currentValue) ? Color.Gray : Color.Blue;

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

        Controls.Add(body);
        Controls.Add(buttons);

        AcceptButton = _okButton;
        CancelButton = _cancelButton;
    }

    public string Value { get; private set; } = "";

    public static TextInputDialog ForPo(RpcClient client, string currentPo) =>
        new(client, "Cập nhật PO", "PO mới:", currentPo, "po.validate", "po");

    public static TextInputDialog ForColor(RpcClient client, string currentColor) =>
        new(client, "Cập nhật Màu", "Màu mới:", currentColor, "color.validate", "color");

    private async Task AcceptAsync()
    {
        var value = _input.Text;
        try
        {
            var parameters = new Dictionary<string, object> { [_paramName] = value };
            var result = await _client.CallAsync<Dto.ValidationResult>(_validateMethod, parameters);

            if (!result.valid)
            {
                MessageBox.Show(this, result.message,
                    "Lỗi Validation", MessageBoxButtons.OK, MessageBoxIcon.Error);
                _input.Focus();
                return;
            }
        }
        catch (RpcException error)
        {
            UiError.Show(this, error);
            return;
        }

        Value = value;
        DialogResult = DialogResult.OK;
        Close();
    }
}
