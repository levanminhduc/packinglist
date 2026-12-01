namespace ExcelController.UI.Dialogs;

public sealed class SheetRenameDialog : Form
{
    private readonly TextBox _input = new() { Width = 280 };
    private readonly Button _okButton = new() { Text = "Đổi tên", Width = 110, Height = 30 };
    private readonly Button _cancelButton = new() { Text = "Hủy", Width = 100, Height = 30, DialogResult = DialogResult.Cancel };
    private readonly IReadOnlyCollection<string> _existingNames;

    public SheetRenameDialog(string currentName, IReadOnlyCollection<string> existingNames)
    {
        _existingNames = existingNames;
        OldName = currentName;

        Text = "Đổi tên sheet";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(380, 150);

        var body = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            Padding = new Padding(14),
        };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        body.Controls.Add(new Label { Text = "Sheet:", AutoSize = true, Padding = new Padding(0, 6, 0, 0) }, 0, 0);
        body.Controls.Add(new Label { Text = currentName, AutoSize = true, Padding = new Padding(0, 6, 0, 0) }, 1, 0);
        body.Controls.Add(new Label { Text = "Tên mới:", AutoSize = true, Padding = new Padding(0, 6, 0, 0) }, 0, 1);
        body.Controls.Add(_input, 1, 1);

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 46,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(8),
        };
        buttons.Controls.Add(_okButton);
        buttons.Controls.Add(_cancelButton);

        _input.Text = currentName;
        _okButton.Click += (_, _) => Accept();

        Controls.Add(body);
        Controls.Add(buttons);

        AcceptButton = _okButton;
        CancelButton = _cancelButton;
    }

    public string OldName { get; }

    public string NewName { get; private set; } = "";

    private void Accept()
    {
        var value = _input.Text.Trim();

        if (value.Length == 0)
        {
            MessageBox.Show(this, "Tên sheet không được rỗng",
                "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (!value.Equals(OldName, StringComparison.OrdinalIgnoreCase) &&
            _existingNames.Any(n => n.Equals(value, StringComparison.OrdinalIgnoreCase)))
        {
            MessageBox.Show(this, $"Sheet '{value}' đã tồn tại",
                "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        NewName = value;
        DialogResult = DialogResult.OK;
        Close();
    }
}
