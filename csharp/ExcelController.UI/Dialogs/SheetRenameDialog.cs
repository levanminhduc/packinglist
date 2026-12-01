namespace ExcelController.UI.Dialogs;

public sealed class SheetRenameDialog : DialogBase
{
    private readonly TextBox _input = new() { Width = 280 };
    private readonly IReadOnlyCollection<string> _existingNames;

    public SheetRenameDialog(string currentName, IReadOnlyCollection<string> existingNames)
        : base("Đổi tên sheet")
    {
        _existingNames = existingNames;
        OldName = currentName;

        var current = UiControls.ValueLabel();
        current.Text = currentName;

        AddField("Sheet:", current);
        AddField("Tên mới:", _input);

        var ok = UiControls.Button("Đổi tên", "Đổi tên sheet", ButtonKind.Dialog);
        var cancel = UiControls.Button("Hủy", "Đóng mà không đổi tên", ButtonKind.Dialog);
        cancel.DialogResult = DialogResult.Cancel;
        ok.Click += (_, _) => Accept();
        SetButtons(ok, cancel);

        _input.Text = currentName;
    }

    public string OldName { get; }

    public string NewName { get; private set; } = "";

    private void Accept()
    {
        var value = _input.Text.Trim();

        if (value.Length == 0)
        {
            UiMessage.Warn(this, "Tên sheet không được rỗng");
            return;
        }

        if (!value.Equals(OldName, StringComparison.OrdinalIgnoreCase) &&
            _existingNames.Any(n => n.Equals(value, StringComparison.OrdinalIgnoreCase)))
        {
            UiMessage.Warn(this, $"Sheet '{value}' đã tồn tại");
            return;
        }

        NewName = value;
        DialogResult = DialogResult.OK;
        Close();
    }
}
