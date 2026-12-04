namespace ExcelController.UI;

public enum SaveChoice
{
    Save,
    DontSave,
    Cancel,
}

public enum StyleMismatchChoice
{
    SkipMismatched,
    ImportAll,
    Cancel,
}

public static class UiMessage
{
    public static void Info(IWin32Window owner, string text) =>
        MessageBox.Show(owner, text, "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

    public static void Warn(IWin32Window owner, string text) =>
        MessageBox.Show(owner, text, "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);

    public static void Error(IWin32Window owner, string text) =>
        MessageBox.Show(owner, text, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);

    public static bool Confirm(IWin32Window owner, string text) =>
        MessageBox.Show(owner, text, "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
            == DialogResult.Yes;

    public static SaveChoice AskSaveOnExit(IWin32Window owner)
    {
        var save = new TaskDialogButton("Lưu");
        var dontSave = new TaskDialogButton("Không lưu");
        var cancel = new TaskDialogButton("Hủy");
        var page = new TaskDialogPage
        {
            Caption = "Xác nhận",
            Heading = "Bạn có muốn lưu thay đổi vào file Excel không?",
            Text = "Excel vẫn mở sau khi đóng ứng dụng.",
            AllowCancel = true,
            Buttons = { save, dontSave, cancel },
        };

        var pressed = TaskDialog.ShowDialog(owner, page);
        if (pressed == save) return SaveChoice.Save;
        if (pressed == dontSave) return SaveChoice.DontSave;
        return SaveChoice.Cancel;
    }

    public static StyleMismatchChoice AskStyleMismatch(IWin32Window owner, string text)
    {
        var skip = new TaskDialogButton("Bỏ file lệch mã");
        var importAll = new TaskDialogButton("Vẫn nhập hết");
        var cancel = new TaskDialogButton("Hủy");
        var page = new TaskDialogPage
        {
            Caption = "Cảnh báo",
            Heading = "Có file PDF khác mã hàng với file Excel đang mở",
            Text = text,
            Icon = TaskDialogIcon.Warning,
            AllowCancel = true,
            Buttons = { skip, importAll, cancel },
        };

        var pressed = TaskDialog.ShowDialog(owner, page);
        if (pressed == skip) return StyleMismatchChoice.SkipMismatched;
        if (pressed == importAll) return StyleMismatchChoice.ImportAll;
        return StyleMismatchChoice.Cancel;
    }
}
