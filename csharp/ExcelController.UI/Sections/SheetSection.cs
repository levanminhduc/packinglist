using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class SheetSection : SectionBase
{
    private readonly ComboBox _sheetBox = new()
    {
        DropDownStyle = ComboBoxStyle.DropDownList,
        Width = 220,
        Anchor = AnchorStyles.Left,
    };
    private readonly Button _reloadButton = UiControls.Button(
        "&Tải lại", "Tải lại danh sách sheet từ file Excel (Alt+T)");
    private readonly Button _copyButton = UiControls.Button(
        "&Sao chép sheet", "Sao chép sheet hiện tại sang sheet mới và xóa số lượng (Alt+S)");
    private readonly Button _renameButton = UiControls.Button(
        "Đổi tê&n", "Đổi tên sheet hiện tại (Alt+N)");
    private readonly Label _statusLabel = new()
    {
        ForeColor = UiTheme.Muted,
        AutoSize = true,
        TextAlign = ContentAlignment.MiddleLeft,
        Anchor = AnchorStyles.Left,
        Margin = new Padding(12, 0, 0, 0),
    };

    private bool _suppressSheetEvent;

    public SheetSection(SectionContext context) : base(context, "Chọn sheet")
    {
        UseAutoHeight();

        var row = UiControls.Row();
        row.Controls.Add(UiControls.Caption("Sheet:"));
        row.Controls.Add(_sheetBox);
        row.Controls.Add(_reloadButton);
        row.Controls.Add(_copyButton);
        row.Controls.Add(_renameButton);
        row.Controls.Add(_statusLabel);
        Controls.Add(row);

        _reloadButton.Click += async (_, _) => await ReloadSheetsAsync();
        _copyButton.Click += async (_, _) => await CopySheetAsync();
        _renameButton.Click += async (_, _) => await RenameSheetAsync();
        _sheetBox.SelectedIndexChanged += async (_, _) => await SwitchSheetAsync();

        State.WorkbookChanged += (_, _) => OnUiThread(RefreshSheetList);

        RefreshEnabled();
    }

    public Func<string, Task>? SheetCopied { get; set; }

    public override void SetBusy(bool busy)
    {
        if (busy)
        {
            _sheetBox.Enabled = false;
            _reloadButton.Enabled = false;
            _copyButton.Enabled = false;
            _renameButton.Enabled = false;
        }
        else
        {
            RefreshEnabled();
        }
    }

    private void RefreshEnabled()
    {
        var open = State.HasWorkbook;
        _sheetBox.Enabled = open;
        _reloadButton.Enabled = open;
        _copyButton.Enabled = open;
        _renameButton.Enabled = open;
    }

    private void SelectCurrentSheet()
    {
        _suppressSheetEvent = true;
        try
        {
            if (State.CurrentSheet is not null) _sheetBox.SelectedItem = State.CurrentSheet;
        }
        finally
        {
            _suppressSheetEvent = false;
        }
    }

    private void RefreshSheetList()
    {
        _suppressSheetEvent = true;
        try
        {
            _sheetBox.Items.Clear();
            foreach (var name in State.SheetNames) _sheetBox.Items.Add(name);
            if (State.CurrentSheet is not null) _sheetBox.SelectedItem = State.CurrentSheet;
        }
        finally
        {
            _suppressSheetEvent = false;
        }

        _statusLabel.Text = State.SheetNames.Count == 0
            ? ""
            : $"{State.SheetNames.Count} sheet";
        RefreshEnabled();
    }

    private Task ReloadSheetsAsync() => RunGuardedAsync(async () =>
    {
        var result = await Context.Backend.Client.CallAsync<SheetListResult>(
            "session.reload_sheets", new { });
        State.SetSheetNames(result.sheet_names);
        State.SetCurrentSheet(result.current_sheet);
        SetStatus("Đã tải lại danh sách sheet");
    });

    private async Task CopySheetAsync()
    {
        if (!RequireWorkbook()) return;

        CopySheetResult? copied = null;
        await RunGuardedWaitAsync("sao chép sheet", async () =>
        {
            copied = await Context.Backend.Client.CallAsync<CopySheetResult>(
                "session.copy_sheet", new { sheet_name = State.CurrentSheet });
            State.SetSheetNames(copied.sheet_names);
        });

        if (copied is null) return;

        var sheetName = copied.new_sheet_name;
        var notDone = new List<string>();

        using (var dialog = new Dialogs.SheetRenameDialog(sheetName, State.SheetNames))
        {
            if (dialog.ShowDialog(this) != DialogResult.OK)
            {
                SetStatus($"Đã tạo sheet '{sheetName}' - chưa xóa số lượng");
                await ReloadSheetsAsync();
                return;
            }

            if (!dialog.NewName.Equals(sheetName, StringComparison.Ordinal))
            {
                var renamedTo = dialog.NewName;
                var renamed = await RunGuardedWaitAsync("đổi tên sheet mới", async () =>
                {
                    var result = await Context.Backend.Client.CallAsync<SheetListResult>(
                        "session.rename_sheet",
                        new { old_name = sheetName, new_name = renamedTo });
                    State.SetSheetNames(result.sheet_names);
                });
                if (renamed) sheetName = renamedTo;
                else notDone.Add($"đổi tên sheet mới (vẫn giữ tên '{sheetName}')");
            }
        }

        var preparedOk = await RunGuardedWaitAsync("xóa số lượng trên sheet mới", async () =>
        {
            var prepared = await Context.Backend.Client.CallAsync<PrepareCopiedSheetResult>(
                "session.prepare_copied_sheet", new { sheet_name = sheetName });

            State.SetSheetNames(prepared.sheet_names);
            State.SetCurrentSheet(prepared.current_sheet);
            RefreshSheetList();

            if (SheetCopied is not null) await SheetCopied(sheetName);
            if (Context.SheetChanged is not null) await Context.SheetChanged();

            SetStatus(string.IsNullOrWhiteSpace(prepared.warning)
                ? $"Đã sao chép sang '{sheetName}' | Xóa {prepared.cleared_count} ô số lượng"
                : prepared.warning);
        });

        if (!preparedOk) notDone.Add("xóa số lượng trên sheet mới");

        if (notDone.Count == 0) return;

        SetStatus($"Đã tạo sheet '{sheetName}' - chưa làm: {string.Join("; ", notDone)}");
        UiMessage.Warn(this,
            $"Đã tạo sheet '{sheetName}' nhưng còn bước chưa làm:\n\n- "
            + string.Join("\n- ", notDone));
    }

    private async Task RenameSheetAsync()
    {
        if (!RequireWorkbook()) return;
        if (State.CurrentSheet is not string currentSheet) return;

        using var dialog = new Dialogs.SheetRenameDialog(currentSheet, State.SheetNames);
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        await RunGuardedAsync(async () =>
        {
            var result = await Context.Backend.Client.CallAsync<SheetListResult>(
                "session.rename_sheet",
                new { old_name = dialog.OldName, new_name = dialog.NewName });
            State.SetSheetNames(result.sheet_names);
            State.SetCurrentSheet(result.current_sheet);
            RefreshSheetList();
            SetStatus($"Đã đổi tên sheet thành {dialog.NewName}");
        });
    }

    private async Task SwitchSheetAsync()
    {
        if (_suppressSheetEvent) return;
        if (_sheetBox.SelectedItem is not string sheetName) return;
        if (sheetName == State.CurrentSheet) return;

        await RunGuardedAsync(async () =>
        {
            var result = await Context.Backend.Client.CallAsync<SwitchSheetResult>(
                "session.switch_sheet", new { sheet_name = sheetName });
            State.SetCurrentSheet(result.current_sheet);
            if (Context.SheetChanged is not null) await Context.SheetChanged();
        });

        if (State.CurrentSheet != sheetName) SelectCurrentSheet();
    }
}
