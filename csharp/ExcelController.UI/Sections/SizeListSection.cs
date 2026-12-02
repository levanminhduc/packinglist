using ExcelController.Ipc;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class SizeListSection : SectionBase, ISizeSelection
{
    private const int AutoSaveDelayMs = 10000;
    private const int AutoSaveRetryMs = 1000;
    private const int SummaryDelayMs = 300;
    private static readonly TimeSpan FlushWait = TimeSpan.FromSeconds(15);
    private const int CellLogicalWidth = 140;
    private const int CellHeight = 32;

    private readonly Panel _gridHost = new() { Dock = DockStyle.Fill, AutoScroll = true };
    private readonly TableLayoutPanel _grid = new()
    {
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        ColumnCount = 1,
        GrowStyle = TableLayoutPanelGrowStyle.AddRows,
    };
    private readonly List<Control> _cells = new();
    private readonly Dictionary<string, CheckBox> _checkBoxes = new();
    private readonly Dictionary<string, TextBox> _entries = new();

    private readonly Button _selectAllButton = UiControls.Button(
        "C&họn tất cả", "Tick tất cả size trong danh sách (Alt+H)");
    private readonly Button _clearAllButton = UiControls.Button(
        "&Bỏ chọn tất cả", "Bỏ tick tất cả size (Alt+B)");
    private readonly Button _refreshButton = UiControls.Button(
        "&Làm mới số liệu", "Đọc lại size, số lượng và layout thùng từ Excel (Alt+L)");
    private readonly Label _countLabel = UiControls.ValueLabel();
    private readonly Label _saveLabel = UiControls.ValueLabel();
    private readonly Label _layoutWarning = new()
    {
        Dock = DockStyle.Top,
        Height = 22,
        ForeColor = UiTheme.Danger,
        Visible = false,
    };

    private readonly System.Windows.Forms.Timer _autoSaveTimer = new() { Interval = AutoSaveDelayMs };
    private readonly System.Windows.Forms.Timer _summaryTimer = new() { Interval = SummaryDelayMs };
    private List<string> _renderedSizes = new();
    private int? _itemsPerBox;
    private bool _suppressChangeEvents;
    private bool _dirty;
    private long _editVersion;
    private string? _editFile;

    public SizeListSection(SectionContext context) : base(context, "Size và số lượng")
    {
        _countLabel.Text = "Chưa quét size";
        _countLabel.ForeColor = UiTheme.Muted;
        _countLabel.Margin = new Padding(16, 0, 16, 0);

        var bar = UiControls.Row();
        bar.Dock = DockStyle.Top;
        bar.Controls.Add(_selectAllButton);
        bar.Controls.Add(_clearAllButton);
        bar.Controls.Add(_refreshButton);
        bar.Controls.Add(_countLabel);
        bar.Controls.Add(_saveLabel);

        _gridHost.SizeChanged += (_, _) => ReflowGrid();

        _gridHost.Controls.Add(_grid);
        Controls.Add(_gridHost);
        Controls.Add(_layoutWarning);
        Controls.Add(bar);

        _selectAllButton.Click += (_, _) => SetAllChecked(true);
        _clearAllButton.Click += (_, _) => SetAllChecked(false);
        _refreshButton.Click += async (_, _) => await RunGuardedAsync(ReloadCoreAsync);
        _autoSaveTimer.Tick += async (_, _) => await AutoSaveAsync();
        _summaryTimer.Tick += async (_, _) => await RefreshSummaryAsync();

        State.SizesChanged += (_, _) => OnUiThread(() =>
        {
            if (_renderedSizes.SequenceEqual(State.Sizes)) return;
            RebuildRows(State.Sizes);
        });
        State.WorkbookChanged += (_, _) => OnUiThread(() =>
        {
            if (!State.HasWorkbook) ResetPendingWork();
        });
    }

    public override Task OnWorkbookChangedAsync()
    {
        ResetPendingWork();
        return ReloadCoreAsync();
    }

    public override Task OnSheetChangedAsync()
    {
        ResetPendingWork();
        return ReloadCoreAsync();
    }

    public override void SetBusy(bool busy)
    {
        _selectAllButton.Enabled = !busy;
        _clearAllButton.Enabled = !busy;
        _refreshButton.Enabled = !busy;
    }

    public List<string> SelectedSizes() =>
        _checkBoxes.Where(pair => pair.Value.Checked).Select(pair => pair.Key).ToList();

    public Dictionary<string, string> RawQuantities() =>
        _entries.ToDictionary(pair => pair.Key, pair => pair.Value.Text);

    public Task ReloadAsync() => RunGuardedAsync(ReloadCoreAsync);

    public void DiscardPendingEdits() => ResetPendingWork();

    public void LoadFromExcel(IReadOnlyList<string> sizes, IReadOnlyDictionary<string, int> quantities)
    {
        RebuildRows(sizes, keepInput: false);

        _suppressChangeEvents = true;
        try
        {
            foreach (var pair in quantities)
            {
                if (!_entries.TryGetValue(pair.Key, out var entry)) continue;
                entry.Text = pair.Value.ToString();
                _checkBoxes[pair.Key].Checked = true;
            }
        }
        finally
        {
            _suppressChangeEvents = false;
        }

        ResetPendingWork();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _autoSaveTimer.Dispose();
            _summaryTimer.Dispose();
        }
        base.Dispose(disposing);
    }

    private void SetAllChecked(bool value)
    {
        _suppressChangeEvents = true;
        try
        {
            foreach (var check in _checkBoxes.Values) check.Checked = value;
        }
        finally
        {
            _suppressChangeEvents = false;
        }
        OnInputChanged();
    }

    private void RebuildRows(IReadOnlyList<string> sizes, bool keepInput = true)
    {
        var checkedSizes = keepInput ? SelectedSizes().ToHashSet() : new HashSet<string>();
        var typed = keepInput
            ? RawQuantities()
            : new Dictionary<string, string>();

        _renderedSizes = sizes.ToList();
        UpdateCountLabel(sizes.Count);

        _suppressChangeEvents = true;
        _grid.SuspendLayout();
        try
        {
            foreach (Control child in _grid.Controls) child.Dispose();
            _grid.Controls.Clear();
            _cells.Clear();
            _checkBoxes.Clear();
            _entries.Clear();
            _grid.RowStyles.Clear();
            _grid.ColumnStyles.Clear();

            if (sizes.Count == 0)
            {
                _grid.ColumnCount = 1;
                _grid.RowCount = 1;
                _grid.Controls.Add(new Label
                {
                    Text = "Không tìm thấy size nào",
                    ForeColor = UiTheme.Danger,
                    AutoSize = true,
                    Padding = new Padding(4, 8, 0, 0),
                }, 0, 0);
                return;
            }

            for (var index = 0; index < sizes.Count; index++)
            {
                var size = sizes[index];
                var cell = BuildCell(
                    size,
                    checkedSizes.Contains(size),
                    typed.TryGetValue(size, out var previous) ? previous : "");
                _cells.Add(cell);
                _grid.Controls.Add(cell);
            }

            PlaceCells(GridColumnCount());
        }
        finally
        {
            _grid.ResumeLayout();
            _suppressChangeEvents = false;
        }
    }

    private int GridColumnCount()
    {
        var cellWidth = LogicalToDeviceUnits(CellLogicalWidth);
        var scrollBar = _gridHost.VerticalScroll.Visible ? 0 : SystemInformation.VerticalScrollBarWidth;
        var usable = _gridHost.ClientSize.Width - scrollBar;
        return Math.Max(1, Math.Min(_cells.Count, usable / cellWidth));
    }

    private void ReflowGrid()
    {
        if (_cells.Count == 0) return;

        var columns = GridColumnCount();
        if (columns == _grid.ColumnCount) return;

        _grid.SuspendLayout();
        try
        {
            PlaceCells(columns);
        }
        finally
        {
            _grid.ResumeLayout();
        }
    }

    private void PlaceCells(int columns)
    {
        var cellWidth = LogicalToDeviceUnits(CellLogicalWidth);
        var rows = (_cells.Count + columns - 1) / columns;

        _grid.ColumnStyles.Clear();
        _grid.RowStyles.Clear();
        _grid.ColumnCount = columns;
        _grid.RowCount = rows;
        for (var column = 0; column < columns; column++)
        {
            _grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, cellWidth));
        }
        for (var row = 0; row < rows; row++)
        {
            _grid.RowStyles.Add(new RowStyle(SizeType.Absolute, LogicalToDeviceUnits(CellHeight + 4)));
        }

        for (var index = 0; index < _cells.Count; index++)
        {
            _grid.SetCellPosition(_cells[index], new TableLayoutPanelCellPosition(index % columns, index / columns));
        }
    }

    private Control BuildCell(string size, bool isChecked, string quantity)
    {
        var check = new CheckBox
        {
            Text = size,
            Checked = isChecked,
            AutoSize = false,
            Width = LogicalToDeviceUnits(62),
            Height = LogicalToDeviceUnits(26),
            Margin = new Padding(0, 2, 2, 0),
        };
        check.CheckedChanged += (_, _) => OnInputChanged();

        var entry = new TextBox
        {
            Width = LogicalToDeviceUnits(52),
            Margin = new Padding(0, 2, 0, 0),
            Text = quantity,
        };
        entry.TextChanged += (_, _) => OnInputChanged();

        var cell = new FlowLayoutPanel
        {
            AutoSize = false,
            Dock = DockStyle.Fill,
            Height = LogicalToDeviceUnits(CellHeight),
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Margin = new Padding(2),
        };
        cell.Controls.Add(check);
        cell.Controls.Add(entry);

        _checkBoxes[size] = check;
        _entries[size] = entry;
        return cell;
    }

    private void UpdateCountLabel(int count)
    {
        _countLabel.Text = count == 0 ? "0 size" : $"Tìm thấy {count} size";
        _countLabel.ForeColor = count == 0 ? UiTheme.Danger : UiTheme.Success;
    }

    private void ShowSaveState(string text, Color color)
    {
        _saveLabel.Text = text;
        _saveLabel.ForeColor = color;
    }

    private void ResetPendingWork()
    {
        _autoSaveTimer.Stop();
        _summaryTimer.Stop();
        _dirty = false;
        ShowSaveState("", UiTheme.Muted);
    }

    private void OnInputChanged()
    {
        if (_suppressChangeEvents) return;

        _editVersion++;
        _dirty = true;
        _editFile = State.FilePath;
        ShowSaveState("Chưa lưu", UiTheme.Info);

        _autoSaveTimer.Stop();
        _autoSaveTimer.Interval = AutoSaveDelayMs;
        _autoSaveTimer.Start();

        _summaryTimer.Stop();
        _summaryTimer.Start();
    }

    private async Task ReloadCoreAsync()
    {
        if (!State.HasWorkbook) return;

        var scanned = await Context.Backend.Client.CallAsync<ScanSizesResult>(
            "size.scan", new { });
        State.SetSizes(scanned.sizes);

        var layout = await Context.Backend.Client.CallAsync<ColumnMapResult>(
            "size.get_column_map", new { available_sizes = scanned.sizes });

        LoadFromExcel(scanned.sizes, layout.quantities);

        _layoutWarning.Visible = !layout.scan_ok;
        _layoutWarning.Text = layout.scan_ok
            ? ""
            : "Chưa đọc được layout thùng - hãy bấm Làm mới số liệu.";

        var perBox = await Context.Backend.Client.CallAsync<ItemsPerBoxResult>(
            "quantity.read_items_per_box", new { });
        _itemsPerBox = perBox.items_per_box;

        SetStatus(layout.status);
        await RefreshSummaryCoreAsync();
    }

    private async Task RefreshSummaryAsync()
    {
        _summaryTimer.Stop();
        if (!State.HasWorkbook) return;

        using var lease = Gate.TryEnterQuiet();
        if (lease is null)
        {
            _summaryTimer.Start();
            return;
        }

        try
        {
            await RefreshSummaryCoreAsync();
        }
        catch (RpcException error)
        {
            SetStatus($"Không tính được số thùng: {error.Message}");
        }
    }

    private async Task RefreshSummaryCoreAsync()
    {
        if (!State.HasWorkbook) return;

        var summary = await Context.Backend.Client.CallAsync<BoxSummaryResult>(
            "quantity.allocate",
            new { raw_quantities = RawQuantities(), items_per_box = _itemsPerBox });

        Context.BoxSummary.Show(summary);
    }

    private async Task AutoSaveAsync()
    {
        _autoSaveTimer.Stop();
        if (!State.HasWorkbook || !_dirty) return;

        if (_editFile != State.FilePath)
        {
            ResetPendingWork();
            SetStatus("Đã bỏ số lượng chưa lưu vì đã mở file khác");
            return;
        }

        using var lease = Gate.TryEnterQuiet();
        if (lease is null)
        {
            _autoSaveTimer.Interval = AutoSaveRetryMs;
            _autoSaveTimer.Start();
            return;
        }

        await SaveCoreAsync(retryOnError: true);
    }

    public async Task<bool> FlushPendingEditsAsync()
    {
        _autoSaveTimer.Stop();
        if (!State.HasWorkbook || !_dirty) return true;

        if (_editFile != State.FilePath)
        {
            ResetPendingWork();
            return true;
        }

        using var lease = await Gate.WaitEnterAsync(FlushWait);
        if (lease is null) return false;

        return await SaveCoreAsync(retryOnError: false);
    }

    public void ResumeAutoSave()
    {
        if (!_dirty) return;

        _autoSaveTimer.Stop();
        _autoSaveTimer.Interval = AutoSaveDelayMs;
        _autoSaveTimer.Start();
    }

    private async Task<bool> SaveCoreAsync(bool retryOnError)
    {
        var version = _editVersion;
        ShowSaveState("Đang lưu...", UiTheme.Muted);

        try
        {
            await RefreshSummaryCoreAsync();

            var result = await Context.Backend.Client.CallAsync<AutoSaveResult>(
                "quantity.auto_save",
                new { selected_sizes = SelectedSizes(), raw_quantities = RawQuantities() });

            if (result.status is not null) SetStatus(result.status);
            ShowSaveOutcome(result, version);
            return version == _editVersion && (result.saved || result.status is null);
        }
        catch (RpcException error)
        {
            SetStatus($"Lưu tự động lỗi: {error.Message}");
            if (!retryOnError)
            {
                ShowSaveState("Lưu lỗi - chưa lưu", UiTheme.Danger);
                return false;
            }

            ShowSaveState("Lưu tự động lỗi - sẽ thử lại", UiTheme.Danger);
            if (version == _editVersion)
            {
                _autoSaveTimer.Interval = AutoSaveDelayMs;
                _autoSaveTimer.Start();
            }
            return false;
        }
    }

    private void ShowSaveOutcome(AutoSaveResult result, long version)
    {
        if (version != _editVersion)
        {
            ShowSaveState("Chưa lưu", UiTheme.Info);
            return;
        }

        if (result.saved)
        {
            _dirty = false;
            ShowSaveState($"Đã lưu lúc {DateTime.Now:HH:mm}", UiTheme.Success);
            return;
        }

        if (result.status is null)
        {
            ShowSaveState("Chưa lưu - cần chọn size và nhập số lượng", UiTheme.Info);
            return;
        }

        ShowSaveState("Chưa lưu - xem thanh trạng thái", UiTheme.Danger);
    }
}
