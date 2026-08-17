using ExcelController.Ipc;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class SizeListSection : SectionBase, ISizeSelection
{
    private const int AutoSaveDelayMs = 10000;
    private const int Columns = 5;
    private const int CellHeight = 32;

    private readonly TableLayoutPanel _grid = new()
    {
        Dock = DockStyle.Fill,
        AutoScroll = true,
        ColumnCount = Columns,
        GrowStyle = TableLayoutPanelGrowStyle.AddRows,
    };
    private readonly Dictionary<string, CheckBox> _checkBoxes = new();
    private readonly Dictionary<string, TextBox> _entries = new();

    private readonly Button _selectAllButton = new() { Text = "✓ Chọn tất cả", Width = 130, Height = 30 };
    private readonly Button _clearAllButton = new() { Text = "✗ Bỏ chọn tất cả", Width = 150, Height = 30 };
    private readonly Button _refreshButton = new() { Text = "🔄 Refresh Số Liệu", Width = 170, Height = 30 };
    private readonly Label _countLabel = new()
    {
        Text = "Chưa quét sizes",
        ForeColor = Color.Gray,
        AutoSize = true,
        Padding = new Padding(16, 7, 0, 0),
    };
    private readonly Label _layoutWarning = new()
    {
        Dock = DockStyle.Top,
        Height = 22,
        ForeColor = Color.FromArgb(198, 40, 40),
        Visible = false,
    };

    private readonly System.Windows.Forms.Timer _autoSaveTimer = new() { Interval = AutoSaveDelayMs };
    private List<string> _renderedSizes = new();
    private int? _itemsPerBox;
    private bool _suppressChangeEvents;

    public SizeListSection(SectionContext context) : base(context, "Chọn Sizes để Hiển thị")
    {
        var bar = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 38,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
        };
        bar.Controls.Add(_selectAllButton);
        bar.Controls.Add(_clearAllButton);
        bar.Controls.Add(_refreshButton);
        bar.Controls.Add(_countLabel);

        for (var i = 0; i < Columns; i++)
        {
            _grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f / Columns));
        }

        Controls.Add(_grid);
        Controls.Add(_layoutWarning);
        Controls.Add(bar);

        _selectAllButton.Click += (_, _) => SetAllChecked(true);
        _clearAllButton.Click += (_, _) => SetAllChecked(false);
        _refreshButton.Click += async (_, _) => await RunGuardedAsync(ReloadCoreAsync);
        _autoSaveTimer.Tick += async (_, _) => await AutoSaveAsync();

        State.SizesChanged += (_, _) => BeginInvoke(() =>
        {
            if (_renderedSizes.SequenceEqual(State.Sizes)) return;
            RebuildRows(State.Sizes);
        });
    }

    public override Task OnWorkbookChangedAsync() => ReloadCoreAsync();

    public override Task OnSheetChangedAsync() => ReloadCoreAsync();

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

    public void StopAutoSave() => _autoSaveTimer.Stop();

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
            _checkBoxes.Clear();
            _entries.Clear();
            _grid.RowStyles.Clear();

            if (sizes.Count == 0)
            {
                _grid.RowCount = 1;
                _grid.Controls.Add(new Label
                {
                    Text = "Không tìm thấy size nào",
                    ForeColor = Color.Red,
                    AutoSize = true,
                    Padding = new Padding(4, 8, 0, 0),
                }, 0, 0);
                return;
            }

            _grid.RowCount = (sizes.Count + Columns - 1) / Columns;

            for (var index = 0; index < sizes.Count; index++)
            {
                var size = sizes[index];

                var check = new CheckBox
                {
                    Text = size,
                    Checked = checkedSizes.Contains(size),
                    AutoSize = false,
                    Width = 74,
                    Height = 26,
                    Margin = new Padding(0, 2, 4, 0),
                };
                check.CheckedChanged += (_, _) => OnInputChanged();

                var entry = new TextBox { Width = 56, Margin = new Padding(0, 2, 0, 0) };
                if (typed.TryGetValue(size, out var previous)) entry.Text = previous;
                entry.TextChanged += (_, _) => OnInputChanged();

                var cell = new FlowLayoutPanel
                {
                    AutoSize = false,
                    Dock = DockStyle.Fill,
                    Height = CellHeight,
                    FlowDirection = FlowDirection.LeftToRight,
                    WrapContents = false,
                    Margin = new Padding(2),
                };
                cell.Controls.Add(check);
                cell.Controls.Add(entry);

                _grid.Controls.Add(cell, index % Columns, index / Columns);

                _checkBoxes[size] = check;
                _entries[size] = entry;
            }

            for (var row = 0; row < _grid.RowCount; row++)
            {
                _grid.RowStyles.Add(new RowStyle(SizeType.Absolute, CellHeight + 4));
            }
        }
        finally
        {
            _grid.ResumeLayout();
            _suppressChangeEvents = false;
        }
    }

    private void UpdateCountLabel(int count)
    {
        _countLabel.Text = count == 0 ? "0 sizes" : $"Tìm thấy {count} sizes";
        _countLabel.ForeColor = count == 0 ? Color.Red : Color.FromArgb(46, 125, 50);
    }

    private void OnInputChanged()
    {
        if (_suppressChangeEvents) return;
        _autoSaveTimer.Stop();
        _autoSaveTimer.Start();
        _ = RefreshSummaryAsync();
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
            : "⚠ Chưa đọc được layout thùng - hãy bấm 🔄 Refresh Số Liệu trước khi ghi.";

        var perBox = await Context.Backend.Client.CallAsync<ItemsPerBoxResult>(
            "quantity.read_items_per_box", new { });
        _itemsPerBox = perBox.items_per_box;

        SetStatus(layout.status);
        await RefreshSummaryCoreAsync();
    }

    private async Task RefreshSummaryAsync()
    {
        using var lease = Gate.TryEnter();
        if (lease is null) return;
        try
        {
            await RefreshSummaryCoreAsync();
        }
        catch (RpcException)
        {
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
        if (!State.HasWorkbook) return;

        using var lease = Gate.TryEnter();
        if (lease is null) return;

        try
        {
            var result = await Context.Backend.Client.CallAsync<AutoSaveResult>(
                "quantity.auto_save",
                new { selected_sizes = SelectedSizes(), raw_quantities = RawQuantities() });

            if (result.status is not null) SetStatus(result.status);
        }
        catch (RpcException)
        {
        }
    }
}
