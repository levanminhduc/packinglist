using ExcelController.Ipc;
using ExcelController.UI.Dto;
using ExcelController.UI.Sections;

namespace ExcelController.UI;

public sealed class MainForm : Form
{
    private const int PollIntervalMs = 3000;
    private const int SizeListMinHeight = 142;
    private const int BoxInfoMinHeight = 131;

    private readonly AppState _state = new();
    private readonly BusyGate _gate = new();
    private readonly BackendConnection _backend = new();
    private readonly UiSettings _settings = UiSettings.Load();

    private readonly TableLayoutPanel _body = new()
    {
        Dock = DockStyle.Fill,
        ColumnCount = 1,
        RowCount = 6,
        Padding = new Padding(10, 10, 10, 4),
    };
    private readonly SplitContainer _split = new()
    {
        Dock = DockStyle.Fill,
        Orientation = Orientation.Horizontal,
        FixedPanel = FixedPanel.Panel2,
        Margin = new Padding(0, 0, 0, 8),
    };
    private readonly StatusStrip _statusStrip = new();
    private readonly ToolStripStatusLabel _statusLabel = new()
    {
        Spring = true,
        TextAlign = ContentAlignment.MiddleLeft,
    };
    private readonly System.Windows.Forms.Timer _pollTimer = new() { Interval = PollIntervalMs };
    private readonly List<ISection> _sections = new();

    private SectionContext _context = null!;
    private FileSection _fileSection = null!;
    private SheetSection _sheetSection = null!;
    private FilterConfigSection _configSection = null!;
    private CurrentInfoSection _infoSection = null!;
    private ActionsSection _actionsSection = null!;
    private SizeListSection _sizeSection = null!;
    private BoxInfoSection _boxSection = null!;

    private bool _shuttingDown;
    private bool _splitRestored;
    private bool _splitAdjusting;
    private bool _userMovingSplitter;
    private int _boxHeight;

    public MainForm()
    {
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoScaleDimensions = new SizeF(96, 96);
        Text = "Excel Realtime Controller";
        MinimumSize = new Size(760, 727);
        RestoreGeometry();

        _statusStrip.Items.Add(_statusLabel);

        BuildSections();

        Controls.Add(_body);
        Controls.Add(_statusStrip);

        _gate.BusyChanged += (_, busy) => BeginInvoke(() => ApplyBusy(busy));
        _pollTimer.Tick += async (_, _) => await PollAsync();

        Load += async (_, _) => await StartBackendAsync();
        FormClosing += MainForm_FormClosing;
    }

    public void SetStatus(string text) => _statusLabel.Text = text;

    private void BuildSections()
    {
        _context = new SectionContext(_state, _backend, _gate, SetStatus)
        {
            WorkbookChanged = NotifyWorkbookChangedAsync,
            SheetChanged = NotifySheetChangedAsync,
        };

        _fileSection = new FileSection(_context);
        _sheetSection = new SheetSection(_context) { SheetCopied = CheckDuplicatesAfterCopyAsync };
        _configSection = new FilterConfigSection(_context);
        _infoSection = new CurrentInfoSection(_context);
        _sizeSection = new SizeListSection(_context);
        _boxSection = new BoxInfoSection(_context);

        _context.Sizes = _sizeSection;
        _context.BoxSummary = _boxSection;

        _actionsSection = new ActionsSection(_context);

        for (var i = 0; i < 5; i++) _body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        AddRow(_fileSection, 0);
        AddRow(_sheetSection, 1);
        AddRow(_configSection, 2);
        AddRow(_infoSection, 3);
        AddRow(_actionsSection, 4);
        _body.Controls.Add(_split, 0, 5);
        AddPanelSection(_split.Panel1, _sizeSection);
        AddPanelSection(_split.Panel2, _boxSection);

        _split.SizeChanged += (_, _) => ApplySplitLimits();
        _split.SplitterMoving += (_, _) => _userMovingSplitter = !_splitAdjusting;
        _split.SplitterMoved += (_, _) => RememberBoxHeight();
    }

    private void AddPanelSection(Control panel, Control section)
    {
        panel.Controls.Add(section);
        if (section is ISection page) _sections.Add(page);
    }

    private int SplitPanel1Min => LogicalToDeviceUnits(SizeListMinHeight);

    private int SplitPanel2Min => LogicalToDeviceUnits(BoxInfoMinHeight);

    private void ApplySplitLimits()
    {
        var panel1Min = SplitPanel1Min;
        var panel2Min = SplitPanel2Min;
        if (_split.Height < panel1Min + panel2Min + _split.SplitterWidth) return;

        _splitAdjusting = true;
        try
        {
            _split.Panel1MinSize = panel1Min;
            _split.Panel2MinSize = panel2Min;
            if (!_splitRestored)
            {
                _boxHeight = LogicalToDeviceUnits(_settings.BoxInfoHeight);
                _splitRestored = true;
            }

            var boxHeight = UiSettings.ClampBoxInfoHeight(
                _boxHeight, _split.Height, panel1Min, panel2Min, _split.SplitterWidth);
            var distance = _split.Height - boxHeight - _split.SplitterWidth;
            if (_split.SplitterDistance != distance) _split.SplitterDistance = distance;
        }
        finally
        {
            _splitAdjusting = false;
        }
    }

    private void RememberBoxHeight()
    {
        if (!_userMovingSplitter || _splitAdjusting || !_splitRestored) return;
        _userMovingSplitter = false;
        _boxHeight = _split.Panel2.Height;
    }

    private void AddRow(Control section, int row)
    {
        section.Margin = new Padding(0, 0, 0, 8);
        _body.Controls.Add(section, 0, row);
        if (section is ISection page) _sections.Add(page);
    }

    private async Task StartBackendAsync()
    {
        try
        {
            _backend.Start(PythonPath());
            _backend.DiagnosticReceived += (_, line) => Console.Error.WriteLine(line);

            await _backend.Client.CallAsync<string>("sidecar.ping", new { });
            _state.Connected = true;
            SetStatus("Sẵn sàng - Vui lòng chọn file Excel");
            await _configSection.RefreshAsync();
            _pollTimer.Start();
        }
        catch (RpcException error)
        {
            _state.Connected = false;
            SetStatus("Không kết nối được tiến trình xử lý Excel");
            UiError.Show(this, error);
        }
    }

    private static string PythonPath()
    {
        var configured = Environment.GetEnvironmentVariable("EXCELCTL_PYTHON");
        if (!string.IsNullOrWhiteSpace(configured)) return configured;

        var miniconda = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "miniconda3", "python.exe");
        return File.Exists(miniconda) ? miniconda : "python";
    }

    private void ApplyBusy(bool busy)
    {
        Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
        foreach (var section in _sections) section.SetBusy(busy);
    }

    private async Task NotifyWorkbookChangedAsync()
    {
        foreach (var section in _sections)
        {
            await UiError.GuardAsync(this, section.OnWorkbookChangedAsync);
        }
    }

    private async Task NotifySheetChangedAsync()
    {
        foreach (var section in _sections)
        {
            await UiError.GuardAsync(this, section.OnSheetChangedAsync);
        }
    }

    private async Task CheckDuplicatesAfterCopyAsync(string newSheetName)
    {
        var result = await _backend.Client.CallAsync<DuplicatesResult>(
            "size.detect_duplicates", new { });

        if (result.duplicates.Count == 0) return;

        var lines = result.duplicates
            .Select(pair => $"  Size {pair.Key}: dòng {string.Join(", ", pair.Value)}");

        var confirmed = UiMessage.Confirm(this,
            $"Sheet '{newSheetName}' có {result.duplicates.Count} size bị trùng:\n\n" +
            string.Join("\n", lines) +
            "\n\nXóa các dòng trùng (giữ lại dòng đầu tiên của mỗi size)?");

        if (!confirmed)
        {
            SetStatus($"Sheet mới có {result.duplicates.Count} size trùng - chưa xử lý");
            return;
        }

        var rows = result.duplicates.Values.SelectMany(r => r.Skip(1)).ToList();
        var deleted = await _backend.Client.CallAsync<DeletedRowsResult>(
            "size.delete_duplicate_rows", new { rows });
        SetStatus($"Đã xóa {deleted.deleted_count} dòng trùng trên sheet mới");
    }

    private async Task PollAsync()
    {
        if (_shuttingDown || !_state.HasWorkbook) return;

        using var lease = _gate.TryEnterQuiet();
        if (lease is null) return;

        try
        {
            var result = await _backend.Client.CallAsync<PollResult>("session.poll", new { });
            if (result.workbook_alive == false)
            {
                ForgetTheClosedWorkbook();
                return;
            }
            if (result.sheet_names is not null) _state.SetSheetNames(result.sheet_names);
            if (result.sizes is not null) _state.SetSizes(result.sizes);
        }
        catch (RpcException error) when (error.Code is "SIDECAR_GONE")
        {
            _pollTimer.Stop();
            _state.Connected = false;
            SetStatus("Mất kết nối tiến trình xử lý Excel");
        }
        catch (RpcException error) when (
            error.Code is "NO_WORKBOOK" or "WORKBOOK_GONE" or "EXCEL_GONE")
        {
            ForgetTheClosedWorkbook();
        }
        catch (RpcException)
        {
        }
    }

    private void ForgetTheClosedWorkbook()
    {
        _state.Clear();
        SetStatus("Excel đã đóng file - Vui lòng mở lại file");
    }

    private void RestoreGeometry()
    {
        StartPosition = _settings.Left >= 0 && _settings.Top >= 0
            ? FormStartPosition.Manual
            : FormStartPosition.CenterScreen;

        Size = new Size(_settings.Width, _settings.Height);
        if (StartPosition == FormStartPosition.Manual)
        {
            Location = new Point(_settings.Left, _settings.Top);
        }
        if (_settings.Maximized) WindowState = FormWindowState.Maximized;
    }

    private void SaveGeometry()
    {
        _settings.Maximized = WindowState == FormWindowState.Maximized;
        var bounds = WindowState == FormWindowState.Normal ? Bounds : RestoreBounds;
        _settings.Width = bounds.Width;
        _settings.Height = bounds.Height;
        _settings.Left = bounds.Left;
        _settings.Top = bounds.Top;
        if (_splitRestored)
        {
            _settings.BoxInfoHeight = (int)Math.Round(_boxHeight * 96.0 / DeviceDpi);
        }
        _settings.Save();
    }

    private async void MainForm_FormClosing(object? sender, FormClosingEventArgs e)
    {
        if (_shuttingDown) return;

        var saveChanges = false;
        if (_state.HasWorkbook)
        {
            var choice = UiMessage.AskSaveOnExit(this);

            if (choice == SaveChoice.Cancel)
            {
                e.Cancel = true;
                return;
            }

            saveChanges = choice == SaveChoice.Save;
        }

        e.Cancel = true;
        _shuttingDown = true;
        _pollTimer.Stop();
        SaveGeometry();
        SetStatus("Đang nhả workbook (Excel vẫn mở)...");

        if (saveChanges && !await _sizeSection.FlushPendingEditsAsync())
        {
            var closeAnyway = UiMessage.Confirm(this,
                "Số lượng vừa nhập CHƯA được ghi vào Excel " +
                "(ứng dụng đang bận hoặc việc lưu bị lỗi - xem thanh trạng thái).\n\n" +
                "Nếu đóng ngay, các số lượng đó sẽ mất.\n\n" +
                "Vẫn đóng ứng dụng?");

            if (!closeAnyway)
            {
                _shuttingDown = false;
                _pollTimer.Start();
                _sizeSection.ResumeAutoSave();
                SetStatus("Đã hủy đóng ứng dụng - số lượng vừa nhập chưa được ghi vào Excel");
                return;
            }
        }

        var saveError = await _backend.ShutdownAsync(saveChanges);
        if (saveChanges && saveError is not null)
        {
            UiMessage.Warn(this,
                "File Excel CHƯA được lưu và vẫn đang mở trong Excel.\n\n" + saveError);
        }

        await _backend.DisposeAsync();

        Close();
    }
}
