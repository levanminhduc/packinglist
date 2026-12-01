using ExcelController.Ipc;
using ExcelController.UI.Dialogs;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class ActionsSection : FlowLayoutPanel, ISection
{
    private static readonly string[] ExportSteps =
    {
        "Đọc dữ liệu thùng từ Excel",
        "Phân tích & gộp sizes",
        "Tạo sheet mới",
        "Ghi danh sách thùng vào sheet",
        "Copy vào clipboard",
        "Hoàn tất",
    };

    private static readonly string[] ImportSteps =
    {
        "Đọc file PDF",
        "Trích xuất dữ liệu PO, Color, Sizes",
        "Scan sizes từ Excel",
        "Chèn dòng size thiếu",
        "Ghi PO vào Excel",
        "Ghi Color Code vào Excel",
        "Cập nhật Sizes & Quantities",
        "Ghi Sizes & Quantities vào Excel",
        "Ẩn dòng không chọn",
        "Hoàn tất",
    };

    private const int FirstWriteStep = 3;

    private readonly SectionContext _context;
    private readonly List<Button> _buttons = new();

    public ActionsSection(SectionContext context)
    {
        _context = context;
        Dock = DockStyle.Fill;
        FlowDirection = FlowDirection.LeftToRight;
        WrapContents = true;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(0, 4, 0, 4);

        Add("📄 Import PO từ PDF", async () => await ImportFromPdfAsync(), Color.FromArgb(200, 230, 201));
        Add("📦 Xuất Danh Sách Thùng", ExportBoxList, Color.FromArgb(187, 222, 251));

        AddHidden("👁 Ẩn dòng ngay", async () => await HideRowsAsync());
        AddHidden("👁 Hiện tất cả", async () => await ShowAllAsync());
        AddHidden("📝 Nhập Số Lượng Size", async () => await InputQuantitiesAsync());
        AddHidden("💾 Ghi vào Excel", async () => await WriteQuantitiesAsync());
        AddHidden("📄 Đọc PDF", ReadPdf);
        AddHidden("📝 Update PO", async () => await UpdatePoAsync());
        AddHidden("🎨 Update Color", async () => await UpdateColorAsync());
    }

    private void Add(string text, Action handler, Color? back = null)
    {
        var button = CreateButton(text, handler);
        button.Width = 230;
        button.Height = 40;
        button.Font = new Font(button.Font, FontStyle.Bold);
        button.FlatStyle = FlatStyle.Flat;
        button.FlatAppearance.BorderColor = Color.FromArgb(189, 189, 189);
        if (back is Color color) button.BackColor = color;
        Controls.Add(button);
    }

    private void AddHidden(string text, Action handler)
    {
        var button = CreateButton(text, handler);
        button.Visible = false;
        Controls.Add(button);
    }

    private Button CreateButton(string text, Action handler)
    {
        var button = new Button
        {
            Text = text,
            Width = 190,
            Height = 32,
            Margin = new Padding(0, 0, 8, 6),
        };
        button.Click += (_, _) => handler();
        _buttons.Add(button);
        return button;
    }

    public void SetBusy(bool busy)
    {
        foreach (var button in _buttons) button.Enabled = !busy;
    }

    public Task OnWorkbookChangedAsync() => Task.CompletedTask;

    public Task OnSheetChangedAsync() => Task.CompletedTask;

    private AppState State => _context.State;

    private BusyGate Gate => _context.Gate;

    private void SetStatus(string text) => _context.SetStatus(text);

    private bool RequireWorkbook()
    {
        if (State.HasWorkbook) return true;
        MessageBox.Show(this, "Vui lòng mở file Excel trước!",
            "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        return false;
    }

    private async Task RunGuardedAsync(Func<Task> work)
    {
        using var lease = Gate.TryEnter();
        if (lease is null) return;
        await UiError.GuardAsync(this, work);
    }

    private void RunGuarded(Action work)
    {
        using var lease = Gate.TryEnter();
        if (lease is null) return;
        try
        {
            work();
        }
        catch (RpcException error)
        {
            UiError.Show(this, error);
        }
    }

    private async Task HideRowsAsync()
    {
        if (!RequireWorkbook()) return;

        var sizes = _context.Sizes.SelectedSizes();
        if (sizes.Count == 0)
        {
            var answer = MessageBox.Show(this,
                "Bạn chưa chọn size nào!\n\nTất cả dòng sẽ bị ẩn.\n\nTiếp tục?",
                "Cảnh báo", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (answer != DialogResult.Yes) return;
        }

        await RunGuardedAsync(async () =>
        {
            var result = await _context.Backend.Client.CallAsync<HiddenRowsResult>(
                "size.hide_rows", new { selected_sizes = sizes });
            SetStatus($"Đã ẩn {result.hidden_count} dòng");
        });
    }

    private async Task ShowAllAsync()
    {
        if (!RequireWorkbook()) return;

        await RunGuardedAsync(async () =>
        {
            await _context.Backend.Client.CallAsync<object>("size.show_all", new { });
            SetStatus("Đã hiện tất cả dòng");
        });
    }

    private async Task InputQuantitiesAsync()
    {
        if (!RequireWorkbook()) return;

        var selected = _context.Sizes.SelectedSizes();
        if (selected.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng chọn ít nhất một size để nhập số lượng!",
                "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        await RunGuardedAsync(async () =>
        {
            var current = await _context.Backend.Client.CallAsync<QuantitiesResult>(
                "quantity.read_current", new { selected_sizes = selected });

            using var dialog = new SizeQuantityInputDialog(
                _context.Backend.Client, selected, current.quantities);

            if (dialog.ShowDialog(this) != DialogResult.OK) return;
            if (dialog.Quantities.Count == 0) return;

            var result = await _context.Backend.Client.CallAsync<WriteResult>(
                "quantity.write_dialog",
                new
                {
                    selected_sizes = selected,
                    quantities = dialog.Quantities,
                    current_quantities = current.quantities,
                });

            _context.Sizes.StopAutoSave();
            SetStatus(result.status);

            MessageBox.Show(this, result.message, "Thành Công",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        });

        await _context.Sizes.ReloadAsync();
    }

    private async Task WriteQuantitiesAsync()
    {
        if (!RequireWorkbook()) return;

        await RunGuardedAsync(async () =>
        {
            var result = await _context.Backend.Client.CallAsync<WriteResult>(
                "quantity.write",
                new
                {
                    selected_sizes = _context.Sizes.SelectedSizes(),
                    raw_quantities = _context.Sizes.RawQuantities(),
                });

            _context.Sizes.StopAutoSave();
            SetStatus(result.status);

            MessageBox.Show(this, result.message, "Thành Công",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        });
    }

    private void ExportBoxList()
    {
        if (!RequireWorkbook()) return;

        var sizes = _context.Sizes.SelectedSizes();
        if (sizes.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng chọn ít nhất một size để xuất danh sách thùng!",
                "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        RunGuarded(() =>
        {
            using var dialog = new StepProgressDialog("Đang xuất danh sách thùng...", ExportSteps);

            void OnProgress(object? sender, ProgressEventArgs e)
            {
                if (dialog.IsDisposed) return;
                dialog.BeginInvoke(() =>
                {
                    dialog.StartStep(e.Step);
                    if (e.Step > 0) dialog.CompleteStep(e.Step - 1);
                });
            }

            _context.Backend.ProgressReceived += OnProgress;
            dialog.RetryRequested += async (_, step) => await RunExportAsync(dialog, sizes, step);
            dialog.Shown += async (_, _) => await RunExportAsync(dialog, sizes, 0);

            try
            {
                dialog.ShowDialog(this);
            }
            finally
            {
                _context.Backend.ProgressReceived -= OnProgress;
            }
        });
    }

    private async Task RunExportAsync(StepProgressDialog dialog, List<string> sizes, int startFrom)
    {
        try
        {
            var result = await _context.Backend.Client.CallAsync<BoxExportResult>(
                "box.export", new { selected_sizes = sizes, start_from = startFrom });

            dialog.Finish();
            SetStatus(result.status);
            dialog.Close();

            var detail = result.is_complete || result.max_box == 0
                ? result.message
                : result.message + "\n\n" + MissingLine(result);

            MessageBox.Show(this, detail, "Thành Công",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (RpcException error)
        {
            dialog.ShowError(error.Step ?? 0, error.Message, error.CanResume);
            SetStatus("Lỗi khi xuất danh sách thùng");
        }
    }

    private static string MissingLine(BoxExportResult result)
    {
        var shown = string.Join(", ", result.missing.Take(10));
        if (result.missing.Count > 10) shown += $"... (+{result.missing.Count - 10} số khác)";
        return $"⚠ Thiếu {result.missing.Count} thùng: {shown}";
    }

    private void ReadPdf() => RunGuarded(() =>
    {
        using var reader = new PdfReaderDialog(_context.Backend.Client);
        reader.ShowDialog(this);
    });

    private async Task ImportFromPdfAsync()
    {
        if (!RequireWorkbook()) return;

        string path;
        using (var picker = new OpenFileDialog
        {
            Title = "Chọn file PDF chứa PO",
            Filter = "PDF Files (*.pdf)|*.pdf|Tất cả (*.*)|*.*",
        })
        {
            await FilePickerMemory.ApplyLastDirAsync(
                picker, _context.Backend.Client, FilePickerMemory.Pdf);
            if (picker.ShowDialog(this) != DialogResult.OK) return;
            path = picker.FileName;
        }

        await FilePickerMemory.RememberAsync(
            path, _context.Backend.Client, FilePickerMemory.Pdf);

        PdfParseResult? parsed = null;
        await RunGuardedAsync(async () =>
        {
            parsed = await _context.Backend.Client.CallAsync<PdfParseResult>(
                "pdf.parse", new { path });
        });

        if (parsed is null) return;

        if (parsed.size_quantities.Count == 0)
        {
            MessageBox.Show(this, "Không đọc được size nào từ file PDF này.",
                "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var lines = new List<string>
        {
            $"PO: {parsed.po_number}",
            $"Màu: {parsed.color_code}",
            $"Tổng số lượng: {parsed.total_quantity:N0}",
            $"Số size: {parsed.size_quantities.Count}",
        };
        if (parsed.quantity_mismatch)
        {
            lines.Add("");
            lines.Add($"⚠ Tổng trên PDF ({parsed.ordertotal_from_pdf:N0}) khác tổng cộng dồn "
                + $"({parsed.total_quantity:N0}) - hãy kiểm tra lại.");
        }
        lines.Add("");
        lines.Add("Import vào Excel?");

        var answer = MessageBox.Show(this, string.Join("\n", lines),
            "Xác nhận import", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
        if (answer != DialogResult.Yes) return;

        var confirmed = parsed;

        RunGuarded(() =>
        {
            using var dialog = new StepProgressDialog("Đang import PO từ PDF...", ImportSteps);

            void OnProgress(object? sender, ProgressEventArgs e)
            {
                if (dialog.IsDisposed) return;
                dialog.BeginInvoke(() =>
                {
                    dialog.StartStep(e.Step);
                    if (e.Step > FirstWriteStep) dialog.CompleteStep(e.Step - 1);
                });
            }

            _context.Backend.ProgressReceived += OnProgress;
            dialog.RetryRequested += async (_, step) => await RunImportAsync(dialog, confirmed, step);
            dialog.Shown += async (_, _) => await RunImportAsync(dialog, confirmed, FirstWriteStep);

            try
            {
                dialog.ShowDialog(this);
            }
            finally
            {
                _context.Backend.ProgressReceived -= OnProgress;
            }
        });
    }

    private async Task RunImportAsync(
        StepProgressDialog dialog,
        PdfParseResult parsed,
        int startFrom)
    {
        try
        {
            var result = await _context.Backend.Client.CallAsync<PdfImportResult>(
                "pdf.apply_import",
                new
                {
                    po = parsed.po_number,
                    color = parsed.color_code,
                    size_quantities = parsed.size_quantities,
                    start_from = startFrom,
                });

            dialog.Finish();
            SetStatus(result.status);
            dialog.Close();

            MessageBox.Show(this, result.message, "Thành Công",
                MessageBoxButtons.OK, MessageBoxIcon.Information);

            if (_context.WorkbookChanged is not null) await _context.WorkbookChanged();
        }
        catch (RpcException error)
        {
            dialog.ShowError(error.Step ?? FirstWriteStep, error.Message, error.CanResume);
            SetStatus("Lỗi khi import PO từ PDF");
        }
    }

    private async Task UpdatePoAsync()
    {
        if (!RequireWorkbook()) return;

        using var dialog = TextInputDialog.ForPo(_context.Backend.Client, State.Po);
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        var po = dialog.Value;

        await RunGuardedAsync(async () =>
        {
            var result = await _context.Backend.Client.CallAsync<FieldUpdateResult>(
                "po.update", new { po });

            SetStatus($"Đã cập nhật {result.updated_count} dòng PO");

            MessageBox.Show(this, $"Đã cập nhật PO cho {result.updated_count} dòng.",
                "Thành Công", MessageBoxButtons.OK, MessageBoxIcon.Information);
        });

        if (_context.SheetChanged is not null) await _context.SheetChanged();
    }

    private async Task UpdateColorAsync()
    {
        if (!RequireWorkbook()) return;

        using var dialog = TextInputDialog.ForColor(_context.Backend.Client, State.Color);
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        var color = dialog.Value;

        await RunGuardedAsync(async () =>
        {
            var result = await _context.Backend.Client.CallAsync<FieldUpdateResult>(
                "color.update", new { color });

            SetStatus($"Đã cập nhật {result.updated_count} dòng màu");

            MessageBox.Show(this, $"Đã cập nhật Màu cho {result.updated_count} dòng.",
                "Thành Công", MessageBoxButtons.OK, MessageBoxIcon.Information);
        });

        if (_context.SheetChanged is not null) await _context.SheetChanged();
    }
}
