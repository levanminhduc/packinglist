using ExcelController.Ipc;
using ExcelController.UI.Dialogs;
using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public sealed class ActionsSection : SectionBase
{
    private static readonly string[] ExportSteps =
    {
        "Đọc dữ liệu thùng từ Excel",
        "Phân tích và gộp size",
        "Tạo sheet mới",
        "Ghi danh sách thùng vào sheet",
        "Sao chép vào clipboard",
        "Hoàn tất",
    };

    private static readonly string[] ImportSteps =
    {
        "Đọc file PDF",
        "Trích xuất dữ liệu PO, màu, size",
        "Quét size từ Excel",
        "Chèn dòng size thiếu",
        "Ghi PO vào Excel",
        "Ghi mã màu vào Excel",
        "Cập nhật size và số lượng",
        "Ghi size và số lượng vào Excel",
        "Ẩn dòng không chọn",
        "Hoàn tất",
    };

    private const int FirstWriteStep = 3;

    private readonly Button _importButton = UiControls.Button(
        "Nhập &PO từ PDF", "Đọc PO từ file PDF và ghi vào Excel (Alt+P)");
    private readonly Button _batchButton = UiControls.Button(
        "Nhập nhiề&u PDF", "Nhập nhiều PDF cùng lúc, mỗi PDF một sheet mới (Alt+U)");
    private readonly Button _exportButton = UiControls.Button(
        "&Xuất danh sách thùng", "Xuất danh sách thùng ra sheet mới (Alt+X)");

    public ActionsSection(SectionContext context) : base(context, "Thao tác")
    {
        UseAutoHeight();

        var row = UiControls.Row();
        _importButton.Margin = new Padding(0, 0, UiTheme.RowGap, 0);
        _batchButton.Margin = new Padding(0, 0, UiTheme.RowGap, 0);
        _exportButton.Margin = new Padding(0);
        row.Controls.Add(_importButton);
        row.Controls.Add(_batchButton);
        row.Controls.Add(_exportButton);
        Controls.Add(row);

        _importButton.Click += async (_, _) => await ImportFromPdfAsync();
        _batchButton.Click += async (_, _) => await ImportBatchAsync();
        _exportButton.Click += (_, _) => ExportBoxList();
    }

    private void ExportBoxList()
    {
        if (!RequireWorkbook()) return;

        var sizes = Context.Sizes.SelectedSizes();
        if (sizes.Count == 0)
        {
            UiMessage.Warn(this, "Vui lòng chọn ít nhất một size để xuất danh sách thùng!");
            return;
        }

        RunWithProgress(
            "Đang xuất danh sách thùng...", ExportSteps, 0,
            (dialog, step) => RunExportAsync(dialog, sizes, step));
    }

    private void RunWithProgress(
        string title,
        string[] steps,
        int firstStep,
        Func<StepProgressDialog, int, Task> run)
    {
        RunGuarded(() =>
        {
            using var dialog = new StepProgressDialog(title, steps);
            dialog.RetryRequested += async (_, step) => await run(dialog, step);
            ShowProgress(
                dialog,
                e =>
                {
                    dialog.StartStep(e.Step);
                    if (e.Step > firstStep) dialog.CompleteStep(e.Step - 1);
                },
                () => run(dialog, firstStep));
        });
    }

    private void ShowProgress(
        StepProgressDialog dialog,
        Action<ProgressEventArgs> onProgress,
        Func<Task> start)
    {
        void OnProgress(object? sender, ProgressEventArgs e)
        {
            if (dialog.IsDisposed) return;
            dialog.BeginInvoke(() => onProgress(e));
        }

        Context.Backend.ProgressReceived += OnProgress;
        dialog.Shown += async (_, _) => await start();

        try
        {
            dialog.ShowDialog(this);
        }
        finally
        {
            Context.Backend.ProgressReceived -= OnProgress;
        }
    }

    private async Task ImportBatchAsync()
    {
        if (!RequireWorkbook()) return;

        var sourceSheet = State.CurrentSheet;
        if (string.IsNullOrEmpty(sourceSheet))
        {
            UiMessage.Warn(this, "Vui lòng chọn sheet nguồn trước!");
            return;
        }

        string[] paths;
        using (var picker = new OpenFileDialog
        {
            Title = "Chọn các file PDF chứa PO",
            Filter = "File PDF (*.pdf)|*.pdf|Tất cả (*.*)|*.*",
            Multiselect = true,
        })
        {
            await FilePickerMemory.ApplyLastDirAsync(
                picker, Context.Backend.Client, FilePickerMemory.Pdf);
            if (picker.ShowDialog(this) != DialogResult.OK) return;
            paths = picker.FileNames;
        }

        if (paths.Length == 0) return;

        await FilePickerMemory.RememberAsync(
            paths[0], Context.Backend.Client, FilePickerMemory.Pdf);

        PdfBatchCheckResult? check = null;
        await RunGuardedAsync(async () =>
        {
            check = await Context.Backend.Client.CallAsync<PdfBatchCheckResult>(
                "pdf.check_batch", new { paths });
        });
        if (check is null) return;

        var styleMismatch = "skip";
        if (check.mismatched.Count > 0)
        {
            var choice = UiMessage.AskStyleMismatch(this, check.message);
            if (choice == StyleMismatchChoice.Cancel) return;
            if (choice == StyleMismatchChoice.ImportAll) styleMismatch = "import";
        }

        var text = $"Nhập {paths.Length} file PDF, mỗi file vào một sheet mới sao chép từ sheet "
            + $"\"{sourceSheet}\"?\n\nSố lượng chưa lưu trên lưới sẽ không được giữ lại.";
        if (!UiMessage.Confirm(this, text)) return;

        await RunGuardedWaitAsync("nhập nhiều PDF", () =>
        {
            ShowBatchProgress(paths, sourceSheet, styleMismatch);
            return Task.CompletedTask;
        });
    }

    private void ShowBatchProgress(string[] paths, string sourceSheet, string styleMismatch)
    {
        var names = paths.Select(Path.GetFileName).OfType<string>().ToArray();
        using var dialog = new StepProgressDialog("Đang nhập nhiều PDF...", names);
        var lastStep = -1;
        ShowProgress(
            dialog,
            e =>
            {
                dialog.StartStep(e.Step, e.Label);
                if (e.Step > lastStep && e.Step > 0) dialog.CompleteStep(e.Step - 1);
                lastStep = e.Step;
            },
            () => RunBatchAsync(dialog, paths, sourceSheet, styleMismatch));
    }

    private async Task RunBatchAsync(
        StepProgressDialog dialog,
        string[] paths,
        string sourceSheet,
        string styleMismatch)
    {
        Context.Sizes.DiscardPendingEdits();
        SetStatus("Đang nhập nhiều PDF - số lượng chưa lưu trên lưới sẽ được thay bằng dữ liệu PDF");

        try
        {
            var result = await Context.Backend.Client.CallAsync<PdfBatchResult>(
                "pdf.import_batch", new { paths, source_sheet = sourceSheet, style_mismatch = styleMismatch });

            SetStatus(result.status);
            State.SetSheetNames(result.sheet_names);
            if (result.current_sheet is not null) State.SetCurrentSheet(result.current_sheet);
            if (Context.WorkbookChanged is not null) await Context.WorkbookChanged();

            dialog.ShowResult(result.message, result.failed_count > 0);
            for (var i = 0; i < result.items.Count; i++)
            {
                if (result.items[i].status == "failed") dialog.FailStep(i);
            }
        }
        catch (RpcException error)
        {
            dialog.ShowError(-1, error.Message, false);
            SetStatus("Lỗi khi nhập nhiều PDF");
            if (error.Code is "NO_WORKBOOK" or "EXCEL_GONE" or "WORKBOOK_GONE" or "SIDECAR_GONE") return;

            await ReloadSheetsAfterFailureAsync();
            if (Context.WorkbookChanged is not null) await Context.WorkbookChanged();
        }
    }

    private async Task ReloadSheetsAfterFailureAsync()
    {
        try
        {
            var sheets = await Context.Backend.Client.CallAsync<SheetListResult>(
                "session.reload_sheets", new { });
            State.SetSheetNames(sheets.sheet_names);
            State.SetCurrentSheet(sheets.current_sheet);
        }
        catch (RpcException)
        {
        }
    }

    private async Task RunExportAsync(StepProgressDialog dialog, List<string> sizes, int startFrom)
    {
        try
        {
            var result = await Context.Backend.Client.CallAsync<BoxExportResult>(
                "box.export", new { selected_sizes = sizes, start_from = startFrom });

            SetStatus(result.status);

            var missing = !result.is_complete && result.max_box != 0;
            var detail = missing
                ? result.message + "\n\n" + MissingLine(result)
                : result.message;
            dialog.ShowResult(detail, missing);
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
        return $"Thiếu {result.missing.Count} thùng: {shown}";
    }

    private async Task ImportFromPdfAsync()
    {
        if (!RequireWorkbook()) return;

        string path;
        using (var picker = new OpenFileDialog
        {
            Title = "Chọn file PDF chứa PO",
            Filter = "File PDF (*.pdf)|*.pdf|Tất cả (*.*)|*.*",
        })
        {
            await FilePickerMemory.ApplyLastDirAsync(
                picker, Context.Backend.Client, FilePickerMemory.Pdf);
            if (picker.ShowDialog(this) != DialogResult.OK) return;
            path = picker.FileName;
        }

        await FilePickerMemory.RememberAsync(
            path, Context.Backend.Client, FilePickerMemory.Pdf);

        PdfParseResult? parsed = null;
        await RunGuardedAsync(async () =>
        {
            parsed = await Context.Backend.Client.CallAsync<PdfParseResult>(
                "pdf.parse", new { path });
        });

        if (parsed is null) return;

        if (parsed.size_quantities.Count == 0)
        {
            UiMessage.Warn(this, "Không đọc được size nào từ file PDF này.");
            return;
        }

        if (!UiMessage.Confirm(this, ConfirmText(parsed))) return;

        var confirmed = parsed;
        RunWithProgress(
            "Đang nhập PO từ PDF...", ImportSteps, FirstWriteStep,
            (dialog, step) => RunImportAsync(dialog, confirmed, step));
    }

    private static string ConfirmText(PdfParseResult parsed)
    {
        var lines = new List<string>
        {
            $"PO: {parsed.po_number}",
            $"Màu: {parsed.color_code}",
            $"Tổng số lượng: {parsed.total_quantity:N0} pcs",
            $"Số size: {parsed.size_quantities.Count}",
        };
        if (parsed.quantity_mismatch)
        {
            lines.Add("");
            lines.Add($"Tổng trên PDF ({parsed.ordertotal_from_pdf:N0}) khác tổng cộng dồn "
                + $"({parsed.total_quantity:N0}) - hãy kiểm tra lại.");
        }
        else if (parsed.ordertotal_from_pdf is null)
        {
            lines.Add("");
            lines.Add("Không tìm thấy dòng \"Order total\" trên PDF nên không đối chiếu được "
                + "tổng số lượng - hãy kiểm tra lại.");
        }
        lines.Add("");
        lines.Add("Nhập vào Excel?");
        return string.Join("\n", lines);
    }

    private async Task RunImportAsync(
        StepProgressDialog dialog,
        PdfParseResult parsed,
        int startFrom)
    {
        Context.Sizes.DiscardPendingEdits();
        SetStatus("Đang nhập PO từ PDF - số lượng chưa lưu trên lưới sẽ được thay bằng dữ liệu PDF");

        try
        {
            var result = await Context.Backend.Client.CallAsync<PdfImportResult>(
                "pdf.apply_import",
                new
                {
                    po = parsed.po_number,
                    color = parsed.color_code,
                    size_quantities = parsed.size_quantities,
                    start_from = startFrom,
                });

            SetStatus(result.status);
            if (Context.WorkbookChanged is not null) await Context.WorkbookChanged();

            dialog.ShowResult(result.message, false);
        }
        catch (RpcException error)
        {
            dialog.ShowError(error.Step ?? FirstWriteStep, error.Message, error.CanResume);
            SetStatus("Lỗi khi nhập PO từ PDF");
        }
    }
}
