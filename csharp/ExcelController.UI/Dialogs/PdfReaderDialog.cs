using ExcelController.Ipc;

namespace ExcelController.UI.Dialogs;

public sealed class PdfReaderDialog : Form
{
    private readonly RpcClient _client;
    private readonly TextBox _pathBox = new() { Width = 380, ReadOnly = true };
    private readonly ComboBox _engineBox = new()
    {
        DropDownStyle = ComboBoxStyle.DropDownList,
        Width = 160,
    };
    private readonly Button _chooseButton = new() { Text = "Chọn PDF", Width = 120, Height = 30 };
    private readonly Button _readButton = new() { Text = "Đọc nội dung", Width = 140, Height = 30, Enabled = false };
    private readonly Button _copyButton = new() { Text = "Copy toàn bộ", Width = 140, Height = 30, Enabled = false };
    private readonly Button _closeButton = new() { Text = "Đóng", Width = 100, Height = 30, DialogResult = DialogResult.Cancel };
    private readonly ProgressBar _progress = new() { Dock = DockStyle.Bottom, Height = 16, Visible = false };
    private readonly Label _statusLabel = new() { Dock = DockStyle.Bottom, Height = 22 };
    private readonly TextBox _textBox = new()
    {
        Dock = DockStyle.Fill,
        Multiline = true,
        ReadOnly = true,
        ScrollBars = ScrollBars.Both,
        WordWrap = false,
        Font = new Font(FontFamily.GenericMonospace, 9),
    };

    private string _pdfPath = "";

    public PdfReaderDialog(RpcClient client)
    {
        _client = client;

        Text = "Đọc nội dung PDF";
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(820, 600);
        MinimumSize = new Size(600, 400);

        _engineBox.Items.AddRange(new object[] { "Tự động", "liteparse", "pdfplumber" });
        _engineBox.SelectedIndex = 0;

        var toolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 40,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
        };
        toolbar.Controls.Add(_chooseButton);
        toolbar.Controls.Add(_pathBox);
        toolbar.Controls.Add(new Label { Text = "Bộ đọc:", AutoSize = true, Padding = new Padding(12, 6, 4, 0) });
        toolbar.Controls.Add(_engineBox);
        toolbar.Controls.Add(_readButton);
        toolbar.Controls.Add(_copyButton);

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 44,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(8),
        };
        buttons.Controls.Add(_closeButton);

        _chooseButton.Click += async (_, _) => await ChoosePdfAsync();
        _readButton.Click += async (_, _) => await ReadAsync();
        _copyButton.Click += (_, _) => CopyAll();

        Controls.Add(_textBox);
        Controls.Add(_progress);
        Controls.Add(_statusLabel);
        Controls.Add(buttons);
        Controls.Add(toolbar);

        CancelButton = _closeButton;
        DialogGeometry.Attach(this, client, "pdf_reader_dialog");
        Shown += async (_, _) => await CheckOcrAsync();
    }

    private sealed record ExtractResult(string text, int length);

    private sealed record OcrStatus(bool available, string? message);

    private async Task ChoosePdfAsync()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Chọn file PDF",
            Filter = "PDF Files (*.pdf)|*.pdf|Tất cả (*.*)|*.*",
        };
        await FilePickerMemory.ApplyLastDirAsync(dialog, _client, FilePickerMemory.Pdf);
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        await FilePickerMemory.RememberAsync(dialog.FileName, _client, FilePickerMemory.Pdf);

        _pdfPath = dialog.FileName;
        _pathBox.Text = _pdfPath;
        _readButton.Enabled = true;
    }

    private async Task CheckOcrAsync()
    {
        try
        {
            var status = await _client.CallAsync<OcrStatus>("pdf.check_ocr", new { });
            if (!status.available)
            {
                _statusLabel.Text = "OCR chưa sẵn sàng - PDF scan có thể đọc không ra chữ. "
                                    + (status.message ?? "");
                _statusLabel.ForeColor = Color.FromArgb(198, 40, 40);
            }
        }
        catch (RpcException)
        {
        }
    }

    private async Task ReadAsync()
    {
        if (_pdfPath.Length == 0) return;

        void OnProgress(object? sender, ProgressEventArgs e)
        {
            if (IsDisposed) return;
            BeginInvoke(() =>
            {
                _progress.Visible = true;
                _progress.Maximum = Math.Max(1, e.Total);
                _progress.Value = Math.Min(e.Step, _progress.Maximum);
                _statusLabel.Text = e.Label;
                _statusLabel.ForeColor = SystemColors.ControlText;
            });
        }

        _client.ProgressReceived += OnProgress;
        _readButton.Enabled = false;
        try
        {
            var engine = _engineBox.SelectedIndex == 0 ? null : (string)_engineBox.SelectedItem!;
            var result = await _client.CallAsync<ExtractResult>(
                "pdf.extract_text", new { path = _pdfPath, engine });

            _textBox.Text = result.text;
            _copyButton.Enabled = result.length > 0;
            _statusLabel.Text = $"Đã đọc {result.length:N0} ký tự";
            _statusLabel.ForeColor = SystemColors.ControlText;
        }
        catch (RpcException error)
        {
            UiError.Show(this, error);
            _statusLabel.Text = "Lỗi khi đọc PDF";
            _statusLabel.ForeColor = Color.FromArgb(198, 40, 40);
        }
        finally
        {
            _client.ProgressReceived -= OnProgress;
            _progress.Visible = false;
            _readButton.Enabled = true;
        }
    }

    private void CopyAll()
    {
        if (_textBox.TextLength == 0) return;
        Clipboard.SetText(_textBox.Text);
        _statusLabel.Text = "Đã copy toàn bộ nội dung vào clipboard";
    }
}
