namespace ExcelController.UI.Dialogs;

public sealed class StepProgressDialog : DialogBase
{
    private const int ContentWidth = 440;

    private readonly IReadOnlyList<string> _steps;
    private readonly List<Label> _labels = new();
    private readonly ProgressBar _bar = new()
    {
        Width = ContentWidth,
        Height = 20,
        Maximum = 100,
        Margin = new Padding(0, UiTheme.RowGap, 0, UiTheme.RowGap),
    };
    private readonly Label _messageLabel = new()
    {
        AutoSize = true,
        MaximumSize = new Size(ContentWidth, 0),
        Visible = false,
        Margin = new Padding(0, 0, 0, UiTheme.RowGap / 2),
    };
    private readonly Button _retryButton = UiControls.Button(
        "&Thử lại từ bước lỗi", "Chạy lại từ bước bị lỗi", ButtonKind.Dialog);
    private readonly Button _closeButton = UiControls.Button(
        "Đóng", "Đóng hộp thoại", ButtonKind.Dialog);

    private int _currentStep;

    public StepProgressDialog(string title, IReadOnlyList<string> steps) : base(title)
    {
        _steps = steps;
        ControlBox = false;

        var content = new TableLayoutPanel
        {
            ColumnCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
        };
        content.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        foreach (var step in steps)
        {
            var label = new Label
            {
                AutoSize = true,
                Text = "[  ]  " + step,
                ForeColor = UiTheme.Muted,
                Margin = new Padding(0, 2, 0, 2),
            };
            _labels.Add(label);
            content.Controls.Add(label);
        }

        content.Controls.Add(_bar);
        content.Controls.Add(_messageLabel);

        Body.RowCount = 1;
        Body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Body.Controls.Add(content, 0, 0);
        Body.SetColumnSpan(content, 2);

        _retryButton.Visible = false;
        _closeButton.Visible = false;
        ButtonBar.Controls.Add(_closeButton);
        ButtonBar.Controls.Add(_retryButton);

        _retryButton.Click += (_, _) => RetryRequested?.Invoke(this, _currentStep);
        _closeButton.Click += (_, _) => Close();
    }

    public event EventHandler<int>? RetryRequested;

    public void StartStep(int index)
    {
        if (index < 0 || index >= _labels.Count) return;
        _currentStep = index;
        for (var i = 0; i < index; i++) MarkDone(i);
        _labels[index].Text = $"[>]  Đang {_steps[index].ToLowerInvariant()}...";
        _labels[index].ForeColor = UiTheme.Info;
        _bar.Value = Math.Min(100, index * 100 / Math.Max(1, _steps.Count));
        Refresh();
    }

    public void StartStep(int index, string detail)
    {
        if (index < 0 || index >= _labels.Count) return;
        _currentStep = index;
        for (var i = 0; i < index; i++) MarkDone(i);
        _labels[index].Text = $"[>]  {_steps[index]} - {detail}...";
        _labels[index].ForeColor = UiTheme.Info;
        _bar.Value = Math.Min(100, index * 100 / Math.Max(1, _steps.Count));
        Refresh();
    }

    public void FailStep(int index)
    {
        if (index < 0 || index >= _labels.Count) return;
        _labels[index].Text = "[!]  " + _steps[index];
        _labels[index].ForeColor = UiTheme.Danger;
    }

    public void CompleteStep(int index)
    {
        MarkDone(index);
        _bar.Value = Math.Min(100, (index + 1) * 100 / Math.Max(1, _steps.Count));
        Refresh();
    }

    private void MarkDone(int index)
    {
        if (index < 0 || index >= _labels.Count) return;
        _labels[index].Text = "[x]  " + _steps[index];
        _labels[index].ForeColor = UiTheme.Success;
    }

    public void Finish()
    {
        for (var i = 0; i < _labels.Count; i++) MarkDone(i);
        _bar.Value = 100;
        Refresh();
    }

    public void ShowResult(string message, bool warning)
    {
        Finish();
        ShowMessage(message, warning ? UiTheme.Danger : UiTheme.Value);
        _retryButton.Visible = false;
        _closeButton.Visible = true;
        ControlBox = true;
    }

    public void ShowError(int step, string message, bool canRetry)
    {
        _currentStep = step;
        if (step >= 0 && step < _labels.Count)
        {
            _labels[step].Text = "[!]  " + _steps[step];
            _labels[step].ForeColor = UiTheme.Danger;
        }

        ShowMessage(message, UiTheme.Danger);
        _retryButton.Visible = canRetry;
        _closeButton.Visible = true;
        ControlBox = true;
    }

    private void ShowMessage(string message, Color color)
    {
        _messageLabel.Text = message;
        _messageLabel.ForeColor = color;
        _messageLabel.Visible = true;
        PerformLayout();
        Refresh();
    }
}
