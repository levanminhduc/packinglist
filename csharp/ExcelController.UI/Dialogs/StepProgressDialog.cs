namespace ExcelController.UI.Dialogs;

public sealed class StepProgressDialog : Form
{
    private readonly IReadOnlyList<string> _steps;
    private readonly List<Label> _labels = new();
    private readonly ProgressBar _bar = new() { Dock = DockStyle.Top, Height = 20, Maximum = 100 };
    private readonly Label _errorLabel = new()
    {
        Dock = DockStyle.Top,
        AutoSize = false,
        Height = 48,
        ForeColor = Color.FromArgb(198, 40, 40),
        Visible = false,
    };
    private readonly Button _retryButton = new() { Text = "Thử lại từ bước lỗi", Width = 170, Height = 30, Visible = false };
    private readonly Button _closeButton = new() { Text = "Đóng", Width = 100, Height = 30, Visible = false };

    private int _currentStep;

    public StepProgressDialog(string title, IReadOnlyList<string> steps)
    {
        _steps = steps;

        Text = title;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(460, 120 + steps.Count * 26);
        ControlBox = false;

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 44,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(8),
        };
        buttons.Controls.Add(_closeButton);
        buttons.Controls.Add(_retryButton);

        var list = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12, 8, 12, 8) };
        for (var i = steps.Count - 1; i >= 0; i--)
        {
            var label = new Label
            {
                Dock = DockStyle.Top,
                Height = 26,
                Text = $"  ⬚  {steps[i]}",
                ForeColor = Color.Gray,
                AutoSize = false,
            };
            _labels.Insert(0, label);
            list.Controls.Add(label);
        }

        _retryButton.Click += (_, _) => RetryRequested?.Invoke(this, _currentStep);
        _closeButton.Click += (_, _) => Close();

        Controls.Add(list);
        Controls.Add(_errorLabel);
        Controls.Add(_bar);
        Controls.Add(buttons);
    }

    public event EventHandler<int>? RetryRequested;

    public void StartStep(int index)
    {
        if (index < 0 || index >= _labels.Count) return;
        _currentStep = index;
        for (var i = 0; i < index; i++) MarkDone(i);
        _labels[index].Text = $"  🔄  Đang {_steps[index].ToLowerInvariant()}...";
        _labels[index].ForeColor = Color.FromArgb(21, 101, 192);
        _bar.Value = Math.Min(100, index * 100 / Math.Max(1, _steps.Count));
        Refresh();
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
        _labels[index].Text = $"  ✅  {_steps[index]}";
        _labels[index].ForeColor = Color.FromArgb(46, 125, 50);
    }

    public void Finish()
    {
        for (var i = 0; i < _labels.Count; i++) MarkDone(i);
        _bar.Value = 100;
        Refresh();
    }

    public void ShowError(int step, string message, bool canRetry)
    {
        _currentStep = step;
        if (step >= 0 && step < _labels.Count)
        {
            _labels[step].Text = $"  ❌  {_steps[step]}";
            _labels[step].ForeColor = Color.FromArgb(198, 40, 40);
        }

        _errorLabel.Text = message;
        _errorLabel.Visible = true;
        _retryButton.Visible = canRetry;
        _closeButton.Visible = true;
        ControlBox = true;
        Refresh();
    }
}
