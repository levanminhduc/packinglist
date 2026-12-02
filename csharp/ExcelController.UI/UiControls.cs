namespace ExcelController.UI;

public enum ButtonKind
{
    Normal,
    Dialog,
}

public static class UiControls
{
    private const int MinButtonWidth = 100;

    [ThreadStatic]
    private static ToolTip? _toolTips;

    public static ToolTip ToolTips => _toolTips ??= new ToolTip();

    public static Button Button(string text, string toolTip, ButtonKind kind = ButtonKind.Normal)
    {
        var height = UiTheme.ButtonHeight;
        var button = new Button
        {
            Text = text,
            AutoSize = true,
            Padding = new Padding(8, 0, 8, 0),
            MinimumSize = new Size(MinButtonWidth, height),
            MaximumSize = new Size(0, height),
            UseVisualStyleBackColor = true,
        };

        ToolTips.SetToolTip(button, toolTip);
        return button;
    }

    public static Label Caption(string text) => new()
    {
        Text = text,
        AutoSize = true,
        TextAlign = ContentAlignment.MiddleLeft,
        Anchor = AnchorStyles.Left,
        Margin = new Padding(0, 0, 6, 0),
    };

    public static Label ValueLabel() => new()
    {
        AutoSize = true,
        TextAlign = ContentAlignment.MiddleLeft,
        Anchor = AnchorStyles.Left,
        ForeColor = UiTheme.Value,
        Margin = new Padding(0, 0, 16, 0),
    };

    public static FlowLayoutPanel Row() => new()
    {
        Dock = DockStyle.Fill,
        FlowDirection = FlowDirection.LeftToRight,
        WrapContents = false,
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
    };
}
