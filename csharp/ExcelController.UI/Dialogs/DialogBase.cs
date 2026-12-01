namespace ExcelController.UI.Dialogs;

public abstract class DialogBase : Form
{
    protected DialogBase(string title)
    {
        Text = title;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoScaleDimensions = new SizeF(96, 96);
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;

        Body = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = UiTheme.DialogPadding,
        };
        Body.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        Body.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        ButtonBar = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(UiTheme.RowGap),
        };

        Controls.Add(Body);
        Controls.Add(ButtonBar);
    }

    protected TableLayoutPanel Body { get; }

    protected FlowLayoutPanel ButtonBar { get; }

    protected void AddField(string label, Control field)
    {
        var row = Body.RowCount;
        Body.RowCount = row + 1;
        Body.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var caption = UiControls.Caption(label);
        caption.Margin = new Padding(0, UiTheme.RowGap / 2, UiTheme.RowGap, UiTheme.RowGap / 2);
        field.Anchor = AnchorStyles.Left;
        field.Margin = new Padding(0, UiTheme.RowGap / 2, 0, UiTheme.RowGap / 2);

        Body.Controls.Add(caption, 0, row);
        Body.Controls.Add(field, 1, row);
    }

    protected void SetButtons(Button accept, Button? cancel)
    {
        if (cancel is not null)
        {
            ButtonBar.Controls.Add(cancel);
            CancelButton = cancel;
        }

        ButtonBar.Controls.Add(accept);
        AcceptButton = accept;
    }
}
