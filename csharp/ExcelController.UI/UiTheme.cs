namespace ExcelController.UI;

public static class UiTheme
{
    public static Color Muted => SystemColors.GrayText;

    public static Color Value => SystemColors.ControlText;

    public static Color Success { get; } = Color.FromArgb(46, 125, 50);

    public static Color Danger { get; } = Color.FromArgb(198, 40, 40);

    public static Color Info { get; } = Color.FromArgb(21, 101, 192);

    public static Color PrimaryBack { get; } = Color.FromArgb(200, 230, 201);

    public static Color PrimaryBorder { get; } = Color.FromArgb(189, 189, 189);

    public const int ButtonHeight = 30;

    public const int PrimaryButtonHeight = 40;

    public const int RowGap = 8;

    public static Padding SectionPadding { get; } = new(10, 6, 10, 8);

    public static Padding DialogPadding { get; } = new(14);

    public static Font MonoFont { get; } = new(FontFamily.GenericMonospace, 9f);
}
