using System.Text.Json;

namespace ExcelController.UI;

public sealed class UiSettings
{
    public int Width { get; set; } = 1200;
    public int Height { get; set; } = 800;
    public int Left { get; set; } = -1;
    public int Top { get; set; } = -1;
    public bool Maximized { get; set; }
    public int BoxInfoHeight { get; set; } = DefaultBoxInfoHeight;

    private const int DefaultBoxInfoHeight = 170;

    public static int ClampBoxInfoHeight(
        int requested, int available, int panel1Min, int panel2Min, int splitterWidth)
    {
        var wanted = requested <= 0 ? DefaultBoxInfoHeight : requested;
        var upper = available - panel1Min - splitterWidth;
        if (upper < panel2Min) return panel2Min;
        return Math.Clamp(wanted, panel2Min, upper);
    }

    private static string SettingsPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
        "ExcelRealtimeController",
        "ui_settings.json");

    public static UiSettings Load()
    {
        try
        {
            var path = SettingsPath;
            if (!File.Exists(path)) return new UiSettings();
            return JsonSerializer.Deserialize<UiSettings>(File.ReadAllText(path))
                ?? new UiSettings();
        }
        catch (Exception)
        {
            return new UiSettings();
        }
    }

    public void Save()
    {
        try
        {
            var path = SettingsPath;
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, JsonSerializer.Serialize(
                this, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch (Exception)
        {
        }
    }
}
