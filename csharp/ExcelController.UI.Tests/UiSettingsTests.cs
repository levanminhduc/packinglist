using System.Reflection;
using System.Text.Json;
using ExcelController.UI;
using Xunit;

namespace ExcelController.UI.Tests;

public class UiSettingsTests
{
    private static int BoxInfoHeightOf(UiSettings settings)
    {
        var property = typeof(UiSettings).GetProperty("BoxInfoHeight", BindingFlags.Public | BindingFlags.Instance);
        Assert.True(property is not null, "UiSettings chua co thuoc tinh BoxInfoHeight");
        Assert.Equal(typeof(int), property!.PropertyType);
        return (int)property.GetValue(settings)!;
    }

    private static int Clamp(int requested, int available, int panel1Min, int panel2Min, int splitterWidth)
    {
        var method = typeof(UiSettings).GetMethod(
            "ClampBoxInfoHeight",
            BindingFlags.Public | BindingFlags.Static,
            new[] { typeof(int), typeof(int), typeof(int), typeof(int), typeof(int) });
        Assert.True(
            method is not null,
            "UiSettings chua co public static int ClampBoxInfoHeight(int requested, int available, "
            + "int panel1Min, int panel2Min, int splitterWidth)");
        Assert.Equal(typeof(int), method!.ReturnType);
        return (int)method.Invoke(null, new object[] { requested, available, panel1Min, panel2Min, splitterWidth })!;
    }

    [Fact]
    public void TheBoxInfoHeightDefaultsTo170()
    {
        Assert.Equal(170, BoxInfoHeightOf(new UiSettings()));
    }

    [Fact]
    public void AnOldSettingsFileWithoutTheKeyStillLoadsWithTheDefault()
    {
        var settings = JsonSerializer.Deserialize<UiSettings>(
            "{\"Width\":1000,\"Height\":700,\"Left\":10,\"Top\":20,\"Maximized\":false}");

        Assert.NotNull(settings);
        Assert.Equal(1000, settings!.Width);
        Assert.Equal(170, BoxInfoHeightOf(settings));
    }

    [Fact]
    public void ASavedBoxInfoHeightRoundTripsThroughJson()
    {
        var property = typeof(UiSettings).GetProperty("BoxInfoHeight", BindingFlags.Public | BindingFlags.Instance);
        Assert.True(property is not null, "UiSettings chua co thuoc tinh BoxInfoHeight");
        Assert.True(property!.CanWrite, "BoxInfoHeight khong ghi duoc");

        var settings = new UiSettings();
        property.SetValue(settings, 250);

        var loaded = JsonSerializer.Deserialize<UiSettings>(JsonSerializer.Serialize(settings));

        Assert.Equal(250, BoxInfoHeightOf(loaded!));
    }

    [Fact]
    public void AValueInsideTheRangeIsKept()
    {
        Assert.Equal(250, Clamp(250, 600, 200, 80, 6));
    }

    [Theory]
    [InlineData(-5)]
    [InlineData(0)]
    [InlineData(int.MinValue)]
    public void ANonPositiveValueFallsBackToTheDefault(int requested)
    {
        Assert.Equal(170, Clamp(requested, 600, 200, 80, 6));
    }

    [Fact]
    public void TheDefaultIsItselfClampedToTheRange()
    {
        Assert.Equal(100, Clamp(0, 300, 194, 80, 6));
    }

    [Theory]
    [InlineData(100000)]
    [InlineData(int.MaxValue)]
    public void ATooLargeValueIsClampedSoTheTopPanelKeepsItsMinimum(int requested)
    {
        Assert.Equal(600 - 200 - 6, Clamp(requested, 600, 200, 80, 6));
    }

    [Fact]
    public void ATooSmallPositiveValueIsClampedToTheBottomPanelMinimum()
    {
        Assert.Equal(80, Clamp(10, 600, 200, 80, 6));
    }

    [Theory]
    [InlineData(80)]
    [InlineData(394)]
    public void TheRangeBoundariesAreInclusive(int requested)
    {
        Assert.Equal(requested, Clamp(requested, 600, 200, 80, 6));
    }

    [Fact]
    public void AnEmptyRangeReturnsTheBottomPanelMinimum()
    {
        Assert.Equal(80, Clamp(170, 200, 150, 80, 6));
        Assert.Equal(80, Clamp(-1, 0, 150, 80, 6));
    }
}
