using ExcelController.UI;
using Xunit;

namespace ExcelController.UI.Tests;

public class AppStateTests
{
    private static AppState Opened()
    {
        var state = new AppState();
        state.SetWorkbook(@"D:\du_lieu\6012.xlsx", new[] { "GOC", "9013501" }, "GOC");
        return state;
    }

    [Fact]
    public void DerivesTheProductCodeFromTheFileName()
    {
        var state = Opened();

        Assert.Equal("6012", state.MaHang);
        Assert.Equal("6012.xlsx", state.FileName);
    }

    [Fact]
    public void KnowsWhetherAWorkbookIsOpen()
    {
        Assert.False(new AppState().HasWorkbook);
        Assert.True(Opened().HasWorkbook);
    }

    [Fact]
    public void AnnouncesANewWorkbook()
    {
        var state = new AppState();
        var announced = 0;
        state.WorkbookChanged += (_, _) => announced++;

        state.SetWorkbook(@"D:\a.xlsx", new[] { "GOC" }, "GOC");

        Assert.Equal(1, announced);
    }

    [Fact]
    public void ForgetsTheOldSizesWhenANewWorkbookOpens()
    {
        var state = Opened();
        state.SetSizes(new[] { "038", "040" });

        state.SetWorkbook(@"D:\b.xlsx", new[] { "GOC" }, "GOC");

        Assert.Empty(state.Sizes);
    }

    [Fact]
    public void StaysQuietWhenTheSheetListIsUnchanged()
    {
        var state = Opened();
        var announced = 0;
        state.WorkbookChanged += (_, _) => announced++;

        state.SetSheetNames(new[] { "GOC", "9013501" });

        Assert.Equal(0, announced);
    }

    [Fact]
    public void AnnouncesAnAddedSheet()
    {
        var state = Opened();
        var announced = 0;
        state.WorkbookChanged += (_, _) => announced++;

        state.SetSheetNames(new[] { "GOC", "9013501", "9013502" });

        Assert.Equal(1, announced);
    }

    [Fact]
    public void StaysQuietWhenTheSizesAreUnchanged()
    {
        var state = Opened();
        state.SetSizes(new[] { "038", "040" });
        var announced = 0;
        state.SizesChanged += (_, _) => announced++;

        state.SetSizes(new[] { "038", "040" });

        Assert.Equal(0, announced);
    }

    [Fact]
    public void AnnouncesASheetSwitchOnlyWhenItActuallyChanges()
    {
        var state = Opened();
        var announced = 0;
        state.SheetChanged += (_, _) => announced++;

        state.SetCurrentSheet("GOC");
        state.SetCurrentSheet("9013501");

        Assert.Equal(1, announced);
        Assert.Equal("9013501", state.CurrentSheet);
    }

    [Fact]
    public void AnnouncesTheConnectionOnlyWhenItFlips()
    {
        var state = new AppState();
        var announced = 0;
        state.ConnectionChanged += (_, _) => announced++;

        state.Connected = true;
        state.Connected = true;
        state.Connected = false;

        Assert.Equal(2, announced);
    }

    [Fact]
    public void ClearingLeavesNothingBehindFromThePreviousFile()
    {
        var state = Opened();
        state.SetSizes(new[] { "038" });
        state.SetHeader("PO-1", "BLACK");

        state.Clear();

        Assert.False(state.HasWorkbook);
        Assert.Empty(state.Sizes);
        Assert.Empty(state.SheetNames);
        Assert.Equal("", state.Po);
        Assert.Equal("", state.Color);
        Assert.Equal("", state.MaHang);
    }
}
