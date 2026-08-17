using ExcelController.UI;
using ExcelController.UI.Sections;
using Xunit;

namespace ExcelController.UI.Tests;

public class SizeListSectionTests
{
    private static void OnStaThread(Action action)
    {
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                action();
            }
            catch (Exception error)
            {
                failure = error;
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (failure is not null) throw failure;
    }

    private static IEnumerable<Control> Descendants(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (var nested in Descendants(child)) yield return nested;
        }
    }

    private static void WithSizes(string[] sizes, Action<SizeListSection, TableLayoutPanel> assert) =>
        OnStaThread(() =>
        {
            var state = new AppState();
            var backend = new BackendConnection();
            var context = new SectionContext(state, backend, new BusyGate(), _ => { });

            using var section = new SizeListSection(context);
            using var boxInfo = new BoxInfoSection(context);
            context.Sizes = section;
            context.BoxSummary = boxInfo;

            section.Size = new Size(900, 300);
            section.CreateControl();

            state.SetSizes(sizes);
            Application.DoEvents();

            var grid = Descendants(section).OfType<TableLayoutPanel>().Single();
            assert(section, grid);
        });

    private static Control CellFor(TableLayoutPanel grid, string size) =>
        grid.Controls
            .Cast<Control>()
            .Single(cell => Descendants(cell).OfType<CheckBox>().Any(box => box.Text == size));

    [Fact]
    public void EachSizeGetsACheckboxAndItsOwnQuantityBoxSideBySide()
    {
        WithSizes(new[] { "038", "040", "042" }, (_, grid) =>
        {
            foreach (var size in new[] { "038", "040", "042" })
            {
                var cell = CellFor(grid, size);
                Assert.Single(Descendants(cell).OfType<CheckBox>());
                Assert.Single(Descendants(cell).OfType<TextBox>());
            }
        });
    }

    [Fact]
    public void NothingInACellIsClippedByTheCellItSitsIn()
    {
        WithSizes(new[] { "038", "040", "042" }, (_, grid) =>
        {
            foreach (Control cell in grid.Controls)
            {
                foreach (Control child in cell.Controls)
                {
                    Assert.True(
                        child.Bottom <= cell.Height,
                        $"{child.GetType().Name} '{child.Text}' cao den y={child.Bottom} "
                        + $"nhung o chua chi cao {cell.Height}px");
                    Assert.True(
                        child.Right <= cell.Width,
                        $"{child.GetType().Name} '{child.Text}' rong den x={child.Right} "
                        + $"nhung o chua chi rong {cell.Width}px");
                }
            }
        });
    }

    [Fact]
    public void SizesFlowFiveToARowLikeTheOldWindow()
    {
        var sizes = new[] { "038", "040", "042", "044", "046", "048", "050" };

        WithSizes(sizes, (_, grid) =>
        {
            Assert.Equal(5, grid.ColumnCount);

            for (var index = 0; index < sizes.Length; index++)
            {
                var position = grid.GetPositionFromControl(CellFor(grid, sizes[index]));
                Assert.Equal(index % 5, position.Column);
                Assert.Equal(index / 5, position.Row);
            }
        });
    }

    [Fact]
    public void TypedQuantitiesSurviveARebuildOfTheSameSizes()
    {
        OnStaThread(() =>
        {
            var state = new AppState();
            var context = new SectionContext(state, new BackendConnection(), new BusyGate(), _ => { });

            using var section = new SizeListSection(context);
            using var boxInfo = new BoxInfoSection(context);
            context.Sizes = section;
            context.BoxSummary = boxInfo;

            section.Size = new Size(900, 300);
            section.CreateControl();

            state.SetSizes(new[] { "038", "040" });
            Application.DoEvents();

            var grid = Descendants(section).OfType<TableLayoutPanel>().Single();
            Descendants(CellFor(grid, "038")).OfType<TextBox>().Single().Text = "120";

            state.SetSizes(new[] { "038", "040", "042" });
            Application.DoEvents();

            Assert.Equal("120", section.RawQuantities()["038"]);
        });
    }

    private static void WithSection(Action<SizeListSection> assert) =>
        OnStaThread(() =>
        {
            var state = new AppState();
            var context = new SectionContext(state, new BackendConnection(), new BusyGate(), _ => { });

            using var section = new SizeListSection(context);
            using var boxInfo = new BoxInfoSection(context);
            context.Sizes = section;
            context.BoxSummary = boxInfo;

            section.Size = new Size(900, 300);
            section.CreateControl();

            assert(section);
        });

    [Fact]
    public void ASheetOnlyTicksTheSizesItActuallyHasQuantitiesFor()
    {
        WithSection(section =>
        {
            section.LoadFromExcel(
                new[] { "038", "040", "042" },
                new Dictionary<string, int> { ["038"] = 120, ["042"] = 60 });

            Assert.Equal(new[] { "038", "042" }, section.SelectedSizes());
            Assert.Equal("120", section.RawQuantities()["038"]);
            Assert.Equal("", section.RawQuantities()["040"]);
        });
    }

    [Fact]
    public void TicksFromTheOldSheetDoNotFollowYouToTheNextOne()
    {
        WithSection(section =>
        {
            section.LoadFromExcel(
                new[] { "038", "040" },
                new Dictionary<string, int> { ["038"] = 120, ["040"] = 60 });

            section.LoadFromExcel(
                new[] { "038", "040" },
                new Dictionary<string, int> { ["038"] = 90 });

            Assert.Equal(new[] { "038" }, section.SelectedSizes());
        });
    }

    [Fact]
    public void QuantitiesFromTheOldSheetDoNotFollowYouToTheNextOne()
    {
        WithSection(section =>
        {
            section.LoadFromExcel(
                new[] { "038", "040" },
                new Dictionary<string, int> { ["038"] = 120, ["040"] = 60 });

            section.LoadFromExcel(
                new[] { "038", "040" },
                new Dictionary<string, int> { ["038"] = 90 });

            Assert.Equal("90", section.RawQuantities()["038"]);
            Assert.Equal("", section.RawQuantities()["040"]);
        });
    }

    [Fact]
    public void ReloadingFromExcelWipesWhatWasTypedByHand()
    {
        WithSection(section =>
        {
            section.LoadFromExcel(new[] { "038", "040" }, new Dictionary<string, int>());

            var grid = Descendants(section).OfType<TableLayoutPanel>().Single();
            Descendants(CellFor(grid, "040")).OfType<TextBox>().Single().Text = "77";

            section.LoadFromExcel(
                new[] { "038", "040" },
                new Dictionary<string, int> { ["038"] = 90 });

            Assert.Equal("", section.RawQuantities()["040"]);
            Assert.Equal(new[] { "038" }, section.SelectedSizes());
        });
    }

    [Fact]
    public void SelectingEverythingTicksEverySize()
    {
        WithSizes(new[] { "038", "040", "042" }, (section, grid) =>
        {
            foreach (Control cell in grid.Controls)
            {
                Descendants(cell).OfType<CheckBox>().Single().Checked = true;
            }

            Assert.Equal(3, section.SelectedSizes().Count);
        });
    }

    [Fact]
    public void SwitchingToASheetWithNoSizesSaysSoInsteadOfLeavingTheOldOnes()
    {
        OnStaThread(() =>
        {
            var state = new AppState();
            var context = new SectionContext(state, new BackendConnection(), new BusyGate(), _ => { });

            using var section = new SizeListSection(context);
            using var boxInfo = new BoxInfoSection(context);
            context.Sizes = section;
            context.BoxSummary = boxInfo;

            section.Size = new Size(900, 300);
            section.CreateControl();

            state.SetSizes(new[] { "038", "040" });
            Application.DoEvents();

            state.SetSizes(Array.Empty<string>());
            Application.DoEvents();

            var grid = Descendants(section).OfType<TableLayoutPanel>().Single();
            var labels = Descendants(grid).OfType<Label>().Select(label => label.Text).ToList();

            Assert.Contains("Không tìm thấy size nào", labels);
            Assert.Empty(section.SelectedSizes());
        });
    }
}
