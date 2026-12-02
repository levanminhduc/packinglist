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
    public void SizesFlowLeftToRightThenDownUsingWhateverColumnCountTheGridHas()
    {
        var sizes = new[] { "038", "040", "042", "044", "046", "048", "050" };

        WithSizes(sizes, (_, grid) =>
        {
            var columns = grid.ColumnCount;
            Assert.InRange(columns, 1, sizes.Length);

            for (var index = 0; index < sizes.Length; index++)
            {
                var position = grid.GetPositionFromControl(CellFor(grid, sizes[index]));
                Assert.Equal(index % columns, position.Column);
                Assert.Equal(index / columns, position.Row);
            }
        });
    }

    private static readonly string[] TwelveSizes =
        { "038", "040", "042", "044", "046", "048", "050", "052", "054", "056", "058", "060" };

    private const int GridCellLogicalWidth = 140;

    private static void Pump(int milliseconds)
    {
        var until = DateTime.UtcNow.AddMilliseconds(milliseconds);
        while (DateTime.UtcNow < until)
        {
            Application.DoEvents();
            Thread.Sleep(10);
        }
    }

    private static void Resize(SizeListSection section, int width)
    {
        section.Size = new Size(width, 400);
        section.PerformLayout();
        Application.DoEvents();
    }

    private static List<(int Column, int Row, string Size)> Placements(TableLayoutPanel grid, string[] sizes) =>
        sizes.Select(size =>
        {
            var position = grid.GetPositionFromControl(CellFor(grid, size));
            return (position.Column, position.Row, size);
        }).ToList();

    private static void AssertGridFitsTheWidth(SizeListSection section, TableLayoutPanel grid, int sizeCount)
    {
        var cell = section.LogicalToDeviceUnits(GridCellLogicalWidth);
        var columns = grid.ColumnCount;
        var available = grid.ClientSize.Width;
        var fitting = Math.Max(1, available / cell);

        Assert.True(columns >= 1, "luoi khong co cot nao");
        Assert.True(columns <= sizeCount, $"luoi co {columns} cot cho {sizeCount} size");
        Assert.True(columns == 1 || columns * cell <= available,
            $"{columns} cot x {cell}px = {columns * cell}px vuot be rong {available}px");
        Assert.True(columns == sizeCount || columns >= Math.Min(sizeCount, fitting) - 1,
            $"luoi chi dung {columns} cot trong khi vua {fitting} o ({available}px / {cell}px)");

        var widths = grid.GetColumnWidths().Take(columns).ToList();
        Assert.True(widths.Distinct().Count() == 1,
            "cac cot khong cung be rong: " + string.Join(",", widths));
        Assert.True(widths[0] == cell,
            $"moi cot phai rong dung mot o ({cell}px) nhung la {widths[0]}px");
    }

    private static void AssertCellsRunLeftToRightThenDown(TableLayoutPanel grid, string[] sizes)
    {
        var columns = grid.ColumnCount;
        var placements = Placements(grid, sizes);

        for (var index = 0; index < sizes.Length; index++)
        {
            Assert.True(
                placements[index].Column == index % columns && placements[index].Row == index / columns,
                $"size {sizes[index]} o (cot {placements[index].Column}, hang {placements[index].Row}) "
                + $"thay vi (cot {index % columns}, hang {index / columns})");
        }

        Assert.Equal(Math.Min(columns, sizes.Length), placements.Max(p => p.Column) + 1);
    }

    [Fact]
    public void TheGridHasAtLeastFourColumnsAtTheNarrowestAllowedWidth()
    {
        WithSizes(TwelveSizes, (section, grid) =>
        {
            Resize(section, 740);

            Assert.True(grid.ColumnCount >= 4, $"o be rong toi thieu chi co {grid.ColumnCount} cot");
            AssertGridFitsTheWidth(section, grid, TwelveSizes.Length);
            AssertCellsRunLeftToRightThenDown(grid, TwelveSizes);
        });
    }

    [Fact]
    public void TheGridHasAtLeastTenColumnsOnA1920WideWindow()
    {
        WithSizes(TwelveSizes, (section, grid) =>
        {
            Resize(section, 1900);

            Assert.True(grid.ColumnCount >= 10, $"o 1920 chi co {grid.ColumnCount} cot");
            AssertGridFitsTheWidth(section, grid, TwelveSizes.Length);
            AssertCellsRunLeftToRightThenDown(grid, TwelveSizes);
        });
    }

    [Fact]
    public void TheColumnCountFollowsTheWidthBothWays()
    {
        WithSizes(TwelveSizes, (section, grid) =>
        {
            Resize(section, 740);
            var narrow = grid.ColumnCount;

            Resize(section, 1900);
            var wide = grid.ColumnCount;
            AssertCellsRunLeftToRightThenDown(grid, TwelveSizes);

            Resize(section, 740);

            Assert.True(wide > narrow, $"rong ra van {narrow} cot (rong: {wide})");
            Assert.Equal(narrow, grid.ColumnCount);
            AssertCellsRunLeftToRightThenDown(grid, TwelveSizes);
        });
    }

    [Fact]
    public void TheGridNeverDropsBelowOneColumnWhateverTheWidth()
    {
        WithSizes(TwelveSizes, (section, grid) =>
        {
            Resize(section, 60);

            Assert.Equal(1, grid.ColumnCount);
            AssertCellsRunLeftToRightThenDown(grid, TwelveSizes);
        });
    }

    [Fact]
    public void TheGridNeverHasMoreColumnsThanSizes()
    {
        WithSizes(new[] { "038", "040", "042" }, (section, grid) =>
        {
            Resize(section, 1900);

            Assert.Equal(3, grid.ColumnCount);
        });
    }

    [Fact]
    public void ResizingKeepsTheSameControlsTheirTicksAndTheirTypedNumbers()
    {
        WithSizes(TwelveSizes, (section, grid) =>
        {
            Resize(section, 1900);
            var wide = grid.ColumnCount;

            Descendants(CellFor(grid, "038")).OfType<CheckBox>().Single().Checked = true;
            Descendants(CellFor(grid, "038")).OfType<TextBox>().Single().Text = "120";
            Descendants(CellFor(grid, "050")).OfType<CheckBox>().Single().Checked = true;
            Descendants(CellFor(grid, "050")).OfType<TextBox>().Single().Text = "75";
            Pump(50);

            var checksBefore = Descendants(grid).OfType<CheckBox>().ToList();
            var textsBefore = Descendants(grid).OfType<TextBox>().ToList();
            var tickedBefore = checksBefore.Select(box => box.Checked).ToList();
            var typedBefore = textsBefore.Select(box => box.Text).ToList();
            var selectedBefore = section.SelectedSizes().ToList();

            Resize(section, 740);

            Assert.NotEqual(wide, grid.ColumnCount);

            var checksAfter = Descendants(grid).OfType<CheckBox>().ToList();
            var textsAfter = Descendants(grid).OfType<TextBox>().ToList();
            Assert.Equal(checksBefore.Count, checksAfter.Count);
            Assert.Equal(textsBefore.Count, textsAfter.Count);
            foreach (var box in checksBefore) Assert.Contains(box, checksAfter);
            foreach (var box in textsBefore) Assert.Contains(box, textsAfter);

            Assert.Equal(tickedBefore, checksBefore.Select(box => box.Checked).ToList());
            Assert.Equal(typedBefore, textsBefore.Select(box => box.Text).ToList());
            Assert.Equal(selectedBefore, section.SelectedSizes().ToList());
            Assert.Equal("120", section.RawQuantities()["038"]);
            Assert.Equal("75", section.RawQuantities()["050"]);
        });
    }

    [Fact]
    public void ResizingLeavesTheSaveIndicatorAloneWhenNothingWasEdited()
    {
        WithSizes(TwelveSizes, (section, grid) =>
        {
            section.LoadFromExcel(TwelveSizes, new Dictionary<string, int> { ["038"] = 120 });
            Resize(section, 1900);
            Pump(50);

            var before = Descendants(section).OfType<Label>().Select(label => label.Text).ToList();

            Resize(section, 740);
            Pump(50);

            var after = Descendants(section).OfType<Label>().Select(label => label.Text).ToList();
            Assert.Equal(before, after);
            Assert.DoesNotContain(after, text => text.Contains("Chưa lưu"));
        });
    }

    private sealed class RecordingTransport : ExcelController.Ipc.IRpcTransport
    {
        private const string EmptySummary =
            "{\"total_qty\":100,\"items_per_box\":null,\"total_boxes\":0,\"full_boxes\":0," +
            "\"combined_boxes\":0,\"allocations\":[],\"combined_cartons\":[]}";

        private readonly System.Collections.Concurrent.BlockingCollection<string> _replies = new();
        private readonly List<string> _methods = new();

        public IReadOnlyList<string> Methods
        {
            get
            {
                lock (_methods) return _methods.ToList();
            }
        }

        public Task SendAsync(string message, CancellationToken cancellationToken)
        {
            var request = System.Text.Json.JsonDocument.Parse(message).RootElement;
            var id = request.GetProperty("id").GetInt64();
            var method = request.GetProperty("method").GetString()!;
            lock (_methods) _methods.Add(method);
            var result = method == "quantity.allocate" ? EmptySummary : "null";
            _replies.Add($"{{\"jsonrpc\":\"2.0\",\"id\":{id},\"result\":{result}}}");
            return Task.CompletedTask;
        }

        public Task<string?> ReceiveAsync(CancellationToken cancellationToken) =>
            Task.Run<string?>(() =>
            {
                try
                {
                    return _replies.Take(cancellationToken);
                }
                catch (OperationCanceledException)
                {
                    return null;
                }
            });
    }

    [Fact]
    public void ResizingAfterTypingKeepsTheUnsavedIndicatorAndSchedulesNoSaveOrAllocate()
    {
        OnStaThread(() =>
        {
            var transport = new RecordingTransport();
            var backend = BackendConnection.ForClient(new ExcelController.Ipc.RpcClient(transport));
            var state = new AppState();
            var context = new SectionContext(state, backend, new BusyGate(), _ => { });

            using var section = new SizeListSection(context);
            using var boxInfo = new BoxInfoSection(context);
            context.Sizes = section;
            context.BoxSummary = boxInfo;

            section.Size = new Size(1900, 400);
            section.CreateControl();

            state.SetWorkbook(@"C:\data\packing.xlsx", new[] { "Sheet1" }, "Sheet1");
            state.SetSizes(TwelveSizes);
            Application.DoEvents();

            var grid = Descendants(section).OfType<TableLayoutPanel>().Single();
            Descendants(CellFor(grid, "038")).OfType<CheckBox>().Single().Checked = true;
            Descendants(CellFor(grid, "038")).OfType<TextBox>().Single().Text = "120";
            Pump(900);

            var indicatorBefore = Descendants(section).OfType<Label>().Select(label => label.Text).ToList();
            Assert.Contains(indicatorBefore, text => text.Contains("Chưa lưu"));
            var callsBefore = transport.Methods.Count;

            Resize(section, 740);
            Pump(900);

            var indicatorAfter = Descendants(section).OfType<Label>().Select(label => label.Text).ToList();
            Assert.Equal(indicatorBefore, indicatorAfter);
            Assert.True(
                transport.Methods.Count == callsBefore,
                "doi kich thuoc da goi RPC: " + string.Join(",", transport.Methods.Skip(callsBefore)));

            backend.DisposeAsync().AsTask().Wait(TimeSpan.FromSeconds(10));
        });
    }

    [Fact]
    public void ResizingAnEmptyGridDoesNotThrow()
    {
        OnStaThread(() =>
        {
            var context = new SectionContext(new AppState(), new BackendConnection(), new BusyGate(), _ => { });

            using var section = new SizeListSection(context);
            using var boxInfo = new BoxInfoSection(context);
            context.Sizes = section;
            context.BoxSummary = boxInfo;

            section.Size = new Size(900, 400);
            section.CreateControl();
            Application.DoEvents();

            foreach (var width in new[] { 1900, 740, 60, 900 }) Resize(section, width);

            var grid = Descendants(section).OfType<TableLayoutPanel>().Single();
            Assert.Empty(Descendants(grid).OfType<CheckBox>());
        });
    }

    [Fact]
    public void ResizingTheNoSizesFoundNoticeKeepsItOnScreen()
    {
        OnStaThread(() =>
        {
            var state = new AppState();
            var context = new SectionContext(state, new BackendConnection(), new BusyGate(), _ => { });

            using var section = new SizeListSection(context);
            using var boxInfo = new BoxInfoSection(context);
            context.Sizes = section;
            context.BoxSummary = boxInfo;

            section.Size = new Size(900, 400);
            section.CreateControl();

            state.SetSizes(TwelveSizes);
            Application.DoEvents();
            state.SetSizes(Array.Empty<string>());
            Application.DoEvents();

            var grid = Descendants(section).OfType<TableLayoutPanel>().Single();
            foreach (var width in new[] { 1900, 740, 60, 900 })
            {
                Resize(section, width);

                var labels = Descendants(grid).OfType<Label>().Select(label => label.Text).ToList();
                Assert.Contains("Không tìm thấy size nào", labels);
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
