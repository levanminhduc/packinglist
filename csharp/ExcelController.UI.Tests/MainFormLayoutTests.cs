using System.Reflection;
using ExcelController.UI.Sections;
using Xunit;

namespace ExcelController.UI.Tests;

public class MainFormLayoutTests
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

    private static void WithLaidOutForm(Action<MainForm> assert) => OnStaThread(() =>
    {
        using var form = new MainForm();
        form.Size = new Size(1200, 900);
        form.CreateControl();
        form.PerformLayout();
        assert(form);
    });

    private static IEnumerable<Control> Descendants(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (var nested in Descendants(child)) yield return nested;
        }
    }

    private static T Single<T>(Control root) where T : Control =>
        Descendants(root).OfType<T>().Single();

    [Fact]
    public void EverySectionOfTheOldLayoutIsOnScreenAtOnce()
    {
        WithLaidOutForm(form =>
        {
            Assert.NotNull(Single<FileSection>(form));
            Assert.NotNull(Single<SheetSection>(form));
            Assert.NotNull(Single<FilterConfigSection>(form));
            Assert.NotNull(Single<CurrentInfoSection>(form));
            Assert.NotNull(Single<ActionsSection>(form));
            Assert.NotNull(Single<SizeListSection>(form));
            Assert.NotNull(Single<BoxInfoSection>(form));
        });
    }

    [Fact]
    public void TheAppNoLongerHidesAnythingBehindTabs()
    {
        WithLaidOutForm(form =>
        {
            Assert.Empty(Descendants(form).OfType<TabControl>());
        });
    }

    [Fact]
    public void TheSectionsAreStackedTopToBottomWithoutOverlapping()
    {
        WithLaidOutForm(form =>
        {
            var order = new Control[]
            {
                Single<FileSection>(form),
                Single<SheetSection>(form),
                Single<FilterConfigSection>(form),
                Single<CurrentInfoSection>(form),
                Single<ActionsSection>(form),
                Single<SizeListSection>(form),
                Single<BoxInfoSection>(form),
            };

            for (var i = 1; i < order.Length; i++)
            {
                var above = order[i - 1];
                var below = order[i];
                var belowTop = ScreenTop(below);
                var aboveBottom = ScreenTop(above) + above.Height;
                Assert.True(
                    belowTop >= aboveBottom,
                    $"{below.GetType().Name} bat dau o y={belowTop} nhung "
                    + $"{above.GetType().Name} ket thuc o y={aboveBottom}");
            }
        });
    }

    private static int ScreenTop(Control control)
    {
        var top = 0;
        for (var current = control; current is not null and not Form; current = current.Parent)
        {
            top += current.Top;
        }
        return top;
    }

    private static SplitContainer FindSplit(MainForm form)
    {
        var splits = Descendants(form).OfType<SplitContainer>().ToList();
        Assert.True(splits.Count == 1, $"MainForm co {splits.Count} SplitContainer, can dung 1");
        return splits[0];
    }

    private static AppState StateOf(MainForm form)
    {
        var field = typeof(MainForm).GetField("_state", BindingFlags.NonPublic | BindingFlags.Instance);
        Assert.True(field is not null, "MainForm khong con truong _state");
        return (AppState)field!.GetValue(form)!;
    }

    private static readonly string[] TwelveSizes =
        { "038", "040", "042", "044", "046", "048", "050", "052", "054", "056", "058", "060" };

    [Fact]
    public void TheSizeListAndTheBoxInfoShareOneHorizontalSplitContainerWithTheSizeListOnTop()
    {
        WithLaidOutForm(form =>
        {
            var split = FindSplit(form);

            Assert.Equal(Orientation.Horizontal, split.Orientation);
            Assert.Single(Descendants(split.Panel1).OfType<SizeListSection>());
            Assert.Single(Descendants(split.Panel2).OfType<BoxInfoSection>());
            Assert.Empty(Descendants(split.Panel1).OfType<BoxInfoSection>());
            Assert.Empty(Descendants(split.Panel2).OfType<SizeListSection>());
            Assert.Equal(FixedPanel.Panel2, split.FixedPanel);
        });
    }

    [Fact]
    public void TheBoxInfoKeepsItsHeightWhenTheWindowGetsTaller()
    {
        OnStaThread(() =>
        {
            using var form = new MainForm();
            form.Size = new Size(1200, 900);
            form.CreateControl();
            form.PerformLayout();
            Application.DoEvents();

            var split = FindSplit(form);
            var boxBefore = split.Panel2.Height;
            var sizesBefore = split.Panel1.Height;

            form.Height = 1000;
            form.PerformLayout();
            Application.DoEvents();

            Assert.Equal(boxBefore, split.Panel2.Height);
            Assert.True(
                split.Panel1.Height >= sizesBefore + 90,
                $"khung size chi cao tu {sizesBefore} len {split.Panel1.Height} khi cua so cao them 100px");

            form.Height = 800;
            form.PerformLayout();
            Application.DoEvents();

            Assert.Equal(boxBefore, split.Panel2.Height);
        });
    }

    [Fact]
    public void TheMinimumHeightFitsA1366By768ScreenMinusTheTaskbar()
    {
        OnStaThread(() =>
        {
            using var form = new MainForm();
            Assert.True(form.MinimumSize.Height <= 728, $"MinimumSize.Height = {form.MinimumSize.Height}");
        });
    }

    private static void AtMinimumSizeWithTwelveSizes(Action<MainForm> assert) => OnStaThread(() =>
    {
        using var form = new MainForm();
        form.Size = form.MinimumSize;
        form.CreateControl();
        form.PerformLayout();

        StateOf(form).SetSizes(TwelveSizes);
        Application.DoEvents();
        form.PerformLayout();
        Application.DoEvents();

        assert(form);
    });

    [Fact]
    public void AtTheMinimumSizeTheSizeGridShowsAtLeastTwoFullRowsOfCells()
    {
        AtMinimumSizeWithTwelveSizes(form =>
        {
            var section = Single<SizeListSection>(form);
            var grid = Descendants(section).OfType<TableLayoutPanel>().Single();
            var cells = grid.Controls.Cast<Control>()
                .Where(cell => grid.GetPositionFromControl(cell).Row < 2)
                .ToList();

            Assert.True(
                cells.Select(cell => grid.GetPositionFromControl(cell).Row).Distinct().Count() == 2,
                $"luoi chi co {grid.RowCount} hang");

            var hidden = cells
                .Where(cell => !IsFullyVisible(cell, section))
                .Select(cell => $"{cell.Bounds} trong {grid.Parent!.ClientRectangle}")
                .ToList();
            Assert.True(
                hidden.Count == 0,
                "o o 2 hang dau khong nam tron trong vung hien thi cua luoi: " + string.Join("; ", hidden));
        });
    }

    [Fact]
    public void AtTheMinimumSizeTheBoxInfoInputIsAtLeast48LogicalPixelsTall()
    {
        AtMinimumSizeWithTwelveSizes(form =>
        {
            var inputs = Descendants(Single<BoxInfoSection>(form)).OfType<TextBox>().ToList();
            Assert.NotEmpty(inputs);

            var needed = form.LogicalToDeviceUnits(48);
            foreach (var input in inputs)
            {
                Assert.True(
                    input.Height >= needed,
                    $"o nhap cao {input.Height}px, can it nhat {needed}px");
            }
        });
    }

    [Fact]
    public void DraggingTheSplitterToEitherEdgeNeverShrinksAPanelBelowItsMinimum()
    {
        AtMinimumSizeWithTwelveSizes(form =>
        {
            var split = FindSplit(form);
            Assert.True(split.Panel1MinSize > 0, "Panel1MinSize chua dat");
            Assert.True(split.Panel2MinSize > 0, "Panel2MinSize chua dat");

            TrySetSplitterDistance(split, 0);
            form.PerformLayout();
            Application.DoEvents();
            Assert.True(split.Panel1.Height >= split.Panel1MinSize,
                $"keo len sat: khung size cao {split.Panel1.Height} < {split.Panel1MinSize}");
            Assert.True(split.Panel2.Height >= split.Panel2MinSize,
                $"keo len sat: khung thung cao {split.Panel2.Height} < {split.Panel2MinSize}");

            TrySetSplitterDistance(split, split.Height);
            form.PerformLayout();
            Application.DoEvents();
            Assert.True(split.Panel1.Height >= split.Panel1MinSize,
                $"keo xuong sat: khung size cao {split.Panel1.Height} < {split.Panel1MinSize}");
            Assert.True(split.Panel2.Height >= split.Panel2MinSize,
                $"keo xuong sat: khung thung cao {split.Panel2.Height} < {split.Panel2MinSize}");
        });
    }

    private static void TrySetSplitterDistance(SplitContainer split, int distance)
    {
        try
        {
            split.SplitterDistance = distance;
        }
        catch (Exception error) when (error is InvalidOperationException or ArgumentException)
        {
        }
    }

    [Fact]
    public void TheStatusStripSitsBelowEverySection()
    {
        WithLaidOutForm(form =>
        {
            var status = form.Controls.OfType<StatusStrip>().Single();
            var lowest = Descendants(form)
                .OfType<SectionBase>()
                .Max(section => section.Parent!.PointToScreen(section.Location).Y + section.Height);
            var statusTop = status.Parent!.PointToScreen(status.Location).Y;

            Assert.True(statusTop >= lowest,
                $"thanh trang thai o y={statusTop} nhung khung thap nhat ket thuc o y={lowest}");
        });
    }

    [Fact]
    public void TheSizeListGetsTheSpaceThatIsLeftOver()
    {
        WithLaidOutForm(form =>
        {
            var sizes = Single<SizeListSection>(form);
            var info = Single<CurrentInfoSection>(form);

            Assert.True(sizes.Height > info.Height,
                $"khung size chi cao {sizes.Height}px, khong duoc uu tien khong gian con lai");
        });
    }

    [Fact]
    public void NoSectionIsClippedAtTheNarrowestAllowedWidth()
    {
        OnStaThread(() =>
        {
            using var form = new MainForm();
            form.Size = form.MinimumSize;
            form.CreateControl();
            form.PerformLayout();

            var clipped = Descendants(form)
                .OfType<SectionBase>()
                .SelectMany(section => section.Controls.Cast<Control>()
                    .Where(row => row.PreferredSize.Width > row.Width)
                    .Select(row => $"{section.GetType().Name} can {row.PreferredSize.Width}px "
                        + $"nhung chi co {row.Width}px"))
                .ToList();

            Assert.True(clipped.Count == 0,
                "khung bi cat o be rong toi thieu: " + string.Join(", ", clipped));
        });
    }

    [Fact]
    public void EveryButtonHasRoomForVietnameseMarksBelowTheBaseline()
    {
        WithLaidOutForm(form =>
        {
            var tooShort = Descendants(form)
                .OfType<Button>()
                .Where(button => button.Height < 28)
                .Select(button => $"'{button.Text}' cao {button.Height}px")
                .ToList();

            Assert.True(
                tooShort.Count == 0,
                "nut qua thap, dau nang se bi cat: " + string.Join(", ", tooShort));
        });
    }

    [Fact]
    public void EveryButtonIsFullyVisibleInsideItsSection()
    {
        WithLaidOutForm(form =>
        {
            var clipped = Descendants(form)
                .OfType<Button>()
                .Where(button => !IsFullyVisible(button, form))
                .Select(button => $"{button.Text} {button.Bounds}")
                .ToList();

            Assert.True(
                clipped.Count == 0,
                "nut bi che hoac bi cat: " + string.Join(", ", clipped));
        });
    }

    private static bool IsFullyVisible(Control control, Control root)
    {
        if (control.Width <= 0 || control.Height <= 0) return false;

        var area = control.Bounds;
        for (var parent = control.Parent; parent is not null; parent = parent.Parent)
        {
            if (!parent.ClientRectangle.Contains(area)) return false;
            if (ReferenceEquals(parent, root)) break;
            area.Offset(parent.Left, parent.Top);
        }
        return true;
    }
}
