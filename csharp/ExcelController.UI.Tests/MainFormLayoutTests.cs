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
                Assert.True(
                    below.Top >= above.Bottom,
                    $"{below.GetType().Name} bat dau o y={below.Top} nhung "
                    + $"{above.GetType().Name} ket thuc o y={above.Bottom}");
            }
        });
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
