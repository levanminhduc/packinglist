using ExcelController.UI;
using ExcelController.UI.Sections;
using Xunit;

namespace ExcelController.UI.Tests;

public class SaveIndicatorTests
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

    private static void WithSizes(Action<SizeListSection, BusyGate, TableLayoutPanel> assert) =>
        OnStaThread(() =>
        {
            var state = new AppState();
            var gate = new BusyGate();
            var context = new SectionContext(state, new BackendConnection(), gate, _ => { });

            using var section = new SizeListSection(context);
            using var boxInfo = new BoxInfoSection(context);
            context.Sizes = section;
            context.BoxSummary = boxInfo;

            section.Size = new Size(900, 300);
            section.CreateControl();

            state.SetWorkbook(@"C:\data\MH123.xlsx", new[] { "Sheet1" }, "Sheet1");
            state.SetSizes(new[] { "038", "040" });
            Application.DoEvents();

            var grid = Descendants(section).OfType<TableLayoutPanel>().Single();
            assert(section, gate, grid);
        });

    private static Control CellFor(TableLayoutPanel grid, string size) =>
        grid.Controls
            .Cast<Control>()
            .Single(cell => Descendants(cell).OfType<CheckBox>().Any(box => box.Text == size));

    private static void PumpFor(int milliseconds)
    {
        var until = DateTime.UtcNow.AddMilliseconds(milliseconds);
        while (DateTime.UtcNow < until)
        {
            Application.DoEvents();
            Thread.Sleep(10);
        }
    }

    [Fact]
    public void TypingAQuantityNeverFlipsTheSharedBusyGate()
    {
        WithSizes((_, gate, grid) =>
        {
            var fired = 0;
            gate.BusyChanged += (_, _) => fired++;

            Descendants(CellFor(grid, "038")).OfType<TextBox>().Single().Text = "120";
            PumpFor(600);

            Assert.True(fired == 0, $"BusyChanged phat {fired} lan khi go so luong");
        });
    }

    [Fact]
    public void TickingASizeNeverFlipsTheSharedBusyGate()
    {
        WithSizes((_, gate, grid) =>
        {
            var fired = 0;
            gate.BusyChanged += (_, _) => fired++;

            Descendants(CellFor(grid, "040")).OfType<CheckBox>().Single().Checked = true;
            PumpFor(600);

            Assert.True(fired == 0, $"BusyChanged phat {fired} lan khi tick size");
        });
    }

    [Fact]
    public void EditingAQuantityShowsTheUnsavedIndicator()
    {
        WithSizes((section, _, grid) =>
        {
            Descendants(CellFor(grid, "038")).OfType<TextBox>().Single().Text = "120";
            Application.DoEvents();

            var labels = Descendants(section).OfType<Label>().Select(label => label.Text).ToList();
            Assert.Contains(labels, text => text.Contains("Chưa lưu"));
        });
    }

    [Fact]
    public void TickingASizeShowsTheUnsavedIndicator()
    {
        WithSizes((section, _, grid) =>
        {
            Descendants(CellFor(grid, "040")).OfType<CheckBox>().Single().Checked = true;
            Application.DoEvents();

            var labels = Descendants(section).OfType<Label>().Select(label => label.Text).ToList();
            Assert.Contains(labels, text => text.Contains("Chưa lưu"));
        });
    }
}
