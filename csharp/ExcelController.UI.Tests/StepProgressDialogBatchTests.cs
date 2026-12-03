using ExcelController.UI;
using ExcelController.UI.Dialogs;
using Xunit;

namespace ExcelController.UI.Tests;

public class StepProgressDialogBatchTests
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

    private static Label RowOf(StepProgressDialog dialog, string fileName) =>
        Descendants(dialog).OfType<Label>().Single(label => label.Text.Contains(fileName));

    private static readonly string[] Files = { "PO_Alpha.pdf", "PO_Beta.pdf", "PO_Gamma.pdf" };

    [Fact]
    public void StartStepWithDetailKeepsTheLetterCaseOfTheDetail()
    {
        OnStaThread(() =>
        {
            using var dialog = new StepProgressDialog("Nhập nhiều PDF", Files);

            dialog.StartStep(1, "Sao chép sheet GOC");

            var row = RowOf(dialog, "PO_Beta.pdf");
            Assert.Contains("Sao chép sheet GOC", row.Text);
            Assert.DoesNotContain("sao chép sheet goc", row.Text);
        });
    }

    [Fact]
    public void StartStepWithDetailShowsTheFileNameTogetherWithTheStepName()
    {
        OnStaThread(() =>
        {
            using var dialog = new StepProgressDialog("Nhập nhiều PDF", Files);

            dialog.StartStep(0, "Đọc PDF");

            var row = RowOf(dialog, "PO_Alpha.pdf");
            Assert.Contains("PO_Alpha.pdf", row.Text);
            Assert.Contains("Đọc PDF", row.Text);
            Assert.Equal(UiTheme.Info, row.ForeColor);
        });
    }

    [Fact]
    public void StartStepWithDetailDoesNotTouchTheRowsOfOtherFiles()
    {
        OnStaThread(() =>
        {
            using var dialog = new StepProgressDialog("Nhập nhiều PDF", Files);

            dialog.StartStep(1, "Đọc PDF");

            Assert.DoesNotContain("Đọc PDF", RowOf(dialog, "PO_Gamma.pdf").Text);
        });
    }

    [Fact]
    public void FailStepMarksTheRowWithBangAndTheDangerColour()
    {
        OnStaThread(() =>
        {
            using var dialog = new StepProgressDialog("Nhập nhiều PDF", Files);
            dialog.StartStep(1, "Đọc PDF");

            dialog.FailStep(1);

            var row = RowOf(dialog, "PO_Beta.pdf");
            Assert.StartsWith("[!]", row.Text);
            Assert.Contains("PO_Beta.pdf", row.Text);
            Assert.Equal(UiTheme.Danger, row.ForeColor);
        });
    }

    [Fact]
    public void FailStepLeavesTheOtherRowsUnmarked()
    {
        OnStaThread(() =>
        {
            using var dialog = new StepProgressDialog("Nhập nhiều PDF", Files);

            dialog.FailStep(1);

            Assert.DoesNotContain("[!]", RowOf(dialog, "PO_Alpha.pdf").Text);
            Assert.DoesNotContain("[!]", RowOf(dialog, "PO_Gamma.pdf").Text);
        });
    }

    [Fact]
    public void FailStepWithAnIndexOutOfRangeDoesNotThrow()
    {
        OnStaThread(() =>
        {
            using var dialog = new StepProgressDialog("Nhập nhiều PDF", Files);

            dialog.FailStep(-1);
            dialog.FailStep(Files.Length);

            Assert.DoesNotContain(
                Descendants(dialog).OfType<Label>(),
                label => label.Text.StartsWith("[!]"));
        });
    }

    [Fact]
    public void ShowResultAfterFailStepKeepsTheFailedMarkOnItsRow()
    {
        OnStaThread(() =>
        {
            using var dialog = new StepProgressDialog("Nhập nhiều PDF", Files);

            dialog.ShowResult("Đã xong 2/3 PDF", true);
            dialog.FailStep(2);

            var row = RowOf(dialog, "PO_Gamma.pdf");
            Assert.StartsWith("[!]", row.Text);
            Assert.Equal(UiTheme.Danger, row.ForeColor);
        });
    }
}
