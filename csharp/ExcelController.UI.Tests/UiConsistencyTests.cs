using System.Reflection;
using System.Text.RegularExpressions;
using ExcelController.UI;
using ExcelController.UI.Dialogs;
using ExcelController.UI.Sections;
using Xunit;

namespace ExcelController.UI.Tests;

public class UiConsistencyTests
{
    private const string BusyMessage = "Đang xử lý, vui lòng thử lại sau giây lát";
    private const string DialogBaseName = "ExcelController.UI.Dialogs.DialogBase";

    private static readonly Assembly UiAssembly = typeof(MainForm).Assembly;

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

    private static SectionContext NewContext(AppState state, Action<string>? status = null, BusyGate? gate = null) =>
        new(state, new BackendConnection(), gate ?? new BusyGate(), status ?? (_ => { }));

    private sealed class ProbeSection : SectionBase
    {
        public ProbeSection(SectionContext context) : base(context, "Probe")
        {
        }

        public Task RunAsync(Func<Task> work) => RunGuardedAsync(work);
    }

    [Fact]
    public void ActionsSectionIsASectionBase()
    {
        Assert.True(
            typeof(SectionBase).IsAssignableFrom(typeof(ActionsSection)),
            "ActionsSection chua ke thua SectionBase");
    }

    [Fact]
    public void ActionsSectionHoldsExactlyTheThreeLiveButtons()
    {
        OnStaThread(() =>
        {
            var context = NewContext(new AppState());
            using var section = new ActionsSection(context);

            var texts = Descendants(section)
                .OfType<Button>()
                .Select(button => button.Text.Replace("&", ""))
                .OrderBy(text => text)
                .ToList();

            Assert.Equal(
                new[] { "Nhập PO từ PDF", "Nhập nhiều PDF", "Xuất danh sách thùng" }.OrderBy(text => text).ToList(),
                texts);
        });
    }

    [Theory]
    [InlineData("ExcelController.UI.Dialogs.SizeQuantityInputDialog")]
    [InlineData("ExcelController.UI.Dialogs.PdfReaderDialog")]
    [InlineData("ExcelController.UI.Dialogs.TextInputDialog")]
    public void RemovedDialogTypesAreGoneFromTheAssembly(string typeName)
    {
        Assert.Null(UiAssembly.GetType(typeName));
    }

    [Fact]
    public void EveryButtonOnTheMainFormHasOneHeightOneFlatStyleAndNoBoldFont()
    {
        WithLaidOutForm(form =>
        {
            var buttons = Descendants(form).OfType<Button>().ToList();
            Assert.NotEmpty(buttons);

            var heights = buttons.Select(button => button.Height).Distinct().ToList();
            Assert.True(heights.Count == 1,
                "cac nut khong cung chieu cao: " + string.Join(",", heights));

            var styles = buttons.Select(button => button.FlatStyle).Distinct().ToList();
            Assert.True(styles.Count == 1,
                "cac nut khong cung FlatStyle: " + string.Join(",", styles));

            var flat = buttons.Where(button => !button.UseVisualStyleBackColor)
                .Select(button => $"'{button.Text}'")
                .ToList();
            Assert.True(flat.Count == 0,
                "nut khong dung UseVisualStyleBackColor: " + string.Join(", ", flat));

            var bold = buttons.Where(button => button.Font.Bold)
                .Select(button => $"'{button.Text}'")
                .ToList();
            Assert.True(bold.Count == 0, "nut chu dam: " + string.Join(", ", bold));
        });
    }

    [Fact]
    public void ThePdfAndExportButtonsLiveInTheActionsSectionWithTheirMnemonics()
    {
        WithLaidOutForm(form =>
        {
            var actions = Single<ActionsSection>(form);
            var buttons = Descendants(actions).OfType<Button>().ToList();

            var pdf = Assert.Single(buttons, button => button.Text.Replace("&", "") == "Nhập PO từ PDF");
            var batch = Assert.Single(buttons, button => button.Text.Replace("&", "") == "Nhập nhiều PDF");
            var export = Assert.Single(buttons, button => button.Text.Replace("&", "") == "Xuất danh sách thùng");

            Assert.Equal(3, buttons.Count);
            Assert.Equal('P', char.ToUpperInvariant(MnemonicOf(pdf.Text)));
            Assert.Equal('U', char.ToUpperInvariant(MnemonicOf(batch.Text)));
            Assert.Equal('X', char.ToUpperInvariant(MnemonicOf(export.Text)));
        });
    }

    [Fact]
    public void ButtonKindHasNoPrimaryValueAnyMore()
    {
        var kind = UiAssembly.GetType("ExcelController.UI.ButtonKind");
        Assert.True(kind is not null, "khong tim thay kieu ExcelController.UI.ButtonKind");

        Assert.DoesNotContain("Primary", Enum.GetNames(kind!));
    }

    [Theory]
    [InlineData("PrimaryButtonHeight")]
    [InlineData("PrimaryBack")]
    [InlineData("PrimaryBorder")]
    public void UiThemeNoLongerHasThePrimaryButtonMembers(string name)
    {
        var theme = UiAssembly.GetType("ExcelController.UI.UiTheme");
        Assert.True(theme is not null, "khong tim thay kieu ExcelController.UI.UiTheme");

        var members = theme!.GetMember(
            name,
            BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static | BindingFlags.Instance);
        Assert.True(members.Length == 0, $"UiTheme van con thanh vien {name}");
    }

    [Fact]
    public void EveryDialogDerivesFromDialogBase()
    {
        var dialogBase = UiAssembly.GetType(DialogBaseName);
        Assert.True(dialogBase is not null, "chua co kieu " + DialogBaseName);

        var offenders = UiAssembly.GetTypes()
            .Where(type => type.Namespace == "ExcelController.UI.Dialogs"
                && !type.IsAbstract
                && !type.IsNested
                && typeof(Form).IsAssignableFrom(type)
                && !dialogBase!.IsAssignableFrom(type))
            .Select(type => type.Name)
            .ToList();

        Assert.True(offenders.Count == 0,
            "dialog khong ke thua DialogBase: " + string.Join(", ", offenders));
    }

    [Fact]
    public void ButtonTextsHaveNoEmojiOrSymbols()
    {
        WithLaidOutForm(form =>
        {
            var allowed = new Regex(@"^[\p{L}\p{N}\s\p{P}&]*$");
            var bad = Descendants(form)
                .OfType<Button>()
                .Where(button => !allowed.IsMatch(button.Text))
                .Select(button => $"'{button.Text}'")
                .ToList();

            Assert.True(bad.Count == 0, "nut co ky tu la/emoji: " + string.Join(", ", bad));
        });
    }

    [Fact]
    public void NoLabelButtonOrGroupTitleUsesTheOldMixedLanguageWords()
    {
        WithLaidOutForm(form =>
        {
            var banned = new[] { "Reload", "Copy Sheet", "Settings", "Refresh", "Update", "Thành Công", "FULL" };
            var hits = Descendants(form)
                .Where(control => control is Label or Button or GroupBox)
                .SelectMany(control => banned
                    .Where(word => control.Text.Contains(word, StringComparison.Ordinal))
                    .Select(word => $"'{control.Text}' chua '{word}'"))
                .ToList();

            Assert.True(hits.Count == 0, string.Join("; ", hits));
        });
    }

    [Fact]
    public void ABusyGateMakesASectionSayWhyNothingHappened()
    {
        OnStaThread(() =>
        {
            var statuses = new List<string>();
            var gate = new BusyGate();
            var context = NewContext(new AppState(), statuses.Add, gate);
            using var section = new ProbeSection(context);

            var ran = false;
            using var held = gate.TryEnter();
            Assert.NotNull(held);

            section.RunAsync(() =>
            {
                ran = true;
                return Task.CompletedTask;
            }).GetAwaiter().GetResult();

            Assert.False(ran, "viec van chay du gate dang ban");
            Assert.Contains(BusyMessage, statuses);
        });
    }

    [Fact]
    public void StepProgressDialogExposesShowResult()
    {
        var method = typeof(StepProgressDialog).GetMethod(
            "ShowResult", BindingFlags.Public | BindingFlags.Instance, new[] { typeof(string), typeof(bool) });

        Assert.True(method is not null, "StepProgressDialog chua co ShowResult(string, bool)");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ShowResultPutsTheMessageInsideTheDialog(bool warning)
    {
        OnStaThread(() =>
        {
            var method = typeof(StepProgressDialog).GetMethod(
                "ShowResult", BindingFlags.Public | BindingFlags.Instance, new[] { typeof(string), typeof(bool) });
            Assert.True(method is not null, "StepProgressDialog chua co ShowResult(string, bool)");

            using var dialog = new StepProgressDialog("Xuất danh sách thùng", new[] { "Bước 1", "Bước 2" });
            dialog.CreateControl();

            method!.Invoke(dialog, new object[] { "Đã xuất 12 thùng", warning });
            Application.DoEvents();

            var labels = Descendants(dialog).OfType<Label>().Select(label => label.Text).ToList();
            Assert.Contains(labels, text => text.Contains("Đã xuất 12 thùng"));
        });
    }

    [Fact]
    public void CurrentInfoSaysNoFileWhenNothingIsOpen()
    {
        OnStaThread(() =>
        {
            var state = new AppState();
            using var section = new CurrentInfoSection(NewContext(state));
            section.CreateControl();
            _ = section.Handle;
            Application.DoEvents();

            var values = Descendants(section).OfType<Label>().Select(label => label.Text).ToList();
            Assert.True(values.Count(text => text == "Chưa mở file") >= 2,
                "khong co file thi PO va Mau phai ghi 'Chưa mở file': " + string.Join("|", values));
        });
    }

    [Fact]
    public void CurrentInfoSaysEmptyWhenAFileIsOpenButPoAndColourAreBlank()
    {
        OnStaThread(() =>
        {
            var state = new AppState();
            using var section = new CurrentInfoSection(NewContext(state));
            section.CreateControl();
            _ = section.Handle;

            state.SetWorkbook(@"C:\data\MH123.xlsx", new[] { "Sheet1" }, "Sheet1");
            state.SetHeader("", "");
            Application.DoEvents();

            var values = Descendants(section).OfType<Label>().Select(label => label.Text).ToList();
            Assert.True(values.Count(text => text == "(trống)") >= 2,
                "PO va Mau rong phai ghi '(trống)': " + string.Join("|", values));
            Assert.DoesNotContain("Chưa mở file", values);
        });
    }

    [Fact]
    public void EveryMainFormButtonHasAUniqueAltMnemonic()
    {
        WithLaidOutForm(form =>
        {
            var buttons = Descendants(form).OfType<Button>().ToList();
            Assert.NotEmpty(buttons);

            var missing = buttons.Where(button => !HasMnemonic(button.Text)).Select(button => $"'{button.Text}'").ToList();
            Assert.True(missing.Count == 0, "nut thieu phim tat &: " + string.Join(", ", missing));

            var letters = buttons.Select(button => char.ToUpperInvariant(MnemonicOf(button.Text))).ToList();
            var duplicates = letters.GroupBy(letter => letter).Where(group => group.Count() > 1).Select(group => group.Key).ToList();
            Assert.True(duplicates.Count == 0, "phim tat trung nhau: " + string.Join(",", duplicates));
        });
    }

    [Fact]
    public void TheFileNameLabelShowsAnEllipsisWhenTooLong()
    {
        WithLaidOutForm(form =>
        {
            var file = Single<FileSection>(form);
            var label = Descendants(file).OfType<Label>().Single();

            Assert.True(label.AutoEllipsis, "nhan ten file chua bat AutoEllipsis");
        });
    }

    [Theory]
    [InlineData("LastTabIndex")]
    [InlineData("LastFilePath")]
    public void UiSettingsNoLongerKeepsDeadProperties(string name)
    {
        Assert.Null(typeof(UiSettings).GetProperty(name));
    }

    private static bool HasMnemonic(string text) => MnemonicIndex(text) >= 0;

    private static char MnemonicOf(string text) => text[MnemonicIndex(text) + 1];

    private static int MnemonicIndex(string text)
    {
        for (var i = 0; i < text.Length - 1; i++)
        {
            if (text[i] != '&') continue;
            if (text[i + 1] == '&')
            {
                i++;
                continue;
            }

            return i;
        }

        return -1;
    }
}
