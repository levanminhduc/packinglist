namespace ExcelController.UI.Sections;

public abstract class SectionBase : GroupBox, ISection
{
    protected SectionBase(SectionContext context, string title)
    {
        Context = context;
        Text = title;
        Dock = DockStyle.Fill;
        Padding = new Padding(10, 6, 10, 8);
    }

    protected SectionContext Context { get; }

    protected AppState State => Context.State;

    protected BusyGate Gate => Context.Gate;

    public virtual Task OnWorkbookChangedAsync() => Task.CompletedTask;

    public virtual Task OnSheetChangedAsync() => Task.CompletedTask;

    public virtual void SetBusy(bool busy) => Enabled = !busy;

    protected void SetStatus(string text) => Context.SetStatus(text);

    protected async Task RunGuardedAsync(Func<Task> work)
    {
        using var lease = Gate.TryEnter();
        if (lease is null) return;
        await UiError.GuardAsync(this, work);
    }

    protected void RunGuarded(Action work)
    {
        using var lease = Gate.TryEnter();
        if (lease is null) return;
        try
        {
            work();
        }
        catch (Ipc.RpcException error)
        {
            UiError.Show(this, error);
        }
    }

    protected bool RequireWorkbook()
    {
        if (State.HasWorkbook) return true;
        MessageBox.Show(this, "Vui lòng mở file Excel trước!",
            "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        return false;
    }
}
