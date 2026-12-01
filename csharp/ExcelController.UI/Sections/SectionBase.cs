namespace ExcelController.UI.Sections;

public abstract class SectionBase : GroupBox, ISection
{
    private const string BusyMessage = "Đang xử lý, vui lòng thử lại sau giây lát";

    private static readonly TimeSpan GateWait = TimeSpan.FromSeconds(15);

    protected SectionBase(SectionContext context, string title)
    {
        Context = context;
        Text = title;
        Dock = DockStyle.Fill;
        Padding = UiTheme.SectionPadding;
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
        if (lease is null)
        {
            SetStatus(BusyMessage);
            return;
        }

        await UiError.GuardAsync(this, work);
    }

    protected async Task<bool> RunGuardedWaitAsync(string stepName, Func<Task> work)
    {
        using var lease = await Gate.WaitEnterAsync(GateWait);
        if (lease is null)
        {
            UiMessage.Warn(this,
                $"Ứng dụng đang bận nên chưa thực hiện được bước: {stepName}. Vui lòng thử lại sau.");
            return false;
        }

        var completed = false;
        await UiError.GuardAsync(this, async () =>
        {
            await work();
            completed = true;
        });
        return completed;
    }

    protected void RunGuarded(Action work)
    {
        using var lease = Gate.TryEnter();
        if (lease is null)
        {
            SetStatus(BusyMessage);
            return;
        }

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
        UiMessage.Warn(this, "Vui lòng mở file Excel trước!");
        return false;
    }

    protected void UseAutoHeight()
    {
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
    }

    protected void OnUiThread(Action action)
    {
        if (IsHandleCreated) BeginInvoke(action);
        else action();
    }
}
