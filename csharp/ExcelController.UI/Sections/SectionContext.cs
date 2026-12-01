namespace ExcelController.UI.Sections;

public sealed class SectionContext
{
    public SectionContext(
        AppState state,
        BackendConnection backend,
        BusyGate gate,
        Action<string> setStatus)
    {
        State = state;
        Backend = backend;
        Gate = gate;
        SetStatus = setStatus;
    }

    public AppState State { get; }

    public BackendConnection Backend { get; }

    public BusyGate Gate { get; }

    public Action<string> SetStatus { get; }

    public ISizeSelection Sizes { get; set; } = null!;

    public IBoxSummaryView BoxSummary { get; set; } = null!;

    public Func<Task>? WorkbookChanged { get; set; }

    public Func<Task>? SheetChanged { get; set; }
}
