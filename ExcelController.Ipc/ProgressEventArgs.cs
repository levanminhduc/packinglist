namespace ExcelController.Ipc;

public sealed class ProgressEventArgs : EventArgs
{
    public ProgressEventArgs(long token, int step, int total, string label)
    {
        Token = token;
        Step = step;
        Total = total;
        Label = label;
    }

    public long Token { get; }

    public int Step { get; }

    public int Total { get; }

    public string Label { get; }
}
