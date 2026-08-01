namespace ExcelController.Ipc;

public sealed class RpcException : Exception
{
    public RpcException(string code, string message, int? step = null)
        : base(message)
    {
        Code = code;
        Step = step;
    }

    public string Code { get; }

    public int? Step { get; }

    public bool CanResume => Step.HasValue;
}
