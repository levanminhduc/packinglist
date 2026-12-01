namespace ExcelController.Ipc;

public interface IRpcTransport
{
    Task SendAsync(string message, CancellationToken cancellationToken);

    Task<string?> ReceiveAsync(CancellationToken cancellationToken);
}
