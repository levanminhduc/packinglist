using ExcelController.Ipc;

namespace ExcelController.UI;

public sealed class BackendConnection : IAsyncDisposable
{
    public static readonly IReadOnlyCollection<string> LongRunningMethods = new[]
    {
        "session.open_file",
        "session.prepare_copied_sheet",
        "box.export",
        "pdf.apply_import",
        "pdf.parse",
        "pdf.import_batch",
        "pdf.check_batch",
    };

    private static readonly TimeSpan SaveShutdownWait = TimeSpan.FromSeconds(120);
    private static readonly TimeSpan PlainShutdownWait = TimeSpan.FromSeconds(10);
    private const string SaveUnconfirmedMessage =
        "Không nhận được xác nhận từ tiến trình xử lý Excel sau khi yêu cầu lưu.";

    private PythonSidecar? _sidecar;
    private RpcClient? _client;

    public RpcClient Client => _client
        ?? throw new RpcException(
            "SIDECAR_GONE",
            "Chưa kết nối được tiến trình xử lý Excel.");

    public bool IsConnected => _sidecar?.IsRunning == true && _client is not null;

    public int ProcessId => _sidecar?.ProcessId ?? -1;

    public event EventHandler<string>? DiagnosticReceived;

    public event EventHandler<ProgressEventArgs>? ProgressReceived;

    public void Start(string pythonPath = "python")
    {
        var launch = BackendLocator.Locate(AppContext.BaseDirectory, pythonPath);
        var sidecar = PythonSidecar.Start(launch);
        sidecar.DiagnosticReceived += (_, line) => DiagnosticReceived?.Invoke(this, line);

        var client = new RpcClient(sidecar, longRunningMethods: LongRunningMethods);
        client.ProgressReceived += (_, e) => ProgressReceived?.Invoke(this, e);

        _sidecar = sidecar;
        _client = client;
    }

    public static BackendConnection ForClient(RpcClient client) => new() { _client = client };

    public async Task<string?> ShutdownAsync(bool saveChanges = false)
    {
        if (_client is null) return saveChanges ? SaveUnconfirmedMessage : null;
        try
        {
            var wait = saveChanges ? SaveShutdownWait : PlainShutdownWait;
            var result = await _client.CallAsync<ShutdownResult>(
                    "sidecar.shutdown", new { save_changes = saveChanges })
                .WaitAsync(wait);
            return saveChanges && !string.IsNullOrWhiteSpace(result.save_error)
                ? result.save_error
                : null;
        }
        catch (Exception)
        {
            return saveChanges ? SaveUnconfirmedMessage : null;
        }
    }

    private sealed record ShutdownResult(bool shutdown, string? save_error);

    public async ValueTask DisposeAsync()
    {
        if (_client is not null) await _client.DisposeAsync();
        if (_sidecar is not null) await _sidecar.DisposeAsync();
        _client = null;
        _sidecar = null;
    }
}
