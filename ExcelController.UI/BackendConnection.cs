using ExcelController.Ipc;

namespace ExcelController.UI;

public sealed class BackendConnection : IAsyncDisposable
{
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

        var client = new RpcClient(sidecar);
        client.ProgressReceived += (_, e) => ProgressReceived?.Invoke(this, e);

        _sidecar = sidecar;
        _client = client;
    }

    public async Task ShutdownAsync(bool saveChanges = false)
    {
        if (_client is null) return;
        try
        {
            await _client.CallAsync<object>("sidecar.shutdown", new { save_changes = saveChanges })
                .WaitAsync(TimeSpan.FromSeconds(10));
        }
        catch (Exception)
        {
        }
    }

    public async ValueTask DisposeAsync()
    {
        if (_client is not null) await _client.DisposeAsync();
        if (_sidecar is not null) await _sidecar.DisposeAsync();
        _client = null;
        _sidecar = null;
    }
}
