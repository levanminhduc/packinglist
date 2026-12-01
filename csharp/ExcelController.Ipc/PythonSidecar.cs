using System.Diagnostics;
using System.Text;

namespace ExcelController.Ipc;

public sealed class PythonSidecar : IRpcTransport, IAsyncDisposable
{
    private static readonly TimeSpan ExitGrace = TimeSpan.FromSeconds(5);

    private readonly Process _process;
    private readonly SemaphoreSlim _writeLock = new(1, 1);

    private PythonSidecar(Process process)
    {
        _process = process;
    }

    public static PythonSidecar Start(BackendLaunch launch)
    {
        var startInfo = new ProcessStartInfo
        {
            FileName = launch.FileName,
            WorkingDirectory = launch.WorkingDirectory,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
            StandardErrorEncoding = Encoding.UTF8,
        };

        foreach (var argument in launch.Arguments)
        {
            startInfo.ArgumentList.Add(argument);
        }

        Process process;
        try
        {
            process = Process.Start(startInfo)
                ?? throw new RpcException(
                    "SIDECAR_START_FAILED",
                    "Không khởi động được tiến trình xử lý Excel.");
        }
        catch (Exception error) when (error is not RpcException)
        {
            throw new RpcException(
                "SIDECAR_START_FAILED",
                $"Không khởi động được tiến trình xử lý Excel:\n\n{error.Message}");
        }

        var sidecar = new PythonSidecar(process);
        _ = sidecar.DrainDiagnosticsAsync();
        return sidecar;
    }

    public int ProcessId
    {
        get
        {
            try
            {
                return _process.Id;
            }
            catch (InvalidOperationException)
            {
                return -1;
            }
        }
    }

    public bool IsRunning
    {
        get
        {
            try
            {
                return !_process.HasExited;
            }
            catch (InvalidOperationException)
            {
                return false;
            }
        }
    }

    public event EventHandler<string>? DiagnosticReceived;

    public async Task SendAsync(string message, CancellationToken cancellationToken)
    {
        await _writeLock.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            await MessageFraming
                .WriteAsync(_process.StandardInput.BaseStream, message, cancellationToken)
                .ConfigureAwait(false);
        }
        catch (Exception error) when (error is IOException or ObjectDisposedException)
        {
            throw new RpcException(
                "SIDECAR_GONE",
                "Tiến trình xử lý Excel đã dừng. Vui lòng khởi động lại ứng dụng.");
        }
        finally
        {
            _writeLock.Release();
        }
    }

    public async Task<string?> ReceiveAsync(CancellationToken cancellationToken)
    {
        try
        {
            return await MessageFraming
                .ReadAsync(_process.StandardOutput.BaseStream, cancellationToken)
                .ConfigureAwait(false);
        }
        catch (Exception error) when (error is IOException or ObjectDisposedException)
        {
            return null;
        }
    }

    private async Task DrainDiagnosticsAsync()
    {
        try
        {
            while (await _process.StandardError.ReadLineAsync().ConfigureAwait(false) is { } line)
            {
                DiagnosticReceived?.Invoke(this, line);
            }
        }
        catch (Exception)
        {
        }
    }

    public async ValueTask DisposeAsync()
    {
        try
        {
            if (IsRunning)
            {
                _process.StandardInput.BaseStream.Close();
                await WaitForExitAsync().ConfigureAwait(false);
            }
        }
        catch (Exception)
        {
        }

        try
        {
            if (IsRunning) _process.Kill(entireProcessTree: true);
        }
        catch (Exception)
        {
        }

        _writeLock.Dispose();
        _process.Dispose();
    }

    private async Task WaitForExitAsync()
    {
        using var timeout = new CancellationTokenSource(ExitGrace);
        try
        {
            await _process.WaitForExitAsync(timeout.Token).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
        }
    }
}
