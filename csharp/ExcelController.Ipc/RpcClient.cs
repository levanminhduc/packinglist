using System.Collections.Concurrent;
using System.Text.Json;

namespace ExcelController.Ipc;

public sealed class RpcClient : IAsyncDisposable
{
    private static readonly TimeSpan DisposeGrace = TimeSpan.FromSeconds(2);

    private const string SidecarGoneCode = "SIDECAR_GONE";
    private const string SidecarGoneMessage =
        "Tiến trình xử lý Excel đã dừng. Vui lòng khởi động lại ứng dụng.";

    private static readonly JsonSerializerOptions SerializerOptions = new()
    {
        PropertyNameCaseInsensitive = true,
    };

    private readonly IRpcTransport _transport;
    private readonly TimeSpan _timeout;
    private readonly HashSet<string> _longRunning;
    private readonly ConcurrentDictionary<long, TaskCompletionSource<JsonElement>> _pending = new();
    private readonly CancellationTokenSource _shutdown = new();
    private readonly SemaphoreSlim _sendLock = new(1, 1);
    private readonly Task _readerLoop;

    private long _nextId;
    private volatile bool _dead;

    public RpcClient(
        IRpcTransport transport,
        TimeSpan? timeout = null,
        IReadOnlyCollection<string>? longRunningMethods = null)
    {
        _transport = transport;
        _timeout = timeout ?? TimeSpan.FromSeconds(120);
        _longRunning = new HashSet<string>(longRunningMethods ?? Array.Empty<string>());
        _readerLoop = Task.Run(ReadLoopAsync);
    }

    public event EventHandler<ProgressEventArgs>? ProgressReceived;

    public async Task<T> CallAsync<T>(
        string method,
        object parameters,
        CancellationToken cancellationToken = default)
    {
        if (_dead) throw new RpcException(SidecarGoneCode, SidecarGoneMessage);

        var id = Interlocked.Increment(ref _nextId);
        var waiter = new TaskCompletionSource<JsonElement>(
            TaskCreationOptions.RunContinuationsAsynchronously);
        _pending[id] = waiter;

        var request = JsonSerializer.Serialize(new
        {
            jsonrpc = "2.0",
            id,
            method,
            @params = parameters,
        });

        try
        {
            await _sendLock.WaitAsync(cancellationToken).ConfigureAwait(false);
            try
            {
                await _transport.SendAsync(request, cancellationToken).ConfigureAwait(false);
            }
            finally
            {
                _sendLock.Release();
            }

            var result = _longRunning.Contains(method)
                ? await waiter.Task.WaitAsync(cancellationToken).ConfigureAwait(false)
                : await WaitWithTimeoutAsync(method, waiter.Task, cancellationToken)
                    .ConfigureAwait(false);
            return Deserialize<T>(result);
        }
        finally
        {
            _pending.TryRemove(id, out _);
        }
    }

    private async Task<JsonElement> WaitWithTimeoutAsync(
        string method,
        Task<JsonElement> waiter,
        CancellationToken cancellationToken)
    {
        using var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        var delay = Task.Delay(_timeout, timeoutCts.Token);

        var completed = await Task.WhenAny(waiter, delay).ConfigureAwait(false);
        if (completed != waiter)
        {
            cancellationToken.ThrowIfCancellationRequested();
            throw new RpcException(
                "TIMEOUT",
                $"Lệnh '{method}' không phản hồi sau {_timeout.TotalSeconds:0} giây.");
        }

        timeoutCts.Cancel();
        return await waiter.ConfigureAwait(false);
    }

    private static T Deserialize<T>(JsonElement result)
    {
        var value = result.Deserialize<T>(SerializerOptions);
        if (value is null)
        {
            throw new RpcException("BAD_RESULT", "Sidecar trả về dữ liệu rỗng không hợp lệ.");
        }
        return value;
    }

    private async Task ReadLoopAsync()
    {
        try
        {
            while (!_shutdown.IsCancellationRequested)
            {
                var message = await _transport.ReceiveAsync(_shutdown.Token).ConfigureAwait(false);
                if (message is null) break;
                Dispatch(message);
            }
        }
        catch (OperationCanceledException)
        {
        }
        catch (Exception)
        {
        }
        finally
        {
            FailEveryPendingCall();
        }
    }

    private void Dispatch(string message)
    {
        JsonElement root;
        try
        {
            root = JsonDocument.Parse(message).RootElement.Clone();
        }
        catch (JsonException)
        {
            return;
        }

        if (!root.TryGetProperty("id", out var idElement) || idElement.ValueKind == JsonValueKind.Null)
        {
            RaiseProgress(root);
            return;
        }

        if (!idElement.TryGetInt64(out var id)) return;
        if (!_pending.TryRemove(id, out var waiter)) return;

        if (root.TryGetProperty("error", out var error))
        {
            waiter.TrySetException(ToException(error));
            return;
        }

        waiter.TrySetResult(root.TryGetProperty("result", out var result) ? result : default);
    }

    private static RpcException ToException(JsonElement error)
    {
        var message = error.TryGetProperty("message", out var m)
            ? m.GetString() ?? "Lỗi không rõ từ sidecar."
            : "Lỗi không rõ từ sidecar.";

        var code = "UNKNOWN";
        int? step = null;

        if (error.TryGetProperty("data", out var data) && data.ValueKind == JsonValueKind.Object)
        {
            if (data.TryGetProperty("code", out var c) && c.ValueKind == JsonValueKind.String)
            {
                code = c.GetString() ?? "UNKNOWN";
            }
            if (data.TryGetProperty("step", out var s) && s.ValueKind == JsonValueKind.Number)
            {
                step = s.GetInt32();
            }
        }

        return new RpcException(code, message, step);
    }

    private void RaiseProgress(JsonElement root)
    {
        if (!root.TryGetProperty("method", out var method)) return;
        if (method.GetString() != "progress") return;
        if (!root.TryGetProperty("params", out var p)) return;

        var token = p.TryGetProperty("token", out var t) && t.TryGetInt64(out var parsed) ? parsed : 0;
        var step = p.TryGetProperty("step", out var s) ? s.GetInt32() : 0;
        var total = p.TryGetProperty("total", out var tot) ? tot.GetInt32() : 0;
        var label = p.TryGetProperty("label", out var l) ? l.GetString() ?? "" : "";

        ProgressReceived?.Invoke(this, new ProgressEventArgs(token, step, total, label));
    }

    private void FailEveryPendingCall()
    {
        _dead = true;
        foreach (var id in _pending.Keys)
        {
            if (_pending.TryRemove(id, out var waiter))
            {
                waiter.TrySetException(new RpcException(SidecarGoneCode, SidecarGoneMessage));
            }
        }
    }

    public async ValueTask DisposeAsync()
    {
        _shutdown.Cancel();
        FailEveryPendingCall();

        var finished = await Task.WhenAny(_readerLoop, Task.Delay(DisposeGrace))
            .ConfigureAwait(false);
        if (finished == _readerLoop)
        {
            try
            {
                await _readerLoop.ConfigureAwait(false);
            }
            catch (Exception)
            {
            }
        }

        _shutdown.Dispose();
        _sendLock.Dispose();
    }
}
