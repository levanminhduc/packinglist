using System.Text.Json;
using ExcelController.Ipc;
using ExcelController.UI;
using Xunit;

namespace ExcelController.UI.Tests;

public class ShutdownSaveErrorTests
{
    private sealed class ScriptedTransport : IRpcTransport
    {
        private readonly object _gate = new();
        private readonly Queue<string> _pending = new();
        private TaskCompletionSource<string>? _waiter;

        public Func<JsonElement, string?>? Responder { get; set; }
        public List<string> Sent { get; } = new();
        public bool Alive { get; private set; } = true;

        public Task SendAsync(string message, CancellationToken cancellationToken)
        {
            lock (_gate) Sent.Add(message);
            var reply = Responder?.Invoke(JsonDocument.Parse(message).RootElement);
            if (reply is not null) Push(reply);
            return Task.CompletedTask;
        }

        private void Push(string message)
        {
            lock (_gate)
            {
                if (_waiter is not null && _waiter.TrySetResult(message))
                {
                    _waiter = null;
                    return;
                }
                _pending.Enqueue(message);
            }
        }

        public void Die()
        {
            lock (_gate)
            {
                Alive = false;
                if (_waiter is not null)
                {
                    var waiter = _waiter;
                    _waiter = null;
                    waiter.TrySetResult(null!);
                }
            }
        }

        public Task<string?> ReceiveAsync(CancellationToken cancellationToken)
        {
            TaskCompletionSource<string> waiter;
            lock (_gate)
            {
                if (_pending.Count > 0) return Task.FromResult<string?>(_pending.Dequeue());
                if (!Alive) return Task.FromResult<string?>(null);
                waiter = new TaskCompletionSource<string>(
                    TaskCreationOptions.RunContinuationsAsynchronously);
                _waiter = waiter;
            }
            cancellationToken.Register(() => waiter.TrySetCanceled());
            return waiter.Task.ContinueWith(
                t => t.IsCanceled ? null : (string?)t.Result,
                TaskContinuationOptions.ExecuteSynchronously);
        }
    }

    private static string Reply(JsonElement request, string resultJson)
    {
        var id = request.GetProperty("id").GetInt64();
        return $"{{\"jsonrpc\":\"2.0\",\"id\":{id},\"result\":{resultJson}}}";
    }

    private static BackendConnection Connect(ScriptedTransport transport, TimeSpan? timeout = null)
    {
        return BackendConnection.ForClient(new RpcClient(transport, timeout));
    }

    [Fact]
    public async Task ReturnsNullWhenTheSidecarSavedWithoutError()
    {
        var transport = new ScriptedTransport
        {
            Responder = r => Reply(r, "{\"shutdown\":true,\"save_error\":null}")
        };
        await using var connection = Connect(transport);

        var error = await connection.ShutdownAsync(saveChanges: true);

        Assert.Null(error);
    }

    [Fact]
    public async Task ReturnsTheSidecarsSaveErrorMessage()
    {
        var transport = new ScriptedTransport
        {
            Responder = r => Reply(r,
                "{\"shutdown\":true,\"save_error\":\"Không lưu được file: file chỉ đọc\"}")
        };
        await using var connection = Connect(transport);

        var error = await connection.ShutdownAsync(saveChanges: true);

        Assert.Equal("Không lưu được file: file chỉ đọc", error);
    }

    [Fact]
    public async Task ReturnsNullWhenNotSavingEvenIfTheReplyHasNoSaveError()
    {
        var transport = new ScriptedTransport
        {
            Responder = r => Reply(r, "{\"shutdown\":true,\"save_error\":null}")
        };
        await using var connection = Connect(transport);

        var error = await connection.ShutdownAsync(saveChanges: false);

        Assert.Null(error);
    }

    [Fact]
    public async Task ReportsAMessageWhenTheShutdownCallTimesOutWhileSaving()
    {
        var transport = new ScriptedTransport();
        await using var connection = Connect(transport, TimeSpan.FromMilliseconds(80));

        var error = await connection.ShutdownAsync(saveChanges: true)
            .WaitAsync(TimeSpan.FromSeconds(10));

        Assert.False(string.IsNullOrWhiteSpace(error));
    }

    [Fact]
    public async Task ReportsAMessageWhenTheSidecarIsGoneWhileSaving()
    {
        var transport = new ScriptedTransport();
        transport.Die();
        await using var connection = Connect(transport);

        var error = await connection.ShutdownAsync(saveChanges: true)
            .WaitAsync(TimeSpan.FromSeconds(10));

        Assert.False(string.IsNullOrWhiteSpace(error));
    }

    [Fact]
    public async Task ReportsAMessageWhenTheSidecarAnswersWithAnErrorWhileSaving()
    {
        var transport = new ScriptedTransport
        {
            Responder = r =>
            {
                var id = r.GetProperty("id").GetInt64();
                return $"{{\"jsonrpc\":\"2.0\",\"id\":{id},\"error\":{{\"code\":-32603," +
                       "\"message\":\"gãy\",\"data\":{\"code\":\"COMMAND_FAILED\",\"step\":null}}}";
            }
        };
        await using var connection = Connect(transport);

        var error = await connection.ShutdownAsync(saveChanges: true);

        Assert.False(string.IsNullOrWhiteSpace(error));
    }

    [Fact]
    public async Task AsksTheSidecarToSaveOnlyWhenToldTo()
    {
        var transport = new ScriptedTransport
        {
            Responder = r => Reply(r, "{\"shutdown\":true,\"save_error\":null}")
        };
        await using var connection = Connect(transport);

        await connection.ShutdownAsync(saveChanges: true);
        await connection.ShutdownAsync(saveChanges: false);

        var sent = transport.Sent.Select(m => JsonDocument.Parse(m).RootElement).ToList();
        Assert.All(sent, s => Assert.Equal("sidecar.shutdown", s.GetProperty("method").GetString()));
        Assert.True(sent[0].GetProperty("params").GetProperty("save_changes").GetBoolean());
        Assert.False(sent[1].GetProperty("params").GetProperty("save_changes").GetBoolean());
    }
}
