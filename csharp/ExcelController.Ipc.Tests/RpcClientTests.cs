using System.Text;
using System.Text.Json;
using ExcelController.Ipc;
using Xunit;

namespace ExcelController.Ipc.Tests;

public class RpcClientTests
{
    private sealed class LoopbackTransport : IRpcTransport
    {
        private readonly Queue<string> _pending = new();
        private TaskCompletionSource<string>? _waiter;
        private readonly object _gate = new();

        public List<string> Sent { get; } = new();
        public Func<JsonElement, IEnumerable<string>>? Responder { get; set; }
        public bool Alive { get; set; } = true;

        public Task SendAsync(string message, CancellationToken cancellationToken)
        {
            Sent.Add(message);
            var request = JsonDocument.Parse(message).RootElement;
            foreach (var reply in Responder?.Invoke(request) ?? Array.Empty<string>())
            {
                Push(reply);
            }
            return Task.CompletedTask;
        }

        public void Push(string message)
        {
            lock (_gate)
            {
                if (_waiter is not null && _waiter.TrySetResult(message))
                {
                    _waiter = null;
                    return;
                }
                _waiter = null;
                _pending.Enqueue(message);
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
    }

    private static string Result(JsonElement request, string json)
    {
        var id = request.GetProperty("id").GetInt64();
        return $"{{\"jsonrpc\":\"2.0\",\"id\":{id},\"result\":{json}}}";
    }

    private static string Error(JsonElement request, string code, string message, int? step = null)
    {
        var id = request.GetProperty("id").GetInt64();
        var data = step is null
            ? $"{{\"code\":\"{code}\",\"step\":null}}"
            : $"{{\"code\":\"{code}\",\"step\":{step}}}";
        return $"{{\"jsonrpc\":\"2.0\",\"id\":{id}," +
               $"\"error\":{{\"code\":-32603,\"message\":{JsonSerializer.Serialize(message)}," +
               $"\"data\":{data}}}}}";
    }

    private sealed record Pong(string current_sheet);

    [Fact]
    public async Task ReturnsTheResultOfTheCallItMade()
    {
        var transport = new LoopbackTransport
        {
            Responder = request => new[] { Result(request, "{\"current_sheet\":\"GOC\"}") }
        };
        await using var client = new RpcClient(transport);

        var result = await client.CallAsync<Pong>("session.get_sheet_names", new { });

        Assert.Equal("GOC", result.current_sheet);
    }

    [Fact]
    public async Task GivesEachCallItsOwnId()
    {
        var transport = new LoopbackTransport
        {
            Responder = request => new[] { Result(request, "{\"current_sheet\":\"GOC\"}") }
        };
        await using var client = new RpcClient(transport);

        await client.CallAsync<Pong>("session.get_sheet_names", new { });
        await client.CallAsync<Pong>("session.get_sheet_names", new { });

        var ids = transport.Sent
            .Select(m => JsonDocument.Parse(m).RootElement.GetProperty("id").GetInt64())
            .ToList();
        Assert.Equal(2, ids.Distinct().Count());
    }

    [Fact]
    public async Task MatchesRepliesToCallsEvenWhenTheyComeBackOutOfOrder()
    {
        var transport = new LoopbackTransport();
        await using var client = new RpcClient(transport);

        var first = client.CallAsync<Pong>("a", new { });
        var second = client.CallAsync<Pong>("b", new { });

        var ids = transport.Sent
            .Select(m => JsonDocument.Parse(m).RootElement.GetProperty("id").GetInt64())
            .ToList();
        transport.Push($"{{\"jsonrpc\":\"2.0\",\"id\":{ids[1]},\"result\":{{\"current_sheet\":\"B\"}}}}");
        transport.Push($"{{\"jsonrpc\":\"2.0\",\"id\":{ids[0]},\"result\":{{\"current_sheet\":\"A\"}}}}");

        Assert.Equal("A", (await first).current_sheet);
        Assert.Equal("B", (await second).current_sheet);
    }

    [Fact]
    public async Task CarriesTheVietnameseMessageAndCodeUpToTheCaller()
    {
        var transport = new LoopbackTransport
        {
            Responder = request => new[]
            {
                Error(request, "NO_WORKBOOK", "Vui lòng mở file Excel trước!")
            }
        };
        await using var client = new RpcClient(transport);

        var error = await Assert.ThrowsAsync<RpcException>(
            () => client.CallAsync<Pong>("size.scan", new { }));

        Assert.Equal("NO_WORKBOOK", error.Code);
        Assert.Equal("Vui lòng mở file Excel trước!", error.Message);
        Assert.Null(error.Step);
    }

    [Fact]
    public async Task CarriesTheStepToResumeFrom()
    {
        var transport = new LoopbackTransport
        {
            Responder = request => new[]
            {
                Error(request, "EXPORT_STEP_FAILED", "Excel gãy ở bước 3", step: 2)
            }
        };
        await using var client = new RpcClient(transport);

        var error = await Assert.ThrowsAsync<RpcException>(
            () => client.CallAsync<Pong>("box.export", new { }));

        Assert.Equal(2, error.Step);
    }

    [Fact]
    public async Task RaisesProgressBeforeTheCallCompletes()
    {
        var seen = new List<(int Step, string Label)>();
        var transport = new LoopbackTransport();
        transport.Responder = request =>
        {
            var id = request.GetProperty("id").GetInt64();
            return new[]
            {
                $"{{\"jsonrpc\":\"2.0\",\"method\":\"progress\",\"params\":" +
                $"{{\"token\":{id},\"step\":0,\"total\":6,\"label\":\"Đọc dữ liệu thùng từ Excel\"}}}}",
                Result(request, "{\"current_sheet\":\"GOC\"}")
            };
        };
        await using var client = new RpcClient(transport);
        client.ProgressReceived += (_, e) => seen.Add((e.Step, e.Label));

        await client.CallAsync<Pong>("box.export", new { });

        Assert.Single(seen);
        Assert.Equal(0, seen[0].Step);
        Assert.Equal("Đọc dữ liệu thùng từ Excel", seen[0].Label);
    }

    [Fact]
    public async Task ProgressDoesNotCompleteTheCall()
    {
        var transport = new LoopbackTransport();
        await using var client = new RpcClient(transport);

        var call = client.CallAsync<Pong>("box.export", new { });
        var id = JsonDocument.Parse(transport.Sent[0]).RootElement.GetProperty("id").GetInt64();
        transport.Push($"{{\"jsonrpc\":\"2.0\",\"method\":\"progress\",\"params\":" +
                       $"{{\"token\":{id},\"step\":1,\"total\":6,\"label\":\"x\"}}}}");

        Assert.False(call.IsCompleted);

        transport.Push(Result(JsonDocument.Parse(transport.Sent[0]).RootElement,
            "{\"current_sheet\":\"GOC\"}"));
        Assert.Equal("GOC", (await call).current_sheet);
    }

    [Fact]
    public async Task FailsEveryWaitingCallWhenTheSidecarDies()
    {
        var transport = new LoopbackTransport();
        await using var client = new RpcClient(transport);

        var first = client.CallAsync<Pong>("a", new { });
        var second = client.CallAsync<Pong>("b", new { });
        transport.Die();

        var error = await Assert.ThrowsAsync<RpcException>(() => first);
        Assert.Equal("SIDECAR_GONE", error.Code);
        await Assert.ThrowsAsync<RpcException>(() => second);
    }

    [Fact]
    public async Task RefusesNewCallsAfterTheSidecarDied()
    {
        var transport = new LoopbackTransport();
        await using var client = new RpcClient(transport);
        var pending = client.CallAsync<Pong>("a", new { });
        transport.Die();
        await Assert.ThrowsAsync<RpcException>(() => pending);

        var error = await Assert.ThrowsAsync<RpcException>(
            () => client.CallAsync<Pong>("b", new { }));

        Assert.Equal("SIDECAR_GONE", error.Code);
    }

    [Fact]
    public async Task GivesUpOnACallThatNeverComesBack()
    {
        var transport = new LoopbackTransport();
        await using var client = new RpcClient(transport, TimeSpan.FromMilliseconds(60));

        var error = await Assert.ThrowsAsync<RpcException>(
            () => client.CallAsync<Pong>("size.scan", new { }));

        Assert.Equal("TIMEOUT", error.Code);
        Assert.Contains("size.scan", error.Message);
    }

    [Fact]
    public async Task SendsTheMethodAndParametersItWasGiven()
    {
        var transport = new LoopbackTransport
        {
            Responder = request => new[] { Result(request, "{\"current_sheet\":\"GOC\"}") }
        };
        await using var client = new RpcClient(transport);

        await client.CallAsync<Pong>("size.hide_rows", new { selected_sizes = new[] { "038" } });

        var sent = JsonDocument.Parse(transport.Sent[0]).RootElement;
        Assert.Equal("size.hide_rows", sent.GetProperty("method").GetString());
        Assert.Equal("2.0", sent.GetProperty("jsonrpc").GetString());
        Assert.Equal("038",
            sent.GetProperty("params").GetProperty("selected_sizes")[0].GetString());
    }
}
