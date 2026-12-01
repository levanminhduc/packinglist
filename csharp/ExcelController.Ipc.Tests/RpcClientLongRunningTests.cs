using System.Text.Json;
using ExcelController.Ipc;
using Xunit;

namespace ExcelController.Ipc.Tests;

public class RpcClientLongRunningTests
{
    private sealed class QuietTransport : IRpcTransport
    {
        private readonly object _gate = new();
        private readonly Queue<string> _pending = new();
        private TaskCompletionSource<string>? _waiter;

        public List<string> Sent { get; } = new();

        public Task SendAsync(string message, CancellationToken cancellationToken)
        {
            lock (_gate) Sent.Add(message);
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
                _pending.Enqueue(message);
            }
        }

        public Task<string?> ReceiveAsync(CancellationToken cancellationToken)
        {
            TaskCompletionSource<string> waiter;
            lock (_gate)
            {
                if (_pending.Count > 0) return Task.FromResult<string?>(_pending.Dequeue());
                waiter = new TaskCompletionSource<string>(
                    TaskCreationOptions.RunContinuationsAsynchronously);
                _waiter = waiter;
            }
            cancellationToken.Register(() => waiter.TrySetCanceled());
            return waiter.Task.ContinueWith(
                t => t.IsCanceled ? null : (string?)t.Result,
                TaskContinuationOptions.ExecuteSynchronously);
        }

        public long LastId()
        {
            lock (_gate)
            {
                return JsonDocument.Parse(Sent[^1]).RootElement.GetProperty("id").GetInt64();
            }
        }
    }

    private static readonly TimeSpan ShortTimeout = TimeSpan.FromMilliseconds(60);

    [Fact]
    public async Task ALongRunningCallIsNotCutOffAfterTheNormalTimeout()
    {
        var transport = new QuietTransport();
        await using var client = new RpcClient(
            transport, ShortTimeout, new[] { "pdf.parse" });

        var call = client.CallAsync<string>("pdf.parse", new { });
        await Task.Delay(400);

        Assert.False(call.IsCompleted);

        transport.Push($"{{\"jsonrpc\":\"2.0\",\"id\":{transport.LastId()},\"result\":\"xong\"}}");
        Assert.Equal("xong", await call.WaitAsync(TimeSpan.FromSeconds(5)));
    }

    [Fact]
    public async Task ANormalCallStillTimesOutWhenLongRunningMethodsAreConfigured()
    {
        var transport = new QuietTransport();
        await using var client = new RpcClient(
            transport, ShortTimeout, new[] { "pdf.parse" });

        var error = await Assert.ThrowsAsync<RpcException>(
            () => client.CallAsync<string>("size.scan", new { }));

        Assert.Equal("TIMEOUT", error.Code);
        Assert.Contains("size.scan", error.Message);
    }

    [Fact]
    public async Task OnlyTheListedMethodsAreExempt()
    {
        var transport = new QuietTransport();
        await using var client = new RpcClient(
            transport, ShortTimeout, new[] { "pdf.parse", "box.export" });

        var error = await Assert.ThrowsAsync<RpcException>(
            () => client.CallAsync<string>("pdf.apply_import", new { }));

        Assert.Equal("TIMEOUT", error.Code);
    }

    [Fact]
    public async Task AnEmptyLongRunningListChangesNothing()
    {
        var transport = new QuietTransport();
        await using var client = new RpcClient(
            transport, ShortTimeout, Array.Empty<string>());

        var error = await Assert.ThrowsAsync<RpcException>(
            () => client.CallAsync<string>("pdf.parse", new { }));

        Assert.Equal("TIMEOUT", error.Code);
    }

    [Fact]
    public async Task ALongRunningCallStillFailsWhenTheCallerCancels()
    {
        var transport = new QuietTransport();
        await using var client = new RpcClient(
            transport, ShortTimeout, new[] { "pdf.parse" });
        using var cancel = new CancellationTokenSource();

        var call = client.CallAsync<string>("pdf.parse", new { }, cancel.Token);
        await Task.Delay(150);
        cancel.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(
            () => call.WaitAsync(TimeSpan.FromSeconds(5)));
    }
}
