using System.Collections.Concurrent;
using System.Text.Json;
using ExcelController.Ipc;
using ExcelController.UI;
using ExcelController.UI.Sections;
using Xunit;

namespace ExcelController.UI.Tests;

public class SizeListFlushTests
{
    private const string EmptySummary =
        "{\"total_qty\":100,\"items_per_box\":null,\"total_boxes\":0,\"full_boxes\":0," +
        "\"combined_boxes\":0,\"allocations\":[],\"combined_cartons\":[]}";

    private sealed class RespondingTransport : IRpcTransport
    {
        private readonly BlockingCollection<string> _replies = new();

        public Func<string, string?, string> Responder { get; set; } = (_, _) => "null";

        public Task SendAsync(string message, CancellationToken cancellationToken)
        {
            var request = JsonDocument.Parse(message).RootElement;
            var id = request.GetProperty("id").GetInt64();
            var method = request.GetProperty("method").GetString()!;
            var reply = Responder(method, request.GetProperty("params").GetRawText());
            _replies.Add(reply.StartsWith("ERROR:", StringComparison.Ordinal)
                ? $"{{\"jsonrpc\":\"2.0\",\"id\":{id},\"error\":{{\"code\":-32603," +
                  $"\"message\":\"{reply[6..]}\",\"data\":{{\"code\":\"COMMAND_FAILED\",\"step\":null}}}}}}"
                : $"{{\"jsonrpc\":\"2.0\",\"id\":{id},\"result\":{reply}}}");
            return Task.CompletedTask;
        }

        public Task<string?> ReceiveAsync(CancellationToken cancellationToken) =>
            Task.Run<string?>(() =>
            {
                try
                {
                    return _replies.Take(cancellationToken);
                }
                catch (OperationCanceledException)
                {
                    return null;
                }
            });
    }

    private static IEnumerable<Control> Descendants(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (var nested in Descendants(child)) yield return nested;
        }
    }

    private static bool Flush(string? autoSaveReply, string? allocateReply)
    {
        var transport = new RespondingTransport
        {
            Responder = (method, _) => method switch
            {
                "quantity.allocate" => allocateReply ?? EmptySummary,
                "quantity.auto_save" => autoSaveReply ?? "ERROR:Excel bận",
                _ => "null",
            }
        };

        var backend = BackendConnection.ForClient(new RpcClient(transport));
        var state = new AppState();
        var context = new SectionContext(state, backend, new BusyGate(), _ => { });

        using var section = new SizeListSection(context);
        using var boxInfo = new BoxInfoSection(context);
        context.Sizes = section;
        context.BoxSummary = boxInfo;

        state.SetWorkbook(@"C:\data\packing.xlsx", new[] { "Sheet1" }, "Sheet1");
        state.SetSizes(new[] { "038" });

        var grid = Descendants(section).OfType<TableLayoutPanel>().Single();
        Descendants(grid).OfType<CheckBox>().Single().Checked = true;
        Descendants(grid).OfType<TextBox>().Single().Text = "120";

        var flush = section.FlushPendingEditsAsync();
        var deadline = DateTime.UtcNow.AddSeconds(30);
        while (!flush.IsCompleted && DateTime.UtcNow < deadline)
        {
            Application.DoEvents();
            Thread.Sleep(5);
        }

        Assert.True(flush.IsCompleted, "Flush không kết thúc kịp");
        var result = flush.GetAwaiter().GetResult();
        backend.DisposeAsync().AsTask().Wait(TimeSpan.FromSeconds(10));
        return result;
    }

    private static bool FlushWithAutoSaveReply(string? autoSaveReply, string? allocateReply = null)
    {
        var result = false;
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                result = Flush(autoSaveReply, allocateReply);
            }
            catch (Exception error)
            {
                failure = error;
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (failure is not null) throw failure;
        return result;
    }
    [Fact]
    public void ReportsFailureWhenTheAutoSaveCallFails()
    {
        Assert.False(FlushWithAutoSaveReply(autoSaveReply: null));
    }

    [Fact]
    public void ReportsFailureWhenTheSummaryCallFails()
    {
        Assert.False(FlushWithAutoSaveReply(
            "{\"saved\":true,\"status\":null,\"written_count\":1}",
            allocateReply: "ERROR:Không tính được"));
    }

    [Fact]
    public void ReportsFailureWhenTheSidecarRefusesToSaveWithAMessage()
    {
        Assert.False(FlushWithAutoSaveReply(
            "{\"saved\":false,\"status\":\"Chưa đọc được layout thùng\",\"written_count\":null}"));
    }

    [Fact]
    public void ReportsSuccessWhenTheQuantitiesWereWritten()
    {
        Assert.True(FlushWithAutoSaveReply(
            "{\"saved\":true,\"status\":null,\"written_count\":1}"));
    }

    [Fact]
    public void ReportsSuccessWhenThereWasNothingToWrite()
    {
        Assert.True(FlushWithAutoSaveReply(
            "{\"saved\":false,\"status\":null,\"written_count\":null}"));
    }
}
