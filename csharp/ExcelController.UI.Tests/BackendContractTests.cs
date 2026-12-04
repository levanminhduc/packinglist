using ExcelController.Ipc;
using ExcelController.UI.Dto;
using Xunit;

namespace ExcelController.UI.Tests;

public class BackendContractTests : IAsyncLifetime
{
    private PythonSidecar _sidecar = null!;
    private RpcClient _client = null!;

    private static string ProjectRoot()
    {
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            if (File.Exists(Path.Combine(dir.FullName, "python", "backend", "rpc_server.py")))
            {
                return dir.FullName;
            }
        }
        throw new InvalidOperationException("Không tìm thấy thư mục gốc dự án");
    }

    private static string PythonPath()
    {
        var candidate = Environment.GetEnvironmentVariable("EXCELCTL_PYTHON");
        if (!string.IsNullOrWhiteSpace(candidate)) return candidate;

        var miniconda = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "miniconda3", "python.exe");
        return File.Exists(miniconda) ? miniconda : "python";
    }

    public Task InitializeAsync()
    {
        var launch = BackendLocator.Locate(ProjectRoot(), PythonPath());
        _sidecar = PythonSidecar.Start(launch);
        _client = new RpcClient(_sidecar, TimeSpan.FromSeconds(60));
        return Task.CompletedTask;
    }

    public async Task DisposeAsync()
    {
        await _client.DisposeAsync();
        await _sidecar.DisposeAsync();
    }

    private static readonly string[] UiCommands =
    {
        "session.open_file", "session.switch_sheet", "session.reload_sheets",
        "session.copy_sheet", "session.rename_sheet", "session.prepare_copied_sheet",
        "session.poll", "session.get_header_info",
        "size.scan", "size.get_column_map", "size.detect_duplicates",
        "size.delete_duplicate_rows",
        "quantity.read_items_per_box", "quantity.allocate", "quantity.auto_save",
        "box.export",
        "pdf.parse", "pdf.apply_import", "pdf.import_batch",
        "pdf.check_batch",
        "config.get", "config.set", "config.get_last_dir", "config.save_last_dir",
    };

    private static readonly string[] KeptForTheLiveTests = { "session.close", "session.detach" };

    private static PythonRegistry ReadPythonRegistry()
    {
        const string script =
            "import json, sys; sys.path.insert(0, sys.argv[1]); " +
            "from backend.command_registry import COMMANDS, LONG_RUNNING_METHODS; " +
            "print(json.dumps({'commands': list(COMMANDS), 'long': sorted(LONG_RUNNING_METHODS)}))";

        var start = new System.Diagnostics.ProcessStartInfo(PythonPath())
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        start.ArgumentList.Add("-c");
        start.ArgumentList.Add(script);
        start.ArgumentList.Add(Path.Combine(ProjectRoot(), "python"));

        using var process = System.Diagnostics.Process.Start(start)
            ?? throw new InvalidOperationException("Không chạy được Python");
        var output = process.StandardOutput.ReadToEnd();
        var errors = process.StandardError.ReadToEnd();
        if (!process.WaitForExit(30000) || process.ExitCode != 0)
        {
            throw new InvalidOperationException($"Không đọc được danh sách lệnh của backend: {errors}");
        }

        return System.Text.Json.JsonSerializer.Deserialize<PythonRegistry>(output)
            ?? throw new InvalidOperationException("Danh sách lệnh của backend rỗng");
    }

    private sealed record PythonRegistry(
        [property: System.Text.Json.Serialization.JsonPropertyName("commands")] string[] Commands,
        [property: System.Text.Json.Serialization.JsonPropertyName("long")] string[] Long);

    [Fact]
    public void TheUiCallsExactlyTheCommandsThePythonSideRegisters()
    {
        var registered = ReadPythonRegistry().Commands
            .Except(KeptForTheLiveTests)
            .OrderBy(name => name, StringComparer.Ordinal);

        Assert.Equal(registered, UiCommands.OrderBy(name => name, StringComparer.Ordinal));
    }

    [Fact]
    public void TheUiTimeoutExemptionsMatchThePythonLongRunningMethods()
    {
        var python = ReadPythonRegistry().Long.OrderBy(name => name, StringComparer.Ordinal);

        Assert.Equal(
            python,
            BackendConnection.LongRunningMethods.OrderBy(name => name, StringComparer.Ordinal));
    }

    [Fact]
    public void CheckBatchIsExemptFromTheUiTimeout()
    {
        Assert.Contains("pdf.check_batch", BackendConnection.LongRunningMethods);
        Assert.Contains("pdf.check_batch", ReadPythonRegistry().Long);
    }

    [Theory]
    [InlineData("session.reload_sheets")]
    [InlineData("session.get_header_info")]
    [InlineData("size.scan")]
    [InlineData("quantity.read_items_per_box")]
    public async Task EveryWorkbookCommandAsksForAFileFirst(string method)
    {
        var error = await Assert.ThrowsAsync<RpcException>(
            () => _client.CallAsync<object>(method, new { }));

        Assert.Equal("NO_WORKBOOK", error.Code);
        Assert.Equal("Vui lòng mở file Excel trước!", error.Message);
    }

    [Fact]
    public async Task PollReportsTheMissingWorkbookInsteadOfFailing()
    {
        var result = await _client.CallAsync<PollResult>("session.poll", new { });

        Assert.False(result.workbook_alive);
        Assert.Equal("NO_WORKBOOK", result.error_code);
        Assert.Null(result.sheet_names);
    }

    [Fact]
    public async Task ConfigGetFillsEveryFieldTheUiReads()
    {
        var config = await _client.CallAsync<ConfigResult>("config.get", new { });

        Assert.False(string.IsNullOrWhiteSpace(config.size_filter.column));
        Assert.True(config.size_filter.start_row > 0);
        Assert.True(config.size_filter.end_row >= config.size_filter.start_row);
    }

    [Fact]
    public async Task AllocateFillsEveryFieldTheQuantityTabReads()
    {
        var summary = await _client.CallAsync<BoxSummaryResult>(
            "quantity.allocate",
            new
            {
                raw_quantities = new Dictionary<string, string> { ["038"] = "45", ["040"] = "35" },
                items_per_box = 20,
            });

        Assert.Equal(80, summary.total_qty);
        Assert.Equal(20, summary.items_per_box);
        Assert.Equal(4, summary.total_boxes);
        Assert.Equal(3, summary.full_boxes);
        Assert.Equal(1, summary.combined_boxes);
        Assert.Equal(2, summary.allocations.Count);
        Assert.Single(summary.combined_cartons);
        Assert.True(summary.combined_cartons[0].is_full);
        Assert.Equal(new[] { "038", "040" }, summary.combined_cartons[0].sizes);
    }

    [Fact]
    public async Task AnUnknownConfigGroupComesBackAsADomainError()
    {
        var error = await Assert.ThrowsAsync<RpcException>(
            () => _client.CallAsync<object>(
                "config.set", new { section = "khong_co", values = new { } }));

        Assert.Equal("UNKNOWN_CONFIG", error.Code);
    }

    [Fact]
    public async Task EveryCommandTheTabsCallIsRegistered()
    {
        foreach (var method in UiCommands)
        {
            try
            {
                await _client.CallAsync<object>(method, new { });
            }
            catch (RpcException error)
            {
                Assert.False(
                    error.Message.Contains("Không có lệnh", StringComparison.Ordinal),
                    $"sidecar không biết lệnh '{method}'");
            }
        }
    }
}
