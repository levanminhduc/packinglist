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

    [Theory]
    [InlineData("session.get_sheet_names")]
    [InlineData("session.reload_sheets")]
    [InlineData("session.get_header_info")]
    [InlineData("size.scan")]
    [InlineData("size.show_all")]
    [InlineData("quantity.read_items_per_box")]
    [InlineData("po.get_current")]
    [InlineData("color.get_current")]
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

    private sealed record ConfigResult(SizeFilterSection size_filter);

    private sealed record SizeFilterSection(
        string column, int start_row, int end_row, string sheet_name);

    [Fact]
    public async Task ConfigGetFillsEveryFieldTheUiReads()
    {
        var config = await _client.CallAsync<ConfigResult>("config.get", new { });

        Assert.False(string.IsNullOrWhiteSpace(config.size_filter.column));
        Assert.True(config.size_filter.start_row > 0);
        Assert.True(config.size_filter.end_row >= config.size_filter.start_row);
    }

    [Fact]
    public async Task ValidateQuantitiesFillsTheErrorShapeTheUiReads()
    {
        var result = await _client.CallAsync<ValidateQuantitiesResult>(
            "quantity.validate",
            new { raw_quantities = new Dictionary<string, string> { ["038"] = "9999" } });

        Assert.NotNull(result.error);
        Assert.Equal("038", result.error!.size);
        Assert.Equal("OUT_OF_RANGE", result.error.code);
        Assert.Contains("Số lượng phải từ 1 đến 5000", result.error.message);
    }

    [Fact]
    public async Task ValidateQuantitiesReportsNoErrorForSoundInput()
    {
        var result = await _client.CallAsync<ValidateQuantitiesResult>(
            "quantity.validate",
            new { raw_quantities = new Dictionary<string, string> { ["038"] = "45" } });

        Assert.Null(result.error);
    }

    [Fact]
    public async Task ComputeSummaryFillsEveryFieldTheQuantityTabReads()
    {
        var summary = await _client.CallAsync<BoxSummaryResult>(
            "quantity.compute_summary",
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
        var methods = new[]
        {
            "session.open_file", "session.switch_sheet", "session.copy_sheet",
            "session.rename_sheet", "session.close",
            "size.get_column_map", "size.hide_rows", "size.detect_duplicates",
            "size.delete_duplicate_rows", "size.insert_missing_rows",
            "quantity.read_current", "quantity.write", "quantity.auto_save",
            "quantity.write_dialog", "quantity.allocate", "quantity.read_total_qty",
            "po.update", "po.validate", "color.update", "color.validate",
            "box.read_ranges", "box.export",
            "pdf.parse", "pdf.apply_import",
        };

        foreach (var method in methods)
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
