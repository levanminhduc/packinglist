using ExcelController.Ipc;
using Xunit;

namespace ExcelController.Ipc.Tests;

public class PythonSidecarTests
{
    private static readonly string ProjectRoot = FindProjectRoot();

    private static string FindProjectRoot()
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

    private sealed record PongResult(string ket_qua);

    [Fact]
    public async Task AnswersAPingOverRealPipes()
    {
        var launch = BackendLocator.Locate(ProjectRoot, PythonPath());
        await using var sidecar = PythonSidecar.Start(launch);
        await using var client = new RpcClient(sidecar, TimeSpan.FromSeconds(60));

        var version = await client.CallAsync<string>("sidecar.ping", new { });

        Assert.Equal("pong", version);
    }

    [Fact]
    public async Task CarriesVietnameseErrorTextBackFromThePythonSide()
    {
        var launch = BackendLocator.Locate(ProjectRoot, PythonPath());
        await using var sidecar = PythonSidecar.Start(launch);
        await using var client = new RpcClient(sidecar, TimeSpan.FromSeconds(60));

        var error = await Assert.ThrowsAsync<RpcException>(
            () => client.CallAsync<object>("size.scan", new { }));

        Assert.Equal("NO_WORKBOOK", error.Code);
        Assert.Equal("Vui lòng mở file Excel trước!", error.Message);
    }

    [Fact]
    public async Task ReportsAnUnknownCommandRatherThanHanging()
    {
        var launch = BackendLocator.Locate(ProjectRoot, PythonPath());
        await using var sidecar = PythonSidecar.Start(launch);
        await using var client = new RpcClient(sidecar, TimeSpan.FromSeconds(60));

        var error = await Assert.ThrowsAsync<RpcException>(
            () => client.CallAsync<object>("khong.ton.tai", new { }));

        Assert.Contains("khong.ton.tai", error.Message);
    }

    [Fact]
    public async Task LeavesNoProcessBehindWhenDisposed()
    {
        var launch = BackendLocator.Locate(ProjectRoot, PythonPath());
        var sidecar = PythonSidecar.Start(launch);
        var client = new RpcClient(sidecar, TimeSpan.FromSeconds(60));
        await client.CallAsync<string>("sidecar.ping", new { });

        await client.DisposeAsync();
        await sidecar.DisposeAsync();

        Assert.False(sidecar.IsRunning);
    }

    [Fact]
    public async Task SurvivesManyCallsInARowWithoutMixingUpReplies()
    {
        var launch = BackendLocator.Locate(ProjectRoot, PythonPath());
        await using var sidecar = PythonSidecar.Start(launch);
        await using var client = new RpcClient(sidecar, TimeSpan.FromSeconds(60));

        var replies = new List<string>();
        for (var i = 0; i < 20; i++)
        {
            replies.Add(await client.CallAsync<string>("sidecar.ping", new { }));
        }

        Assert.All(replies, r => Assert.Equal("pong", r));
    }
}
