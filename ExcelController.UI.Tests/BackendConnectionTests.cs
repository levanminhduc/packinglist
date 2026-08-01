using System.Diagnostics;
using ExcelController.Ipc;
using ExcelController.UI;
using Xunit;

namespace ExcelController.UI.Tests;

public class BackendConnectionTests
{
    private static string PythonPath()
    {
        var candidate = Environment.GetEnvironmentVariable("EXCELCTL_PYTHON");
        if (!string.IsNullOrWhiteSpace(candidate)) return candidate;

        var miniconda = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "miniconda3", "python.exe");
        return File.Exists(miniconda) ? miniconda : "python";
    }

    private static bool IsAlive(int processId)
    {
        try
        {
            using var process = Process.GetProcessById(processId);
            return !process.HasExited;
        }
        catch (ArgumentException)
        {
            return false;
        }
    }

    [Fact]
    public async Task ConnectsAndAnswers()
    {
        var connection = new BackendConnection();
        connection.Start(PythonPath());
        try
        {
            var reply = await connection.Client.CallAsync<string>("sidecar.ping", new { });
            Assert.Equal("pong", reply);
            Assert.True(connection.IsConnected);
        }
        finally
        {
            await connection.DisposeAsync();
        }
    }

    [Fact]
    public async Task LeavesNoBackendProcessBehindAfterAClosingApp()
    {
        var connection = new BackendConnection();
        connection.Start(PythonPath());
        await connection.Client.CallAsync<string>("sidecar.ping", new { });

        var processId = connection.ProcessId;
        Assert.True(IsAlive(processId), "sidecar chưa chạy thì test này vô nghĩa");

        await connection.ShutdownAsync();
        await connection.DisposeAsync();

        Assert.False(IsAlive(processId),
            $"còn sót tiến trình backend {processId} sau khi đóng ứng dụng");
    }

    [Fact]
    public async Task ShutdownReleasesExcelButLeavesTheProcessAliveForDisposal()
    {
        var connection = new BackendConnection();
        connection.Start(PythonPath());
        try
        {
            await connection.ShutdownAsync();

            Assert.True(connection.IsConnected,
                "sidecar.shutdown chỉ nhả Excel, việc kết thúc tiến trình là của DisposeAsync");
            Assert.Equal("pong", await connection.Client.CallAsync<string>("sidecar.ping", new { }));
        }
        finally
        {
            await connection.DisposeAsync();
        }

        Assert.False(connection.IsConnected);
    }

    [Fact]
    public async Task DisposingTwiceIsHarmless()
    {
        var connection = new BackendConnection();
        connection.Start(PythonPath());
        await connection.DisposeAsync();

        await connection.DisposeAsync();

        Assert.False(connection.IsConnected);
    }

    [Fact]
    public void ReportsAMissingBackendInVietnamese()
    {
        var empty = Path.Combine(Path.GetTempPath(), "excelctl-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(empty);
        try
        {
            var error = Assert.Throws<RpcException>(() => BackendLocator.Locate(empty));
            Assert.Equal("BACKEND_NOT_FOUND", error.Code);
            Assert.Contains("Không tìm thấy tiến trình xử lý Excel", error.Message);
        }
        finally
        {
            Directory.Delete(empty, recursive: true);
        }
    }
}
