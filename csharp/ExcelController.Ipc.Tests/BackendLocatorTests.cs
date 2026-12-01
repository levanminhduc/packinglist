using ExcelController.Ipc;
using Xunit;

namespace ExcelController.Ipc.Tests;

public class BackendLocatorTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(), "excelctl-" + Guid.NewGuid().ToString("N"));

    public BackendLocatorTests() => Directory.CreateDirectory(_root);

    public void Dispose()
    {
        if (Directory.Exists(_root)) Directory.Delete(_root, recursive: true);
    }

    private string Touch(params string[] parts)
    {
        var path = Path.Combine(new[] { _root }.Concat(parts).ToArray());
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, "");
        return path;
    }

    [Fact]
    public void PrefersThePackagedExecutableWhenItIsPresent()
    {
        var exe = Touch("backend", "excel_backend.exe");
        Touch("python", "backend", "rpc_server.py");

        var launch = BackendLocator.Locate(_root);

        Assert.Equal(exe, launch.FileName);
        Assert.Empty(launch.Arguments);
    }

    [Fact]
    public void FallsBackToRunningTheScriptWithPython()
    {
        Touch("python", "backend", "rpc_server.py");

        var launch = BackendLocator.Locate(_root, pythonPath: "C:/mini/python.exe");

        Assert.Equal("C:/mini/python.exe", launch.FileName);
        Assert.Contains("-m", launch.Arguments);
        Assert.Contains("backend", launch.Arguments);
    }

    [Fact]
    public void RunsTheScriptFromThePythonFolderSoImportsResolve()
    {
        Touch("python", "backend", "rpc_server.py");

        var launch = BackendLocator.Locate(_root, pythonPath: "python");

        Assert.Equal(Path.Combine(_root, "python"), launch.WorkingDirectory);
    }

    [Fact]
    public void ExplainsInVietnameseWhichPlacesItLookedIn()
    {
        var error = Assert.Throws<RpcException>(() => BackendLocator.Locate(_root));

        Assert.Equal("BACKEND_NOT_FOUND", error.Code);
        Assert.Contains("Không tìm thấy", error.Message);
        Assert.Contains(Path.Combine(_root, "backend", "excel_backend.exe"), error.Message);
        Assert.Contains(Path.Combine(_root, "python", "backend", "rpc_server.py"), error.Message);
    }

    [Fact]
    public void LooksUpwardsFromTheBinFolderDuringDevelopment()
    {
        Touch("python", "backend", "rpc_server.py");
        var binDir = Path.Combine(_root, "csharp", "ExcelController.UI", "bin", "Debug", "net8.0-windows");
        Directory.CreateDirectory(binDir);

        var launch = BackendLocator.Locate(binDir, pythonPath: "python");

        Assert.Equal(Path.Combine(_root, "python"), launch.WorkingDirectory);
    }

    [Fact]
    public void FindsThePackagedBackendInTheRealPublishFolder()
    {
        var publishDir = FindPublishFolder();
        if (publishDir is null) return;

        var launch = BackendLocator.Locate(publishDir);

        Assert.Equal(
            Path.Combine(publishDir, "backend", "excel_backend.exe"),
            launch.FileName);
        Assert.Empty(launch.Arguments);
        Assert.Equal(publishDir, launch.WorkingDirectory);
    }

    private static string? FindPublishFolder()
    {
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            var candidate = Path.Combine(dir.FullName, "dist", "ExcelController");
            if (File.Exists(Path.Combine(candidate, "backend", "excel_backend.exe")))
            {
                return candidate;
            }
        }
        return null;
    }

    [Fact]
    public void StopsClimbingAtTheDriveRoot()
    {
        var deepDir = Path.Combine(_root, "a", "b", "c");
        Directory.CreateDirectory(deepDir);

        var error = Assert.Throws<RpcException>(() => BackendLocator.Locate(deepDir));

        Assert.Equal("BACKEND_NOT_FOUND", error.Code);
    }
}
