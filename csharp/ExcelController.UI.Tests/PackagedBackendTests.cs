using System.Diagnostics;
using System.Text;
using ExcelController.Ipc;
using Xunit;

namespace ExcelController.UI.Tests;

public class PackagedBackendTests
{
    private static string? PublishedBackend()
    {
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            var candidate = Path.Combine(
                dir.FullName, "dist", "ExcelController", "backend", "excel_backend.exe");
            if (File.Exists(candidate)) return candidate;
        }
        return null;
    }

    private static ProcessStartInfo WithoutPython(string exe)
    {
        var startInfo = new ProcessStartInfo
        {
            FileName = exe,
            WorkingDirectory = Path.GetDirectoryName(exe)!,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };

        var sanitized = (Environment.GetEnvironmentVariable("PATH") ?? "")
            .Split(';', StringSplitOptions.RemoveEmptyEntries)
            .Where(part =>
                !part.Contains("python", StringComparison.OrdinalIgnoreCase) &&
                !part.Contains("conda", StringComparison.OrdinalIgnoreCase));

        startInfo.Environment["PATH"] = string.Join(';', sanitized);

        foreach (var name in new[]
                 {
                     "PYTHONHOME", "PYTHONPATH", "PYTHONSTARTUP",
                     "CONDA_PREFIX", "CONDA_DEFAULT_ENV", "EXCELCTL_PYTHON",
                 })
        {
            startInfo.Environment.Remove(name);
        }

        return startInfo;
    }

    [Fact]
    public async Task ThePackagedBackendNeedsNoPythonOnTheMachine()
    {
        var exe = PublishedBackend();
        if (exe is null) return;

        using var process = Process.Start(WithoutPython(exe))!;
        var stderr = process.StandardError.ReadToEndAsync();

        try
        {
            await MessageFraming.WriteAsync(
                process.StandardInput.BaseStream,
                "{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"sidecar.ping\",\"params\":{}}");

            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(60));
            var reply = await MessageFraming.ReadAsync(
                process.StandardOutput.BaseStream, timeout.Token);

            Assert.NotNull(reply);
            Assert.Contains("\"pong\"", reply!);
        }
        finally
        {
            process.StandardInput.Close();
            if (!process.WaitForExit(30000)) process.Kill(entireProcessTree: true);
        }

        Assert.Equal(0, process.ExitCode);
    }

    [Fact]
    public async Task ThePackagedBackendKeepsVietnameseTextIntactWithoutPython()
    {
        var exe = PublishedBackend();
        if (exe is null) return;

        using var process = Process.Start(WithoutPython(exe))!;
        try
        {
            await MessageFraming.WriteAsync(
                process.StandardInput.BaseStream,
                "{\"jsonrpc\":\"2.0\",\"id\":2,\"method\":\"size.scan\",\"params\":{}}");

            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(60));
            var reply = await MessageFraming.ReadAsync(
                process.StandardOutput.BaseStream, timeout.Token);

            Assert.NotNull(reply);
            Assert.Contains("Vui lòng mở file Excel trước!", reply!);
            Assert.Contains("NO_WORKBOOK", reply!);
        }
        finally
        {
            process.StandardInput.Close();
            if (!process.WaitForExit(30000)) process.Kill(entireProcessTree: true);
        }
    }

    [Fact]
    public void ThePublishedFolderCarriesBothExecutables()
    {
        var backend = PublishedBackend();
        if (backend is null) return;

        var publishDir = Directory.GetParent(Path.GetDirectoryName(backend)!)!.FullName;

        Assert.True(File.Exists(Path.Combine(publishDir, "ExcelRealtimeController.exe")),
            "thiếu ExcelRealtimeController.exe trong thư mục phát hành");
        Assert.True(File.Exists(Path.Combine(publishDir, "ExcelController.Ipc.dll")));
    }

    [Fact]
    public void ThePublishedBackendCarriesNoTkinter()
    {
        var backend = PublishedBackend();
        if (backend is null) return;

        var backendDir = Path.GetDirectoryName(backend)!;

        var tkinterFiles = Directory
            .EnumerateFiles(backendDir, "*tkinter*", SearchOption.AllDirectories)
            .ToList();
        var tclDirs = Directory
            .EnumerateDirectories(backendDir, "tcl*", SearchOption.AllDirectories)
            .ToList();

        Assert.Empty(tkinterFiles);
        Assert.Empty(tclDirs);
    }
}
