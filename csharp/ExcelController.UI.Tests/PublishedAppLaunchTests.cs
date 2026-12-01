using System.Diagnostics;
using Xunit;

namespace ExcelController.UI.Tests;

public class PublishedAppLaunchTests
{
    private static string? PublishedApp()
    {
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            var candidate = Path.Combine(
                dir.FullName, "dist", "ExcelController", "ExcelRealtimeController.exe");
            if (File.Exists(candidate)) return candidate;
        }
        return null;
    }

    private static int BackendCount() =>
        Process.GetProcessesByName("excel_backend").Length;

    [Fact]
    public void ThePublishedAppStartsConnectsItsBackendAndClosesCleanly()
    {
        var exe = PublishedApp();
        if (exe is null) return;

        var before = BackendCount();

        using var app = Process.Start(new ProcessStartInfo
        {
            FileName = exe,
            WorkingDirectory = Path.GetDirectoryName(exe)!,
            UseShellExecute = true,
        })!;

        try
        {
            var window = WaitFor(() =>
            {
                app.Refresh();
                return !app.HasExited && app.MainWindowHandle != IntPtr.Zero;
            }, TimeSpan.FromSeconds(30));

            Assert.False(app.HasExited,
                $"ứng dụng thoát ngay khi khởi động, exit code {(app.HasExited ? app.ExitCode : 0)}");
            Assert.True(window, "không thấy cửa sổ chính sau 30 giây");

            app.Refresh();
            Assert.Equal("Excel Realtime Controller", app.MainWindowTitle);

            var spawned = WaitFor(() => BackendCount() > before, TimeSpan.FromSeconds(30));
            Assert.True(spawned, "ứng dụng không khởi động được tiến trình backend");

            Assert.True(app.CloseMainWindow(), "không gửi được lệnh đóng cửa sổ");
            Assert.True(app.WaitForExit(30000), "ứng dụng không tự thoát sau khi đóng cửa sổ");
            Assert.Equal(0, app.ExitCode);

            var cleanedUp = WaitFor(() => BackendCount() <= before, TimeSpan.FromSeconds(20));
            Assert.True(cleanedUp, "còn sót tiến trình backend sau khi đóng ứng dụng");
        }
        finally
        {
            try
            {
                if (!app.HasExited) app.Kill(entireProcessTree: true);
            }
            catch (Exception)
            {
            }
        }
    }

    private static bool WaitFor(Func<bool> condition, TimeSpan timeout)
    {
        var deadline = DateTime.UtcNow + timeout;
        while (DateTime.UtcNow < deadline)
        {
            if (condition()) return true;
            Thread.Sleep(250);
        }
        return condition();
    }
}
