using ExcelController.Ipc;

namespace ExcelController.UI.Dialogs;

public static class DialogGeometry
{
    private sealed record Geometry(int width, int height, int? x, int? y);

    public static void Attach(Form form, RpcClient client, string dialogName)
    {
        form.Shown += async (_, _) => await RestoreAsync(form, client, dialogName);
        form.FormClosing += async (_, _) => await SaveAsync(form, client, dialogName);
    }

    private static async Task RestoreAsync(Form form, RpcClient client, string dialogName)
    {
        try
        {
            var geometry = await client.CallAsync<Geometry>(
                "config.get_dialog_geometry", new { dialog_name = dialogName });

            if (geometry.width > 0 && geometry.height > 0)
            {
                form.Size = new Size(geometry.width, geometry.height);
            }

            if (geometry.x is int x && geometry.y is int y && IsOnScreen(x, y))
            {
                form.StartPosition = FormStartPosition.Manual;
                form.Location = new Point(x, y);
            }
        }
        catch (RpcException)
        {
        }
    }

    private static bool IsOnScreen(int x, int y) =>
        Screen.AllScreens.Any(screen => screen.WorkingArea.Contains(x + 40, y + 40));

    private static async Task SaveAsync(Form form, RpcClient client, string dialogName)
    {
        try
        {
            var bounds = form.WindowState == FormWindowState.Normal
                ? form.Bounds
                : form.RestoreBounds;

            await client.CallAsync<object>("config.save_dialog_geometry", new
            {
                dialog_name = dialogName,
                width = bounds.Width,
                height = bounds.Height,
                x = bounds.Left,
                y = bounds.Top,
            });
        }
        catch (Exception)
        {
        }
    }
}
