using ExcelController.Ipc;

namespace ExcelController.UI.Dialogs;

public static class FilePickerMemory
{
    public const string Excel = "excel";
    public const string Pdf = "pdf";

    private sealed record LastDir(string? path);

    public static async Task ApplyLastDirAsync(
        OpenFileDialog dialog, RpcClient client, string kind)
    {
        dialog.RestoreDirectory = true;

        try
        {
            var last = await client.CallAsync<LastDir>(
                "config.get_last_dir", new { kind });

            if (!string.IsNullOrEmpty(last.path) && Directory.Exists(last.path))
            {
                dialog.InitialDirectory = last.path;
            }
        }
        catch (Exception)
        {
        }
    }

    public static async Task RememberAsync(string filePath, RpcClient client, string kind)
    {
        try
        {
            var directory = Path.GetDirectoryName(filePath);
            if (string.IsNullOrEmpty(directory)) return;

            await client.CallAsync<object>(
                "config.save_last_dir", new { kind, path = directory });
        }
        catch (Exception)
        {
        }
    }
}
