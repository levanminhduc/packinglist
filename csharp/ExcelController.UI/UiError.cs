using ExcelController.Ipc;

namespace ExcelController.UI;

public static class UiError
{
    public static async Task GuardAsync(IWin32Window owner, Func<Task> work)
    {
        try
        {
            await work();
        }
        catch (RpcException error)
        {
            Show(owner, error);
        }
        catch (Exception error)
        {
            MessageBox.Show(owner,
                $"Đã xảy ra lỗi không mong muốn:\n\n{error.Message}",
                "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public static void Show(IWin32Window owner, RpcException error)
    {
        var icon = error.Code is "NO_WORKBOOK" or "NO_SIZE_SELECTED"
            or "NO_QUANTITY_ENTERED" or "LAYOUT_NOT_SCANNED"
            or "INVALID_PO" or "INVALID_COLOR"
            or "OUT_OF_RANGE" or "NOT_A_NUMBER"
            ? MessageBoxIcon.Warning
            : MessageBoxIcon.Error;

        var title = icon == MessageBoxIcon.Warning ? "Cảnh báo" : "Lỗi";

        MessageBox.Show(owner, error.Message, title, MessageBoxButtons.OK, icon);
    }
}
