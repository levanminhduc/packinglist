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
            UiMessage.Error(owner, $"Đã xảy ra lỗi không mong muốn:\n\n{error.Message}");
        }
    }

    public static void Show(IWin32Window owner, RpcException error)
    {
        var isWarning = error.Code is "NO_WORKBOOK" or "NO_SIZE_SELECTED"
            or "INVALID_SHEET_NAME";

        if (isWarning) UiMessage.Warn(owner, error.Message);
        else UiMessage.Error(owner, error.Message);
    }
}
