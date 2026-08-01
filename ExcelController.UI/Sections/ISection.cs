namespace ExcelController.UI.Sections;

public interface ISection
{
    void SetBusy(bool busy);

    Task OnWorkbookChangedAsync();

    Task OnSheetChangedAsync();
}
