namespace ExcelController.UI.Sections;

public interface ISizeSelection
{
    List<string> SelectedSizes();

    Dictionary<string, string> RawQuantities();

    Task ReloadAsync();

    void DiscardPendingEdits();

    Task<bool> FlushPendingEditsAsync();

    void ResumeAutoSave();
}
