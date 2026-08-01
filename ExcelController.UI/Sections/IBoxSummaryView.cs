using ExcelController.UI.Dto;

namespace ExcelController.UI.Sections;

public interface IBoxSummaryView
{
    void Show(BoxSummaryResult summary);

    void Clear();
}
