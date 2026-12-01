namespace ExcelController.UI;

public static class SheetNameRules
{
    private const int MaxLength = 31;
    private static readonly char[] ForbiddenChars = { ':', '\\', '/', '?', '*', '[', ']' };

    public static string? Validate(string name, IEnumerable<string> existing)
    {
        var value = name.Trim();

        if (value.Length == 0) return "Tên sheet không được rỗng";

        if (value.Length > MaxLength)
        {
            return $"Tên sheet tối đa {MaxLength} ký tự (hiện có {value.Length} ký tự)";
        }

        if (value.IndexOfAny(ForbiddenChars) >= 0)
        {
            return "Tên sheet không được chứa các ký tự : \\ / ? * [ ]";
        }

        if (value.StartsWith('\'') || value.EndsWith('\''))
        {
            return "Tên sheet không được bắt đầu hoặc kết thúc bằng dấu nháy đơn (')";
        }

        if (existing.Any(n => n.Equals(value, StringComparison.OrdinalIgnoreCase)))
        {
            return $"Sheet '{value}' đã tồn tại";
        }

        return null;
    }
}
