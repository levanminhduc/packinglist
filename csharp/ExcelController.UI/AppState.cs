namespace ExcelController.UI;

public sealed class AppState
{
    private string? _filePath;
    private string? _currentSheet;
    private IReadOnlyList<string> _sheetNames = Array.Empty<string>();
    private IReadOnlyList<string> _sizes = Array.Empty<string>();
    private bool _connected;

    public event EventHandler? WorkbookChanged;
    public event EventHandler? SheetChanged;
    public event EventHandler? SizesChanged;
    public event EventHandler? ConnectionChanged;
    public event EventHandler? HeaderChanged;

    public string? FilePath => _filePath;

    public string FileName => string.IsNullOrEmpty(_filePath) ? "" : Path.GetFileName(_filePath);

    public string MaHang => string.IsNullOrEmpty(_filePath)
        ? ""
        : Path.GetFileNameWithoutExtension(_filePath);

    public string? CurrentSheet => _currentSheet;

    public IReadOnlyList<string> SheetNames => _sheetNames;

    public IReadOnlyList<string> Sizes => _sizes;

    public string Po { get; private set; } = "";

    public string Color { get; private set; } = "";

    public bool HasWorkbook => !string.IsNullOrEmpty(_filePath);

    public bool Connected
    {
        get => _connected;
        set
        {
            if (_connected == value) return;
            _connected = value;
            ConnectionChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    public void SetWorkbook(string filePath, IReadOnlyList<string> sheetNames, string? currentSheet)
    {
        _filePath = filePath;
        _sheetNames = sheetNames;
        _currentSheet = currentSheet;
        _sizes = Array.Empty<string>();
        WorkbookChanged?.Invoke(this, EventArgs.Empty);
    }

    public void SetSheetNames(IReadOnlyList<string> sheetNames)
    {
        if (_sheetNames.SequenceEqual(sheetNames)) return;
        _sheetNames = sheetNames;
        WorkbookChanged?.Invoke(this, EventArgs.Empty);
    }

    public void SetCurrentSheet(string? sheetName)
    {
        if (_currentSheet == sheetName) return;
        _currentSheet = sheetName;
        SheetChanged?.Invoke(this, EventArgs.Empty);
    }

    public void SetSizes(IReadOnlyList<string> sizes)
    {
        if (_sizes.SequenceEqual(sizes)) return;
        _sizes = sizes;
        SizesChanged?.Invoke(this, EventArgs.Empty);
    }

    public void SetHeader(string po, string color)
    {
        Po = po;
        Color = color;
        HeaderChanged?.Invoke(this, EventArgs.Empty);
    }

    public void Clear()
    {
        _filePath = null;
        _currentSheet = null;
        _sheetNames = Array.Empty<string>();
        _sizes = Array.Empty<string>();
        Po = "";
        Color = "";
        WorkbookChanged?.Invoke(this, EventArgs.Empty);
    }
}
