namespace ExcelController.Ipc;

public sealed record BackendLaunch(
    string FileName,
    IReadOnlyList<string> Arguments,
    string WorkingDirectory);

public static class BackendLocator
{
    private const string BackendFolder = "backend";
    private const string PythonFolder = "python";
    private const string PackagedExecutable = "excel_backend.exe";
    private const string ScriptFile = "rpc_server.py";
    private const string ModuleName = "backend";

    public static BackendLaunch Locate(string startDirectory, string pythonPath = "python")
    {
        var searched = new List<string>();

        for (var dir = new DirectoryInfo(startDirectory); dir is not null; dir = dir.Parent)
        {
            var packaged = Path.Combine(dir.FullName, BackendFolder, PackagedExecutable);
            searched.Add(packaged);
            if (File.Exists(packaged))
            {
                return new BackendLaunch(packaged, Array.Empty<string>(), dir.FullName);
            }

            var pythonRoot = Path.Combine(dir.FullName, PythonFolder);
            var script = Path.Combine(pythonRoot, BackendFolder, ScriptFile);
            searched.Add(script);
            if (File.Exists(script))
            {
                return new BackendLaunch(
                    pythonPath,
                    new[] { "-m", ModuleName },
                    pythonRoot);
            }
        }

        throw new RpcException(
            "BACKEND_NOT_FOUND",
            "Không tìm thấy tiến trình xử lý Excel.\n\n" +
            "Đã tìm ở các đường dẫn sau:\n" +
            string.Join("\n", searched.Select(p => "  " + p)));
    }
}
