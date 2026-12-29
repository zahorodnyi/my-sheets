namespace MySheets.Tests;

internal sealed class TempDirectory : IDisposable {
    private readonly string _path = Directory.CreateTempSubdirectory("mysheets-").FullName;

    public string PathTo(string file) => Path.Combine(_path, file);

    public void Dispose() => Directory.Delete(_path, recursive: true);
}
