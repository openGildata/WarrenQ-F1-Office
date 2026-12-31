using System.IO.Compression;
using System.Security.Cryptography;

namespace WarrenQ.Office;

// 系统通知用于尽快发现覆盖和替换。定时检查补偿丢失的通知，空文件和未完成的写入稍后重试。
internal sealed class DocumentWatch(string path) : IDisposable
{
    private FileSystemWatcher? _watcher;
    private (long Length, long Time) _stamp;
    private int _pending = 1;

    public void Start()
    {
        try
        {
            _watcher = new FileSystemWatcher(Path.GetDirectoryName(path)!, Path.GetFileName(path));
            _watcher.Changed += Changed;
            _watcher.Created += Changed;
            _watcher.Renamed += Changed;
            _watcher.Deleted += Changed;
            _watcher.Error += Changed;
            _watcher.EnableRaisingEvents = true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or PlatformNotSupportedException)
        {
            Dispose();
        }
    }

    public void Recheck() => Interlocked.Exchange(ref _pending, 1);
    private void Changed(object sender, EventArgs e) => Recheck();

    private (long, long) Stamp()
    {
        var file = new FileInfo(path);
        return (file.Length, file.LastWriteTimeUtc.Ticks);
    }

    public string? ReadVersion()
    {
        try
        {
            var before = Stamp();
            if (Interlocked.Exchange(ref _pending, 0) == 0 && _stamp == before) return null;
            if (before.Item1 == 0) throw new InvalidDataException();
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            var part = Path.GetExtension(path).ToLowerInvariant() switch
            {
                ".xlsx" => "xl/workbook.xml",
                ".docx" => "word/document.xml",
                ".pptx" => "ppt/presentation.xml",
                _ => throw new InvalidDataException()
            };
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true))
                if (zip.GetEntry(part) is not { Length: > 0 }) throw new InvalidDataException();
            stream.Position = 0;
            var digest = Convert.ToHexStringLower(SHA256.HashData(stream));
            if (Stamp() != before) throw new IOException();
            _stamp = before;
            return digest;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException)
        {
            Recheck();
            return null;
        }
    }

    public void Dispose() => _watcher?.Dispose();
}
