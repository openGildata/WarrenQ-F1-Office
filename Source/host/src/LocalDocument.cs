using System.IO.Compression;
using System.Security.Cryptography;

namespace WarrenQ.Office;

// 保存权限绑定到实际文档和一次请求。网页只收到临时编号，不能变更磁盘路径。
internal sealed class LocalDocument(string id, string? path, string fileName, bool readOnly)
{
    internal string Id { get; } = id;
    internal string? LocalPath { get; } = path;
    internal string FileName { get; } = fileName;
    internal bool ReadOnly { get; set; } = readOnly;
    internal long Grant { get; set; }
    internal long ExpiresAt { get; set; }
    private byte[]? _fingerprint;
    internal object Sync { get; } = new();

    internal async Task<byte[]> ReadAsync(CancellationToken cancellation)
    {
        if (LocalPath == null)
            return OnlyOfficeEmptyDocuments.Create(Path.GetExtension(FileName)[1..]);
        await using var stream = new FileStream(LocalPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete,
            65536, FileOptions.Asynchronous | FileOptions.SequentialScan);
        var bytes = new byte[checked((int)stream.Length)];
        await stream.ReadExactlyAsync(bytes, cancellation);
        var fingerprint = SHA256.HashData(bytes);
        lock (Sync) _fingerprint ??= fingerprint;
        return bytes;
    }

    // 同目录临时文件完整写入后再替换原件。外部编辑、取消、写盘失败均保留已有文件。
    internal async Task<(string? CopyPath, string Sha256)> SaveAsync(Stream input, long request, bool allowCopy, CancellationToken cancellation)
    {
        var original = LocalPath ?? throw new InvalidDataException();
        byte[] initial;
        lock (Sync)
        {
            CheckGrant(request);
            initial = _fingerprint ?? throw new InvalidDataException();
            Grant = -request;
        }
        var temporary = Path.Combine(Path.GetDirectoryName(original)!, $".office-{Guid.NewGuid():N}.tmp");
        try
        {
            var options = new FileStreamOptions
            {
                Mode = FileMode.CreateNew, Access = FileAccess.ReadWrite, Share = FileShare.None,
                Options = FileOptions.Asynchronous, BufferSize = 65536
            };
            if (!OperatingSystem.IsWindows())
                options.UnixCreateMode = UnixFileMode.UserRead | UnixFileMode.UserWrite;
            bool copy;
            byte[] digest;
            await using (var output = new FileStream(temporary, options))
            {
                await input.CopyToAsync(output, cancellation);
                if (output.Length == 0) throw new InvalidDataException("文档为空。");
                output.Position = 0;
                var ext = Path.GetExtension(original).ToLowerInvariant();
                var lead = new byte[4];
                if (output.Length >= 4) await output.ReadExactlyAsync(lead, cancellation);
                copy = allowCopy && ext == ".xls" && lead.AsSpan().SequenceEqual("PK\x03\x04"u8);
                var part = copy ? "xl/workbook.xml" : ext switch
                {
                    ".docx" or ".docm" => "word/document.xml",
                    ".xlsx" or ".xlsm" => "xl/workbook.xml",
                    ".pptx" or ".pptm" => "ppt/presentation.xml",
                    _ => null
                };
                if (part != null)
                {
                    output.Position = 0;
                    using var zip = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true);
                    if (zip.GetEntry(part) == null) throw new InvalidDataException("导出文档结构不完整。");
                }
                output.Position = 0;
                digest = await SHA256.HashDataAsync(output, cancellation);
                output.Flush(flushToDisk: true);
            }
            if (!copy)
            {
                if ((File.GetAttributes(original) & (FileAttributes.ReadOnly | FileAttributes.ReparsePoint)) != 0)
                    throw new UnauthorizedAccessException();
                await using var current = new FileStream(original, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete,
                    65536, FileOptions.Asynchronous | FileOptions.SequentialScan);
                var actual = await SHA256.HashDataAsync(current, cancellation);
                if (!actual.AsSpan().SequenceEqual(initial)) throw new IOException("原件已被外部应用修改。");
                if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(temporary, File.GetUnixFileMode(original));
            }
            lock (Sync)
            {
                CheckGrant(-request);
                cancellation.ThrowIfCancellationRequested();
                if (copy)
                {
                    var target = Path.ChangeExtension(original, ".xlsx");
                    var destination = DownloadFileHelper.ResolveUniquePath(target, Path.GetFileName(target));
                    File.Move(temporary, destination);
                    return (destination, Convert.ToHexStringLower(digest));
                }
                File.Replace(temporary, original, null);
                _fingerprint = digest;
                return (null, Convert.ToHexStringLower(digest));
            }
        }
        finally
        {
            lock (Sync) { if (Grant == -request) Grant = 0; }
            try { File.Delete(temporary); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }

    private void CheckGrant(long request)
    {
        if (request == 0 || Grant != request || ReadOnly || Environment.TickCount64 >= ExpiresAt)
            throw new UnauthorizedAccessException();
    }
}
