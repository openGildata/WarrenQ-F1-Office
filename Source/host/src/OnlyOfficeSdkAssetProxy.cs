using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace WarrenQ.Office;

/// <summary>
/// 只从程序目录本地 SDK 提供 OnlyOffice 资源，不从云端拉取。
/// 对照 WarrenQ.Office.Web 的 <c>SdkAssetProxy</c>，去掉了上游下载。
/// </summary>
[System.Runtime.Versioning.UnsupportedOSPlatform("browser")]
internal sealed class OnlyOfficeSdkAssetProxy : IDisposable
{
    public static readonly string[] X2tWarmupPaths =
    [
        "/packages/onlyoffice/9.4.0-ce/x2t/x2t.js",
        "/packages/onlyoffice/9.4.0-ce/x2t/x2t.wasm",
    ];

    private readonly string[] _localRoots;

    public bool HasLocalX2t { get; }

    public OnlyOfficeSdkAssetProxy(IEnumerable<string> localRoots)
    {
        _localRoots = localRoots
            .Select(Path.GetFullPath)
            .Where(Directory.Exists)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        HasLocalX2t = X2tWarmupPaths.All(path => FindLocalFile(path) is not null);
    }

    public async Task ServeAsync(string requestPath, HttpListenerResponse response, CancellationToken cancellationToken)
    {
        var localFile = FindLocalFile(requestPath);
        if (localFile is null)
        {
            response.StatusCode = 404;
            var message = Encoding.UTF8.GetBytes("未找到本地 Office 运行环境。");
            response.ContentType = "text/plain; charset=utf-8";
            await response.OutputStream.WriteAsync(message, cancellationToken).ConfigureAwait(false);
            response.OutputStream.Close();
            return;
        }

        response.StatusCode = 200;
        if (OnlyOfficeLocalWebHost.IsEditorMainHtml(requestPath)
            && Path.GetExtension(localFile).Equals(".html", StringComparison.OrdinalIgnoreCase))
        {
            var html = await File.ReadAllTextAsync(localFile, cancellationToken).ConfigureAwait(false);
            var bytes = Encoding.UTF8.GetBytes(OnlyOfficeLocalWebHost.InjectEditorFrameChrome(html));
            response.ContentType = "text/html; charset=utf-8";
            response.ContentLength64 = bytes.Length;
            response.AddHeader("Cache-Control", "no-store, no-cache, must-revalidate");
            response.AddHeader("Pragma", "no-cache");
            await response.OutputStream.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
            response.OutputStream.Close();
            return;
        }

        response.ContentType = OnlyOfficeLocalWebHost.GuessMime(localFile);
        response.AddHeader("Cache-Control", "public, max-age=31536000");
        await using var stream = File.OpenRead(localFile);
        await stream.CopyToAsync(response.OutputStream, cancellationToken).ConfigureAwait(false);
        response.OutputStream.Close();
    }

    private string? FindLocalFile(string requestPath)
    {
        foreach (var root in _localRoots)
        {
            var fullPath = OnlyOfficeLocalWebHost.ResolveResource(root, requestPath);
            if (fullPath is not null && new FileInfo(fullPath).Length > 0)
            {
                return fullPath;
            }
        }

        return null;
    }

    public void Dispose()
    {
    }
}
