using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Threading.Channels;

namespace WarrenQ.Office;

// 从独立目录提供本机资源。随机能力值经标准输出传递，不放进查询参数、文件或日志。
internal sealed partial class OnlyOfficeLocalWebHost : IDisposable
{
    private readonly HttpListener _listener = new();
    private readonly string _webRoot;
    private readonly OnlyOfficeSdkAssetProxy _sdk;
    private readonly CancellationTokenSource _cts = new();
    private readonly Channel<string> _commands = Channel.CreateUnbounded<string>();
    private readonly string _key = Convert.ToHexString(RandomNumberGenerator.GetBytes(32));
    private Uri BaseUri { get; }
    private bool AllowXlsxCopy { get; }
    internal string EntryUrl => BaseUri.AbsoluteUri + "#" + _key;
    internal bool HasLocalSdk => _sdk.HasLocalX2t;

    internal OnlyOfficeLocalWebHost(string webRoot, bool allowXlsxCopy)
    {
        _webRoot = Path.GetFullPath(webRoot);
        AllowXlsxCopy = allowXlsxCopy;
        _sdk = new OnlyOfficeSdkAssetProxy([_webRoot]);
        BaseUri = StartListening();
        _ = ListenLoopAsync();
    }

    private Uri StartListening()
    {
        for (var attempt = 1; ; attempt++)
        {
            var prefix = $"http://127.0.0.1:{GetFreePort()}/";
            try
            {
                _listener.Prefixes.Clear();
                _listener.Prefixes.Add(prefix);
                _listener.Start();
                return new Uri(prefix);
            }
            catch (HttpListenerException) when (attempt < 5) { }
        }
    }

    private async Task ListenLoopAsync()
    {
        while (!_cts.IsCancellationRequested)
        {
            try
            {
                var context = await _listener.GetContextAsync().ConfigureAwait(false);
                _ = HandleAsync(context);
            }
            catch (Exception ex) when (ex is ObjectDisposedException or HttpListenerException or InvalidOperationException)
            {
                if (_cts.IsCancellationRequested || !_listener.IsListening) return;
                await Task.Delay(50).ConfigureAwait(false);
            }
        }
    }

    private static async Task FailAsync(HttpListenerResponse response, int status, string message)
    {
        response.StatusCode = status;
        await WriteTextAsync(response, message);
    }

    private async Task HandleAsync(HttpListenerContext context)
    {
        var request = context.Request;
        var response = context.Response;
        try
        {
            AddSharedHeaders(response);
            response.AddHeader("Referrer-Policy", "no-referrer");
            response.AddHeader("X-Content-Type-Options", "nosniff");
            if (!string.Equals(request.Headers["Host"], BaseUri.Authority, StringComparison.OrdinalIgnoreCase))
            {
                await FailAsync(response, 403, "仅限本机访问。");
                return;
            }
            var path = Uri.UnescapeDataString(request.Url?.AbsolutePath ?? "/");
            if (path.Contains('\\') || path.Contains(':') || path.Split('/').Any(s => s is "." or ".."))
            {
                await FailAsync(response, 400, "路径无效。");
                return;
            }
            if (path.StartsWith("/api/", StringComparison.Ordinal))
            {
                response.Headers["Cache-Control"] = "no-store";
                if (request.Headers["X-Office-Session"] != _key ||
                    request.Headers["Origin"] is { } origin && origin != BaseUri.GetLeftPart(UriPartial.Authority))
                {
                    await FailAsync(response, 403, "会话无效。");
                    return;
                }
                await HandleApiAsync(path, request, response);
                return;
            }
            if (request.HttpMethod is not ("GET" or "HEAD"))
            {
                await FailAsync(response, 405, "访问方式不支持。");
                return;
            }
            if (path.StartsWith("/packages/", StringComparison.Ordinal))
            {
                await _sdk.ServeAsync(path, response, _cts.Token);
                return;
            }
            if (path == "/") path = "/index.html";
            if (path is not ("/index.html" or "/LICENSE.txt" or "/THIRD-PARTY-NOTICES.txt")
                && !path.StartsWith("/assets/", StringComparison.Ordinal))
            {
                await FailAsync(response, 404, "没有此资源。");
                return;
            }
            var file = ResolveResource(_webRoot, path);
            if (file == null)
            {
                await FailAsync(response, 404, "没有此资源。");
                return;
            }
            response.ContentType = GuessMime(file);
            if (path == "/index.html")
            {
                response.Headers["Cache-Control"] = "no-store";
                response.Headers["X-Frame-Options"] = "SAMEORIGIN";
                var bytes = Encoding.UTF8.GetBytes(InjectEmbedChrome(await File.ReadAllTextAsync(file)));
                response.ContentLength64 = bytes.Length;
                await response.OutputStream.WriteAsync(bytes);
                return;
            }
            await using var stream = File.OpenRead(file);
            response.ContentLength64 = stream.Length;
            await stream.CopyToAsync(response.OutputStream, _cts.Token);
        }
        catch (Exception)
        {
            try { await FailAsync(response, 500, "文档服务请求失败。请检查文件状态。"); }
            catch (Exception) { /* 客户端已经离开。 */ }
        }
        finally
        {
            try { response.Close(); } catch (Exception) { /* 连接已经关闭。 */ }
        }
    }

    private async Task HandleApiAsync(string path, HttpListenerRequest request, HttpListenerResponse response)
    {
        var method = request.HttpMethod;
        if (path == "/api/command" && method == "GET")
        {
            await WriteNextCommandAsync(response);
            return;
        }
        if (path == "/api/event" && method == "POST")
        {
            if (request.ContentLength64 is < 1 or > 16_384)
            {
                await FailAsync(response, 400, "事件格式无效。");
                return;
            }
            var message = await JsonSerializer.DeserializeAsync(request.InputStream, OfficeJson.Default.PageEvent, _cts.Token);
            if (message is not null) Receive(message);
            await WriteTextAsync(response, "ok");
            return;
        }
        if (path == "/api/x2t-ready" && method == "GET")
        {
            response.StatusCode = HasLocalSdk ? 200 : 503;
            await WriteTextAsync(response, HasLocalSdk ? "ok" : "转换器缺失。");
            return;
        }
        if (method == "GET" && path.StartsWith("/api/files/", StringComparison.Ordinal)
            && _documents.TryGetValue(path["/api/files/".Length..], out var doc))
        {
            var bytes = await doc.ReadAsync(_cts.Token);
            if (bytes.Length == 0)
            {
                await FailAsync(response, 400, "文档为空。");
                return;
            }
            response.ContentType = "application/octet-stream";
            response.ContentLength64 = bytes.Length;
            response.AddHeader("Content-Disposition", BuildContentDisposition(doc.FileName));
            await response.OutputStream.WriteAsync(bytes);
            return;
        }
        if (method == "POST" && path == "/api/save" &&
            request.QueryString["tabId"] is { } id && _documents.TryGetValue(id, out var target) &&
            long.TryParse(request.QueryString["request"], out var number) && number > 0)
        {
            try
            {
                var (copy, hash) = await target.SaveAsync(request.InputStream, number, AllowXlsxCopy, _cts.Token);
                Send(new("saved", id, number, CopyPath: copy, Sha256: hash));
                await WriteTextAsync(response, "ok");
            }
            catch (UnauthorizedAccessException) { await FailAsync(response, 403, "未获保存授权或文件为只读。"); }
            catch (IOException) { await FailAsync(response, 409, "文档发生变化或写入失败。"); }
            return;
        }
        await FailAsync(response, 404, "没有此接口或会话已关闭。");
    }

    internal static string? ResolveResource(string root, string path)
    {
        // 演示文稿主题 URL 可能包含连续分隔符，路径边界检查在规范化后执行。
        var parts = path.Split('/', StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length == 0 || parts.Any(p => p is "." or ".." || p.Contains(':') || p.Contains('\\'))) return null;
        var relative = Path.Combine(parts);
        var full = Path.GetFullPath(relative, root);
        if (!Path.GetRelativePath(root, full).Equals(relative, StringComparison.Ordinal) ||
            relative.StartsWith("..", StringComparison.Ordinal) || !File.Exists(full)) return null;
        return full;
    }

    private async Task WriteNextCommandAsync(HttpListenerResponse response)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(_cts.Token);
        timeout.CancelAfter(TimeSpan.FromSeconds(20));
        try
        {
            var json = await _commands.Reader.ReadAsync(timeout.Token).ConfigureAwait(false);
            response.StatusCode = 200;
            response.ContentType = "application/json; charset=utf-8";
            var bytes = Encoding.UTF8.GetBytes(json);
            response.ContentLength64 = bytes.Length;
            await response.OutputStream.WriteAsync(bytes).ConfigureAwait(false);
            response.OutputStream.Close();
        }
        catch (OperationCanceledException)
        {
            if (_cts.IsCancellationRequested)
            {
                return;
            }

            response.StatusCode = 204;
            response.OutputStream.Close();
        }
        catch (ChannelClosedException)
        {
            response.StatusCode = 503;
            await WriteTextAsync(response, "host stopped").ConfigureAwait(false);
        }
    }

    private static void AddSharedHeaders(HttpListenerResponse response)
    {
        response.AddHeader("Cross-Origin-Opener-Policy", "same-origin");
        response.AddHeader("Cross-Origin-Embedder-Policy", "require-corp");
        response.AddHeader("Cross-Origin-Resource-Policy", "same-origin");
        response.AddHeader("Cache-Control", "no-cache");
    }

    private static async Task WriteTextAsync(HttpListenerResponse response, string text)
    {
        response.ContentType = "text/plain; charset=utf-8";
        var bytes = Encoding.UTF8.GetBytes(text);
        await response.OutputStream.WriteAsync(bytes).ConfigureAwait(false);
        response.OutputStream.Close();
    }

    internal static bool IsEditorMainHtml(string requestPath)
    {
        var path = requestPath.Replace('\\', '/');
        return path.EndsWith("/documenteditor/main/index.html", StringComparison.OrdinalIgnoreCase)
            || path.EndsWith("/spreadsheeteditor/main/index.html", StringComparison.OrdinalIgnoreCase)
            || path.EndsWith("/presentationeditor/main/index.html", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// 编辑器 iframe 首屏就把顶栏 logo 藏掉、快捷按钮排到右上角，并在本页把标识挪到底部状态栏。预热出来的隐藏页签也走这里。
    /// </summary>
    internal static string InjectEditorFrameChrome(string html)
    {
        if (html.Contains("id=\"warrenq-office-logo-style\"", StringComparison.Ordinal))
        {
            return html;
        }

        var chrome = BuildOfficeLogoChrome(observeFrames: false);
        var headIndex = html.IndexOf("</head>", StringComparison.OrdinalIgnoreCase);
        return headIndex >= 0 ? html.Insert(headIndex, chrome) : chrome + html;
    }

    /// <summary>
    /// 文档中心只要编辑器画布。宿主页自带的状态栏、页签条和「正在打开文档」蒙层会叠在预览上，嵌入时去掉。
    /// 同时把工具栏左上角的 ONLYOFFICE 标识挪到编辑器底部状态栏左侧，把撤销/重做快捷栏挪到右上角。Word / Excel / PPT 都走同一套。
    /// </summary>
    private string InjectEmbedChrome(string html)
    {
        const string embedStyle =
            """
            <style id="warrenq-doc-embed">
            html, body, .page { background: #fff !important; }
            .status, .tab-bar, .empty, .loading { display: none !important; }
            .tab-pane { visibility: visible !important; opacity: 0; pointer-events: none; z-index: 0; }
            .tab-pane.active { opacity: 1 !important; pointer-events: auto; z-index: 10; }
            </style>
            """;

        if (html.Contains("id=\"warrenq-doc-embed\"", StringComparison.Ordinal))
        {
            return html;
        }

        var embedChrome = embedStyle + BuildOfficeLogoChrome(observeFrames: true);
        if (AllowXlsxCopy)
        {
            embedChrome += "<meta name=\"allow-xlsx-copy\" content=\"true\">";
        }
        var headIndex = html.IndexOf("</head>", StringComparison.OrdinalIgnoreCase);
        return headIndex >= 0
            ? html.Insert(headIndex, embedChrome)
            : embedChrome + html;
    }

    /// <summary>
    /// 把 <c>#header-logo</c> 从顶栏挪到 <c>.statusbar</c> 左侧，并把快捷访问栏（撤销/重做）挪到顶栏右上角。
    /// <paramref name="observeFrames"/> 为真时还要盯宿主里后挂上的编辑器 iframe（预热页签）。
    /// 顶栏 logo 用 CSS 先藏掉，快捷栏用 flex order 先排到右侧，避免第一帧还停在左上角。
    /// </summary>
    private static string BuildOfficeLogoChrome(bool observeFrames)
    {
        const string logoCss =
            """
            .toolbar .box-tabs .extra.left:not(:has(.hedset)),
            #box-document-title > .extra { display: none !important; }
            .extra #header-logo,
            #box-document-title #header-logo { visibility: hidden !important; }
            #warrenq-bottom-logo { display: flex; align-items: center; flex: none; height: 100%; padding: 0 8px 0 6px; order: -1; }
            #warrenq-bottom-logo #header-logo { visibility: visible !important; height: auto; padding: 0; display: flex; align-items: center; }
            #warrenq-bottom-logo #header-logo i { cursor: default; width: 86px; height: 20px; display: inline-block; vertical-align: middle; background-image: url("/packages/onlyoffice/9.4.0-ce/web-apps/apps/common/main/resources/img/header/dark-logo_s.svg"); background-repeat: no-repeat; background-size: contain; background-position: center; }
            #box-document-title { display: flex !important; }
            #box-document-title > .extra { order: 0; }
            #box-document-title > .lr-separator,
            #box-document-title > #id-box-doc-name { order: 1; }
            #box-document-title > .hedset[role="menubar"] { order: 2; flex: none; }
            #box-document-title > .hedset:not([role="menubar"]) { order: 3; }
            """;

        var scanFrames = observeFrames
            ? "hookFrames(doc);"
            : "";

        var jsCssLiteral = JsonSerializer.Serialize(logoCss, OfficeJson.Default.String);
        const string script =
            """
            <script id="warrenq-office-logo-move">
            (function () {
              if (window.__warrenqOfficeLogoMoved) return;
              window.__warrenqOfficeLogoMoved = true;
              var css = __WARRENQ_LOGO_CSS__;

              function injectStyle(doc) {
                if (!doc || doc.getElementById('warrenq-office-logo-style')) return;
                var style = doc.createElement('style');
                style.id = 'warrenq-office-logo-style';
                style.textContent = css;
                (doc.head || doc.documentElement).appendChild(style);
              }

              function placeDock(doc, dock) {
                var bar = doc.querySelector('.statusbar');
                if (bar) {
                  dock.removeAttribute('data-warrenq-float');
                  dock.style.cssText = '';
                  if (dock.parentElement !== bar) bar.insertBefore(dock, bar.firstChild);
                  return;
                }
                if (dock.getAttribute('data-warrenq-float') === '1' && dock.parentElement === doc.body) return;
                dock.setAttribute('data-warrenq-float', '1');
                dock.style.cssText = 'position:fixed;left:8px;bottom:8px;z-index:10000;height:24px;';
                if (doc.body && dock.parentElement !== doc.body) doc.body.appendChild(dock);
              }

              function userAnchor(root) {
                if (!root) return null;
                var slot = root.querySelector('[data-layout-name="header-user"], .btn-current-user, .slot-btn-user-name');
                if (!slot) return null;
                return slot.closest('.hedset') || slot.parentElement;
              }

              function relocateQat(doc) {
                var qat = doc.querySelector('.hedset[role="menubar"]');
                if (!qat) return;
                var title = doc.getElementById('box-document-title');
                if (title && title.contains(qat)) {
                  var titleUser = userAnchor(title);
                  if (titleUser && titleUser.parentElement === title && qat.nextElementSibling !== titleUser) {
                    title.insertBefore(qat, titleUser);
                  }
                  return;
                }
                var right = doc.querySelector('#box-right-btn-group') || doc.querySelector('.toolbar .box-tabs .extra.right');
                if (!right) return;
                var rightUser = userAnchor(right);
                if (rightUser && rightUser.parentElement && qat.nextElementSibling !== rightUser) {
                  rightUser.parentElement.insertBefore(qat, rightUser);
                } else if (qat.parentElement !== right) {
                  right.insertBefore(qat, right.firstChild);
                }
              }

              function relocate(doc) {
                if (!doc || !doc.documentElement) return;
                injectStyle(doc);
                var inHeader = doc.querySelector('.extra #header-logo, #box-document-title #header-logo');
                var dock = doc.getElementById('warrenq-bottom-logo');
                if (!dock) {
                  dock = doc.createElement('div');
                  dock.id = 'warrenq-bottom-logo';
                }
                if (inHeader) {
                  inHeader.classList.add('logo-light');
                  dock.replaceChildren(inHeader);
                }
                if (dock.firstChild) placeDock(doc, dock);
                relocateQat(doc);
              }

              function hookFrames(root) {
                if (!root) return;
                try {
                  var frames = root.querySelectorAll('iframe');
                  for (var i = 0; i < frames.length; i++) hookIframe(frames[i]);
                } catch (ex) {}
              }

              function hookDoc(doc) {
                if (!doc || doc.__warrenqLogoHooked) return;
                doc.__warrenqLogoHooked = true;
                relocate(doc);
                __WARRENQ_SCAN_FRAMES__
                try {
                  new MutationObserver(function () {
                    relocate(doc);
                    __WARRENQ_SCAN_FRAMES__
                  }).observe(doc.documentElement || doc, { childList: true, subtree: true });
                } catch (ex) {}
              }

              function hookIframe(iframe) {
                if (!iframe || iframe.__warrenqLogoFrame) return;
                iframe.__warrenqLogoFrame = true;
                iframe.addEventListener('load', function () {
                  try { hookWin(iframe.contentWindow); } catch (ex) {}
                });
                try { hookWin(iframe.contentWindow); } catch (ex) {}
              }

              function hookWin(win) {
                if (!win) return;
                try { hookDoc(win.document); } catch (ex) {}
              }

              hookWin(window);
              document.addEventListener('DOMContentLoaded', function () { hookWin(window); });
            })();
            </script>
            """;

        return "<style id=\"warrenq-office-logo-style\">" + logoCss + "</style>"
            + script
                .Replace("__WARRENQ_LOGO_CSS__", jsCssLiteral, StringComparison.Ordinal)
                .Replace("__WARRENQ_SCAN_FRAMES__", scanFrames, StringComparison.Ordinal);
    }

    internal static string GuessMime(string path)
    {
        return Path.GetExtension(path).ToLowerInvariant() switch
        {
            ".html" => "text/html; charset=utf-8",
            ".js" => "text/javascript; charset=utf-8",
            ".mjs" => "text/javascript; charset=utf-8",
            ".css" => "text/css; charset=utf-8",
            ".json" => "application/json; charset=utf-8",
            ".map" => "application/json; charset=utf-8",
            ".wasm" => "application/wasm",
            ".svg" => "image/svg+xml",
            ".png" => "image/png",
            ".txt" => "text/plain; charset=utf-8",
            ".zip" => "application/zip",
            ".woff2" => "font/woff2",
            _ => "application/octet-stream",
        };
    }

    private static string BuildContentDisposition(string fileName)
    {
        var safeName = Path.GetFileName(fileName)
            .Replace("\"", string.Empty)
            .Replace("\r", string.Empty)
            .Replace("\n", string.Empty);
        var asciiName = new string(safeName.Select(ch => ch <= 127 ? ch : '_').ToArray());
        if (string.IsNullOrWhiteSpace(asciiName))
        {
            asciiName = "document.bin";
        }

        return $"inline; filename=\"{asciiName}\"; filename*=UTF-8''{Uri.EscapeDataString(safeName)}";
    }

    private static int GetFreePort()
    {
        var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        try
        {
            return ((IPEndPoint)listener.LocalEndpoint).Port;
        }
        finally
        {
            listener.Stop();
        }
    }

    public void Dispose()
    {
        _cts.Cancel();
        _commands.Writer.TryComplete();
        _sdk.Dispose();
        try
        {
            _listener.Stop();
            _listener.Close();
        }
        catch
        {
            // 监听已经关闭。
        }

        _cts.Dispose();
    }
}
