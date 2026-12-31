using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Layout;
using Avalonia.Platform;
using Avalonia.Platform.Storage;
using Avalonia.Threading;

namespace WarrenQ.Office;

internal sealed class PreviewWindow : Window
{
    private readonly NativeWebView _view = new();
    private readonly Button _open = new() { Content = "打开文档" };
    private readonly Button _sample = new() { Content = "示例表格" };
    private readonly Button _save = new() { Content = "保存原文件" };
    private readonly TextBlock _status = new() { VerticalAlignment = VerticalAlignment.Center };
    private readonly DispatcherTimer _timer = new() { Interval = TimeSpan.FromMilliseconds(450) };
    private readonly string _example = Path.Combine(AppContext.BaseDirectory, "Samples", "weekly-review.xlsx");
    private DocumentServiceClient? _client;
    private Uri? _entry;
    private DocumentWatch? _watch;
    private string? _id, _path, _digest, _candidate, _operation;
    private long _request, _start;
    private bool _ready, _dirty, _reading, _closed, _dialog;
    private Action? _next;

    public PreviewWindow(string? argument)
    {
        Width = 1310;
        Height = 850;
        MinWidth = 760;
        MinHeight = 500;
        WindowStartupLocation = WindowStartupLocation.CenterScreen;
        var bar = new StackPanel
        {
            Orientation = Orientation.Horizontal, Spacing = 10, Margin = new Thickness(12, 8),
            Children = { _open, _sample, _save, _status }
        };
        DockPanel.SetDock(bar, Dock.Top);
        Content = new DockPanel { Children = { bar, _view } };
        _open.Click += (_, _) => PickFile();
        _sample.Click += (_, _) => SwitchTo(_example);
        _save.Click += (_, _) => Save();
        DragDrop.SetAllowDrop(this, true);
        AddHandler(DragDrop.DragOverEvent, (_, e) =>
            e.DragEffects = Available && Dropped(e) != null ? DragDropEffects.Copy : DragDropEffects.None);
        AddHandler(DragDrop.DropEvent, (_, e) => { if (Dropped(e) is { } file) SwitchTo(file); });
        _view.EnvironmentRequested += Configure;
        _view.NavigationStarted += (_, e) =>
        {
            if (!_ready && e.Request?.OriginalString == "about:blank") return;
            e.Cancel = !IsAllowedNavigation(e.Request, allowEditorFrames: OperatingSystem.IsMacOS());
        };
        _view.NavigationCompleted += (_, e) =>
        {
            if (!_closed && _client != null && !e.IsSuccess && IsAllowedNavigation(e.Request, allowEditorFrames: false))
                Fail("暂时无法显示文档内容，请重新打开预览窗口。");
        };
        _view.NewWindowRequested += (_, e) => e.Handled = true;
        _view.ProcessTerminated += (_, _) => Fail();
        _timer.Tick += (_, _) => CheckFile();
        ShowStatus("正在准备文档预览…");
        Opened += (_, _) =>
        {
            try
            {
                _next = () =>
                {
                    if (argument != null) SwitchTo(argument);
                    else if (File.Exists(_example)) SwitchTo(_example);
                    else PickFile();
                };
                _client = new(e => Dispatcher.UIThread.Post(() => Receive(e)));
                _start = Environment.TickCount64;
                _timer.Start();
            }
            catch (Exception) { Fail("暂时无法打开文档，请重启应用后再试。"); }
        };
        Closing += (_, e) =>
        {
            if (_closed || !_ready || _id == null) return;
            e.Cancel = true;
            if (Available) Commit(() => { _closed = true; Close(); });
        };
        Closed += (_, _) =>
        {
            _closed = true;
            _timer.Stop();
            _watch?.Dispose();
            _client?.Dispose();
        };
    }

    private bool IsAllowedNavigation(Uri? request, bool allowEditorFrames)
    {
        if (_entry is null || request is not { IsAbsoluteUri: true } || request.UserInfo.Length != 0 ||
            request.Scheme != _entry.Scheme || request.Authority != _entry.Authority)
            return false;

        if (request.AbsolutePath == "/") return request.Query.Length == 0;

        // macOS 的 NavigationStarted 也会收到 iframe 导航，编辑器入口会携带语言等参数。
        const string apps = "/packages/onlyoffice/9.4.0-ce/web-apps/apps/";
        return allowEditorFrames && request.AbsolutePath is
            apps + "api/documents/preload.html" or
            apps + "documenteditor/main/index.html" or
            apps + "spreadsheeteditor/main/index.html" or
            apps + "presentationeditor/main/index.html";
    }

    private static void Configure(object? sender, WebViewEnvironmentRequestedEventArgs e)
    {
        e.EnableDevTools = false;
        if (e is WindowsWebView2EnvironmentRequestedEventArgs windows)
        {
            windows.UserDataFolder = Environment.GetEnvironmentVariable("WEBVIEW2_USER_DATA_FOLDER") ?? Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WarrenQ-Office", "WebView");
            windows.IsInPrivateModeEnabled = true;
            windows.AdditionalBrowserArguments = "--no-proxy-server";
        }
        else if (e is AppleWKWebViewEnvironmentRequestedEventArgs apple)
        {
            apple.NonPersistentDataStore = true;
            apple.UpgradeKnownHostsToHTTPS = false;
        }
        else if (e is GtkWebViewEnvironmentRequestedEventArgs gtk)
            gtk.EphemeralDataManager = true;
    }

    private bool Available => _ready && !_closed && !_dialog && _operation == null;
    private static bool Supported(string file) => Path.GetExtension(file).ToLowerInvariant() is ".xlsx" or ".docx" or ".pptx";
    private static string? Dropped(DragEventArgs e) =>
        e.DataTransfer.TryGetFiles()?.OfType<IStorageFile>().FirstOrDefault()?.TryGetLocalPath();

    private void ShowStatus(string message)
    {
        Title = (_dirty ? "* " : "") + (_path == null ? "" : Path.GetFileName(_path) + "   ·   ") + "WarrenQ Office";
        _open.IsEnabled = Available;
        _sample.IsEnabled = Available && File.Exists(_example);
        _save.IsEnabled = Available && _id != null;
        _status.Text = message;
    }

    private async void PickFile()
    {
        if (!Available) return;
        _dialog = true;
        string? file = null;
        try
        {
            var result = await StorageProvider.OpenFilePickerAsync(new()
            {
                Title = "打开本地 Office 文档",
                FileTypeFilter = [new("Office 文档") { Patterns = ["*.docx", "*.xlsx", "*.pptx"] }]
            });
            file = result.FirstOrDefault()?.TryGetLocalPath();
        }
        catch (Exception) { ShowStatus("无法打开选择器，请将文档拖到工具栏。"); }
        finally { _dialog = false; }
        if (file != null) SwitchTo(file);
        else ShowStatus(_status.Text ?? "");
    }

    private void SwitchTo(string file)
    {
        if (!Available) return;
        if (!File.Exists(file) || !Supported(file)) { ShowStatus("请选择本地 DOCX、XLSX 或 PPTX 文件。"); return; }
        var path = Path.GetFullPath(file);
        if (_path == path) return;
        if (_id != null) Commit(() => LoadFile(path));
        else LoadFile(path);
    }

    private void Commit(Action next)
    {
        _next = next;
        Send("commit");
    }

    private async void ContinueAfterCommit()
    {
        var next = _next;
        _next = null;
        if (_dirty)
        {
            _dialog = true;
            var cancel = new Button { Content = "返回编辑" };
            var discard = new Button { Content = "放弃修改" };
            var dialog = new Window
            {
                Title = "尚有未保存的修改", SizeToContent = SizeToContent.WidthAndHeight,
                CanResize = false, WindowStartupLocation = WindowStartupLocation.CenterOwner,
                Content = new StackPanel
                {
                    Margin = new Thickness(24), Spacing = 20,
                    Children = { new TextBlock { Text = "继续将丢弃本次修改。要保留修改，请返回并保存原文件。" },
                        new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                            Spacing = 10, Children = { discard, cancel } } }
                }
            };
            cancel.Click += (_, _) => dialog.Close(false);
            discard.Click += (_, _) => dialog.Close(true);
            var proceed = await dialog.ShowDialog<bool>(this);
            _dialog = false;
            ShowStatus("尚未保存");
            if (!proceed) return;
        }
        if (Available) next?.Invoke();
    }

    private async void LoadFile(string path, string? digest = null)
    {
        _operation = "read";
        _start = Environment.TickCount64;
        ShowStatus(digest == null ? "正在打开…" : "检测到外部更改，正在重开…");
        var watch = new DocumentWatch(path);
        watch.Start();
        digest ??= await Task.Run(watch.ReadVersion);
        if (!_ready || _closed || digest == null)
        {
            watch.Dispose();
            _operation = null;
            if (_ready && !_closed) ShowStatus("文件不可读或格式不完整，请稍后重试。");
            return;
        }
        if (_id != null) _client!.Send(new("close", _id));
        _watch?.Dispose();
        _watch = watch;
        _candidate = null;
        _digest = digest;
        _path = path;
        _dirty = false;
        _id = "doc" + (_request + 1);
        Send("open");
    }

    private async void CheckFile()
    {
        if (_closed) return;
        if (!_ready || _operation != null)
        {
            if (Environment.TickCount64 - _start > 90000)
                Fail(_operation switch
                {
                    "save" => "保存用时过长，请检查原文件是否已保存。",
                    "commit" => "检查修改用时过长，请重新打开预览窗口。",
                    _ => "打开文档用时过长，请重新打开预览窗口。"
                });
            return;
        }
        if (!Available || _reading || _watch is not { } watch) return;
        _reading = true;
        var version = await Task.Run(watch.ReadVersion);
        _reading = false;
        if (watch != _watch || !Available) { watch.Recheck(); return; }
        if (version == null || version == _digest) { _candidate = null; return; }
        // 等待连续两次内容一致，避免在其他程序仍在写盘时重开。
        if (version != _candidate) { _candidate = version; watch.Recheck(); return; }
        LoadFile(_path!, version);
    }

    private void Save()
    {
        if (Available && _id != null) Send("save");
    }

    private void Send(string op)
    {
        _operation = op;
        _start = Environment.TickCount64;
        var open = op == "open";
        if (_client?.Send(new(op, _id, ++_request, open ? _path : null, open ? false : null)) != true) Fail();
        else ShowStatus(op switch { "save" => "正在保存…", "commit" => "正在检查修改…", _ => "正在打开…" });
    }

    private void Receive(ClientEvent e)
    {
        if (_closed || _client == null) return;
        if (e.Type == "listening") { _view.Source = _entry = new Uri(e.Url!); return; }
        if (e.Type == "ready")
        {
            _ready = true;
            ShowStatus("请选择文档");
            var start = _next;
            _next = null;
            start?.Invoke();
            return;
        }
        if (e.Type is "disconnected" or "reloaded" || e.Operation == "initialize") { Fail(); return; }
        if (_id == null || e.Id != _id) return;
        if (e.Type == "save-request") { Save(); return; }
        if (e.Type == "dirty")
        {
            if (e.Dirty == true) _dirty = true;
            if (Available && _dirty) ShowStatus("尚未保存，外部更新会覆盖本次编辑");
            return;
        }
        if (e.Request != _request || _operation == null) return;
        var op = _operation;
        if (e.Type == "error")
        {
            _operation = null;
            _next = null;
            if (op == "open")
            {
                _client.Send(new("close", _id));
                _watch?.Dispose();
                _watch = null;
                _id = _path = null;
            }
            else _dirty = true;
            ShowStatus(op switch
            {
                "save" => "保存失败，已保留原文件。请检查文件是否正在其他应用中编辑。",
                "open" => "未能打开此文档，请稍后重试。",
                _ => "无法确认文档修改，请先保存后再试。"
            });
        }
        else if (op == "open" && e.Type == "opened")
        {
            _operation = null;
            ShowStatus("外部更新将自动重开，未保存修改会丢失");
        }
        else if (op == "commit" && e.Type == "committed")
        {
            _operation = null;
            _dirty |= e.Dirty == true;
            ShowStatus(_dirty ? "尚未保存" : "就绪");
            ContinueAfterCommit();
        }
        else if (op == "save" && e.Type == "saved")
        {
            _operation = null;
            _dirty = false;
            _digest = e.Sha256;
            _candidate = null;
            _watch?.Recheck();
            ShowStatus("已保存到原文件");
        }
    }

    private void Fail(string message = "文档预览出现异常，请重新打开预览窗口。")
    {
        _timer.Stop();
        _ready = false;
        _client?.Dispose();
        _client = null;
        if (!_closed) ShowStatus(message);
    }
}
