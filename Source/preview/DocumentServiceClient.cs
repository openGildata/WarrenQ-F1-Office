using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Channels;
using System.Threading.Tasks;

namespace WarrenQ.Office;

/// <summary>每个共享预览区使用一个无窗体的本地文档进程。管道只连接到本次启动的进程。</summary>
[UnsupportedOSPlatform("browser")]
internal sealed class DocumentServiceClient : IDisposable
{
    private readonly Channel<ClientCommand> _outgoing = Channel.CreateUnbounded<ClientCommand>(
        new UnboundedChannelOptions { SingleReader = true });
    private readonly Action<ClientEvent> _receive;
    private readonly Process _child;
    private int _closed;

    public DocumentServiceClient(Action<ClientEvent> receive)
    {
        _receive = receive;
        var root = Path.Combine(AppContext.BaseDirectory, "Office");
        var rid = RuntimeFolder();
        var executable = OperatingSystem.IsWindows() ? "WarrenQ.Office.Host.exe" : "WarrenQ.Office.Host";
        var program = Path.Combine(root, "host", rid, executable);
        if (!File.Exists(program))
            throw new FileNotFoundException($"缺少当前平台的文档服务（{rid}）。");

        var info = new ProcessStartInfo(program)
        {
            WorkingDirectory = root,
            UseShellExecute = false,
            CreateNoWindow = true,
            WindowStyle = ProcessWindowStyle.Hidden,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardInputEncoding = new UTF8Encoding(false),
            StandardOutputEncoding = new UTF8Encoding(false)
        };
        info.ArgumentList.Add("--stdio");
        info.ArgumentList.Add(root);
        _child = Process.Start(info) ?? throw new InvalidOperationException("文档服务未能启动。");
        _ = Task.Run(CommunicateAsync);
    }

    private static string RuntimeFolder()
    {
        var os = OperatingSystem.IsWindows() ? "win" :
            OperatingSystem.IsMacOS() ? "osx" :
            OperatingSystem.IsLinux() ? "linux" :
            throw new PlatformNotSupportedException("当前系统不支持本地文档服务。");
        var cpu = RuntimeInformation.ProcessArchitecture switch
        {
            Architecture.Arm64 => "arm64",
            Architecture.X64 => "x64",
            _ => throw new PlatformNotSupportedException("当前处理器不支持本地文档服务。")
        };
        return os + "-" + cpu;
    }

    public bool Send(ClientCommand command) => Volatile.Read(ref _closed) == 0 && _outgoing.Writer.TryWrite(command);

    private async Task WriteAsync()
    {
        using var writer = _child.StandardInput;
        await foreach (var command in _outgoing.Reader.ReadAllAsync().ConfigureAwait(false))
        {
            if (Volatile.Read(ref _closed) != 0) break;
            var json = JsonSerializer.Serialize(command, OfficeJson.Default.ClientCommand);
            await writer.WriteLineAsync(json).ConfigureAwait(false);
        }
        // 关闭写入端也是父进程异常退出时的停止信号。
    }

    private async Task ReadAsync()
    {
        var reader = _child.StandardOutput;
        var first = true;
        while (await reader.ReadLineAsync().ConfigureAwait(false) is { } line)
        {
            var evt = JsonSerializer.Deserialize(line, OfficeJson.Default.ClientEvent)
                ?? throw new InvalidDataException();
            if (first)
            {
                if (evt.Type != "listening" || evt.Version != 1 ||
                    !Uri.TryCreate(evt.Url, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttp ||
                    uri.Host != "127.0.0.1" || uri.UserInfo.Length != 0 || uri.Port <= 0 ||
                    uri.AbsolutePath != "/" || uri.Query.Length != 0 || uri.Fragment.Length != 65)
                    throw new InvalidDataException("文档服务未返回有效的本机地址。");
                first = false;
            }
            else if (evt.Type == "listening") throw new InvalidDataException();
            if (Volatile.Read(ref _closed) == 0) _receive(evt);
        }
    }

    private async Task CommunicateAsync()
    {
        try
        {
            // 标准错误不进入应用日志，避免将文档或本地路径带出进程。
            _child.BeginErrorReadLine();
            var reader = ReadAsync();
            var writer = WriteAsync();
            var completed = await Task.WhenAny(reader, writer).ConfigureAwait(false);
            try { await completed.ConfigureAwait(false); }
            finally
            {
                _outgoing.Writer.TryComplete();
                _ = ObserveAsync(completed == reader ? writer : reader);
            }
        }
        catch (Exception)
        {
            // 统一走断线处理，让所有等待中的操作返回失败。
        }
        finally
        {
            if (Volatile.Read(ref _closed) == 0)
                _receive(new ClientEvent("disconnected"));
            Stop();
        }
    }

    private static async Task ObserveAsync(Task task)
    {
        try { await task.ConfigureAwait(false); }
        catch (Exception) { /* 对端已退出。 */ }
    }

    private void Stop()
    {
        if (Interlocked.Exchange(ref _closed, 1) != 0) return;
        _outgoing.Writer.TryComplete();
        try
        {
            if (!_child.WaitForExit(1200))
            {
                _child.Kill(entireProcessTree: true);
                _child.WaitForExit(1200);
            }
        }
        catch (Exception) { /* 进程已结束或由系统回收。 */ }
        finally
        {
            _child.Dispose();
        }
    }

    public void Dispose() => Stop();
}
