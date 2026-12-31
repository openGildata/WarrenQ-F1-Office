using System.Text;
using System.Text.Json;
using WarrenQ.Office;

// 标准输出只发送协议事件。父进程关闭输入管道时正常退出，不依赖桌面窗口或系统托盘。
Console.InputEncoding = new UTF8Encoding(false);
Console.OutputEncoding = new UTF8Encoding(false);
var sample = args is ["--sample", _, _];
if (!sample && args is not ["--stdio", _] and not ["--stdio", _, "--xlsx-copy"])
{
    Console.Error.WriteLine("用法：WarrenQ.Office.Host --stdio <运行目录> [--xlsx-copy] 或 --sample <运行目录> <文档副本>");
    return 2;
}

try
{
    var root = Path.GetFullPath(args[1]);
    if (!File.Exists(Path.Combine(root, "index.html")) || !File.Exists(Path.Combine(root, "LICENSE.txt"))
        || !File.Exists(Path.Combine(root, "THIRD-PARTY-NOTICES.txt")))
        throw new FileNotFoundException();
    using var host = new OnlyOfficeLocalWebHost(root, !sample && args.Length == 3);
    if (!host.HasLocalSdk) throw new FileNotFoundException();
    var url = host.EntryUrl;
    if (sample)
    {
        Console.WriteLine(url);
        host.Dispatch(new("open", "demo", 1, Path.GetFullPath(args[2]), true));
    }
    else
    {
        host.Send(new("listening", Url: url, Version: 1));
    }
    while (Console.ReadLine() is { } line)
    {
        if (sample && line.Length == 0) break;
        ClientCommand? command = null;
        try
        {
            command = JsonSerializer.Deserialize(line, OfficeJson.Default.ClientCommand);
            if (command?.Type == "shutdown") break;
            if (command is null) throw new InvalidDataException();
            host.Dispatch(command);
        }
        catch (Exception ex) when (ex is JsonException or InvalidDataException or IOException
            or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            host.Send(new("error", command?.Id, command?.Request ?? 0, Operation: command?.Type ?? "command"));
        }
    }
    return 0;
}
catch (Exception)
{
    Console.Error.WriteLine("文档服务启动或通信失败，请检查运行文件和本机回环网络。");
    return 1;
}
