using System.Collections.Concurrent;
using System.Text.Json;

namespace WarrenQ.Office;

internal sealed partial class OnlyOfficeLocalWebHost
{
    private readonly ConcurrentDictionary<string, LocalDocument> _documents = new(StringComparer.Ordinal);
    private readonly HashSet<string> _warm = [];
    private string? _displayName;
    private int _pageReady;

    internal void Send(ClientEvent message) =>
        Console.WriteLine(JsonSerializer.Serialize(message, OfficeJson.Default.ClientEvent));

    private void Enqueue(PageCommand command) =>
        _commands.Writer.TryWrite(JsonSerializer.Serialize(command, OfficeJson.Default.PageCommand));

    private void QueueOpen(LocalDocument doc, long request, bool background)
    {
        Enqueue(new("open", doc.Id, request, doc.FileName, "/api/files/" + doc.Id,
            doc.ReadOnly, Background: background));
    }

    internal void Dispatch(ClientCommand command)
    {
        if (command.Type == "user")
        {
            var user = command.User?.Trim();
            if (user is not { Length: > 0 and <= 256 } || user == _displayName) return;
            _displayName = user;
            Enqueue(new("setUser", User: user));
            return;
        }
        var id = command.Id;
        if (id is not { Length: >= 1 and <= 64 } || id.StartsWith('_') ||
            !id.All(c => char.IsAsciiLetterOrDigit(c) || c is '-' or '_'))
            throw new InvalidDataException();

        if (command.Type is "open" or "preload")
        {
            if (!Path.IsPathFullyQualified(command.Path ?? "")) throw new InvalidDataException();
            var path = Path.GetFullPath(command.Path!);
            var existing = _documents.TryGetValue(id, out var doc);
            if (!existing)
            {
                if (!File.Exists(path)) throw new FileNotFoundException();
                doc = new LocalDocument(id, path, Path.GetFileName(path), command.ReadOnly ?? true);
                _documents[id] = doc;
            }
            if (doc!.LocalPath != path) throw new InvalidDataException();
            var preload = command.Type == "preload";
            if (preload && existing) return;
            lock (doc.Sync)
            {
                doc.ReadOnly = preload || (command.ReadOnly ?? true);
                if (doc.ReadOnly) doc.Grant = 0;
                QueueOpen(doc, command.Request, preload);
            }
            return;
        }

        if (!_documents.TryGetValue(id, out var target))
        {
            if (command.Type == "close") return;
            throw new InvalidDataException();
        }
        switch (command.Type)
        {
            case "warm":
                var ext = Path.GetExtension(target.FileName).ToLowerInvariant();
                var used = ext switch
                {
                    ".xlsx" or ".xls" or ".xlsm" or ".ods" or ".csv" => "xlsx",
                    ".pptx" or ".ppt" or ".pptm" or ".odp" => "pptx",
                    _ => "docx"
                };
                foreach (var kind in new[] { "docx", "xlsx", "pptx" })
                {
                    if (kind == used || !_warm.Add(kind)) continue;
                    var empty = new LocalDocument("_" + kind, null, "empty." + kind, true);
                    _documents[empty.Id] = empty;
                    QueueOpen(empty, 0, true);
                }
                break;
            case "readonly":
                lock (target.Sync)
                {
                    target.ReadOnly = command.ReadOnly ?? true;
                    if (target.ReadOnly) target.Grant = 0;
                    Enqueue(new("readonly", id, command.Request, ReadOnly: target.ReadOnly));
                }
                break;
            case "close":
                lock (target.Sync) target.Grant = 0;
                _documents.TryRemove(id, out _);
                Enqueue(new("close", id, command.Request));
                break;
            case "commit":
                Enqueue(new("commit", id, command.Request));
                break;
            case "save":
                lock (target.Sync)
                {
                    if (target.ReadOnly || command.Request <= 0 ||
                        (target.Grant != 0 && Environment.TickCount64 < target.ExpiresAt))
                        throw new UnauthorizedAccessException();
                    target.Grant = command.Request;
                    target.ExpiresAt = Environment.TickCount64 + 30_000;
                    Enqueue(new("save", id, command.Request));
                }
                break;
            case "cancel":
                lock (target.Sync)
                    if (Math.Abs(target.Grant) == command.Request) target.Grant = 0;
                break;
            default:
                throw new InvalidDataException();
        }
    }

    // 只转发定义过的事件。保存成功与副本路径只由文件落盘代码产生。
    private void Receive(PageEvent message)
    {
        if (message.Type == "ready")
        {
            Send(new(Interlocked.Exchange(ref _pageReady, 1) == 0 ? "ready" : "reloaded"));
            return;
        }
        if (message.Type == "error" && message.Operation == "initialize")
        {
            Send(new("error", Operation: "initialize"));
            return;
        }
        if (message.TabId is not { } id || !_documents.TryGetValue(id, out var doc) || doc.LocalPath is null)
            return;
        if (message.Type is "opened" or "dirty" or "readonly" or "committed" or "save-request" or "error")
        {
            if (message.Type == "error" && message.Operation == "save")
            {
                lock (doc.Sync)
                    if (doc.Grant == message.Request) doc.Grant = 0;
            }
            Send(new(message.Type, id, message.Request, message.Dirty, message.ReadOnly, Operation: message.Operation));
        }
    }
}
