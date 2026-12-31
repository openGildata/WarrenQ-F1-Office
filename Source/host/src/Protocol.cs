using System.Text.Json.Serialization;

namespace WarrenQ.Office;

// 文件路径只允许从父进程传来，浏览器的协议类型不包含该字段。
internal sealed record ClientCommand(
    string Type, string? Id = null, long Request = 0, string? Path = null,
    bool? ReadOnly = null, string? User = null);

internal sealed record ClientEvent(
    string Type, string? Id = null, long Request = 0, bool? Dirty = null, bool? ReadOnly = null,
    string? CopyPath = null, string? Operation = null, string? Url = null, int? Version = null,
    string? Sha256 = null);

internal sealed record PageCommand(
    string Type, string? TabId = null, long Request = 0, string? FileName = null,
    string? Url = null, bool? ReadOnly = null, string? User = null, bool? Background = null);

internal sealed record PageEvent(
    string Type, string? TabId = null, long Request = 0, bool? Dirty = null,
    bool? ReadOnly = null, string? Operation = null);

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(string))]
[JsonSerializable(typeof(ClientCommand))]
[JsonSerializable(typeof(ClientEvent))]
[JsonSerializable(typeof(PageCommand))]
[JsonSerializable(typeof(PageEvent))]
internal partial class OfficeJson : JsonSerializerContext;
