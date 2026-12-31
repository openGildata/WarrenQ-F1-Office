namespace WarrenQ.Office;

// 为 XLS 导出的新副本选择未使用的文件名。
internal static class DownloadFileHelper
{
    public static string ResolveUniquePath(string fullPath, string fileName)
    {
        var candidate = fullPath;
        var stem = Path.GetFileNameWithoutExtension(fileName);
        for (var i = 1; File.Exists(candidate); i++)
        {
            candidate = Path.Combine(Path.GetDirectoryName(fullPath)!, $"{stem}({i}){Path.GetExtension(fileName)}");
        }
        return candidate;
    }
}
