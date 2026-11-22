namespace E2e4.Office.Reflow.Desktop;

/// <summary>
/// Where finished files wait to be taken out: <c>%LOCALAPPDATA%\E2e4.Office.Reflow\Results\{guid}\{name}</c>. Each file has its own
/// folder, so names never collide and a file dragged out keeps its original name.
/// </summary>
internal static class ResultStore
{
    private static string Root => Path.Combine(AppSettings.Folder, "Results");

    public static async Task<string> SaveAsync(string fileName, byte[] content)
    {
        string folder = Path.Combine(Root, Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, fileName);
        await File.WriteAllBytesAsync(path, content);
        return path;
    }

    /// <summary>Deletes one result and its folder.</summary>
    public static void Delete(string path)
    {
        string? folder = Path.GetDirectoryName(path);
        if (folder != null && Path.GetDirectoryName(folder) is string parent && string.Equals(parent, Root, StringComparison.OrdinalIgnoreCase))
        {
            DeleteQuietly(folder);
        }
    }

    /// <summary>Deletes every result; called at start-up, since the list starts empty.</summary>
    public static void DeleteAll()
    {
        DeleteQuietly(Root);
    }

    private static void DeleteQuietly(string folder)
    {
        try
        {
            if (Directory.Exists(folder))
            {
                Directory.Delete(folder, recursive: true);
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            //Open in Word or Excel; it goes next time.
        }
    }
}
