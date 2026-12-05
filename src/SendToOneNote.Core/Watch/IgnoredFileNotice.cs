namespace SendToOneNote.Core.Watch;

public static class IgnoredFileNotice
{
    /// <summary>
    /// A message worth showing the user for a file the watcher ignored, or null when the
    /// file should stay silent (swap files, unrelated files).
    /// </summary>
    public static string? For(string path) =>
        path.EndsWith(".msg", StringComparison.OrdinalIgnoreCase)
            ? $"{Path.GetFileName(path)} is a .msg file, which SendToOneNote can't read. " +
              "Save the email again as EML (.eml) — it was left in the drop folder."
            : null;
}
