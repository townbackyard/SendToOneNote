namespace SendToOneNote.Core.Watch;

public enum FileReadyResult
{
    /// <summary>The file has content and nobody else has it open.</summary>
    Ready,
    /// <summary>The file no longer exists (a save dialog's test file, or already handled).</summary>
    Vanished,
    /// <summary>Another process still held the file open when the timeout ran out.</summary>
    StillLocked,
    /// <summary>The file was still zero bytes when the timeout ran out.</summary>
    StillEmpty,
}

public static class FileReadiness
{
    public static async Task<bool> WaitUntilUnlockedAsync(string path, TimeSpan timeout,
        CancellationToken ct = default) =>
        await WaitUntilReadyAsync(path, timeout, ct) == FileReadyResult.Ready;

    /// <summary>
    /// Waits until the file has content and is no longer held open by its writer.
    /// A zero-byte file is a placeholder, not a finished email: new Outlook's "Save as" creates
    /// the final name empty, writes the content to a swap file, then swaps it in — so empty
    /// means "not written yet", and the same path is simply polled until the content arrives.
    /// </summary>
    public static async Task<FileReadyResult> WaitUntilReadyAsync(string path, TimeSpan timeout,
        CancellationToken ct = default)
    {
        var deadline = DateTimeOffset.UtcNow + timeout;
        var last = FileReadyResult.StillLocked;
        while (DateTimeOffset.UtcNow < deadline)
        {
            ct.ThrowIfCancellationRequested();
            try
            {
                // Length is checked without opening the file, so the writer's swap over an
                // empty placeholder is never blocked by this poll.
                var info = new FileInfo(path);
                if (!info.Exists) return FileReadyResult.Vanished;
                if (info.Length == 0)
                {
                    last = FileReadyResult.StillEmpty;
                }
                else
                {
                    using var _ = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.None);
                    return FileReadyResult.Ready;
                }
            }
            catch (FileNotFoundException) { return FileReadyResult.Vanished; }
            catch (IOException) { last = FileReadyResult.StillLocked; }
            await Task.Delay(250, ct);
        }
        return last;
    }
}
