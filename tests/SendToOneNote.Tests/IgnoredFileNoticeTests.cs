using SendToOneNote.Core.Watch;

namespace SendToOneNote.Tests;

public class IgnoredFileNoticeTests
{
    // New Outlook's "Save as" can write .msg as well as .eml. A .msg landing in the drop folder
    // would otherwise be ignored with only a log line, which looks like the app did nothing.
    [Theory]
    [InlineData(@"D:\Drop\Quarterly statement.msg")]
    [InlineData(@"D:\Drop\Quarterly statement.MSG")]
    public void MsgFileGetsANoticePointingToEml(string path)
    {
        var notice = IgnoredFileNotice.For(path);
        Assert.NotNull(notice);
        Assert.Contains("Quarterly statement.msg", notice, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(".eml", notice);
    }

    // Swap files from an in-progress save and unrelated files stay silent.
    [Theory]
    [InlineData(@"D:\Drop\Quarterly statement.msg.crswap")]
    [InlineData(@"D:\Drop\Quarterly statement.eml.crswap")]
    [InlineData(@"D:\Drop\note.txt")]
    [InlineData(@"D:\Drop\no-extension")]
    public void OtherIgnoredFilesGetNoNotice(string path) =>
        Assert.Null(IgnoredFileNotice.For(path));
}
