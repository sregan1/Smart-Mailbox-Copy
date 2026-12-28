namespace SmartMailboxCopy;

/// <summary>Where journals, logs and reports are kept: %LOCALAPPDATA%\SmartMailboxCopy. The offline tests point it elsewhere.</summary>
internal static class AppData
{
    public static string Root =>
        Environment.GetEnvironmentVariable("SMARTMAILBOXCOPY_DATA") is { Length: > 0 } other ? other
        : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SmartMailboxCopy");
}
