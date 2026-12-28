using System.IO;
using System.Text.Json;

namespace SmartMailboxCopy.App;

public sealed class MigrationRow
{
    public string Source { get; set; } = "";
    public string Target { get; set; } = "";
}

/// <summary>
/// A whole migration saved to a file: which app registrations, which mailboxes matched to which, and every option. It holds mailbox addresses
/// but never a client secret (the registrations are named by tenant and client ID; their secrets stay in the Windows-protected store).
/// </summary>
public sealed class MigrationFile
{
    public const string Extension = ".smcmigration";
    private static readonly JsonSerializerOptions Json = new() { WriteIndented = true };

    public int Version { get; set; } = 1;
    public string SourceRegistration { get; set; } = "";
    public string TargetRegistration { get; set; } = "";
    public List<MigrationRow> Mailboxes { get; set; } = new();
    public bool PimOnly { get; set; }
    public bool Merge { get; set; }
    public string ContainerName { get; set; } = "";
    public bool IncludePim { get; set; } = true;
    public bool IncludeOther { get; set; }
    public bool IncludeArchive { get; set; }
    public bool IncludeRules { get; set; }
    public bool IncludeSettings { get; set; }
    public bool IncludeRecoverable { get; set; }
    public bool UpdateChanged { get; set; }
    public bool ReverifyAll { get; set; }
    public bool Dedupe { get; set; } = true;
    public bool Verify { get; set; } = true;
    public bool AllowNonEmpty { get; set; }
    /// <summary>Top-level folders left out: inbox, sentitems, drafts, deleteditems, junkemail, archive, and "user" for the person's own folders.</summary>
    public List<string> LeaveOutFolders { get; set; } = new();
    public string? Since { get; set; }
    public int? MaxMb { get; set; }
    /// <summary>Additional calendars and contact folders left out, by name.</summary>
    public List<string> LeaveOutCalendars { get; set; } = new();
    /// <summary>Mailboxes that must never be written to. Opening a file adds these to the list; it never removes any.</summary>
    public List<string> ProtectedMailboxes { get; set; } = new();
    /// <summary>Mailboxes copied at the same time (1 to 4).</summary>
    public int Parallel { get; set; } = 1;

    public void Save(string path) => File.WriteAllText(path, JsonSerializer.Serialize(this, Json));

    public static MigrationFile Load(string path) =>
        JsonSerializer.Deserialize<MigrationFile>(File.ReadAllText(path), Json) ?? throw new InvalidDataException("The file is empty.");
}
