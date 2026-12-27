using System.Text.Json;

namespace SmartMailboxCopy;

/// <summary>A safety refusal (a guard, a protected mailbox, a target that already holds mail). It ends the mailbox's copy; per-folder error handling never swallows it.</summary>
public sealed class RefusalException : InvalidOperationException
{
    public RefusalException(string message) : base(message) { }
}

/// <summary>
/// The "never write to" list is matched against every address the target mailbox answers to (sign-in name, mail address and aliases), not only
/// against the text that was typed as the target.
/// </summary>
internal static class ProtectedCheck
{
    /// <summary>The fields to ask for when reading the target user, so that <see cref="Refuse"/> has something to compare.</summary>
    public const string Select = "userPrincipalName,mail,proxyAddresses";

    public const string Message = "The target account is listed in protectedMailboxes. It is a real mailbox and is refused as a copy target.";

    public static void Refuse(CopyConfig cfg, JsonElement user)
    {
        if (cfg.Protected is not { Count: > 0 }) return;
        if (Addresses(user).Any(cfg.IsProtected)) throw new RefusalException(Message);
    }

    private static IEnumerable<string> Addresses(JsonElement user)
    {
        foreach (var name in new[] { "userPrincipalName", "mail" })
            if (user.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String) yield return v.GetString()!;
        if (user.TryGetProperty("proxyAddresses", out var p) && p.ValueKind == JsonValueKind.Array)
            foreach (var a in p.EnumerateArray().Select(x => x.GetString() ?? ""))
                if (a.StartsWith("smtp:", StringComparison.OrdinalIgnoreCase)) yield return a[5..];
    }
}
