using System.Security.Cryptography;
using System.Text;
using Microsoft.Identity.Client;

namespace SmartMailboxCopy;

/// <summary>
/// TEST HARNESS ONLY. Remembers interactive (delegated) sign-ins between runs so the test harness (tools\run-tests.ps1 and the seeder) does not ask
/// for a browser sign-in every time. It is OFF unless the environment variable <see cref="HarnessVariable"/> is "1", which only the harness sets,
/// so a normal run of the command line or the wizard never remembers anything. Even then it applies only to tenants the owner listed by ID in
/// the config's rememberSignInTenants: nothing is remembered for any other tenant, and nothing at all when the list is empty.
/// The token cache is encrypted for the current Windows user (DPAPI), one file per tenant and app registration, and a remembered account is
/// used only when both its sign-in name and its home tenant match what was asked for. This file is shared as source with the seeding tool.
/// </summary>
public static class SignInCache
{
    private static readonly object Gate = new();

    public static string Dir => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SmartMailboxCopy", "signin-cache");

    /// <summary>The environment variable the test harness sets to switch remembering on. Nothing else sets it.</summary>
    public const string HarnessVariable = "SMARTMAILBOXCOPY_TEST_HARNESS";

    public static bool HarnessMode => Environment.GetEnvironmentVariable(HarnessVariable) == "1";

    /// <summary>True only in harness mode AND when the tenant ID is on the allowlist. Only GUID entries count: a domain name could be anyone's, an ID cannot.</summary>
    public static bool IsAllowed(string tenant, IEnumerable<string>? allowedTenantIds) =>
        HarnessMode && Guid.TryParse(tenant, out var t) && allowedTenantIds != null && allowedTenantIds.Any(a => Guid.TryParse(a, out var g) && g == t);

    /// <summary>Keeps this app's token cache in an encrypted file. Call only for an allowed tenant (see <see cref="IsAllowed"/>).</summary>
    public static void Attach(IPublicClientApplication app, string tenantId, string clientId)
    {
        if (!OperatingSystem.IsWindows()) return;   // DPAPI is Windows-only; elsewhere nothing is remembered
        var key = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes($"{tenantId}|{clientId}".ToLowerInvariant())))[..32];
        var path = Path.Combine(Dir, key + ".bin");
        app.UserTokenCache.SetBeforeAccess(args =>
        {
            if (!OperatingSystem.IsWindows()) return;
            lock (Gate)
                try { if (File.Exists(path)) args.TokenCache.DeserializeMsalV3(ProtectedData.Unprotect(File.ReadAllBytes(path), null, DataProtectionScope.CurrentUser)); }
                catch { /* unreadable or from another Windows user: sign in again */ }
        });
        app.UserTokenCache.SetAfterAccess(args =>
        {
            if (!args.HasStateChanged || !OperatingSystem.IsWindows()) return;
            lock (Gate)
                try
                {
                    Directory.CreateDirectory(Dir);
                    var tmp = path + ".tmp";
                    File.WriteAllBytes(tmp, ProtectedData.Protect(args.TokenCache.SerializeMsalV3(), null, DataProtectionScope.CurrentUser));
                    File.Move(tmp, path, true);   // write then move: a crash cannot leave a half-written cache
                }
                catch { /* not remembering is harmless: the next run signs in again */ }
        });
    }

    /// <summary>A remembered account for this sign-in name AND this home tenant, or null.</summary>
    public static async Task<IAccount?> FindAccountAsync(IPublicClientApplication app, string upn, string tenantId) =>
        (await app.GetAccountsAsync()).FirstOrDefault(a =>
            string.Equals(a.Username, upn, StringComparison.OrdinalIgnoreCase) && string.Equals(a.HomeAccountId?.TenantId, tenantId, StringComparison.OrdinalIgnoreCase));
}
