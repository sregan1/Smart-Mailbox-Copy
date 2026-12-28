using System.Security.Cryptography.X509Certificates;

namespace SmartMailboxCopy;

/// <summary>A certificate from the Windows store that can be used instead of a client secret.</summary>
public sealed record StoreCertificate(string Thumbprint, string Name, DateTime Expires);

/// <summary>Certificate sign-in for app-only runs. Where a secret is expected, "cert:&lt;thumbprint&gt;" names a certificate instead.</summary>
public static class Certificates
{
    public const string Prefix = "cert:";

    /// <summary>The certificates with a private key, this user's first.</summary>
    public static List<StoreCertificate> List()
    {
        var all = new List<StoreCertificate>();
        foreach (var c in All())
            if (all.All(x => x.Thumbprint != c.Thumbprint)) all.Add(new StoreCertificate(c.Thumbprint, c.GetNameInfo(X509NameType.SimpleName, false), c.NotAfter));
        return all;
    }

    public static X509Certificate2 Find(string thumbprint)
    {
        var wanted = new string(thumbprint.Where(char.IsAsciiHexDigit).ToArray());
        var found = All().FirstOrDefault(c => string.Equals(c.Thumbprint, wanted, StringComparison.OrdinalIgnoreCase))
            ?? throw new InvalidOperationException("The certificate was not found in the Windows certificate store (Personal), or it has no private key.");
        if (found.NotAfter < DateTime.Now) throw new InvalidOperationException($"The certificate expired on {found.NotAfter:yyyy-MM-dd}.");
        return found;
    }

    private static IEnumerable<X509Certificate2> All()
    {
        foreach (var location in new[] { StoreLocation.CurrentUser, StoreLocation.LocalMachine })
        {
            using var store = new X509Store(StoreName.My, location);
            try { store.Open(OpenFlags.ReadOnly | OpenFlags.OpenExistingOnly); }
            catch (System.Security.Cryptography.CryptographicException) { continue; }
            foreach (var c in store.Certificates) if (c.HasPrivateKey) yield return c;
        }
    }
}
