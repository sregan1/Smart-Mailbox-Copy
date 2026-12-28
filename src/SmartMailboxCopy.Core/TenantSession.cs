using System.Text.Json;
using Microsoft.Identity.Client;

namespace SmartMailboxCopy;

public enum SessionRole { Source, Target }

/// <summary>
/// One signed-in side of the copy. Interactive (delegated) by default; with a client secret it uses application
/// (app-only) auth instead. Every request made through <see cref="GraphHttp"/> is checked against <see cref="Allowed"/>.
/// </summary>
public sealed class TenantSession
{
    // Least privilege per role: the source only ever reads and exports, the target only imports.
    private static readonly string[] SourceScopes = { "Mail.Read", "MailboxItem.Export", "MailboxItem.Read", "MailboxFolder.Read", "User.Read.All" };
    private static readonly string[] TargetScopes = { "Mail.ReadWrite", "MailboxItem.ImportExport", "MailboxItem.Read", "MailboxFolder.Read", "User.Read.All" };

    public SessionRole Role { get; }
    public string Upn { get; }
    public string Domain => Upn.Contains('@') ? Upn[(Upn.IndexOf('@') + 1)..] : Upn;
    public string MailboxId { get; set; } = "";
    /// <summary>The Graph root for import/export calls. Archive mailboxes are only documented on the beta endpoint.</summary>
    public string ApiRoot { get; init; } = GraphHttp.Graph;
    /// <summary>Offline tests only: supplies the token so nothing signs in.</summary>
    internal Func<Task<string>>? TokenOverride { get; init; }
    private TenantSession? _parent;

    /// <summary>A second view of the same sign-in with its own guard and mailbox id (used for the archive and for mail rules).</summary>
    internal TenantSession Fork(string mailboxId, string apiRoot = GraphHttp.Graph) => new(this) { MailboxId = mailboxId, ApiRoot = apiRoot };

    private TenantSession(TenantSession parent)
    {
        _parent = parent; Role = parent.Role; Upn = parent.Upn; _log = parent._log; _tenantId = parent._tenantId;
        _app = parent._app; _capp = parent._capp; _scopes = parent._scopes; TokenOverride = parent.TokenOverride;
    }
    public bool AppOnly => _capp != null;
    /// <summary>"/me" for a signed-in user, "/users/{address}" for app-only.</summary>
    public string Me => AppOnly ? $"/users/{Uri.EscapeDataString(Upn).Replace("%40", "@")}" : "/me";   // '@' stays as is; '#', an apostrophe or a space in an address would otherwise break the URL
    public Func<HttpMethod, string, bool>? Allowed { get; set; }

    private readonly IPublicClientApplication? _app;
    private readonly IConfidentialClientApplication? _capp;
    private readonly string[] _scopes;
    /// <summary>Fixed on purpose: every sign-in gets 4 attempts of 12 seconds, each opening a fresh browser window.</summary>
    private const int SecondsPerAttempt = 12, Attempts = 4;
    private readonly RunLog _log;
    private IAccount? _account;
    private readonly SemaphoreSlim _gate = new(1, 1);

    private readonly bool _remember;
    private readonly string _tenantId;

    /// <param name="rememberSignIn">Keep the interactive sign-in between runs (encrypted for this Windows user). The caller decides with
    /// <see cref="CopyConfig.MayRememberSignIn"/>, which allows it only for tenants listed in rememberSignInTenants. Ignored for app-only.</param>
    public TenantSession(SessionRole role, SideConfig cfg, bool appOnly, RunLog log, bool rememberSignIn = false, IEnumerable<string>? extraScopes = null)
    {
        Role = role; Upn = cfg.Upn; _log = log; _tenantId = cfg.Tenant;
        _scopes = (role == SessionRole.Source ? SourceScopes : TargetScopes).Concat(extraScopes ?? Array.Empty<string>()).Select(s => "https://graph.microsoft.com/" + s).ToArray();
        var authority = $"https://login.microsoftonline.com/{cfg.Tenant}";
        if (appOnly)
        {
            var builder = ConfidentialClientApplicationBuilder.Create(cfg.AppClientId).WithAuthority(authority);
            _capp = (cfg.ClientSecret.StartsWith(Certificates.Prefix, StringComparison.Ordinal)
                ? builder.WithCertificate(Certificates.Find(cfg.ClientSecret[Certificates.Prefix.Length..]))
                : builder.WithClientSecret(cfg.ClientSecret)).Build();
        }
        else
        {
            _app = PublicClientApplicationBuilder.Create(cfg.ClientId).WithAuthority(authority).WithRedirectUri("http://localhost").Build();
            if (rememberSignIn) { _remember = true; SignInCache.Attach(_app, cfg.Tenant, cfg.ClientId); }
        }
    }

    /// <summary>
    /// The application permissions (app roles) the app has actually been granted, read from the "roles" claim of its app-only token. Names only; no secret
    /// is involved. Empty for an interactive session. A permission added moments ago can take a few minutes to appear.
    /// </summary>
    public async Task<List<string>> GetGrantedRolesAsync()
    {
        if (!AppOnly) return new();
        var parts = (await GetTokenAsync()).Split('.');
        if (parts.Length < 2) return new();
        var payload = parts[1].Replace('-', '+').Replace('_', '/');
        payload = payload.PadRight(payload.Length + (4 - payload.Length % 4) % 4, '=');
        using var doc = JsonDocument.Parse(Convert.FromBase64String(payload));
        return doc.RootElement.TryGetProperty("roles", out var r) && r.ValueKind == JsonValueKind.Array
            ? r.EnumerateArray().Select(x => x.GetString() ?? "").Where(x => x != "").OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList()
            : new();
    }

    private volatile bool _forceRefresh;
    /// <summary>Makes the next token request ask Microsoft for a new token instead of using the cached one.</summary>
    internal void RefreshToken() { if (_parent != null) _parent.RefreshToken(); else _forceRefresh = true; }

    public async Task<string> GetTokenAsync()
    {
        if (_parent != null) return await _parent.GetTokenAsync();
        if (TokenOverride != null) return await TokenOverride();
        if (_capp != null)   // app-only: the token comes from the client secret, no sign-in
        {
            var force = _forceRefresh; _forceRefresh = false;
            return (await _capp.AcquireTokenForClient(new[] { "https://graph.microsoft.com/.default" }).WithForceRefresh(force).ExecuteAsync()).AccessToken;
        }

        await _gate.WaitAsync();
        try
        {
            var who = Role == SessionRole.Source ? "SOURCE" : "TARGET";
            var fromCache = false;
            if (_account == null && _remember)
            {
                // a sign-in remembered from an earlier run: only for this exact account in this exact tenant
                _account = await SignInCache.FindAccountAsync(_app!, Upn, _tenantId);
                fromCache = _account != null;
            }
            if (_account != null)
            {
                try
                {
                    var t = (await _app!.AcquireTokenSilent(_scopes, _account).WithForceRefresh(_forceRefresh).ExecuteAsync()).AccessToken;
                    _forceRefresh = false;
                    if (fromCache) _log.Info($">>> using the remembered sign-in: {who} (@{Domain}).");
                    return t;
                }
                catch (MsalUiRequiredException) { if (fromCache) _log.Info($"The remembered {who} sign-in has expired or needs consent: signing in again."); _account = null; }
            }
            // Four attempts, each opening a fresh browser tab: the newest tab is the one that counts.
            for (var attempt = 1; attempt <= Attempts; attempt++)
            {
                _log.Info($">>> SIGN IN NOW — {who}: use the account @{Domain} — attempt {attempt}/{Attempts}, waiting {SecondsPerAttempt}s (use the NEWEST window).");
                using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(SecondsPerAttempt));
                try
                {
                    var r = await _app!.AcquireTokenInteractive(_scopes).WithLoginHint(Upn).ExecuteAsync(cts.Token);
                    if (!string.Equals(r.Account.Username, Upn, StringComparison.OrdinalIgnoreCase))
                    {
                        if (_remember) await _app.RemoveAsync(r.Account);   // never keep a sign-in for the wrong account
                        throw new InvalidOperationException($"The {who} sign-in used a different account than the one configured. Stopping so nothing is read or written with the wrong account.");
                    }
                    if (_remember && !string.Equals(r.Account.HomeAccountId?.TenantId, _tenantId, StringComparison.OrdinalIgnoreCase))
                    {
                        await _app.RemoveAsync(r.Account);   // an account from another home tenant is never kept
                        throw new InvalidOperationException($"The {who} sign-in is from a different tenant than the configured one. Stopping.");
                    }
                    _account = r.Account;
                    _log.Info($">>> signed in: {who} (@{Domain}).");
                    return r.AccessToken;
                }
                catch (OperationCanceledException) { _log.Warn($"no sign-in within {SecondsPerAttempt}s."); }
            }
            throw new TimeoutException($"{who} sign-in was not completed after {Attempts} attempts.");
        }
        finally { _gate.Release(); }
    }
}
