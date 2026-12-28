// TEST HARNESS TOOL, not part of the product. It DELETES folders from the TEST TARGET mailbox, which the product itself never does.
// It removes only folders the test harness created: top-level folders (and folders under the Inbox) whose names start with one of our own test
// prefixes. Everything else in the mailbox is never touched. Safety:
//   - you must pass --confirm-target-mailbox <upn> equal to the config's targetUpn, which must not be in protectedMailboxes;
//   - without --delete it only LISTS what it would delete (names of our own test folders and item counts, never mail content);
//   - every request is checked: reads of the folder lists, and a DELETE only of a folder id this run listed under a test prefix.
// Deleting a mail folder moves it to Deleted Items (recoverable); --purge then deletes those copies from Deleted Items as well.
using System.Net.Http.Headers;
using System.Text.Json;
using Microsoft.Identity.Client;
using SmartMailboxCopy;

const string Graph = "https://graph.microsoft.com/v1.0";
var prefixes = new[] { "ZZ-Test-", "ZZ-Suite-", "ZZ-Seed-", "ZZ-Migrated-" };

string? Opt(string n) { var i = Array.IndexOf(args, n); return i >= 0 && i + 1 < args.Length ? args[i + 1] : null; }
bool Flag(string n) => args.Contains(n);
// --only narrows the run to some of our own prefixes (for example "ZZ-Test-;ZZ-Suite-"); it can never add one.
if (Opt("--only") is { } only)
{
    var wanted = only.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
    prefixes = prefixes.Where(wanted.Contains).ToArray();
    if (prefixes.Length == 0) { Console.WriteLine("--only matched none of the test prefixes."); return 1; }
}
if (args.Contains("--help") || args.Length == 0)
{
    Console.WriteLine("SmartMailboxCopyTargetCleanup --confirm-target-mailbox <targetUpn> [--only <prefix;prefix>] [--delete] [--purge] [--config <path>]\n  Lists (or with --delete removes) the ZZ-Test-, ZZ-Suite-, ZZ-Seed- and ZZ-Migrated- folders in the TEST target mailbox.\n  --purge also removes them from Deleted Items afterwards.");
    return 0;
}

string? FindConfig(string start) { var d = new DirectoryInfo(start); while (d != null) { var p = Path.Combine(d.FullName, "smartmailboxcopy.config.json"); if (File.Exists(p)) return p; d = d.Parent; } return null; }
var cfgPath = Opt("--config") ?? FindConfig(Directory.GetCurrentDirectory()) ?? FindConfig(AppContext.BaseDirectory);
if (cfgPath == null) { Console.WriteLine("smartmailboxcopy.config.json not found."); return 1; }
var root = JsonDocument.Parse(File.ReadAllText(cfgPath)).RootElement;
string C(string n) => root.TryGetProperty(n, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";
var tenant = C("targetTenant"); var clientId = C("targetClientId"); var upn = C("targetUpn");
if (tenant == "" || clientId == "" || upn == "" || tenant.StartsWith('<') || clientId.StartsWith('<') || upn.StartsWith('<')) { Console.WriteLine("targetTenant, targetClientId and targetUpn must be filled in."); return 1; }
var protectedList = root.TryGetProperty("protectedMailboxes", out var pm) && pm.ValueKind == JsonValueKind.Array ? pm.EnumerateArray().Select(x => x.GetString() ?? "").ToList() : new List<string>();
if (protectedList.Any(p => string.Equals(p, upn, StringComparison.OrdinalIgnoreCase))) { Console.WriteLine("Refusing: the target account is listed in protectedMailboxes."); return 1; }
if (!string.Equals(Opt("--confirm-target-mailbox"), upn, StringComparison.OrdinalIgnoreCase)) { Console.WriteLine("Refusing: pass --confirm-target-mailbox with the exact targetUpn from the config, to confirm it is the TEST target mailbox."); return 1; }
var doDelete = Flag("--delete"); var purge = Flag("--purge");

// ---- sign in (the target registration, Mail.ReadWrite only); remembered like the harness's other sign-ins ----
Environment.SetEnvironmentVariable(SignInCache.HarnessVariable, "1");
var remember = SignInCache.IsAllowed(tenant, root.TryGetProperty("rememberSignInTenants", out var rl) && rl.ValueKind == JsonValueKind.Array ? rl.EnumerateArray().Select(x => x.GetString() ?? "").ToList() : null);
var app = PublicClientApplicationBuilder.Create(clientId).WithAuthority($"https://login.microsoftonline.com/{tenant}").WithRedirectUri("http://localhost").Build();
if (remember) SignInCache.Attach(app, tenant, clientId);
var scopes = new[] { "https://graph.microsoft.com/Mail.ReadWrite" };
IAccount? account = null;
async Task<string> Token()
{
    if (account == null && remember) account = await SignInCache.FindAccountAsync(app, upn, tenant);
    if (account != null) { try { return (await app.AcquireTokenSilent(scopes, account).ExecuteAsync()).AccessToken; } catch (MsalUiRequiredException) { account = null; } }
    for (var attempt = 1; attempt <= 4; attempt++)
    {
        Console.WriteLine($">>> SIGN IN NOW with the test target account @{upn[(upn.IndexOf('@') + 1)..]} - attempt {attempt}/4, waiting 12s (use the NEWEST window).");
        using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(12));
        try
        {
            var r = await app.AcquireTokenInteractive(scopes).WithLoginHint(upn).ExecuteAsync(cts.Token);
            if (!string.Equals(r.Account.Username, upn, StringComparison.OrdinalIgnoreCase) || (remember && !string.Equals(r.Account.HomeAccountId?.TenantId, tenant, StringComparison.OrdinalIgnoreCase)))
            { if (remember) await app.RemoveAsync(r.Account); throw new InvalidOperationException("Signed in as a different account than the configured target. Stopping."); }
            account = r.Account; return r.AccessToken;
        }
        catch (OperationCanceledException) { Console.WriteLine("no sign-in within 12s."); }
    }
    throw new TimeoutException("Sign-in was not completed after 4 attempts.");
}

// ---- guarded HTTP: reads of the folder lists, and a DELETE only of a folder this run listed under a test prefix ----
var http = new HttpClient { Timeout = TimeSpan.FromMinutes(15) };
var owned = new HashSet<string>(StringComparer.Ordinal);
bool Allowed(HttpMethod m, string url)
{
    if (m == HttpMethod.Get) return url.StartsWith($"{Graph}/me?$select=") || url.StartsWith($"{Graph}/me/mailFolders?") || url.StartsWith($"{Graph}/me/mailFolders/inbox/childFolders?") || url.StartsWith($"{Graph}/me/mailFolders/deleteditems/childFolders?");
    return m == HttpMethod.Delete && url.StartsWith($"{Graph}/me/mailFolders/") && owned.Contains(url[$"{Graph}/me/mailFolders/".Length..]);
}
async Task<(int Status, JsonElement Json)> Send(HttpMethod m, string url)
{
    if (!Allowed(m, url)) throw new InvalidOperationException($"Refusing {m} {url}");
    for (var attempt = 0; ; attempt++)
    {
        using var req = new HttpRequestMessage(m, url);
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await Token());
        using var resp = await http.SendAsync(req);
        var text = await resp.Content.ReadAsStringAsync();
        var code = (int)resp.StatusCode;
        if (code is 429 or 503 or 504 && attempt < 5) { await Task.Delay(resp.Headers.RetryAfter?.Delta ?? TimeSpan.FromSeconds(5 * (attempt + 1))); continue; }
        JsonElement el = default; try { if (text.Length > 0) el = JsonDocument.Parse(text).RootElement.Clone(); } catch { }
        return (code, el);
    }
}
string Str(JsonElement e, string n) => e.ValueKind == JsonValueKind.Object && e.TryGetProperty(n, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";

var (ist, ij) = await Send(HttpMethod.Get, $"{Graph}/me?$select=userPrincipalName");
if (ist != 200 || !string.Equals(Str(ij, "userPrincipalName"), upn, StringComparison.OrdinalIgnoreCase)) { Console.WriteLine("The signed-in account is not the configured target. Stopping."); return 1; }

async Task<List<(string Id, string Name, int Items, int Kids)>> List(string url)
{
    var found = new List<(string, string, int, int)>();
    string? next = url;
    while (next != null)
    {
        var (st, j) = await Send(HttpMethod.Get, next);
        if (st != 200) throw new InvalidOperationException($"Could not list folders ({st}).");
        foreach (var f in j.GetProperty("value").EnumerateArray())
        {
            var name = Str(f, "displayName");
            if (!prefixes.Any(p => name.StartsWith(p, StringComparison.Ordinal))) continue;
            found.Add((Str(f, "id"), name, f.TryGetProperty("totalItemCount", out var t) && t.ValueKind == JsonValueKind.Number ? t.GetInt32() : 0, f.TryGetProperty("childFolderCount", out var c) && c.ValueKind == JsonValueKind.Number ? c.GetInt32() : 0));
        }
        next = j.TryGetProperty("@odata.nextLink", out var nl) ? nl.GetString() : null;
    }
    return found;
}

const string Select = "$select=id,displayName,totalItemCount,childFolderCount";
var places = new List<(string Where, string Url)> { ("top level", $"{Graph}/me/mailFolders?$top=100&{Select}"), ("under the Inbox", $"{Graph}/me/mailFolders/inbox/childFolders?$top=100&{Select}") };
var totalFolders = 0; var deleted = 0; var failed = 0;
foreach (var (where, url) in places)
{
    var list = await List(url);
    Console.WriteLine($"\nTest folders {where}: {list.Count}");
    foreach (var (id, name, items, kids) in list)
    {
        totalFolders++; owned.Add(id);
        Console.Write($"  {name}  ({items} items directly in it, {kids} subfolders)");
        if (!doDelete) { Console.WriteLine("  [would delete]"); continue; }
        var (st, _) = await Send(HttpMethod.Delete, $"{Graph}/me/mailFolders/{id}");
        if (st == 204) { deleted++; Console.WriteLine("  deleted (moved to Deleted Items)"); } else { failed++; Console.WriteLine($"  FAILED ({st})"); }
    }
}
if (doDelete && purge)
{
    var list = await List($"{Graph}/me/mailFolders/deleteditems/childFolders?$top=100&{Select}");
    Console.WriteLine($"\nTest folders now in Deleted Items: {list.Count}");
    foreach (var (id, name, items, kids) in list)
    {
        owned.Add(id);
        var (st, _) = await Send(HttpMethod.Delete, $"{Graph}/me/mailFolders/{id}");
        Console.WriteLine($"  {name}: {(st == 204 ? "removed from Deleted Items" : $"FAILED ({st})")}");
        if (st == 204) deleted++; else failed++;
    }
}
Console.WriteLine(doDelete ? $"\nDone: {deleted} folder deletions, {failed} failed." : $"\nDry run: {totalFolders} test folders found. Nothing was deleted. Run again with --delete (and --purge) to remove them.");
return failed > 0 ? 2 : 0;
