using System.Text;
using System.Text.Json;

namespace SmartMailboxCopy;

/// <summary>An item as the import/export API lists it. Keys holds the names (never the values) of the properties the API returned, for discovery.</summary>
internal sealed record AdminItem(string Id, string Type, long Size, string Keys = "", string ChangeKey = "", string Created = "");
internal sealed record ExportedItem(string Id, string Data);

/// <summary>An import session: a pre-authenticated URL (no Authorization header) tied to one target mailbox.</summary>
internal sealed class ImportSession
{
    public string Url { get; init; } = "";
    public DateTime ExpiresUtc { get; init; }
    /// <summary>The target session this import URL belongs to: imports count against that mailbox's request budget.</summary>
    public TenantSession? Owner { get; init; }
    public bool NearlyExpired => ExpiresUtc - DateTime.UtcNow < TimeSpan.FromSeconds(60);
}

/// <summary>ItemId and ChangeKey are those of the target item, when the import answered with them.</summary>
internal sealed record ImportResult(bool Ok, string Detail, int Status, string ItemId = "", string ChangeKey = "");

/// <summary>Thin wrappers over Microsoft Graph's mailbox import/export API (/admin/exchange/mailboxes/...).</summary>
internal static class ImportExportApi
{
    private const string G = GraphHttp.Graph;
    private static readonly JsonSerializerOptions ImportJson = new() { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping };

    public static async Task<string> GetMailboxIdAsync(GraphHttp http, TenantSession s)
    {
        var (status, json, body) = await http.JsonAsync(s, HttpMethod.Get, $"{G}{s.Me}/settings/exchange");
        if (status != 200) throw new InvalidOperationException($"Could not get the {s.Role} mailbox id ({status}): {GraphHttp.Truncate(body)}");
        return json.GetProperty("primaryMailboxId").GetString()!;
    }

    public static Task<List<JsonElement>> ListFoldersAsync(GraphHttp http, TenantSession s) =>
        http.GetAllAsync(s, $"{s.ApiRoot}/admin/exchange/mailboxes/{s.MailboxId}/folders?$top=100");

    /// <summary>Set once a request for larger, trimmed pages is refused; from then on the plain 100 per page is asked for.</summary>
    private static volatile bool _plainPages;

    public static async Task<List<AdminItem>> ListItemsAsync(GraphHttp http, TenantSession s, string adminFolderId)
    {
        var url = $"{s.ApiRoot}/admin/exchange/mailboxes/{s.MailboxId}/folders/{adminFolderId}/items";
        List<JsonElement>? items = null;
        if (!_plainPages)
        {
            // large folders: ask for big pages holding only what is used. Not documented, so fall back if it is refused.
            try { items = await http.GetAllAsync(s, url + "?$top=1000&$select=id,type,size,changeKey,createdDateTime"); }
            catch (InvalidOperationException ex) when (ex.Message.StartsWith("GET failed (400)")) { _plainPages = true; }
        }
        items ??= await http.GetAllAsync(s, url + "?$top=100");
        return items.Select(i => new AdminItem(
            i.GetProperty("id").GetString()!,
            i.TryGetProperty("type", out var t) ? t.GetString() ?? "" : "",
            i.TryGetProperty("size", out var z) ? z.GetInt64() : 0,
            string.Intern(string.Join(",", i.EnumerateObject().Select(p => p.Name))),
            i.TryGetProperty("changeKey", out var ck) && ck.ValueKind == JsonValueKind.String ? ck.GetString() ?? "" : "",
            i.TryGetProperty("createdDateTime", out var cd) && cd.ValueKind == JsonValueKind.String ? cd.GetString() ?? "" : "")).ToList();
    }

    /// <summary>Exports items in batches of 20 (the API maximum); a failed batch is retried one item at a time.</summary>
    public static async Task<List<ExportedItem>> ExportAsync(GraphHttp http, TenantSession s, IReadOnlyList<string> ids, RunLog log)
    {
        var result = new List<ExportedItem>();
        var url = $"{s.ApiRoot}/admin/exchange/mailboxes/{s.MailboxId}/exportItems";
        for (var offset = 0; offset < ids.Count; offset += 20)
        {
            var batch = ids.Skip(offset).Take(20).ToList();
            var (status, body) = await Post(batch);
            if (status == 200 && TryCollect(body, result)) { }
            else
            {
                log.Warn($"batch export of {batch.Count} items failed ({status}): {GraphHttp.Truncate(body, 200)} — retrying that batch one item at a time");
                foreach (var id in batch)
                {
                    var (s1, b1) = await Post(new[] { id });
                    if (s1 == 200 && TryCollect(b1, result)) { }
                    else log.Error($"EXPORT FAILED for source item id {id} ({s1}): {GraphHttp.Truncate(b1, 200)}");
                }
            }
            log.Debug($"exported {result.Count}/{ids.Count}");
        }
        return result;

        Task<(int Status, string Body)> Post(IEnumerable<string> itemIds) =>
            http.SendAsync(s, HttpMethod.Post, url, new StringContent(JsonSerializer.Serialize(new { itemIds }), Encoding.UTF8, "application/json"));

        // Reads the items straight out of the response and lets go of the parsed copy at once (a batch can be tens of MB); nothing is added unless all parse.
        static bool TryCollect(string body, List<ExportedItem> into)
        {
            try
            {
                using var doc = JsonDocument.Parse(body);
                var got = new List<ExportedItem>();
                foreach (var v in doc.RootElement.GetProperty("value").EnumerateArray())
                    got.Add(new ExportedItem(v.GetProperty("itemId").GetString()!, v.GetProperty("data").GetString()!));
                into.AddRange(got);
                return true;
            }
            catch (Exception ex) when (ex is JsonException or KeyNotFoundException or InvalidOperationException) { return false; }
        }
    }

    public static async Task<ImportSession> CreateSessionAsync(GraphHttp http, TenantSession target)
    {
        var (status, json, body) = await http.JsonAsync(target, HttpMethod.Post, $"{target.ApiRoot}/admin/exchange/mailboxes/{target.MailboxId}/createImportSession");
        if (status is not (200 or 201)) throw new InvalidOperationException($"createImportSession failed ({status}): {GraphHttp.Truncate(body)}");
        var url = json.GetProperty("importUrl").GetString()!;
        // The URL is pre-authenticated, so make sure it points at the target mailbox and nowhere else.
        if (new Uri(url).Host != "outlook.office365.com" || !Uri.UnescapeDataString(url).Contains(target.MailboxId))
            throw new RefusalException("The import URL is not the target mailbox on outlook.office365.com. Stopping.");
        return new ImportSession { Url = url, ExpiresUtc = json.GetProperty("expirationDateTime").GetDateTime().ToUniversalTime(), Owner = target };
    }

    /// <summary>Status is the HTTP status; 401 or 403 usually means the import URL expired and a new session is needed.</summary>
    /// <param name="updateItemId">Set, with the change key the item had when this tool created it, to overwrite that target item instead of creating one.
    /// Exchange refuses the update when the item has changed in the target since.</param>
    public static async Task<ImportResult> ImportAsync(GraphHttp http, ImportSession session, string adminFolderId, string data, string updateItemId = "", string changeKey = "")
    {
        // Relaxed escaping keeps '+' in the base64 as it is (the default writes \u002B, about 8% more to upload); base64 holds nothing that needs escaping.
        object request = updateItemId == "" ? new { FolderId = adminFolderId, Mode = "create", Data = data }
            : new { FolderId = adminFolderId, Mode = "update", ItemId = updateItemId, ChangeKey = changeKey, Data = data };
        var content = new StringContent(JsonSerializer.Serialize(request, ImportJson), Encoding.UTF8, "application/json");
        try
        {
            // not idempotent: after a timeout or a dropped connection the item may already be in the target, and sending it again would duplicate it
            var (status, body) = await http.SendAsync(null, HttpMethod.Post, session.Url, content, idempotent: false, limitAs: session.Owner);   // no Authorization header, by design
            if (status != 200) return new ImportResult(false, $"{status}: {GraphHttp.Truncate(body, 300)}", status);
            string newId = "", newKey = "";
            try
            {
                using var doc = JsonDocument.Parse(body);
                if (doc.RootElement.TryGetProperty("itemId", out var i)) newId = i.GetString() ?? "";
                if (doc.RootElement.TryGetProperty("changeKey", out var k)) newKey = k.GetString() ?? "";
            }
            catch (JsonException) { /* the import worked; only the id is unknown */ }
            return new ImportResult(true, "", status, newId, newKey);
        }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or IOException && !http.Cancel.IsCancellationRequested)
        {
            return new ImportResult(false, $"no answer ({ex.GetType().Name}); the item may or may not have been imported. Run again: the duplicate check skips it if it arrived", 0);
        }
    }
}
