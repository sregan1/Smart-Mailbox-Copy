using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace SmartMailboxCopy;

/// <param name="Earlier">Messages not compared again because an earlier run found them identical and they have not changed since.</param>
public sealed record VerifyOutcome(int Paired, int Identical, int Different, int Unpaired, int Earlier = 0);

/// <summary>
/// Compares every copied message with its source (paired by internet message id) field by field.
/// Reports never contain mail content: content fields are named, never shown; only flags, dates and importance show values.
/// </summary>
internal sealed class FidelityVerifier
{
    private const string G = GraphHttp.Graph;
    private const string PrTime = "SystemTime 0x0E06", PrSubmit = "SystemTime 0x0039", PrFlags = "Integer 0x0E07";
    private const string Select = "id,subject,body,isDraft,isRead,receivedDateTime,sentDateTime,importance,categories,flag,from,toRecipients,ccRecipients,bccRecipients,internetMessageId,internetMessageHeaders";
    private static readonly string Expand =
        $"attachments($select=name,size,isInline),singleValueExtendedProperties($filter=id eq '{PrTime}' or id eq '{PrFlags}' or id eq '{PrSubmit}')";
    private static readonly HashSet<string> ShownValues = new() { "isDraft", "isRead", "received", "sent", "importance", "flag", "body.type" };

    private readonly GraphHttp _http; private readonly TenantSession _src, _tgt; private readonly RunLog _log;
    public FidelityVerifier(GraphHttp http, TenantSession src, TenantSession tgt, RunLog log) { _http = http; _src = src; _tgt = tgt; _log = log; }

    public async Task<VerifyOutcome> VerifyAsync(IReadOnlyDictionary<string, string> sourceByMessageId, IReadOnlyList<(string MessageId, string TargetId)> copies)
    {
        var pairs = new List<(string Key, string SrcId, string DstId)>(); var unpaired = 0; var n = 0;
        foreach (var (imid, tid) in copies)
        {
            if (imid != "" && sourceByMessageId.TryGetValue(imid, out var sid)) pairs.Add(($"item {++n}", sid, tid)); else unpaired++;
        }
        _log.Info($"{copies.Count} messages in the target folder; {pairs.Count} paired with a source message by internet message id; {unpaired} could not be paired.");
        return await CompareAsync(pairs, unpaired);
    }

    /// <summary>Compares already-paired messages (key is a label for the log, never content). Used directly by tree mode, which pairs per folder.</summary>
    public async Task<VerifyOutcome> CompareAsync(IReadOnlyList<(string Key, string SrcId, string DstId)> pairs, int unpaired, Action<int, int>? progress = null, Action<string>? identicalSource = null)
    {
        int identical = 0, failedPairs = 0; var perField = new SortedDictionary<string, int>(); var info = new SortedDictionary<string, int>(); var i = 0;
        var gate = new object();
        // Messages are read in groups: one $batch call of up to 10 reads for the source and one for the target, one group at a time. If $batch is
        // not available the same reads are sent one by one (four at a time, the limit per mailbox).
        await Parallel.ForEachAsync(pairs.Chunk(GroupSize), new ParallelOptions { MaxDegreeOfParallelism = GroupsAtOnce, CancellationToken = _http.Cancel }, async (group, _) =>
        {
            var fromSrc = FetchAsync(_src, group.Select(p => p.SrcId).ToList()); var fromTgt = FetchAsync(_tgt, group.Select(p => p.DstId).ToList());
            var rs = await fromSrc; var rt = await fromTgt;
            for (var g = 0; g < group.Length; g++)
            {
                var key = group[g].Key;
                SortedDictionary<string, string> a, b;
                try { a = Snapshot(rs[g].Status, rs[g].Json); b = Snapshot(rt[g].Status, rt[g].Json); }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    // one unusual message must not fail the whole mailbox: it is counted as not compared
                    _log.Warn($"- {key}: could not be compared ({ex.GetType().Name}).");
                    lock (gate) { i++; failedPairs++; }
                    continue;
                }
                if (a.ContainsKey("_error") || b.ContainsKey("_error"))
                {
                    _log.Warn($"- {key}: could not be read for comparison (source {a.GetValueOrDefault("_error", "ok")}, target {b.GetValueOrDefault("_error", "ok")}).");
                    lock (gate) { i++; failedPairs++; }
                    continue;
                }
                var keys = a.Keys.Union(b.Keys).ToList();
                var diffs = keys.Where(k => !k.StartsWith("info.") && a.GetValueOrDefault(k) != b.GetValueOrDefault(k)).ToList();
                var infoDiffs = keys.Where(k => k.StartsWith("info.") && a.GetValueOrDefault(k) != b.GetValueOrDefault(k)).ToList();
                int n;
                lock (gate)
                {
                    n = ++i;
                    foreach (var k in infoDiffs) info[k] = info.GetValueOrDefault(k) + 1;
                    foreach (var k in diffs) perField[k] = perField.GetValueOrDefault(k) + 1;
                    if (diffs.Count == 0) { identical++; identicalSource?.Invoke(group[g].SrcId); }
                }
                if (n % 25 == 0) _log.Info($"  …compared {n}/{pairs.Count}");
                if (n % 5 == 0 || n == pairs.Count) progress?.Invoke(n, pairs.Count);   // for a screen; never parsed out of the log
                if (diffs.Count == 0) continue;
                _log.Info($"- {key}: differs in " + string.Join("; ", diffs.Select(k => ShownValues.Contains(k) ? $"{k} `{a.GetValueOrDefault(k)}` → `{b.GetValueOrDefault(k)}`" : k)));
                if (diffs.Contains("attachments"))   // sizes and inline flags only, never names
                    _log.Info($"    attachments (size, inline) source: [{AttachmentShape(a.GetValueOrDefault("attachments"))}]  target: [{AttachmentShape(b.GetValueOrDefault("attachments"))}]");
            }
        });
        unpaired += failedPairs;
        _log.Info($"{identical} of {pairs.Count} items identical on every compared field; {unpaired} could not be paired or read.");
        _log.Info($"Fields that differed, by number of items: {(perField.Count == 0 ? "none" : string.Join(", ", perField.Select(p => $"{p.Key}={p.Value}")))}");
        _log.Info($"Informational differences (not counted as loss): {(info.Count == 0 ? "none" : string.Join(", ", info.Select(p => $"{p.Key}={p.Value}")))}");
        return new VerifyOutcome(pairs.Count, identical, pairs.Count - identical - failedPairs, unpaired);
    }

    /// <summary>"name:12KB:inline | other:3KB" becomes "12KB inline, 3KB": the shape of the attachments without their names.</summary>
    private static string AttachmentShape(string? s) =>
        string.IsNullOrEmpty(s) ? "none" : string.Join(", ", s.Split(" | ").Select(p => { var m = Regex.Match(p, @":(\d+KB|item)(:inline)?$"); return m.Success ? m.Groups[1].Value + (m.Groups[2].Success ? " inline" : "") : "?"; }));

    /// <summary>Messages read per group, and groups at a time. The first live run (groups of 20, two at a time) made Microsoft throttle the target, so this is 10 and 1; raise it only if a run shows no throttling.</summary>
    private const int GroupSize = 10, GroupsAtOnce = 1;
    private bool _batchBroken;

    private static string MessageUrl(TenantSession s, string id) => $"{s.Me}/messages/{id}?$select={Select}&$expand={Uri.EscapeDataString(Expand).Replace("%24", "$")}";

    /// <summary>Reads the messages in one $batch call; if $batch itself fails, reads them one by one instead (and keeps doing so for the rest of the run).</summary>
    private async Task<List<(int Status, JsonElement Json)>> FetchAsync(TenantSession s, IReadOnlyList<string> ids)
    {
        var urls = ids.Select(id => MessageUrl(s, id)).ToList();
        if (!_batchBroken)
        {
            try { return await _http.BatchGetAsync(s, urls); }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                _batchBroken = true;
                _log.Warn($"[{s.Role}] reading messages in $batch calls did not work ({ex.Message}); reading them one at a time from now on.");
            }
        }
        var single = await Task.WhenAll(urls.Select(async u => { var (st, j, _) = await _http.JsonAsync(s, HttpMethod.Get, GraphHttp.Graph + u); return (st, j); }));
        return single.ToList();
    }

    private static SortedDictionary<string, string> Snapshot(int status, JsonElement j)
    {
        var d = new SortedDictionary<string, string>();
        if (status != 200) { d["_error"] = status.ToString(); return d; }
        string S(string n) => j.TryGetProperty(n, out var v) && v.ValueKind != JsonValueKind.Null ? v.ToString() : "";
        string Addrs(string n) => j.TryGetProperty(n, out var v) && v.ValueKind == JsonValueKind.Array
            ? string.Join(";", v.EnumerateArray().Select(Addr).OrderBy(x => x, StringComparer.Ordinal)) : "";
        string Prop(JsonElement e, string n) => e.ValueKind == JsonValueKind.Object && e.TryGetProperty(n, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";
        string Addr(JsonElement e) => e.ValueKind == JsonValueKind.Object && e.TryGetProperty("emailAddress", out var ea) ? Prop(ea, "address").ToLowerInvariant() : "";
        // the whole body, not just Graph's short preview; line endings and runs of spaces are evened out
        var bodyText = Regex.Replace(j.TryGetProperty("body", out var full) ? Prop(full, "content") : "", @"\s+", " ").Trim();
        d["subject"] = S("subject");
        d["body.type"] = j.TryGetProperty("body", out var bd) ? Prop(bd, "contentType") : "";
        d["body.text"] = Convert.ToHexString(SHA1.HashData(System.Text.Encoding.UTF8.GetBytes(bodyText)))[..10];
        d["isDraft"] = S("isDraft"); d["isRead"] = S("isRead");
        d["received"] = S("receivedDateTime"); d["sent"] = S("sentDateTime"); d["importance"] = S("importance");
        d["categories"] = j.TryGetProperty("categories", out var c) ? string.Join(",", c.EnumerateArray().Select(x => x.GetString())) : "";
        d["flag"] = j.TryGetProperty("flag", out var f) && f.TryGetProperty("flagStatus", out var fs) ? fs.GetString() ?? "" : "";
        d["from"] = j.TryGetProperty("from", out var fr) ? Addr(fr) : "";
        d["to"] = Addrs("toRecipients"); d["cc"] = Addrs("ccRecipients"); d["bcc"] = Addrs("bccRecipients");
        // File attachments are compared by name, exact size and inline flag. An item attachment (an embedded message) is compared by name
        // and inline flag only: Exchange re-serializes the embedded message on import, so its reported size can shift by a few KB.
        // That size is kept as an informational difference (info.itemAttachmentSize), never silently dropped.
        string AttType(JsonElement x) => x.TryGetProperty("@odata.type", out var t) ? t.GetString() ?? "" : "";
        bool IsItem(JsonElement x) => AttType(x).EndsWith("itemAttachment", StringComparison.OrdinalIgnoreCase);
        if (j.TryGetProperty("attachments", out var at))
        {
            var list = at.EnumerateArray().ToList();
            long Size(JsonElement x) => x.TryGetProperty("size", out var z) && z.ValueKind == JsonValueKind.Number ? z.GetInt64() : 0;
            bool Inline(JsonElement x) => x.TryGetProperty("isInline", out var z) && z.ValueKind == JsonValueKind.True;
            d["attachments"] = string.Join(" | ", list.Select(x => $"{Prop(x, "name")}:{(IsItem(x) ? "item" : Size(x) / 1024 + "KB")}{(Inline(x) ? ":inline" : "")}").OrderBy(x => x, StringComparer.Ordinal));
            d["info.itemAttachmentSize"] = string.Join(",", list.Where(IsItem).Select(x => (Size(x) / 1024) + "KB").OrderBy(x => x, StringComparer.Ordinal));
        }
        else d["attachments"] = "";
        d["info.internetMessageId"] = S("internetMessageId");
        d["info.headers.count"] = j.TryGetProperty("internetMessageHeaders", out var hh) && hh.ValueKind == JsonValueKind.Array ? hh.GetArrayLength().ToString() : "";
        // PidTagMessageFlags differs by the UNMODIFIED bit after an import (see docs/SPIKE-FINDINGS.md); informational only.
        if (j.TryGetProperty("singleValueExtendedProperties", out var sv) && sv.ValueKind == JsonValueKind.Array)
            foreach (var p in sv.EnumerateArray()) d["info.prop " + Prop(p, "id")] = Prop(p, "value");
        return d;
    }
}
