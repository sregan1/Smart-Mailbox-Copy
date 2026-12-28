using System.Text.Json;
using System.Text.Json.Nodes;

namespace SmartMailboxCopy;

/// <summary>
/// Copies Inbox rules. Every rule is created switched OFF, because a rule can forward or delete mail and its addresses still point at the old tenant.
/// A rule whose folder cannot be found in the target is left out rather than changed. A rule with the same name as an existing target rule is left alone.
/// Rule names and addresses are never logged: rules are identified by their position in the list.
/// </summary>
internal sealed class RulesCopier
{
    private const string G = GraphHttp.Graph;
    private readonly GraphHttp _http; private readonly TenantSession _src, _tgt; private readonly RunLog _log;
    private readonly Action<string, string, string, string> _issue;

    public RulesCopier(GraphHttp http, TenantSession src, TenantSession tgt, RunLog log, Action<string, string, string, string> issue)
    {
        _http = http; _log = log; _issue = issue;
        _src = src.Fork(src.MailboxId); _tgt = tgt.Fork(tgt.MailboxId);
        Guards.ApplyRules(_src, _tgt);
    }

    private static readonly string[] WellKnown = { "inbox", "sentitems", "drafts", "deleteditems", "junkemail", "archive" };

    private async Task<List<JsonElement>> ReadRulesAsync(TenantSession s)
    {
        try { return await _http.GetAllAsync(s, $"{G}{s.Me}/mailFolders/inbox/messageRules"); }
        catch (InvalidOperationException ex) when (ex.Message.StartsWith("GET failed (403)"))
        {
            var (side, permission) = s.Role == SessionRole.Source ? ("source", "MailboxSettings.Read") : ("target", "MailboxSettings.ReadWrite");
            throw new InvalidOperationException($"the {side} app needs the {permission} permission, with admin consent");
        }
    }

    /// <summary>Counts the source's rules. A problem is only a warning here: it must not spoil the estimate for the mail.</summary>
    public async Task ScanAsync()
    {
        try { _log.Info($"Mail rules (source, read only): {(await ReadRulesAsync(_src)).Count} Inbox rules."); }
        catch (InvalidOperationException ex) { _log.Warn($"Mail rules could not be counted: {ex.Message}"); }
    }

    /// <returns>How many rules need a look (not copied).</returns>
    public async Task<int> CopyAsync(string container, CancellationToken ct)
    {
        _log.Info("\n=== Inbox rules (created switched off, for review)");
        var rules = await ReadRulesAsync(_src);
        if (rules.Count == 0) { _log.Info("Mail rules: none in the source."); return 0; }
        var existing = (await ReadRulesAsync(_tgt)).Select(r => Str(r, "displayName")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var srcWellKnown = new Dictionary<string, string>();
        foreach (var w in WellKnown.Append("msgfolderroot"))
        {
            var (st, j, _) = await _http.JsonAsync(_src, HttpMethod.Get, $"{G}{_src.Me}/mailFolders/{w}?$select=id");
            if (st == 200) srcWellKnown[Str(j, "id")] = w;
        }

        int created = 0, kept = 0, problems = 0, n = 0;
        foreach (var rule in rules)
        {
            ct.ThrowIfCancellationRequested();
            var label = $"rule {++n}";
            var name = Str(rule, "displayName");
            if (existing.Contains(name)) { kept++; _log.Info($"{label}: a rule with this name is already in the target; left as it is."); continue; }
            void Problem(string why) { problems++; _log.Warn($"{label}: not copied, {why}."); _issue("Rules", "", $"Rule {n} not copied", why); }
            if (rule.TryGetProperty("isReadOnly", out var ro) && ro.ValueKind == JsonValueKind.True) { Problem("it is read only and must be recreated by hand"); continue; }

            var body = new JsonObject { ["displayName"] = name, ["isEnabled"] = false, ["sequence"] = rule.TryGetProperty("sequence", out var sq) && sq.ValueKind == JsonValueKind.Number ? sq.GetInt32() : n };
            foreach (var part in new[] { "conditions", "exceptions", "actions" })
                if (rule.TryGetProperty(part, out var v) && v.ValueKind == JsonValueKind.Object) body[part] = JsonNode.Parse(v.GetRawText());
            if (body["actions"] is not JsonObject actions) { Problem("it has no actions Graph can recreate"); continue; }

            var folderMissing = false;
            foreach (var key in new[] { "moveToFolder", "copyToFolder" })
            {
                if (actions[key]?.GetValue<string>() is not { Length: > 0 } sourceFolder) continue;
                var targetFolder = await MapFolderAsync(sourceFolder, srcWellKnown, container);
                if (targetFolder == null) { folderMissing = true; break; }
                actions[key] = targetFolder;
            }
            if (folderMissing) { Problem("the folder it moves or copies to is not in the target"); continue; }

            var forwards = actions.ContainsKey("forwardTo") || actions.ContainsKey("redirectTo") || actions.ContainsKey("forwardAsAttachmentTo");
            int status;
            try { (status, _, _) = await _http.JsonAsync(_tgt, HttpMethod.Post, $"{G}{_tgt.Me}/mailFolders/inbox/messageRules", body, idempotent: false); }
            catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or IOException && !_http.Cancel.IsCancellationRequested) { status = 0; }
            // no clear answer: the rule may have been created anyway, so look before reporting it
            if (status is not (200 or 201 or 403) && (await ReadRulesAsync(_tgt)).Any(r => string.Equals(Str(r, "displayName"), name, StringComparison.OrdinalIgnoreCase))) status = 201;
            if (status is not (200 or 201)) { Problem(status == 403 ? "the target app needs the MailboxSettings.ReadWrite permission" : $"the target refused it (HTTP {status})"); continue; }
            created++;
            _log.Info($"{label}: created, switched off." + (forwards ? " It forwards or redirects mail: check the addresses before turning it on." : ""));
            if (forwards) _issue("Rules", "", $"Rule {n} forwards mail", "created switched off; check the addresses before turning it on");
        }
        _log.Info($"Mail rules: {created} created (all switched off), {kept} already there, {problems} not copied.");
        return problems;
    }

    /// <summary>The target folder with the same position as a source folder: walks up the source folder's names, then down the target's.</summary>
    private async Task<string?> MapFolderAsync(string sourceFolderId, Dictionary<string, string> srcWellKnown, string container)
    {
        var names = new List<string>(); var id = sourceFolderId; var anchor = "msgfolderroot";
        for (var depth = 0; depth < 30; depth++)
        {
            if (srcWellKnown.TryGetValue(id, out var w)) { anchor = w; break; }
            var (st, j, _) = await _http.JsonAsync(_src, HttpMethod.Get, $"{G}{_src.Me}/mailFolders/{id}?$select=id,displayName,parentFolderId");
            if (st != 200) return null;
            names.Insert(0, Str(j, "displayName"));
            id = Str(j, "parentFolderId");
        }
        var (ast, aj, _) = await _http.JsonAsync(_tgt, HttpMethod.Get, $"{G}{_tgt.Me}/mailFolders/{anchor}?$select=id");
        if (ast != 200) return null;
        var current = Str(aj, "id");
        // container mode: the whole source tree, system folders included, sits under the container folder by name
        if (container != "")
        {
            if (anchor != "msgfolderroot")
            {
                var (nst, nj, _) = await _http.JsonAsync(_src, HttpMethod.Get, $"{G}{_src.Me}/mailFolders/{anchor}?$select=id,displayName");
                if (nst != 200) return null;
                names.Insert(0, Str(nj, "displayName"));
                var (rst, rj, _) = await _http.JsonAsync(_tgt, HttpMethod.Get, $"{G}{_tgt.Me}/mailFolders/msgfolderroot?$select=id");
                if (rst != 200) return null;
                current = Str(rj, "id");
            }
            names.Insert(0, container);
        }
        foreach (var name in names)
        {
            var match = (await _http.GetAllAsync(_tgt, $"{G}{_tgt.Me}/mailFolders/{current}/childFolders?$top=100&$select=id,displayName"))
                .Where(k => string.Equals(Str(k, "displayName"), name, StringComparison.OrdinalIgnoreCase)).ToList();
            if (match.Count != 1) return null;
            current = Str(match[0], "id");
        }
        return current;
    }

    private static string Str(JsonElement e, string name) =>
        e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";
}
